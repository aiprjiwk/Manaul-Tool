import os
import shutil
import json
from datetime import datetime
from fastapi import FastAPI, Request, Form, File, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from typing import List, Optional, Dict, Any

from bs4 import BeautifulSoup
from app.database import (
    init_db, get_all_modules, get_module_by_id, update_module_tags,
    batch_update_module_tags, update_module_content, save_module_full_content, reset_module_content,
    add_module, move_module_order, get_all_tags, add_tag, update_tag, delete_tag,
    get_recent_manual_orders, get_distinct_manual_types
)
from app.parser import ingest_master_manual, parse_uploaded_docx, extract_module_html, get_effective_module_indices
from app.generator import generate_custom_manual, OUTPUT_DIR

# Initialize App
app = FastAPI(title="IWK Manual Generator & CCMS")

BASE_DIR = os.path.dirname(__file__)
STATIC_DIR = os.path.join(BASE_DIR, "static")
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
UPLOADS_DIR = os.path.join(os.path.dirname(BASE_DIR), "data", "uploads")
MEDIA_DIR = os.path.join(os.path.dirname(BASE_DIR), "data", "media")

os.makedirs(STATIC_DIR, exist_ok=True)
os.makedirs(UPLOADS_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(MEDIA_DIR, exist_ok=True)

app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
app.mount("/media", StaticFiles(directory=MEDIA_DIR), name="media")
templates = Jinja2Templates(directory=TEMPLATES_DIR)

# Pydantic Request Models
class GenerateRequest(BaseModel):
    order_no: str
    customer_name: str
    machine_model: str
    serial_no: str
    doc_version: str
    year_manufacture: str
    selected_modules: List[int]
    export_pdf: bool = True

class ModuleUpdateRequest(BaseModel):
    title: str
    content_preview: str
    is_mandatory: bool
    tags: List[str]

class ModuleMoveRequest(BaseModel):
    direction: str

class FullContentUpdateRequest(BaseModel):
    title: str
    content_html: str

class TagCreateRequest(BaseModel):
    tag_name: str
    category: str
    description: Optional[str] = ""
    color: Optional[str] = "blue"

class TagUpdateRequest(BaseModel):
    tag_name: str
    category: Optional[str] = None
    description: Optional[str] = ""
    color: Optional[str] = "blue"

class MappingItem(BaseModel):
    title: str
    level: int
    preview: str
    action: str
    chapter_num: int
    existing_module_id: Optional[int] = None
    tags: List[str] = []

class ConfirmMappingRequest(BaseModel):
    mappings: List[MappingItem]
    manual_type: Optional[str] = "FP 10"

class MatrixItem(BaseModel):
    id: int
    tags: List[str]
    is_mandatory: Optional[bool] = None

class MatrixSaveRequest(BaseModel):
    updates: List[MatrixItem]

@app.on_event("startup")
def startup_event():
    init_db()
    ingest_master_manual(force=False)

# 1. Dashboard
@app.get("/", response_class=HTMLResponse)
async def dashboard_view(request: Request):
    modules = get_all_modules()
    tags = get_all_tags()
    recent_orders = get_recent_manual_orders(10)

    return templates.TemplateResponse(
        request=request,
        name="dashboard.html",
        context={
            "active_page": "dashboard",
            "total_modules": len(modules),
            "total_tags": len(tags),
            "total_generated": len(recent_orders),
            "recent_orders": recent_orders
        }
    )

def compute_section_hierarchy(modules: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Calculates hierarchical multilevel numbering (1 -> 1.1 -> 1.4 -> 1.4.1) like Word Navigation Pane."""
    h1 = 0
    h2 = 0
    h3 = 0
    h4 = 0
    for m in modules:
        lvl = m.get("heading_level", 1)
        if lvl == 1:
            h1 += 1
            h2 = 0
            h3 = 0
            h4 = 0
            m["section_num"] = str(h1)
            m["parent_num"] = ""
        elif lvl == 2:
            h2 += 1
            h3 = 0
            h4 = 0
            m["section_num"] = f"{h1}.{h2}"
            m["parent_num"] = str(h1)
        elif lvl == 3:
            h3 += 1
            h4 = 0
            m["section_num"] = f"{h1}.{h2}.{h3}"
            m["parent_num"] = f"{h1}.{h2}"
        elif lvl == 4:
            h4 += 1
            m["section_num"] = f"{h1}.{h2}.{h3}.{h4}"
            m["parent_num"] = f"{h1}.{h2}.{h3}"
        else:
            m["section_num"] = ""
            m["parent_num"] = ""

    all_parents = set(m["parent_num"] for m in modules if m["parent_num"])
    for m in modules:
        m["has_children"] = m["section_num"] in all_parents

    return modules

# 2. Generator Page
@app.get("/generate", response_class=HTMLResponse)
async def generator_view(
    request: Request,
    order_no: Optional[str] = "55963",
    customer: Optional[str] = "Customer, XX",
    serial_no: Optional[str] = "305",
    machine_model: Optional[str] = "IWK FP 10",
    manual_type: Optional[str] = None
):
    distinct_types = get_distinct_manual_types()
    current_type = manual_type if manual_type else (distinct_types[0] if distinct_types else "FP 10")
    
    if current_type and current_type.lower() != "all":
        modules = get_all_modules(manual_type=current_type)
        if not modules:
            modules = get_all_modules()
    else:
        modules = get_all_modules()

    modules = compute_section_hierarchy(modules)
    tags = get_all_tags()

    model_tags = [t for t in tags if t.get("category") == "Machine Model" or t.get("tag_name", "").startswith("Model:")]
    standard_tags = [t for t in tags if t.get("category") == "Safety & Compliance" or t.get("tag_name", "").startswith("Standard:") or t.get("tag_name", "").startswith("Safety:")]
    station_tags = [t for t in tags if t.get("category") in ["Station", "Tooling / Closure"] or t.get("tag_name", "").startswith("Station:") or t.get("tag_name", "").startswith("Closure:")]
    option_tags = [t for t in tags if t.get("category") in ["Options", "Controls", "Maintenance"] or t.get("tag_name", "").startswith("Option:") or t.get("tag_name", "").startswith("Controls:") or t.get("tag_name", "").startswith("Maintenance:")]

    # Group modules by Chapter
    chapters: Dict[int, Dict[str, Any]] = {}
    for m in modules:
        ch = m["chapter_num"]
        if ch not in chapters:
            chapters[ch] = {
                "num": ch,
                "title": m["chapter_title"] or f"Chapter {ch}",
                "modules": []
            }
        chapters[ch]["modules"].append(m)

    return templates.TemplateResponse(
        request=request,
        name="generator.html",
        context={
            "active_page": "generate",
            "all_modules": modules,
            "all_tags": tags,
            "model_tags": model_tags,
            "standard_tags": standard_tags,
            "station_tags": station_tags,
            "option_tags": option_tags,
            "chapters": chapters,
            "chapters_json": json.dumps(chapters),
            "modules_json": json.dumps(modules),
            "default_order": order_no,
            "default_customer": customer,
            "default_serial": serial_no,
            "default_model": machine_model,
            "distinct_types": distinct_types,
            "selected_type": current_type
        }
    )

# 3. Generate Action Endpoint
@app.post("/api/generate")
async def api_generate(req: GenerateRequest):
    try:
        result = generate_custom_manual(
            order_no=req.order_no,
            customer_name=req.customer_name,
            machine_model=req.machine_model,
            serial_no=req.serial_no,
            doc_version=req.doc_version,
            year_manufacture=req.year_manufacture,
            selected_module_ids=req.selected_modules,
            export_pdf=req.export_pdf
        )
        return {"success": True, **result}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 4. Content Modules View
@app.get("/modules", response_class=HTMLResponse)
async def modules_view(request: Request, manual_type: Optional[str] = None):
    distinct_types = get_distinct_manual_types()
    current_type = manual_type or "all"
    
    if current_type != "all":
        modules = get_all_modules(manual_type=current_type)
    else:
        modules = get_all_modules()
        
    modules = compute_section_hierarchy(modules)
    tags = get_all_tags()

    # Get distinct chapter numbers and titles
    chapters_map = {}
    for m in modules:
        ch = m["chapter_num"]
        if ch not in chapters_map:
            chapters_map[ch] = m["chapter_title"]

    chapters_list = [{"num": k, "title": v} for k, v in sorted(chapters_map.items())]

    return templates.TemplateResponse(
        request=request,
        name="modules.html",
        context={
            "active_page": "modules",
            "modules": modules,
            "all_tags": tags,
            "chapters_list": chapters_list,
            "distinct_types": distinct_types,
            "selected_type": current_type
        }
    )

# 5. Update Module Endpoint
@app.post("/api/modules/{module_id}")
async def api_update_module(module_id: int, req: ModuleUpdateRequest):
    try:
        update_module_content(
            module_id=module_id,
            title=req.title,
            content_preview=req.content_preview,
            tags=req.tags,
            is_mandatory=req.is_mandatory
        )
        return {"success": True}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 5.0 Move Module Order Endpoint
@app.post("/api/modules/{module_id}/move")
async def api_move_module(module_id: int, req: ModuleMoveRequest):
    try:
        success = move_module_order(module_id, req.direction)
        if success:
            return {"success": True}
        return {"success": False, "error": "ไม่สามารถเลื่อนได้ (อยู่บนสุดหรือล่างสุดแล้ว)"}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 5.1 Full Content Editor API
@app.get("/api/modules/{module_id}/content")
async def api_get_module_content(module_id: int):
    try:
        mod = get_module_by_id(module_id)
        if not mod:
            raise HTTPException(status_code=404, detail="Module not found")
            
        is_custom = bool(mod.get("custom_content_html"))
        if is_custom:
            content_html = mod["custom_content_html"]
        else:
            s_idx, e_idx = get_effective_module_indices(module_id)
            if s_idx == 0 and e_idx == 0:
                s_idx = mod.get("body_start_index", 0)
                e_idx = mod.get("body_end_index", 0)
            content_html = extract_module_html(s_idx, e_idx)
            if not content_html:
                content_html = f"<h3>{mod['title']}</h3><p>{mod.get('content_preview', '')}</p>"
                
        return {
            "success": True,
            "id": mod["id"],
            "title": mod["title"],
            "chapter_num": mod["chapter_num"],
            "content_html": content_html,
            "is_custom": is_custom
        }
    except Exception as e:
        return {"success": False, "error": str(e)}

@app.post("/api/modules/{module_id}/content")
async def api_save_module_content(module_id: int, req: FullContentUpdateRequest):
    try:
        soup = BeautifulSoup(req.content_html, "html.parser")
        plain_text = soup.get_text(separator=" ", strip=True)
        preview = plain_text[:250]
        
        save_module_full_content(
            module_id=module_id,
            title=req.title,
            content_html=req.content_html,
            content_preview=preview
        )
        return {"success": True, "preview": preview, "title": req.title}
    except Exception as e:
        return {"success": False, "error": str(e)}

@app.post("/api/modules/{module_id}/reset")
async def api_reset_module_content(module_id: int):
    try:
        mod = get_module_by_id(module_id)
        if not mod:
            raise HTTPException(status_code=404, detail="Module not found")
        reset_module_content(module_id)
        start_i = mod.get("body_start_index", 0)
        end_i = mod.get("body_end_index", 0)
        content_html = extract_module_html(start_i, end_i)
        return {"success": True, "content_html": content_html}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 5.2 Upload Image for Word Editor
@app.post("/api/upload-image")
async def api_upload_image(image: UploadFile = File(...)):
    try:
        safe_name = f"user_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(image.filename)}"
        target_path = os.path.join(MEDIA_DIR, safe_name)
        with open(target_path, "wb") as buffer:
            shutil.copyfileobj(image.file, buffer)
        return {"success": True, "url": f"/media/{safe_name}", "filename": safe_name}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 6. File Mapping View
@app.get("/mapping", response_class=HTMLResponse)
async def mapping_view(request: Request):
    modules = get_all_modules()
    tags = get_all_tags()
    distinct_types = get_distinct_manual_types()

    # JSON representation for JavaScript
    existing_modules_json = json.dumps([
        {"id": m["id"], "chapter_num": m["chapter_num"], "title": m["title"], "manual_type": m.get("manual_type", "FP 10")}
        for m in modules
    ])
    all_tags_json = json.dumps([t["tag_name"] for t in tags])

    return templates.TemplateResponse(
        request=request,
        name="mapping.html",
        context={
            "active_page": "mapping",
            "existing_modules_json": existing_modules_json,
            "all_tags_json": all_tags_json,
            "distinct_types": distinct_types
        }
    )

# 7. Upload and Analyze Mapping Endpoint
@app.post("/api/upload-mapping")
async def api_upload_mapping(file: UploadFile = File(...), source_name: Optional[str] = Form("")):
    try:
        temp_path = os.path.join(UPLOADS_DIR, file.filename)
        with open(temp_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)

        # Parse headings and sections
        sections = parse_uploaded_docx(temp_path)
        return {"success": True, "filename": file.filename, "sections": sections}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 8. Confirm Mapping Endpoint
@app.post("/api/confirm-mapping")
async def api_confirm_mapping(req: ConfirmMappingRequest):
    try:
        count = 0
        for item in req.mappings:
            if item.action == "map_existing" and item.existing_module_id:
                # Update existing module
                mod = get_module_by_id(item.existing_module_id)
                if mod:
                    merged_tags = list(set(mod.get("tags", []) + item.tags))
                    update_module_tags(item.existing_module_id, merged_tags)
                    count += 1
            else:
                # Add as new module
                add_module({
                    "module_key": f"ext_{datetime.now().strftime('%Y%m%d%H%M%S')}_{count}",
                    "chapter_num": item.chapter_num,
                    "chapter_title": f"Chapter {item.chapter_num}",
                    "heading_level": item.level,
                    "title": item.title,
                    "is_mandatory": False,
                    "order_index": 5000 + count,
                    "tags": item.tags,
                    "content_preview": item.preview,
                    "body_start_index": 0,
                    "body_end_index": 0,
                    "version": "2.1",
                    "source_file": "uploaded_mapping",
                    "manual_type": req.manual_type or "FP 10"
                })
                count += 1
        return {"success": True, "count": count}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 9. Tags View
@app.get("/tags", response_class=HTMLResponse)
async def tags_view(request: Request):
    tags = get_all_tags()
    tag_categories: Dict[str, List[Dict[str, Any]]] = {}
    for t in tags:
        cat = t.get("category", "General")
        if cat not in tag_categories:
            tag_categories[cat] = []
        tag_categories[cat].append(t)

    return templates.TemplateResponse(
        request=request,
        name="tags.html",
        context={
            "active_page": "tags",
            "tag_categories": tag_categories
        }
    )

# 10. Add Tag Endpoint
@app.post("/api/tags")
async def api_add_tag(req: TagCreateRequest):
    try:
        success = add_tag(req.tag_name, req.category, req.description, req.color)
        if success:
            return {"success": True}
        return {"success": False, "error": "ชื่อแท็กนี้มีอยู่ในระบบแล้ว"}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 11. Delete Tag Endpoint
@app.delete("/api/tags/{tag_id}")
async def api_delete_tag(tag_id: int):
    try:
        delete_tag(tag_id)
        return {"success": True}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 11.1 Update Tag Endpoint
@app.put("/api/tags/{tag_id}")
@app.post("/api/tags/{tag_id}/update")
async def api_update_tag(tag_id: int, req: TagUpdateRequest):
    try:
        success = update_tag(tag_id, req.tag_name, req.category, req.description, req.color)
        if success:
            return {"success": True}
        return {"success": False, "error": "ชื่อแท็กนี้ซ้ำกับแท็กอื่นที่มีอยู่แล้ว"}
    except Exception as e:
        return {"success": False, "error": str(e)}

# 12. File Download Endpoint
@app.get("/download/{filename}")
async def download_file(filename: str):
    file_path = os.path.join(OUTPUT_DIR, filename)
    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(file_path, filename=filename)

# 13. Model & Standards Matrix View
@app.get("/standards", response_class=HTMLResponse)
async def standards_view(request: Request, manual_type: Optional[str] = "all"):
    distinct_types = get_distinct_manual_types()
    modules = get_all_modules(manual_type=manual_type)
    modules = compute_section_hierarchy(modules)
    all_tags = get_all_tags()

    # Model and Standard tags specifically
    model_tags = [t for t in all_tags if t.get("category") == "Machine Model" or t.get("tag_name", "").startswith("Model:")]
    standard_tags = [t for t in all_tags if t.get("tag_name", "").startswith("Standard:") or (t.get("category") == "Safety & Compliance" and not t.get("tag_name", "").startswith("Safety:"))]

    # Group by chapter
    chapters: Dict[int, Dict[str, Any]] = {}
    for m in modules:
        ch = m["chapter_num"]
        if ch not in chapters:
            chapters[ch] = {
                "num": ch,
                "title": m["chapter_title"] or f"Chapter {ch}",
                "modules": []
            }
        chapters[ch]["modules"].append(m)

    return templates.TemplateResponse(
        request=request,
        name="standards.html",
        context={
            "active_page": "standards",
            "modules": modules,
            "chapters": chapters,
            "model_tags": model_tags,
            "standard_tags": standard_tags,
            "distinct_types": distinct_types,
            "selected_type": manual_type
        }
    )

# 14. Batch Save Matrix Endpoint
@app.post("/api/matrix/save")
async def api_save_matrix(req: MatrixSaveRequest):
    try:
        updates = [{"id": item.id, "tags": item.tags, "is_mandatory": item.is_mandatory} for item in req.updates]
        batch_update_module_tags(updates)
        return {"success": True, "count": len(updates)}
    except Exception as e:
        return {"success": False, "error": str(e)}

