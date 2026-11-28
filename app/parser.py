import os
import re
import json
import docx
from datetime import datetime
from typing import List, Dict, Any, Tuple
from app.database import get_db_connection, init_db

MASTER_MANUAL_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "master", "master_manual.docx")

def get_tag_suggestions(chapter_title: str, title: str, level: int) -> Tuple[List[str], bool]:
    """Determine smart default tags and whether module is mandatory based on IWK manual standards."""
    tags = ["Model: FP 10"]
    is_mandatory = False

    ch_lower = chapter_title.lower()
    t_lower = title.lower()

    # Mandatory chapters
    if any(k in ch_lower for k in ["introduction", "safety", "legal", "transport"]):
        is_mandatory = True
        if "safety" in ch_lower or "safety" in t_lower:
            tags.append("Safety: Mandatory")
            tags.append("Standard: ISO/CE")
        elif "introduction" in ch_lower:
            tags.append("Standard: ISO/CE")

    # Specific station / function mapping
    if "infeed" in t_lower or "feeding" in t_lower or "tube infeed" in t_lower:
        tags.append("Station: Tube Infeed")
    if "dedusting" in t_lower or "cleaning" in t_lower:
        tags.append("Station: Tube Dedusting")
    if "print-mark" in t_lower or "orientation" in t_lower:
        tags.append("Station: Orientation")
    if "dosing" in t_lower or "pump" in t_lower or "filling" in t_lower:
        tags.append("Station: Dosing")
    if "closure" in t_lower or "sealing" in t_lower or "fold" in t_lower or "welding" in t_lower:
        tags.append("Station: Tube Closure")
        if "hot air" in t_lower or "hot-air" in t_lower:
            tags.append("Closure: Hot Air")
        elif "ultrasonic" in t_lower:
            tags.append("Closure: Ultrasonic")
        elif "fold" in t_lower or "metal" in t_lower:
            tags.append("Closure: Metal Fold")
    if "touch" in t_lower or "screen" in t_lower or "control" in t_lower or "hmi" in t_lower or "operating panel" in t_lower:
        tags.append("Controls: HMI Touch")
    if "nitrogen" in t_lower or "inert gas" in t_lower:
        tags.append("Option: Nitrogen Purging")
    if "ejection" in t_lower or "reject" in t_lower or "fault" in t_lower:
        tags.append("Option: Tube Ejection Code")
    if "maintenance" in ch_lower or "lubricat" in t_lower or "inspection" in t_lower:
        tags.append("Maintenance: Periodic")

    # If it's a main chapter (Heading 1)
    if level == 1:
        if ch_lower in ["introduction", "safety", "transport and set-up", "technical data", "operation", "fault elimination", "maintenance and calibration"]:
            is_mandatory = True

    return list(set(tags)), is_mandatory

def ingest_master_manual(force: bool = False) -> int:
    """Parses master_manual.docx and populates the SQLite modules table."""
    init_db()
    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT COUNT(*) FROM modules")
    existing_count = cursor.fetchone()[0]
    if existing_count > 0 and not force:
        conn.close()
        return existing_count

    if force:
        cursor.execute("DELETE FROM modules")
        conn.commit()

    if not os.path.exists(MASTER_MANUAL_PATH):
        conn.close()
        return 0

    doc = docx.Document(MASTER_MANUAL_PATH)
    body = doc.element.body

    # Extract all headings with their body indices
    headings = []
    for idx, child in enumerate(body):
        if child.tag.endswith('p'):
            p = docx.text.paragraph.Paragraph(child, doc)
            style_name = p.style.name if p.style else ""
            text = p.text.strip()
            if style_name in ['Heading 1', 'Heading 2', 'Heading 3'] and text:
                level = int(style_name.split()[-1])
                headings.append({
                    'body_idx': idx,
                    'level': level,
                    'title': text,
                    'style': style_name
                })

    if not headings:
        conn.close()
        return 0

    # Build modules with ranges
    modules_to_insert = []
    current_ch_num = 0
    current_ch_title = ""

    total_headings = len(headings)
    for i, h in enumerate(headings):
        start_idx = h['body_idx']
        end_idx = headings[i + 1]['body_idx'] if i + 1 < total_headings else len(body)

        if h['level'] == 1:
            current_ch_num += 1
            current_ch_title = h['title']

        # Extract text preview
        preview_parts = []
        for b_idx in range(start_idx, min(start_idx + 15, end_idx)):
            child = body[b_idx]
            if child.tag.endswith('p'):
                p_text = docx.text.paragraph.Paragraph(child, doc).text.strip()
                if p_text and p_text != h['title']:
                    preview_parts.append(p_text)
            elif child.tag.endswith('tbl'):
                preview_parts.append("[Table]")

        preview_text = " ".join(preview_parts)[:250]
        if not preview_text:
            preview_text = f"{h['title']} section content."

        tags, is_mandatory = get_tag_suggestions(current_ch_title, h['title'], h['level'])
        module_key = f"m_{current_ch_num:02d}_{i:03d}_{re.sub(r'[^a-zA-Z0-9]', '_', h['title'])[:20].lower()}"

        modules_to_insert.append((
            module_key,
            current_ch_num,
            current_ch_title,
            h['level'],
            h['title'],
            1 if is_mandatory else 0,
            i + 1,
            json.dumps(tags),
            preview_text,
            start_idx,
            end_idx,
            "2.0",
            "master_manual.docx",
            "",
            datetime.now().isoformat(),
            datetime.now().isoformat()
        ))

    cursor.executemany("""
    INSERT INTO modules (
        module_key, chapter_num, chapter_title, heading_level, title,
        is_mandatory, order_index, tags, content_preview, body_start_index,
        body_end_index, version, source_file, custom_content_xml, created_at, updated_at
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, modules_to_insert)

    conn.commit()
    inserted_count = len(modules_to_insert)
    conn.close()
    return inserted_count

def parse_uploaded_docx(file_path: str) -> List[Dict[str, Any]]:
    """Analyzes an uploaded docx and extracts headings, summaries, and stats for mapping."""
    if not os.path.exists(file_path):
        return []

    doc = docx.Document(file_path)
    body = doc.element.body

    detected_sections = []
    current_h1 = "General"

    for idx, child in enumerate(body):
        if child.tag.endswith('p'):
            p = docx.text.paragraph.Paragraph(child, doc)
            style_name = p.style.name if p.style else ""
            text = p.text.strip()

            # Check if this paragraph is a heading
            is_heading = False
            level = 2
            if style_name.startswith("Heading"):
                try:
                    level = int(style_name.split()[-1])
                    is_heading = True
                except:
                    is_heading = True
            elif style_name in ["Title", "iwk_cover_title"]:
                level = 1
                is_heading = True
            elif p.runs and any(r.bold for r in p.runs) and len(text) < 80 and not text.endswith("."):
                # Heuristic for bold subheadings
                level = 2
                is_heading = True

            if is_heading and text:
                if level == 1:
                    current_h1 = text

                suggested_tags, is_mandatory = get_tag_suggestions(current_h1, text, level)

                detected_sections.append({
                    "index": len(detected_sections) + 1,
                    "title": text,
                    "level": level,
                    "chapter_hint": current_h1,
                    "suggested_tags": suggested_tags,
                    "is_mandatory": is_mandatory,
                    "preview": "",
                    "body_idx": idx
                })

    # Fill previews
    for i, sec in enumerate(detected_sections):
        start = sec["body_idx"]
        end = detected_sections[i + 1]["body_idx"] if i + 1 < len(detected_sections) else len(body)
        previews = []
        for b in range(start + 1, min(start + 10, end)):
            ch = body[b]
            if ch.tag.endswith('p'):
                txt = docx.text.paragraph.Paragraph(ch, doc).text.strip()
                if txt:
                    previews.append(txt)
            elif ch.tag.endswith('tbl'):
                previews.append("[Table Content]")
        sec["preview"] = " ".join(previews)[:250] or "(No additional text in section)"

    return detected_sections

def get_effective_module_indices(module_id: int) -> Tuple[int, int]:
    """Calculates the full effective body range for a module, expanding parent modules to include their subheadings."""
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id, heading_level, body_start_index, body_end_index FROM modules ORDER BY order_index ASC")
    all_mods = cursor.fetchall()
    conn.close()

    mod_idx = -1
    for i, m in enumerate(all_mods):
        if m["id"] == module_id:
            mod_idx = i
            break
            
    if mod_idx == -1:
        return 0, 0
        
    target_mod = all_mods[mod_idx]
    s_idx = target_mod["body_start_index"]
    e_idx = target_mod["body_end_index"]
    target_lvl = target_mod["heading_level"]
    
    # If this module is a parent (range <= 2 elements), extend to next module of same or higher level
    if e_idx - s_idx <= 2:
        for j in range(mod_idx + 1, len(all_mods)):
            if all_mods[j]["heading_level"] <= target_lvl:
                e_idx = all_mods[j]["body_start_index"]
                break
                
    return s_idx, e_idx

MEDIA_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "media")
_MEDIA_RELS_CACHE = None
_MASTER_DOC_CACHE = None

def get_master_doc():
    global _MASTER_DOC_CACHE
    if _MASTER_DOC_CACHE is not None:
        return _MASTER_DOC_CACHE
    if os.path.exists(MASTER_MANUAL_PATH):
        _MASTER_DOC_CACHE = docx.Document(MASTER_MANUAL_PATH)
    return _MASTER_DOC_CACHE

def get_docx_media_rels() -> Dict[str, str]:
    global _MEDIA_RELS_CACHE
    if _MEDIA_RELS_CACHE is not None:
        return _MEDIA_RELS_CACHE
    import zipfile
    import xml.etree.ElementTree as ET
    mapping = {}
    if os.path.exists(MASTER_MANUAL_PATH):
        try:
            with zipfile.ZipFile(MASTER_MANUAL_PATH) as z:
                os.makedirs(MEDIA_DIR, exist_ok=True)
                for f in z.namelist():
                    if f.startswith('word/media/'):
                        fname = os.path.basename(f)
                        if fname:
                            out_p = os.path.join(MEDIA_DIR, fname)
                            if not os.path.exists(out_p):
                                with open(out_p, 'wb') as out_f:
                                    out_f.write(z.read(f))
                
                if 'word/_rels/document.xml.rels' in z.namelist():
                    rels_xml = z.read('word/_rels/document.xml.rels')
                    root = ET.fromstring(rels_xml)
                    for child in root:
                        rid = child.attrib.get('Id')
                        target = child.attrib.get('Target')
                        if target and 'media/' in target:
                            mapping[rid] = target.split('/')[-1]
        except:
            pass
    _MEDIA_RELS_CACHE = mapping
    return _MEDIA_RELS_CACHE

def extract_module_html(start_idx: int, end_idx: int) -> str:
    """Extracts rich formatted HTML for a module from the master docx, including embedded pictures and tables."""
    doc = get_master_doc()
    if not doc:
        return ""
    body = doc.element.body
    html_parts = []
    rels_map = get_docx_media_rels()
    
    for idx in range(start_idx, end_idx):
        if idx >= len(body):
            break
        child = body[idx]
        if child.tag.endswith('p'):
            # 1. Check for embedded images in the paragraph
            drawings = child.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
            for d in drawings:
                eid = d.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if eid and eid in rels_map:
                    img_name = rels_map[eid]
                    html_parts.append(f'''
                    <div class="my-3 text-center">
                        <img src="/media/{img_name}" class="img-fluid rounded border shadow-sm" style="max-height: 420px; object-fit: contain;" alt="{img_name}">
                    </div>
                    ''')

            vml_images = child.findall('.//{urn:schemas-microsoft-com:vml}imagedata')
            for vi in vml_images:
                eid = vi.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                if eid and eid in rels_map:
                    img_name = rels_map[eid]
                    html_parts.append(f'''
                    <div class="my-3 text-center">
                        <img src="/media/{img_name}" class="img-fluid rounded border shadow-sm" style="max-height: 420px; object-fit: contain;" alt="{img_name}">
                    </div>
                    ''')

            p = docx.text.paragraph.Paragraph(child, doc)
            text = p.text.strip()
            if not text:
                continue
            style_name = p.style.name if p.style else ""
            
            # runs with formatting
            runs_html = []
            for r in p.runs:
                r_text = r.text
                if not r_text:
                    continue
                r_text = r_text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                if r.bold:
                    r_text = f"<strong>{r_text}</strong>"
                if r.italic:
                    r_text = f"<em>{r_text}</em>"
                if r.underline:
                    r_text = f"<u>{r_text}</u>"
                runs_html.append(r_text)
            inner_html = "".join(runs_html) if runs_html else text
            
            if style_name.startswith("Heading 1"):
                html_parts.append(f"<h2>{inner_html}</h2>")
            elif style_name.startswith("Heading 2"):
                html_parts.append(f"<h3>{inner_html}</h3>")
            elif style_name.startswith("Heading 3"):
                html_parts.append(f"<h4>{inner_html}</h4>")
            elif style_name.startswith("Heading 4"):
                html_parts.append(f"<h5>{inner_html}</h5>")
            elif any(k in style_name for k in ["HA", "List", "Handlung", "Schritt"]):
                html_parts.append(f"<ul><li>{inner_html}</li></ul>")
            else:
                html_parts.append(f"<p>{inner_html}</p>")
                
        elif child.tag.endswith('tbl'):
            t = docx.table.Table(child, doc)
            full_text = " ".join(c.text for r in t.rows for c in r.cells).upper()
            if "WARNING" in full_text or "DANGER" in full_text:
                html_parts.append(f'''
                <div class="callout-box callout-warning p-3 my-3 border border-start border-4 border-warning rounded bg-warning-subtle text-dark">
                    <div class="fw-bold text-uppercase d-flex align-items-center mb-1 text-warning">
                        <i class="bi bi-exclamation-triangle-fill me-2 fs-5"></i> WARNING
                    </div>
                    <div>{full_text.replace("WARNING", "").strip()}</div>
                </div>
                ''')
            elif "INFORMATION" in full_text or "NOTE" in full_text or "HINWEIS" in full_text:
                html_parts.append(f'''
                <div class="callout-box callout-info p-3 my-3 border border-start border-4 border-info rounded bg-info-subtle text-dark">
                    <div class="fw-bold text-uppercase d-flex align-items-center mb-1 text-info">
                        <i class="bi bi-info-circle-fill me-2 fs-5"></i> INFORMATION
                    </div>
                    <div>{full_text.replace("INFORMATION", "").strip()}</div>
                </div>
                ''')
            else:
                t_html = ['<table class="table table-bordered table-sm my-3 align-middle">']
                for r_idx, row in enumerate(t.rows):
                    t_html.append('<tr>')
                    for cell in row.cells:
                        tag = "th" if r_idx == 0 else "td"
                        t_html.append(f'<{tag}>{cell.text.strip()}</{tag}>')
                    t_html.append('</tr>')
                t_html.append('</table>')
                html_parts.append(''.join(t_html))
                
    return "\n".join(html_parts)
