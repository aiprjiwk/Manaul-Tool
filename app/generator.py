import os
import shutil
import docx
import subprocess
from bs4 import BeautifulSoup
from datetime import datetime
from typing import List, Dict, Any, Tuple, Optional
from app.database import get_db_connection, log_manual_order

MASTER_MANUAL_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "master", "master_manual.docx")
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "output")

def cleanup_orphan_word_processes():
    """Kills any background headless WINWORD processes that were left hanging."""
    try:
        cmd = 'powershell -Command "Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq \'\' } | Stop-Process -Force"'
        subprocess.run(cmd, shell=True, capture_output=True, timeout=3)
    except:
        pass

def is_file_locked(filepath: str) -> bool:
    """Checks if a file exists and is currently locked by another process (like Word)."""
    if not os.path.exists(filepath):
        return False
    try:
        with open(filepath, "r+b"):
            return False
    except (IOError, PermissionError):
        return True

def generate_custom_manual(
    order_no: str,
    customer_name: str,
    machine_model: str,
    serial_no: str,
    doc_version: str,
    year_manufacture: str,
    selected_module_ids: List[int],
    export_pdf: bool = True
) -> Dict[str, Any]:
    """
    Generates a production-ready IWK Word Operating Manual (.docx) and optional PDF.
    Maintains all 11 technical requirements: template, styles, multilevel lists,
    odd-page section breaks, odd/even headers, dynamic fields, and TOC updates.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    cleanup_orphan_word_processes()

    safe_model = machine_model.replace(" ", "_").replace("/", "_")
    safe_order = order_no.replace(" ", "_")
    safe_ver = doc_version.replace(" ", "_")
    filename_base = f"{safe_order}_{safe_model}_Operating_Manual_{safe_ver}_en"
    
    docx_filename = f"{filename_base}.docx"
    docx_path = os.path.join(OUTPUT_DIR, docx_filename)
    pdf_filename = f"{filename_base}.pdf"
    pdf_path = os.path.join(OUTPUT_DIR, pdf_filename)

    # If the file is locked (e.g. open in Word on the user's desktop), add a timestamp to avoid Permission Denied
    if is_file_locked(docx_path) or is_file_locked(pdf_path):
        ts = datetime.now().strftime("%H%M%S")
        docx_filename = f"{filename_base}_{ts}.docx"
        docx_path = os.path.join(OUTPUT_DIR, docx_filename)
        pdf_filename = f"{filename_base}_{ts}.pdf"
        pdf_path = os.path.join(OUTPUT_DIR, pdf_filename)

    # 1. Copy master manual to new file
    shutil.copyfile(MASTER_MANUAL_PATH, docx_path)

    # 2. Open with python-docx to update cover, footers, and filter modules
    doc = docx.Document(docx_path)
    body = doc.element.body

    # Update Cover Page Table (doc.tables[0]) preserving iwk_cover_meta style
    if doc.tables:
        t = doc.tables[0]
        field_updates = {
            "customer": customer_name,
            "machine type": machine_model,
            "order-no": order_no,
            "serial-no": serial_no,
            "document version": doc_version,
            "year of manufacture": str(year_manufacture)
        }

        for row in t.rows:
            if len(row.cells) >= 2:
                label = row.cells[0].text.strip().lower().replace(":", "")
                for k, val in field_updates.items():
                    if k in label:
                        cell = row.cells[1]
                        if cell.paragraphs:
                            p = cell.paragraphs[0]
                            orig_style = p.style
                            p.text = val
                            if orig_style:
                                p.style = orig_style
                        else:
                            cell.text = val
                        break

    # Update Footers and Headers across all sections preserving IWK styles
    footer_text_target = f"{order_no} {machine_model} {customer_name}"
    version_text_target = f"Document version: {doc_version}"

    for sec in doc.sections:
        # 1. Update Odd Header (Document version in cell 0, 2)
        if sec.header and sec.header.tables:
            ht = sec.header.tables[0]
            if len(ht.rows) > 0 and len(ht.rows[0].cells) >= 3:
                h_cell = ht.rows[0].cells[2]
                if len(h_cell.paragraphs) >= 1:
                    p0 = h_cell.paragraphs[0]
                    if "document version" in p0.text.lower():
                        orig_style = p0.style
                        p0.text = version_text_target
                        if orig_style:
                            p0.style = orig_style

        # 2. Update Even Header (Document version in cell 0, 0)
        if sec.even_page_header and sec.even_page_header.tables:
            ht = sec.even_page_header.tables[0]
            if len(ht.rows) > 0 and len(ht.rows[0].cells) >= 1:
                h_cell = ht.rows[0].cells[0]
                if len(h_cell.paragraphs) >= 1:
                    p0 = h_cell.paragraphs[0]
                    if "document version" in p0.text.lower():
                        orig_style = p0.style
                        p0.text = version_text_target
                        if orig_style:
                            p0.style = orig_style

        # 3. Update Normal/Odd Footer
        if sec.footer and sec.footer.tables:
            ft = sec.footer.tables[0]
            if len(ft.rows) > 0 and len(ft.rows[0].cells) > 0:
                cell = ft.rows[0].cells[0]
                if cell.paragraphs:
                    p = cell.paragraphs[0]
                    orig_style = p.style
                    p.text = footer_text_target
                    if orig_style:
                        p.style = orig_style
                else:
                    cell.text = footer_text_target

        # 4. Update Even Page Footer
        if sec.even_page_footer and sec.even_page_footer.tables:
            ft = sec.even_page_footer.tables[0]
            if len(ft.rows) > 0 and len(ft.rows[0].cells) > 0:
                cell = ft.rows[0].cells[0]
                if cell.paragraphs:
                    p = cell.paragraphs[0]
                    orig_style = p.style
                    p.text = footer_text_target
                    if orig_style:
                        p.style = orig_style
                else:
                    cell.text = footer_text_target

    # 3. Filter Body Modules
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id, is_mandatory, body_start_index, body_end_index, title FROM modules ORDER BY body_start_index DESC")
    all_modules = cursor.fetchall()
    conn.close()

    selected_set = set(selected_module_ids)
    elements_to_remove = []

    # Collect elements to remove in reverse order so indices remain stable
    for m in all_modules:
        m_id = m['id']
        is_mand = bool(m['is_mandatory'])
        if not is_mand and m_id not in selected_set:
            start_i = m['body_start_index']
            end_i = m['body_end_index']
            if start_i > 0 and end_i > start_i:
                # Add body elements to removal list, skipping any element that holds a sectPr
                for b_idx in range(start_i, end_i):
                    if b_idx < len(body):
                        child = body[b_idx]
                        # Don't delete section breaks to keep layout & headers intact
                        has_sectpr = child.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sectPr')
                        if not has_sectpr:
                            elements_to_remove.append(child)

    # Remove unselected elements
    for el in elements_to_remove:
        try:
            body.remove(el)
        except:
            pass

    # 3.1 Apply Custom Edited Content to Retained Modules
    cursor.execute("SELECT id, body_start_index, body_end_index, title, custom_content_html FROM modules WHERE custom_content_html IS NOT NULL")
    edited_modules = cursor.fetchall()
    for em in edited_modules:
        m_id = em['id']
        if m_id in selected_set or bool(em.get('is_mandatory')):
            s_idx = em['body_start_index']
            e_idx = em['body_end_index']
            raw_html = em['custom_content_html']
            if s_idx > 0 and s_idx < len(body) and raw_html:
                soup = BeautifulSoup(raw_html, "html.parser")
                if body[s_idx].tag.endswith('p') and em['title']:
                    p_head = docx.text.paragraph.Paragraph(body[s_idx], doc)
                    p_head.text = em['title']
                
                tags_found = soup.find_all(['p', 'li', 'h1', 'h2', 'h3', 'h4', 'h5'])
                t_offset = 1
                for tag in tags_found:
                    tag_text = tag.get_text(strip=True)
                    if tag_text and tag_text != em['title']:
                        curr_b_idx = s_idx + t_offset
                        if curr_b_idx < e_idx and curr_b_idx < len(body):
                            if body[curr_b_idx].tag.endswith('p'):
                                p_body = docx.text.paragraph.Paragraph(body[curr_b_idx], doc)
                                p_body.text = tag_text
                                t_offset += 1

    # Save filtered and updated docx
    doc.save(docx_path)

    # 4. Word COM Automation (Ctrl+A -> F9, TOC update, PDF Export)
    pdf_generated = False
    word = None
    doc_com = None
    try:
        import win32com.client
        import pythoncom
        import time

        pythoncom.CoInitialize()
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = False

        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)

        doc_com = word.Documents.Open(abs_docx)
        
        # Update all fields (PAGE, NUMPAGES, STYLEREF, DocProperty)
        doc_com.Fields.Update()

        # Update all Tables of Contents
        for toc in doc_com.TablesOfContents:
            try:
                toc.Update()
            except:
                pass

        # Save the updated docx with all refreshed fields
        doc_com.Save()

        # Export to PDF if requested
        if export_pdf:
            # 17 = wdExportFormatPDF
            doc_com.ExportAsFixedFormat(
                OutputFileName=abs_pdf,
                ExportFormat=17,
                OpenAfterExport=False,
                OptimizeFor=0, # wdExportOptimizeForPrint
                CreateBookmarks=1 # wdExportCreateHeadingBookmarks
            )
            time.sleep(0.5)
            pdf_generated = os.path.exists(abs_pdf)
    except Exception as e:
        print(f"Word COM Automation notice: {e}")
    finally:
        if doc_com is not None:
            try:
                doc_com.Close(False)
            except:
                pass
        if word is not None:
            try:
                word.Quit()
            except:
                pass
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        cleanup_orphan_word_processes()

    # Log order into database
    log_data = {
        "order_no": order_no,
        "customer_name": customer_name,
        "machine_model": machine_model,
        "serial_no": serial_no,
        "doc_version": doc_version,
        "year_manufacture": year_manufacture,
        "selected_modules_count": len(selected_module_ids),
        "selected_tags": [],
        "docx_file": docx_filename,
        "pdf_file": pdf_filename if pdf_generated else ""
    }
    order_id = log_manual_order(log_data)

    return {
        "order_id": order_id,
        "docx_filename": docx_filename,
        "docx_path": docx_path,
        "docx_size": os.path.getsize(docx_path) if os.path.exists(docx_path) else 0,
        "pdf_filename": pdf_filename if pdf_generated else None,
        "pdf_path": pdf_path if pdf_generated else None,
        "pdf_size": os.path.getsize(pdf_path) if pdf_generated else 0,
        "selected_modules_count": len(selected_module_ids)
    }
