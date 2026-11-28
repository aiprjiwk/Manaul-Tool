import sqlite3
import json
import os
from datetime import datetime
from typing import List, Dict, Any, Optional, Tuple

DB_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "manuals.db")

def get_db_connection():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db_connection()
    cursor = conn.cursor()

    # Modules table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS modules (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        module_key TEXT UNIQUE,
        chapter_num INTEGER,
        chapter_title TEXT,
        heading_level INTEGER,
        title TEXT,
        is_mandatory INTEGER DEFAULT 0,
        order_index INTEGER,
        tags TEXT DEFAULT '[]',
        content_preview TEXT,
        body_start_index INTEGER,
        body_end_index INTEGER,
        version TEXT DEFAULT '2.0',
        source_file TEXT DEFAULT 'master_manual.docx',
        custom_content_xml TEXT,
        created_at TEXT,
        updated_at TEXT,
        custom_content_html TEXT,
        manual_type TEXT DEFAULT 'FP 10'
    )
    """)

    # Tags table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS tags (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tag_name TEXT UNIQUE,
        category TEXT,
        description TEXT,
        color TEXT DEFAULT 'blue'
    )
    """)

    # Generated manuals / orders
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS manual_orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        order_no TEXT,
        customer_name TEXT,
        machine_model TEXT,
        serial_no TEXT,
        doc_version TEXT,
        year_manufacture TEXT,
        selected_modules_count INTEGER,
        selected_tags TEXT DEFAULT '[]',
        docx_file TEXT,
        pdf_file TEXT,
        created_at TEXT
    )
    """)

    # Mapped / Ingested external files
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS mapped_files (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        filename TEXT,
        original_name TEXT,
        file_size INTEGER,
        headings_count INTEGER,
        mapped_status TEXT DEFAULT 'pending',
        created_at TEXT
    )
    """)

    # Default tags setup
    default_tags = [
        ("Model: FP 10", "Machine Model", "IWK Tube Filling Machine FP 10 Series", "blue"),
        ("Model: FP 20", "Machine Model", "IWK Tube Filling Machine FP 20 Series", "indigo"),
        ("Safety: Mandatory", "Safety & Compliance", "Essential CE and industrial safety rules", "red"),
        ("Station: Tube Infeed", "Station", "Automatic & manual tube feeding unit", "teal"),
        ("Station: Tube Dedusting", "Station", "Tube cleaning & dedusting station", "cyan"),
        ("Station: Orientation", "Station", "Print-mark photo-sensor orientation station", "sky"),
        ("Station: Dosing", "Station", "Product dosing pump and nozzle unit", "emerald"),
        ("Station: Tube Closure", "Station", "Tube sealing and crimping unit", "amber"),
        ("Closure: Hot Air", "Tooling / Closure", "Hot air sealing for plastic & laminate tubes", "orange"),
        ("Closure: Ultrasonic", "Tooling / Closure", "Ultrasonic sealing unit", "rose"),
        ("Closure: Metal Fold", "Tooling / Closure", "Fold beam and crimping for aluminum tubes", "amber"),
        ("Closure: Heated Jaws", "Tooling / Closure", "Heated jaws sealing", "violet"),
        ("Controls: HMI Touch", "Controls", "B&R or Siemens Touch Screen controls", "purple"),
        ("Option: Nitrogen Purging", "Options", "Inert gas dosing before sealing", "lime"),
        ("Option: Tube Ejection Code", "Options", "Reject station for bad tubes", "slate"),
        ("Maintenance: Periodic", "Maintenance", "Lubrication and preventive maintenance", "yellow"),
        ("Standard: ISO/CE", "Safety & Compliance", "Harmonized standards compliance (European Union)", "zinc"),
        ("Standard: FDA/cGMP", "Safety & Compliance", "Food and Drug Administration & Good Manufacturing Practice", "emerald"),
        ("Standard: OSHA/UL", "Safety & Compliance", "North America Electrical and Workplace Safety Standards", "amber")
    ]

    for tag_name, category, description, color in default_tags:
        cursor.execute("""
        INSERT OR IGNORE INTO tags (tag_name, category, description, color)
        VALUES (?, ?, ?, ?)
        """, (tag_name, category, description, color))

    conn.commit()
    conn.close()

# CRUD operations for modules
def get_distinct_manual_types() -> List[str]:
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT DISTINCT manual_type FROM modules WHERE manual_type IS NOT NULL AND manual_type != '' ORDER BY manual_type ASC")
    rows = cursor.fetchall()
    conn.close()
    types = [r[0] for r in rows]
    if not types:
        types = ["FP 10"]
    return types

def get_all_modules(manual_type: Optional[str] = None) -> List[Dict[str, Any]]:
    conn = get_db_connection()
    cursor = conn.cursor()
    if manual_type and manual_type.lower() != "all":
        cursor.execute("SELECT * FROM modules WHERE manual_type = ? ORDER BY order_index ASC", (manual_type,))
    else:
        cursor.execute("SELECT * FROM modules ORDER BY order_index ASC")
    rows = cursor.fetchall()
    conn.close()
    result = []
    for row in rows:
        d = dict(row)
        try:
            d["tags"] = json.loads(d["tags"]) if d["tags"] else []
        except:
            d["tags"] = []
        result.append(d)
    return result

def get_module_by_id(module_id: int) -> Optional[Dict[str, Any]]:
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM modules WHERE id = ?", (module_id,))
    row = cursor.fetchone()
    conn.close()
    if row:
        d = dict(row)
        try:
            d["tags"] = json.loads(d["tags"]) if d["tags"] else []
        except:
            d["tags"] = []
        return d
    return None

def update_module_tags(module_id: int, tags: List[str], is_mandatory: Optional[bool] = None):
    conn = get_db_connection()
    cursor = conn.cursor()
    tags_json = json.dumps(tags)
    now = datetime.now().isoformat()
    if is_mandatory is not None:
        cursor.execute("""
        UPDATE modules SET tags = ?, is_mandatory = ?, updated_at = ? WHERE id = ?
        """, (tags_json, 1 if is_mandatory else 0, now, module_id))
    else:
        cursor.execute("""
        UPDATE modules SET tags = ?, updated_at = ? WHERE id = ?
        """, (tags_json, now, module_id))
    conn.commit()
    conn.close()

def batch_update_module_tags(updates: List[Dict[str, Any]]):
    """Updates tags and optionally is_mandatory for multiple modules in a single transaction."""
    conn = get_db_connection()
    cursor = conn.cursor()
    now = datetime.now().isoformat()
    for item in updates:
        mod_id = item.get("id")
        tags = item.get("tags", [])
        tags_json = json.dumps(tags)
        is_mandatory = item.get("is_mandatory")
        if is_mandatory is not None:
            cursor.execute("""
            UPDATE modules SET tags = ?, is_mandatory = ?, updated_at = ? WHERE id = ?
            """, (tags_json, 1 if is_mandatory else 0, now, mod_id))
        else:
            cursor.execute("""
            UPDATE modules SET tags = ?, updated_at = ? WHERE id = ?
            """, (tags_json, now, mod_id))
    conn.commit()
    conn.close()

def update_module_content(module_id: int, title: str, content_preview: str, tags: List[str], is_mandatory: bool):
    conn = get_db_connection()
    cursor = conn.cursor()
    tags_json = json.dumps(tags)
    now = datetime.now().isoformat()
    cursor.execute("""
    UPDATE modules 
    SET title = ?, content_preview = ?, tags = ?, is_mandatory = ?, updated_at = ?
    WHERE id = ?
    """, (title, content_preview, tags_json, 1 if is_mandatory else 0, now, module_id))
    conn.commit()
    conn.close()

def save_module_full_content(module_id: int, title: str, content_html: str, content_preview: str):
    conn = get_db_connection()
    cursor = conn.cursor()
    now = datetime.now().isoformat()
    cursor.execute("""
    UPDATE modules 
    SET title = ?, custom_content_html = ?, content_preview = ?, updated_at = ?
    WHERE id = ?
    """, (title, content_html, content_preview, now, module_id))
    conn.commit()
    conn.close()

def reset_module_content(module_id: int):
    conn = get_db_connection()
    cursor = conn.cursor()
    now = datetime.now().isoformat()
    cursor.execute("""
    UPDATE modules 
    SET custom_content_html = NULL, updated_at = ?
    WHERE id = ?
    """, (now, module_id))
    conn.commit()
    conn.close()

def add_module(data: Dict[str, Any]) -> int:
    conn = get_db_connection()
    cursor = conn.cursor()
    now = datetime.now().isoformat()
    tags_json = json.dumps(data.get("tags", []))
    manual_type = data.get("manual_type", "FP 10") or "FP 10"
    cursor.execute("""
    INSERT INTO modules (
        module_key, chapter_num, chapter_title, heading_level, title,
        is_mandatory, order_index, tags, content_preview, body_start_index,
        body_end_index, version, source_file, custom_content_xml, created_at, updated_at,
        manual_type
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        data.get("module_key"),
        data.get("chapter_num", 1),
        data.get("chapter_title", ""),
        data.get("heading_level", 2),
        data.get("title", "New Module"),
        1 if data.get("is_mandatory") else 0,
        data.get("order_index", 999),
        tags_json,
        data.get("content_preview", ""),
        data.get("body_start_index", 0),
        data.get("body_end_index", 0),
        data.get("version", "2.0"),
        data.get("source_file", "manual_input"),
        data.get("custom_content_xml", ""),
        now, now,
        manual_type
    ))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id

def reorder_modules_list(mods: List[Dict[str, Any]], mod_id: int, direction: str) -> Tuple[List[Dict[str, Any]], bool]:
    """Smartly reorders a module block (including its child sub-sections) up or down."""
    start_idx = -1
    for i, m in enumerate(mods):
        if m["id"] == mod_id:
            start_idx = i
            break
    if start_idx == -1:
        return mods, False

    target_lvl = mods[start_idx].get("heading_level", 2)
    end_idx = start_idx
    for j in range(start_idx + 1, len(mods)):
        if mods[j].get("heading_level", 2) > target_lvl:
            end_idx = j
        else:
            break

    target_block = mods[start_idx : end_idx + 1]

    if direction == "up":
        if start_idx == 0:
            return mods, False
        prev_idx = start_idx - 1
        p_start = prev_idx
        while p_start > 0 and mods[p_start - 1].get("heading_level", 2) > target_lvl:
            p_start -= 1
        prev_block = mods[p_start : start_idx]
        new_mods = mods[:p_start] + target_block + prev_block + mods[end_idx + 1:]
        return new_mods, True

    elif direction == "down":
        if end_idx >= len(mods) - 1:
            return mods, False
        next_start = end_idx + 1
        next_end = next_start
        for k in range(next_start + 1, len(mods)):
            if mods[k].get("heading_level", 2) > target_lvl:
                next_end = k
            else:
                break
        next_block = mods[next_start : next_end + 1]
        new_mods = mods[:start_idx] + next_block + target_block + mods[next_end + 1:]
        return new_mods, True

    return mods, False

def move_module_order(module_id: int, direction: str) -> bool:
    """Swaps or moves module up/down in sequence and recalculates order_index."""
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT manual_type FROM modules WHERE id = ?", (module_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return False
    manual_type = row["manual_type"] or "FP 10"

    cursor.execute("SELECT id, heading_level, order_index FROM modules WHERE manual_type = ? ORDER BY order_index ASC", (manual_type,))
    mods = [dict(r) for r in cursor.fetchall()]

    new_mods, ok = reorder_modules_list(mods, module_id, direction)
    if not ok:
        conn.close()
        return False

    for idx, m in enumerate(new_mods):
        cursor.execute("UPDATE modules SET order_index = ? WHERE id = ?", (idx + 1, m["id"]))

    conn.commit()
    conn.close()
    return True

# Tags CRUD
def get_all_tags() -> List[Dict[str, Any]]:
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM tags ORDER BY category ASC, tag_name ASC")
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]

def add_tag(tag_name: str, category: str, description: str, color: str = "blue") -> bool:
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("""
        INSERT INTO tags (tag_name, category, description, color)
        VALUES (?, ?, ?, ?)
        """, (tag_name, category, description, color))
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        return False

def update_tag(tag_id: int, new_name: str, category: Optional[str] = None, description: Optional[str] = None, color: Optional[str] = None) -> bool:
    """Updates tag name and cascades rename across all modules in modules table."""
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT tag_name, category, description, color FROM tags WHERE id = ?", (tag_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return False

    old_name = row["tag_name"]
    new_cat = category or row["category"]
    new_desc = description if description is not None else row["description"]
    new_color = color or row["color"]

    try:
        cursor.execute("""
        UPDATE tags SET tag_name = ?, category = ?, description = ?, color = ? WHERE id = ?
        """, (new_name, new_cat, new_desc, new_color, tag_id))

        if old_name != new_name:
            cursor.execute("SELECT id, tags FROM modules WHERE tags LIKE ?", (f'%"{old_name}"%',))
            mods = cursor.fetchall()
            now = datetime.now().isoformat()
            for m in mods:
                try:
                    t_list = json.loads(m["tags"]) if m["tags"] else []
                    if old_name in t_list:
                        updated_t_list = [new_name if t == old_name else t for t in t_list]
                        cursor.execute("UPDATE modules SET tags = ?, updated_at = ? WHERE id = ?", (json.dumps(updated_t_list), now, m["id"]))
                except:
                    pass

        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        conn.close()
        return False

def delete_tag(tag_id: int):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT tag_name FROM tags WHERE id = ?", (tag_id,))
    row = cursor.fetchone()
    if row:
        old_name = row["tag_name"]
        cursor.execute("DELETE FROM tags WHERE id = ?", (tag_id,))
        cursor.execute("SELECT id, tags FROM modules WHERE tags LIKE ?", (f'%"{old_name}"%',))
        mods = cursor.fetchall()
        now = datetime.now().isoformat()
        for m in mods:
            try:
                t_list = json.loads(m["tags"]) if m["tags"] else []
                if old_name in t_list:
                    updated_t_list = [t for t in t_list if t != old_name]
                    cursor.execute("UPDATE modules SET tags = ?, updated_at = ? WHERE id = ?", (json.dumps(updated_t_list), now, m["id"]))
            except:
                pass
        conn.commit()
    conn.close()

# Manual orders CRUD
def log_manual_order(data: Dict[str, Any]) -> int:
    conn = get_db_connection()
    cursor = conn.cursor()
    now = datetime.now().isoformat()
    selected_tags_json = json.dumps(data.get("selected_tags", []))
    cursor.execute("""
    INSERT INTO manual_orders (
        order_no, customer_name, machine_model, serial_no, doc_version,
        year_manufacture, selected_modules_count, selected_tags,
        docx_file, pdf_file, created_at
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        data.get("order_no", ""),
        data.get("customer_name", ""),
        data.get("machine_model", "IWK FP 10"),
        data.get("serial_no", ""),
        data.get("doc_version", "2.0"),
        data.get("year_manufacture", datetime.now().year),
        data.get("selected_modules_count", 0),
        selected_tags_json,
        data.get("docx_file", ""),
        data.get("pdf_file", ""),
        now
    ))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id

def get_recent_manual_orders(limit: int = 10) -> List[Dict[str, Any]]:
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM manual_orders ORDER BY id DESC LIMIT ?", (limit,))
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]
