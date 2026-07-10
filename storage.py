"""Local SQLite storage for drug label templates - no external database or
POS integration needed. Each installation keeps its own drug list."""
import json
import os
import sqlite3
from datetime import datetime

APP_DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "LabelPrinterStandalone")
DB_PATH = os.path.join(APP_DATA_DIR, "data.db")

TIME_OPTIONS = ["เช้า", "เที่ยง", "เย็น", "ก่อนนอน"]


def _connect():
    os.makedirs(APP_DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS drug_templates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            drug1 TEXT UNIQUE NOT NULL,
            drug2 TEXT, note TEXT, qty TEXT, unit TEXT,
            per_day TEXT, every_hr TEXT, meal TEXT,
            times TEXT, extra_labels TEXT,
            updated_at TEXT
        )
    """)
    # usage_mode (กิน/ทา/หยอด) was added after the table already existed on
    # some installs - add it if missing rather than requiring a fresh DB.
    existing_cols = {row[1] for row in conn.execute("PRAGMA table_info(drug_templates)")}
    if "usage_mode" not in existing_cols:
        conn.execute("ALTER TABLE drug_templates ADD COLUMN usage_mode TEXT")
    return conn


def search_templates(term, limit=30):
    """Prefix-priority search over saved drug1 names (ชื่อการค้า)."""
    term = (term or "").strip()
    if not term:
        return []
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, drug1 FROM drug_templates
            WHERE drug1 LIKE ?
            ORDER BY CASE WHEN drug1 LIKE ? THEN 0 ELSE 1 END, drug1
            LIMIT ?
            """,
            (f"%{term}%", f"{term}%", limit),
        )
        return [{"idproduct": row[0], "name": row[1]} for row in cur.fetchall()]
    finally:
        conn.close()


def get_template(idproduct):
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT drug1, drug2, note, qty, unit, per_day, every_hr, meal, times, extra_labels, usage_mode "
            "FROM drug_templates WHERE id = ?",
            (idproduct,),
        )
        row = cur.fetchone()
        if not row:
            return None
        drug1, drug2, note, qty, unit, per_day, every_hr, meal, times_json, extra_json, usage_mode = row
        return {
            "drug1": drug1, "drug2": drug2 or "", "note": note or "",
            "qty": qty or "", "unit": unit or "", "per_day": per_day or "",
            "every_hr": every_hr or "", "meal": meal or "",
            "times": json.loads(times_json) if times_json else [],
            "extra_labels": json.loads(extra_json) if extra_json else [],
            "usage_mode": usage_mode or "oral",
        }
    finally:
        conn.close()


def upsert_template(idproduct, drug):
    """Insert or update a drug template. idproduct is the row id (None for a
    brand-new drug that hasn't been saved yet - a new row is created and its
    id returned). drug1 (ชื่อการค้า) is UNIQUE but is NOT the key we match on,
    so renaming an already-saved drug's trade name updates the same row
    instead of creating a duplicate."""
    conn = _connect()
    try:
        cur = conn.cursor()
        times_json = json.dumps(drug.get("times") or [], ensure_ascii=False)
        extra_json = json.dumps(drug.get("extra_labels") or [], ensure_ascii=False)
        usage_mode = drug.get("usage_mode", "oral")
        now = datetime.now().isoformat()
        if idproduct:
            cur.execute(
                """
                UPDATE drug_templates SET
                    drug1 = ?, drug2 = ?, note = ?, qty = ?, unit = ?, per_day = ?,
                    every_hr = ?, meal = ?, times = ?, extra_labels = ?, usage_mode = ?, updated_at = ?
                WHERE id = ?
                """,
                (drug["drug1"], drug.get("drug2", ""), drug.get("note", ""), drug.get("qty", ""),
                 drug.get("unit", ""), drug.get("per_day", ""), drug.get("every_hr", ""),
                 drug.get("meal", ""), times_json, extra_json, usage_mode, now, idproduct),
            )
            row_id = idproduct
        else:
            cur.execute(
                """
                INSERT INTO drug_templates
                    (drug1, drug2, note, qty, unit, per_day, every_hr, meal, times, extra_labels, usage_mode, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (drug["drug1"], drug.get("drug2", ""), drug.get("note", ""), drug.get("qty", ""),
                 drug.get("unit", ""), drug.get("per_day", ""), drug.get("every_hr", ""),
                 drug.get("meal", ""), times_json, extra_json, usage_mode, now),
            )
            row_id = cur.lastrowid
        conn.commit()
        return row_id
    finally:
        conn.close()


def bulk_import_names(names):
    """Create blank drug templates (ชื่อการค้า only, everything else empty)
    for an Excel import. Names that already exist are left untouched - this
    never overwrites dosing info a pharmacist already entered. Returns
    (imported, skipped_existing, skipped_blank)."""
    conn = _connect()
    imported = skipped_existing = skipped_blank = 0
    try:
        cur = conn.cursor()
        now = datetime.now().isoformat()
        seen_this_batch = set()
        for raw in names:
            name = (raw or "").strip()
            if not name or name in seen_this_batch:
                skipped_blank += 1
                continue
            seen_this_batch.add(name)
            cur.execute("SELECT id FROM drug_templates WHERE drug1 = ?", (name,))
            if cur.fetchone():
                skipped_existing += 1
                continue
            cur.execute(
                """
                INSERT INTO drug_templates
                    (drug1, drug2, note, qty, unit, per_day, every_hr, meal, times, extra_labels, updated_at)
                VALUES (?, '', '', '', '', '', '', '', '[]', '[]', ?)
                """,
                (name, now),
            )
            imported += 1
        conn.commit()
    finally:
        conn.close()
    return imported, skipped_existing, skipped_blank


def delete_template(idproduct):
    """Delete one drug template by row id."""
    conn = _connect()
    try:
        conn.execute("DELETE FROM drug_templates WHERE id = ?", (idproduct,))
        conn.commit()
    finally:
        conn.close()


def count_templates():
    conn = _connect()
    try:
        return conn.execute("SELECT COUNT(*) FROM drug_templates").fetchone()[0]
    finally:
        conn.close()


def clear_all_templates():
    """Delete every drug template - e.g. to redo a bad Excel import from
    scratch. Returns the number of rows removed."""
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM drug_templates")
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()
