import json
import sqlite3
from datetime import datetime
from pathlib import Path

DB_PATH = None

def connect():
    if DB_PATH is None:
        raise RuntimeError("DB is not initialized.")
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db(path: Path):
    global DB_PATH
    DB_PATH = path
    with connect() as conn:
        conn.execute('''
            CREATE TABLE IF NOT EXISTS estimates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                estimate_no TEXT,
                project_name TEXT,
                client_name TEXT,
                site_name TEXT,
                site_address TEXT,
                person TEXT,
                status TEXT,
                total INTEGER,
                details_json TEXT,
                created_at TEXT,
                updated_at TEXT
            )
        ''')
        conn.commit()

def next_estimate_number():
    now = datetime.now()
    prefix = now.strftime("%y%m")
    with connect() as conn:
        row = conn.execute(
            "SELECT estimate_no FROM estimates WHERE estimate_no LIKE ? ORDER BY estimate_no DESC LIMIT 1",
            (f"{prefix}%",)
        ).fetchone()
    seq = int(row["estimate_no"][-4:]) + 1 if row and row["estimate_no"] else 1
    return f"{prefix}{seq:04d}"

def save_estimate(data):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with connect() as conn:
        conn.execute('''
            INSERT INTO estimates (
                estimate_no, project_name, client_name, site_name, site_address,
                person, status, total, details_json, created_at, updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            data.get("estimate_no", ""),
            data.get("project_name", ""),
            data.get("client_name", ""),
            data.get("site_name", ""),
            data.get("site_address", ""),
            data.get("person", ""),
            data.get("status", ""),
            int(data.get("total") or 0),
            json.dumps(data.get("details", []), ensure_ascii=False),
            now,
            now,
        ))
        conn.commit()

def list_estimates(keyword=""):
    with connect() as conn:
        if keyword:
            like = f"%{keyword}%"
            rows = conn.execute('''
                SELECT * FROM estimates
                WHERE estimate_no LIKE ? OR project_name LIKE ? OR client_name LIKE ?
                ORDER BY id DESC
            ''', (like, like, like)).fetchall()
        else:
            rows = conn.execute("SELECT * FROM estimates ORDER BY id DESC").fetchall()
    return rows
