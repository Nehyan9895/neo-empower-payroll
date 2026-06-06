import sqlite3
import os

# On Railway, mount a volume at /data and set DATA_DIR=/data
# Locally it falls back to the app directory
DATA_DIR = os.environ.get("DATA_DIR", os.path.dirname(__file__))
DB_PATH = os.path.join(DATA_DIR, "payroll.db")


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = get_db()
    c = conn.cursor()

    c.executescript("""
        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_no TEXT UNIQUE NOT NULL,
            name TEXT NOT NULL,
            designation TEXT DEFAULT '',
            wage_per_day REAL NOT NULL DEFAULT 0,
            ot_rate REAL NOT NULL DEFAULT 100,
            is_active INTEGER NOT NULL DEFAULT 1
        );

        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id INTEGER NOT NULL REFERENCES employees(id),
            date TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'A',
            job_no TEXT DEFAULT '',
            ot_hours REAL NOT NULL DEFAULT 0,
            UNIQUE(emp_id, date)
        );

        CREATE TABLE IF NOT EXISTS advances (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id INTEGER NOT NULL REFERENCES employees(id),
            date TEXT NOT NULL,
            amount REAL NOT NULL,
            note TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS opening_balances (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id INTEGER NOT NULL REFERENCES employees(id),
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            amount REAL NOT NULL DEFAULT 0,
            UNIQUE(emp_id, year, month)
        );
    """)

    conn.commit()
    conn.close()
