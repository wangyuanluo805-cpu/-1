import sqlite3
import os

DB_PATH = os.path.join(os.path.dirname(__file__), 'trademark.db')


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS cases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_no TEXT UNIQUE NOT NULL,
            applicant_name TEXT,
            applicant_address TEXT,
            trademark_name TEXT,
            category INTEGER,
            trademark_type TEXT DEFAULT '普通',
            is_sound INTEGER DEFAULT 0,
            is_3d INTEGER DEFAULT 0,
            is_color INTEGER DEFAULT 0,
            trademark_desc TEXT,
            applicant_type TEXT DEFAULT '企业',
            credit_code TEXT,
            contact_person TEXT,
            contact_phone TEXT,
            fill_date TEXT,
            trademark_image TEXT,
            status TEXT DEFAULT 'draft',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS case_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            goods_code TEXT NOT NULL,
            goods_name TEXT NOT NULL,
            category INTEGER,
            similar_group TEXT,
            sort_order INTEGER DEFAULT 0,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS goods (
            category INTEGER,
            similar_group TEXT,
            code TEXT,
            name TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_goods_category ON goods(category);
        CREATE INDEX IF NOT EXISTS idx_goods_code ON goods(code);
        CREATE INDEX IF NOT EXISTS idx_goods_name ON goods(name);
        CREATE INDEX IF NOT EXISTS idx_case_items_case ON case_items(case_id);
    ''')

    try:
        conn.execute("ALTER TABLE cases ADD COLUMN trademark_image TEXT")
    except sqlite3.OperationalError:
        pass
    try:
        conn.execute("ALTER TABLE cases ADD COLUMN status TEXT DEFAULT 'draft'")
    except sqlite3.OperationalError:
        pass

    conn.commit()
    conn.close()


def import_goods_from_xlsx(xlsx_path):
    """Import goods database from Excel into SQLite."""
    try:
        import openpyxl
    except ImportError:
        print("openpyxl not installed, skipping goods import")
        return

    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.active

    conn = get_db()
    conn.execute("DELETE FROM goods")

    count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        category = row[0]
        similar_group = str(row[1]) if row[1] else ''
        code = str(row[2]) if row[2] else ''
        name = str(row[3]) if row[3] else ''
        if name:
            conn.execute(
                "INSERT INTO goods (category, similar_group, code, name) VALUES (?,?,?,?)",
                (category, similar_group, code, name)
            )
            count += 1

    conn.commit()
    conn.close()
    wb.close()
    print(f"Imported {count} goods")
