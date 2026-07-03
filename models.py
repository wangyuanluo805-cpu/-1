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
            role TEXT DEFAULT 'client',
            phone TEXT UNIQUE,
            disabled INTEGER DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS cases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_no TEXT UNIQUE NOT NULL,
            user_id INTEGER,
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
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users(id)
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

        CREATE TABLE IF NOT EXISTS case_categories (
            case_id INTEGER NOT NULL,
            category INTEGER NOT NULL,
            PRIMARY KEY (case_id, category),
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

        CREATE TABLE IF NOT EXISTS sms_codes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            phone TEXT NOT NULL,
            code TEXT NOT NULL,
            expires_at TIMESTAMP NOT NULL,
            used INTEGER DEFAULT 0
        );

        CREATE TABLE IF NOT EXISTS similar_groups (
            category INTEGER NOT NULL,
            group1 TEXT NOT NULL,
            group2 TEXT NOT NULL,
            relationship TEXT DEFAULT 'cross-search'
        );
        CREATE INDEX IF NOT EXISTS idx_similar_groups_cat ON similar_groups(category);

        CREATE TABLE IF NOT EXISTS renewal_monitor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            registration_no TEXT NOT NULL,
            trademark_name TEXT DEFAULT '',
            category TEXT DEFAULT '',
            applicant_name TEXT DEFAULT '',
            registration_date TEXT DEFAULT '',
            expiry_date TEXT DEFAULT '',
            agent_org TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            status TEXT DEFAULT 'active',
            source TEXT DEFAULT 'import',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    ''')

    # 迁移：已有数据库新增列
    migrations = [
        "ALTER TABLE users ADD COLUMN role TEXT DEFAULT 'client'",
        "ALTER TABLE users ADD COLUMN phone TEXT",
        "ALTER TABLE users ADD COLUMN disabled INTEGER DEFAULT 0",
        "ALTER TABLE cases ADD COLUMN user_id INTEGER",
        "ALTER TABLE cases ADD COLUMN trademark_image TEXT",
        "ALTER TABLE cases ADD COLUMN status TEXT DEFAULT 'draft'",
        "ALTER TABLE cases ADD COLUMN agent_org TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN agent_contact TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN agent_phone TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN zip_code TEXT DEFAULT '130000'",
        "ALTER TABLE cases ADD COLUMN case_type TEXT DEFAULT 'new'",
        "ALTER TABLE cases ADD COLUMN registration_no TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN registration_date TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN is_shared INTEGER DEFAULT 0",
        "ALTER TABLE cases ADD COLUMN contact_address TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN contact_zip TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN email TEXT DEFAULT ''",
    ]
    for m in migrations:
        try:
            conn.execute(m)
        except sqlite3.OperationalError:
            pass

    # 迁移：把旧案件的单类别搬进 case_categories
    try:
        conn.execute('''
            INSERT OR IGNORE INTO case_categories (case_id, category)
            SELECT id, category FROM cases WHERE category IS NOT NULL AND category != ''
        ''')
    except sqlite3.OperationalError:
        pass

    # 迁移后创建索引
    try:
        conn.execute("CREATE INDEX IF NOT EXISTS idx_cases_user ON cases(user_id)")
    except sqlite3.OperationalError:
        pass

    # 确保管理员账号存在
    from auth import hash_password
    existing = conn.execute("SELECT id FROM users WHERE username='beyondream'").fetchone()
    if not existing:
        conn.execute(
            "INSERT INTO users (username, password_hash, role) VALUES (?, ?, 'admin')",
            ('beyondream', hash_password('beyondream'))
        )
    else:
        conn.execute(
            "UPDATE users SET role='admin' WHERE username='beyondream' AND role!='admin'"
        )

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
