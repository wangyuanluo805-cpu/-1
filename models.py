import sqlite3
import os
import re
import sys
import datetime

from utils.crypto import encrypt_field, decrypt_field, lookup_hash

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'scripts'))
from region_parse import parse_region

DB_PATH = os.environ.get('TM_DB') or os.path.join(os.path.dirname(__file__), 'trademark.db')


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
            id_number TEXT DEFAULT '',
            original_address TEXT DEFAULT '',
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

        CREATE TABLE IF NOT EXISTS case_registrations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            registration_no TEXT NOT NULL,
            trademark_name TEXT DEFAULT '',
            category TEXT DEFAULT '',
            sort_order INTEGER DEFAULT 0,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS goods (
            category INTEGER,
            similar_group TEXT,
            code TEXT,
            name TEXT,
            is_standard INTEGER DEFAULT 1
        );
        CREATE INDEX IF NOT EXISTS idx_goods_category ON goods(category);
        CREATE INDEX IF NOT EXISTS idx_goods_code ON goods(code);
        CREATE INDEX IF NOT EXISTS idx_goods_name ON goods(name);
        CREATE UNIQUE INDEX IF NOT EXISTS idx_goods_uniq_cat_code_name_group ON goods(category, code, name, similar_group);
        CREATE INDEX IF NOT EXISTS idx_goods_cat_code ON goods(category, code);
        CREATE INDEX IF NOT EXISTS idx_goods_cat_name ON goods(category, name);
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
            applicant_address TEXT DEFAULT '',
            applicant_en_name TEXT DEFAULT '',
            applicant_en_address TEXT DEFAULT '',
            credit_code TEXT DEFAULT '',
            contact_person TEXT DEFAULT '',
            contact_phone TEXT DEFAULT '',
            contact_address TEXT DEFAULT '',
            contact_zip TEXT DEFAULT '',
            email TEXT DEFAULT '',
            registration_date TEXT DEFAULT '',
            expiry_date TEXT DEFAULT '',
            agent_org TEXT DEFAULT '',
            trademark_image TEXT DEFAULT '',
            goods TEXT DEFAULT '',
            is_shared INTEGER DEFAULT 0,
            notes TEXT DEFAULT '',
            status TEXT DEFAULT 'active',
            source TEXT DEFAULT 'import',
            scenario TEXT DEFAULT 'renewal',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS renewal_monitor_categories (
            monitor_id INTEGER NOT NULL,
            category INTEGER NOT NULL,
            goods TEXT DEFAULT '',
            PRIMARY KEY (monitor_id, category),
            FOREIGN KEY (monitor_id) REFERENCES renewal_monitor(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS renewal_supplement (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            monitor_id INTEGER NOT NULL,
            scenario TEXT NOT NULL,
            original_name TEXT DEFAULT '',
            original_address TEXT DEFAULT '',
            original_en_name TEXT DEFAULT '',
            original_en_address TEXT DEFAULT '',
            original_credit_code TEXT DEFAULT '',
            new_name TEXT DEFAULT '',
            new_address TEXT DEFAULT '',
            new_en_name TEXT DEFAULT '',
            new_en_address TEXT DEFAULT '',
            new_credit_code TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (monitor_id) REFERENCES renewal_monitor(id) ON DELETE CASCADE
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
        "ALTER TABLE cases ADD COLUMN renewal_monitor_id INTEGER",
        "ALTER TABLE cases ADD COLUMN form_extra TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN applicant_address TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN applicant_en_name TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN applicant_en_address TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN credit_code TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN contact_person TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN contact_phone TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN contact_address TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN contact_zip TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN email TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN trademark_image TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN goods TEXT DEFAULT ''",
        "ALTER TABLE renewal_monitor ADD COLUMN is_shared INTEGER DEFAULT 0",
        "ALTER TABLE renewal_monitor ADD COLUMN scenario TEXT DEFAULT 'renewal'",
        "ALTER TABLE cases ADD COLUMN id_number TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN original_address TEXT DEFAULT ''",
        "ALTER TABLE cases ADD COLUMN customer_id INTEGER",
        "ALTER TABLE renewal_monitor ADD COLUMN customer_id INTEGER",
        "ALTER TABLE cases ADD COLUMN source TEXT DEFAULT 'staff'",
        "ALTER TABLE customers ADD COLUMN applicant_type TEXT DEFAULT ''",
        "ALTER TABLE customers ADD COLUMN industry TEXT DEFAULT ''",
        "ALTER TABLE customers ADD COLUMN id_number TEXT DEFAULT ''",
        "ALTER TABLE customers ADD COLUMN customer_no TEXT DEFAULT ''",
        "ALTER TABLE customers ADD COLUMN credit_code_hash TEXT DEFAULT ''",
        "ALTER TABLE users ADD COLUMN customer_id INTEGER",
        "ALTER TABLE cases ADD COLUMN monitor_origin TEXT",
        "ALTER TABLE orders ADD COLUMN alerted_at TIMESTAMP",
        "ALTER TABLE orders ADD COLUMN sla_alerted_at TIMESTAMP",
        "ALTER TABLE orders ADD COLUMN reassigned_at TIMESTAMP",
        "ALTER TABLE orders ADD COLUMN amount REAL",
        "ALTER TABLE case_items ADD COLUMN mark_id INTEGER",
        "ALTER TABLE case_registrations ADD COLUMN mark_id INTEGER",
        "ALTER TABLE case_categories ADD COLUMN mark_id INTEGER",
    ]
    for m in migrations:
        try:
            conn.execute(m)
        except sqlite3.OperationalError:
            pass

    # J1A-2a 一单多标：case_marks 表懒创建（迁移脚本已建则跳过；此处兜底新环境）
    conn.execute('''
        CREATE TABLE IF NOT EXISTS case_marks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            trademark_name TEXT NOT NULL,
            mark_type TEXT,
            trademark_image TEXT,
            sort_order INTEGER DEFAULT 0,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_case_marks_case_id ON case_marks(case_id)")

    # 一次性回填 monitor_origin（幂等：已填的不再覆盖）
    try:
        # 1) 有 renewal_monitor_id 的 → 'monitor'
        conn.execute("UPDATE cases SET monitor_origin='monitor' WHERE renewal_monitor_id IS NOT NULL AND monitor_origin IS NULL")
        # 2) audit_log 中 action='清理孤儿监控引用' 的 → 'monitor_cleared'
        conn.execute("""
            UPDATE cases SET monitor_origin='monitor_cleared'
            WHERE id IN (SELECT DISTINCT target_id FROM audit_log WHERE action='清理孤儿监控引用' AND target_id IS NOT NULL)
              AND monitor_origin IS NULL
        """)
        conn.commit()
    except sqlite3.OperationalError:
        pass

    # 迁移：把旧案件的单类别搬进 case_categories
    try:
        conn.execute('''
            INSERT OR IGNORE INTO case_categories (case_id, mark_id, category)
            SELECT c.id,
                   (SELECT m.id FROM case_marks m WHERE m.case_id=c.id ORDER BY m.sort_order, m.id LIMIT 1),
                   c.category
            FROM cases c
            WHERE c.category IS NOT NULL AND c.category != ''
              AND NOT EXISTS (SELECT 1 FROM case_categories cc WHERE cc.case_id=c.id AND cc.category=c.category)
        ''')
    except sqlite3.OperationalError:
        pass

    # 新表懒创建（已有数据库升级）
    conn.execute('''
        CREATE TABLE IF NOT EXISTS renewal_monitor_categories (
            monitor_id INTEGER NOT NULL,
            category INTEGER NOT NULL,
            goods TEXT DEFAULT '',
            PRIMARY KEY (monitor_id, category),
            FOREIGN KEY (monitor_id) REFERENCES renewal_monitor(id) ON DELETE CASCADE
        )
    ''')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS renewal_supplement (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            monitor_id INTEGER NOT NULL,
            scenario TEXT NOT NULL,
            original_name TEXT DEFAULT '',
            original_address TEXT DEFAULT '',
            original_en_name TEXT DEFAULT '',
            original_en_address TEXT DEFAULT '',
            original_credit_code TEXT DEFAULT '',
            new_name TEXT DEFAULT '',
            new_address TEXT DEFAULT '',
            new_en_name TEXT DEFAULT '',
            new_en_address TEXT DEFAULT '',
            new_credit_code TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (monitor_id) REFERENCES renewal_monitor(id) ON DELETE CASCADE
        )
    ''')

    # 新表：多注册号（转让案件）
    conn.execute('''
        CREATE TABLE IF NOT EXISTS case_registrations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            registration_no TEXT NOT NULL,
            trademark_name TEXT DEFAULT '',
            sort_order INTEGER DEFAULT 0,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
        )
    ''')

    # 迁移：把旧案件的单注册号搬进 case_registrations
    try:
        conn.execute('''
            INSERT OR IGNORE INTO case_registrations (case_id, registration_no, trademark_name, sort_order)
            SELECT id, registration_no, trademark_name, 0 FROM cases
            WHERE registration_no IS NOT NULL AND registration_no != ''
            AND NOT EXISTS (SELECT 1 FROM case_registrations WHERE case_registrations.case_id = cases.id)
        ''')
    except sqlite3.OperationalError:
        pass

    # 迁移后创建索引
    try:
        conn.execute("CREATE INDEX IF NOT EXISTS idx_cases_user ON cases(user_id)")
    except sqlite3.OperationalError:
        pass

    # 迁移：case_registrations 加 category 列（v3.7，2026.07.14）
    try:
        conn.execute("ALTER TABLE case_registrations ADD COLUMN category TEXT DEFAULT ''")
    except sqlite3.OperationalError:
        pass  # 列已存在

    # ─── 案件状态流转日志（指令57C：from_status/to_status/operator/note 7字段，created_at UTC） ───
    # 迁移：旧表(status/notes 5字段) → 新表(7字段)；旧表无数据，直接 DROP 重建
    try:
        old_cols = [r[1] for r in conn.execute("PRAGMA table_info(case_status_log)").fetchall()]
        if 'status' in old_cols and 'to_status' not in old_cols:
            conn.execute("DROP TABLE case_status_log")
    except sqlite3.OperationalError:
        pass  # 表不存在
    conn.execute('''
        CREATE TABLE IF NOT EXISTS case_status_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            from_status TEXT,
            to_status TEXT NOT NULL,
            operator TEXT,
            note TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_status_log_case ON case_status_log(case_id, created_at)")

    # ─── v5.0 新表：操作审计日志 ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            username TEXT NOT NULL,
            action TEXT NOT NULL,
            target_type TEXT NOT NULL,
            target_id INTEGER,
            details TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_audit_created ON audit_log(created_at)")

    # ─── v5.0 新表：费用台账 ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS fees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER,
            description TEXT NOT NULL,
            fee_type TEXT DEFAULT '代理费',
            amount REAL NOT NULL DEFAULT 0,
            paid REAL NOT NULL DEFAULT 0,
            notes TEXT DEFAULT '',
            fee_date TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE SET NULL
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_fees_case ON fees(case_id)")

    # ─── 57ZG 收款登记：线下收款（对公转账/现金等）+ 管理员核对 ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            amount REAL NOT NULL DEFAULT 0,
            method TEXT DEFAULT 'transfer',
            status TEXT DEFAULT 'pending',
            payer_name TEXT,
            voucher_url TEXT,
            voucher_note TEXT,
            operator TEXT,
            paid_at TEXT,
            confirmed_at TEXT,
            reject_reason TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            notes TEXT
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_payments_case ON payments(case_id)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_payments_status ON payments(status)")

    # ─── 57ZG 收款信息配置（单行，id 固定 1） ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS payment_config (
            id INTEGER PRIMARY KEY,
            payee_name TEXT DEFAULT '',
            bank_name TEXT DEFAULT '',
            account_no TEXT DEFAULT '',
            tax_no TEXT DEFAULT '',
            contact_phone TEXT DEFAULT '',
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("INSERT OR IGNORE INTO payment_config (id) VALUES (1)")

    # ─── v5.3 新表：客户实体 + 期限事件 + 跟进记录（商标 CRM 二期） ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS customers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT DEFAULT '',
            credit_code TEXT DEFAULT '',
            credit_code_hash TEXT DEFAULT '',
            contact_person TEXT DEFAULT '',
            contact_phone TEXT DEFAULT '',
            contact_address TEXT DEFAULT '',
            email TEXT DEFAULT '',
            agent_org TEXT DEFAULT '',
            level TEXT DEFAULT '普通',
            applicant_type TEXT DEFAULT '',
            industry TEXT DEFAULT '',
            id_number TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_customers_credit ON customers(credit_code)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_customers_hash ON customers(credit_code_hash)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_customers_name ON customers(name)")

    # ─── 私有附件：token→磁盘路径映射（统一取文件路由 /trademark/file/<token>） ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS file_tokens (
            token TEXT PRIMARY KEY,
            filepath TEXT NOT NULL,
            customer_id INTEGER,
            original_name TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_file_tokens_customer ON file_tokens(customer_id)")

    conn.execute('''
        CREATE TABLE IF NOT EXISTS deadlines (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            monitor_id INTEGER,
            customer_id INTEGER,
            deadline_type TEXT DEFAULT '',
            due_date TEXT DEFAULT '',
            status TEXT DEFAULT 'pending',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(monitor_id, deadline_type)
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_deadlines_customer ON deadlines(customer_id)")

    conn.execute('''
        CREATE TABLE IF NOT EXISTS followups (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer_id INTEGER NOT NULL,
            channel TEXT DEFAULT '电话',
            content TEXT DEFAULT '',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_followups_customer ON followups(customer_id)")

    # ─── v5.4 行业推荐表：常见行业 → 推荐类别组合（客户自助端口用） ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS industry_categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            industry TEXT NOT NULL,
            keywords TEXT DEFAULT '',
            category INTEGER NOT NULL,
            cat_level TEXT DEFAULT 'core',
            reason TEXT DEFAULT '',
            sort_order INTEGER DEFAULT 0
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_industry_cat ON industry_categories(industry)")

    # ─── v5.5 客户订单表：客户下单留痕 + 管理员接单流转（与 cases 一对一关联） ───
    conn.execute('''
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_no TEXT UNIQUE NOT NULL
                CHECK (order_no GLOB 'BY-DD[0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9]'),
            customer_id INTEGER,
            case_id INTEGER,
            case_type TEXT DEFAULT 'new',
            subject TEXT DEFAULT '',
            categories TEXT DEFAULT '',
            remark TEXT DEFAULT '',
            source TEXT DEFAULT 'self',
            status TEXT DEFAULT 'pending',
            assignee TEXT DEFAULT '',
            seen_at TIMESTAMP,
            accepted_at TIMESTAMP,
            alerted_at TIMESTAMP,
            sla_alerted_at TIMESTAMP,
            reassigned_at TIMESTAMP,
            amount REAL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_status ON orders(status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_case ON orders(case_id)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_customer ON orders(customer_id)")

    # 一次性回填：把散落在 cases / renewal_monitor 的申请人聚合为 customers
    try:
        backfill_customers(conn)
        generate_deadlines(conn)
    except Exception:
        pass

    # 客户编号：补号 + 唯一索引（部分索引，空值不占用编号段）
    try:
        backfill_customer_no(conn)
        conn.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS idx_customers_no "
            "ON customers(customer_no) WHERE customer_no!=''"
        )
    except Exception:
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

    # ─── 指令57C 历史回填：无日志案件补一条 to_status='draft' / operator='system' / note='历史案件回填' ───
    try:
        conn.execute('''
            INSERT INTO case_status_log (case_id, from_status, to_status, operator, note, created_at)
            SELECT c.id, NULL, 'draft', 'system', '历史案件回填', c.created_at
            FROM cases c
            WHERE NOT EXISTS (SELECT 1 FROM case_status_log s WHERE s.case_id = c.id)
        ''')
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

    rows = []
    seen = set()
    duplicate_keys = []
    read_count = 0
    dup_count = 0
    invalid_count = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        read_count += 1
        raw_cat = row[0] if len(row) > 0 else None
        raw_group = row[1] if len(row) > 1 else None
        raw_code = row[2] if len(row) > 2 else None
        raw_name = row[3] if len(row) > 3 else None

        cat_text = '' if raw_cat is None else str(raw_cat).strip()
        code = '' if raw_code is None else str(raw_code).strip()
        if cat_text == '' or code == '':
            invalid_count += 1
            continue
        try:
            category = int(raw_cat) if not isinstance(raw_cat, str) else int(cat_text)
        except (TypeError, ValueError):
            invalid_count += 1
            continue

        similar_group = '' if raw_group is None else str(raw_group).strip()
        name = '' if raw_name is None else str(raw_name).strip()
        key = (category, code, name, similar_group)
        if key in seen:
            dup_count += 1
            if len(duplicate_keys) < 10:
                duplicate_keys.append('%s/%s/%s/%s' % key)
            continue
        seen.add(key)
        rows.append((category, similar_group, code, name, 1))

    written = len(rows)
    conn = get_db()
    try:
        conn.execute("DELETE FROM goods")
        if rows:
            conn.executemany(
                "INSERT INTO goods (category, similar_group, code, name, is_standard) VALUES (?,?,?,?,?)",
                rows
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
        wb.close()

    print(f"读入 {read_count} 行、跳过重复 {dup_count} 行、跳过无效 {invalid_count} 行、实际写入 {written} 行")
    print("重复键示例: " + (" | ".join(duplicate_keys) if duplicate_keys else "无"))


# ─── 客户聚合与期限事件生成（商标 CRM 二期） ───

def _normalize_name(name):
    """名称归一化：去空白，用于客户去重匹配"""
    return re.sub(r'\s+', '', str(name or '')).strip()


def ensure_customer(db, credit_code='', name='', contact_person='', contact_phone='',
                    contact_address='', email='', agent_org='', applicant_type='', industry='', id_number=''):
    """按信用代码优先、名称次之 查找或创建客户，返回 customer_id（无法识别身份则 None）"""
    credit_code = (credit_code or '').strip()
    name = (name or '').strip()
    if not credit_code and not name:
        return None

    row = None
    cc_hash = lookup_hash(credit_code) if credit_code else ''
    if credit_code:
        row = db.execute(
            "SELECT * FROM customers WHERE credit_code_hash=? AND credit_code_hash!='' LIMIT 1",
            (cc_hash,)
        ).fetchone()
    if not row and name:
        key = _normalize_name(name)
        if key:
            for r in db.execute("SELECT * FROM customers WHERE name!=''").fetchall():
                if _normalize_name(r['name']) == key:
                    row = r
                    break

    if row:
        cid = row['id']
        # 补充缺失字段（只在原值空缺时填充，不覆盖已有数据）
        fills = []
        params = []
        for field, val in (('credit_code', credit_code), ('contact_person', contact_person),
                           ('contact_phone', contact_phone), ('contact_address', contact_address),
                           ('email', email), ('agent_org', agent_org),
                           ('applicant_type', applicant_type), ('industry', industry),
                           ('id_number', id_number)):
            val = (val or '').strip()
            if val and not (row[field] or '').strip():
                if field == 'credit_code':
                    fills.append("credit_code=?")
                    params.append(encrypt_field(val))
                    fills.append("credit_code_hash=?")
                    params.append(cc_hash)
                elif field == 'id_number':
                    fills.append("id_number=?")
                    params.append(encrypt_field(val))
                else:
                    fills.append(f"{field}=?")
                    params.append(val)
                    if field == 'contact_address':
                        prov, city, dist, street = parse_region(val)
                        for col, cv in (('province', prov), ('city', city),
                                        ('district', dist), ('street', street)):
                            if cv and not (row[col] or '').strip():
                                fills.append(f"{col}=?")
                                params.append(cv)
        if fills:
            db.execute("UPDATE customers SET " + ", ".join(fills) +
                       ", updated_at=CURRENT_TIMESTAMP WHERE id=?", params + [cid])
        return cid

    prov, city, dist, street = parse_region(contact_address or '')
    cur = db.execute(
        "INSERT INTO customers (customer_no, name, credit_code, credit_code_hash, contact_person, contact_phone, contact_address, email, agent_org, applicant_type, industry, id_number, province, city, district, street) "
        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (_next_customer_no(db, datetime.date.today().strftime('%Y%m%d')),
         name, encrypt_field(credit_code), cc_hash, contact_person or '', contact_phone or '', contact_address or '', email or '', agent_org or '',
         applicant_type or '', industry or '', encrypt_field(id_number),
         prov, city, dist, street)
    )
    return cur.lastrowid


def _next_customer_no(db, date_str):
    """按日期取下一个客户编号：TSZH-YYYYMMDD-NNN，同日 3 位流水，跨日从 001 重新开始"""
    prefix = 'TSZH-%s-' % date_str
    maxn = 0
    for r in db.execute("SELECT customer_no FROM customers WHERE customer_no LIKE ?", (prefix + '%',)):
        try:
            maxn = max(maxn, int(str(r['customer_no']).rsplit('-', 1)[-1]))
        except (ValueError, TypeError):
            continue
    return prefix + '%03d' % (maxn + 1)


def backfill_customer_no(conn):
    """给缺号的客户补编号：按 created_at 日期分组、同日按 id 升序；已有编号的绝不重新生成"""
    rows = conn.execute(
        "SELECT id, created_at FROM customers "
        "WHERE customer_no IS NULL OR customer_no='' ORDER BY date(created_at), id"
    ).fetchall()
    for r in rows:
        created = str(r['created_at'] or '')[:10]
        try:
            date_str = datetime.datetime.strptime(created, '%Y-%m-%d').strftime('%Y%m%d')
        except ValueError:
            date_str = datetime.date.today().strftime('%Y%m%d')
        conn.execute(
            "UPDATE customers SET customer_no=? WHERE id=? AND (customer_no IS NULL OR customer_no='')",
            (_next_customer_no(conn, date_str), r['id'])
        )


def backfill_customers(conn):
    """一次性回填：扫描 cases + renewal_monitor，聚合申请人到 customers 并写回 customer_id"""
    for r in conn.execute(
        "SELECT id, applicant_name, credit_code, contact_person, contact_phone, contact_address, email "
        "FROM cases WHERE customer_id IS NULL AND (applicant_name!='' OR credit_code!='')"
    ).fetchall():
        cid = ensure_customer(conn, decrypt_field(r['credit_code']), r['applicant_name'], r['contact_person'],
                              r['contact_phone'], r['contact_address'], r['email'], '')
        if cid:
            conn.execute("UPDATE cases SET customer_id=? WHERE id=?", (cid, r['id']))
    for r in conn.execute(
        "SELECT id, applicant_name, credit_code, contact_person, contact_phone, contact_address, email, agent_org "
        "FROM renewal_monitor WHERE customer_id IS NULL AND (applicant_name!='' OR credit_code!='')"
    ).fetchall():
        cid = ensure_customer(conn, r['credit_code'], r['applicant_name'], r['contact_person'],
                              r['contact_phone'], r['contact_address'], r['email'], r['agent_org'])
        if cid:
            conn.execute("UPDATE renewal_monitor SET customer_id=? WHERE id=?", (cid, r['id']))


def _add_years(date_str, years):
    """日期加 N 年，返回 ISO 字符串（2/29 边界退到 2/28）"""
    try:
        d = datetime.datetime.strptime((date_str or '')[:10], '%Y-%m-%d').date()
    except (ValueError, TypeError):
        return ''
    try:
        return d.replace(year=d.year + years).isoformat()
    except ValueError:
        return d.replace(year=d.year + years, month=2, day=28).isoformat()


def _upsert_deadline(db, monitor_id, customer_id, dtype, due_date):
    if not due_date:
        return
    db.execute(
        "INSERT INTO deadlines (monitor_id, customer_id, deadline_type, due_date) VALUES (?,?,?,?) "
        "ON CONFLICT(monitor_id, deadline_type) DO UPDATE SET "
        "customer_id=excluded.customer_id, due_date=excluded.due_date, "
        "status=CASE WHEN deadlines.status='done' THEN 'done' ELSE 'pending' END",
        (monitor_id, customer_id, dtype, due_date)
    )


def generate_deadlines(conn):
    """扫描 renewal_monitor，生成续展 + 三年使用证据期限事件"""
    today = datetime.date.today().isoformat()
    for r in conn.execute(
        "SELECT id, customer_id, registration_no, trademark_name, registration_date, expiry_date "
        "FROM renewal_monitor WHERE status='active' AND customer_id IS NOT NULL"
    ).fetchall():
        mid = r['id']
        cid = r['customer_id']
        # 续展期限（以专用权截止日 expiry_date 为 due_date）
        if r['expiry_date']:
            _upsert_deadline(conn, mid, cid, 'renewal', (r['expiry_date'] or '')[:10])
        # 三年不使用证据（注册满 3 年触发，提醒保留使用证据防撤三）
        three_year = _add_years(r['registration_date'], 3)
        if three_year and three_year <= today:
            _upsert_deadline(conn, mid, cid, 'three_year', three_year)


# ─── J1A-2a 一单多标：case_marks 读写 ───────────────────

def get_case_marks(db, case_id):
    """返回该案件的全部标（按 sort_order, id 排序），dict 列表。"""
    rows = db.execute(
        "SELECT id, case_id, trademark_name, mark_type, trademark_image, sort_order "
        "FROM case_marks WHERE case_id=? ORDER BY sort_order, id",
        (case_id,)).fetchall()
    return [dict(r) for r in rows]


def replace_case_marks(db, case_id, marks):
    """事务内整体重建该案件的标（删旧→插新），返回新 mark_id 列表。

    marks: [{name, mark_type, image, sort_order}]
    不提交事务；categories/items 的挂载由调用方在同一事务完成。
    """
    db.execute("DELETE FROM case_marks WHERE case_id=?", (case_id,))
    ids = []
    for i, m in enumerate(marks or []):
        so = m.get('sort_order', i)
        if so is None:
            so = i
        cur = db.execute(
            "INSERT INTO case_marks (case_id, trademark_name, mark_type, trademark_image, sort_order) "
            "VALUES (?,?,?,?,?)",
            (case_id, (m.get('name') or ''), (m.get('mark_type') or ''),
             (m.get('image') or ''), so))
        ids.append(cur.lastrowid)
    return ids
