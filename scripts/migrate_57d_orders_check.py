#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""指令57D：orders.order_no 加 GLOB CHECK（SQLite 12-step 重建）"""
import sqlite3
import os
import time

DB = '/opt/trademark-web/trademark.db'
BAK_DIR = '/opt/trademark-web/.bak57d'
CHECK = "BY-DD[0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9]"

DDL = """
CREATE TABLE orders_new (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_no TEXT UNIQUE NOT NULL CHECK (order_no GLOB '%s'),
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
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    alerted_at TIMESTAMP,
    sla_alerted_at TIMESTAMP,
    reassigned_at TIMESTAMP
)
""" % CHECK

COLS = ('id, order_no, customer_id, case_id, case_type, subject, categories, remark, '
        'source, status, assignee, seen_at, accepted_at, created_at, updated_at, '
        'alerted_at, sla_alerted_at, reassigned_at')


def main():
    os.makedirs(BAK_DIR, exist_ok=True)
    bak = os.path.join(BAK_DIR, 'trademark.db.bak_' + time.strftime('%Y%m%d_%H%M%S'))
    src = sqlite3.connect(DB)
    dst = sqlite3.connect(bak)
    src.backup(dst)
    dst.close()
    src.close()
    print('BACKUP=' + bak, 'SIZE=' + str(os.path.getsize(bak)))

    conn = sqlite3.connect(DB, isolation_level=None, timeout=30)
    conn.execute('PRAGMA foreign_keys=OFF')
    before = conn.execute('SELECT COUNT(*) FROM orders').fetchone()[0]
    print('ROWS_BEFORE=' + str(before))

    conn.execute('BEGIN')
    conn.execute('DROP TABLE IF EXISTS orders_new')
    conn.execute(DDL)
    conn.execute('INSERT INTO orders_new (%s) SELECT %s FROM orders' % (COLS, COLS))
    after = conn.execute('SELECT COUNT(*) FROM orders_new').fetchone()[0]
    print('ROWS_NEW=' + str(after))
    if after != before:
        conn.execute('ROLLBACK')
        print('FAIL=count mismatch, rolled back')
        return 2
    conn.execute('DROP TABLE orders')
    conn.execute('ALTER TABLE orders_new RENAME TO orders')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_orders_status ON orders(status)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_orders_case ON orders(case_id)')
    conn.execute('CREATE INDEX IF NOT EXISTS idx_orders_customer ON orders(customer_id)')
    conn.execute('COMMIT')
    conn.execute('PRAGMA foreign_keys=ON')

    print('INTEGRITY=' + conn.execute('PRAGMA integrity_check').fetchone()[0])
    print('FK_CHECK=' + repr(conn.execute('PRAGMA foreign_key_check').fetchall()))
    print('ROWS_AFTER=' + str(conn.execute('SELECT COUNT(*) FROM orders').fetchone()[0]))
    print('INDEXES=' + repr([r[0] for r in conn.execute(
        "SELECT name FROM sqlite_master WHERE type='index' AND tbl_name='orders'")]))
    conn.close()
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
