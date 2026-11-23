"""孤儿监控引用清零脚本（幂等可重跑）。

把 cases.renewal_monitor_id 指向已删除监控的案件置 NULL，每条写 audit_log 留痕
（action=清理孤儿监控引用，target_type=case，details 含原值）。幂等：第二次跑清理 0 条。

用法：
    python scripts/cleanup_orphan_monitors.py [数据库路径]

默认数据库路径：web/trademark.db（本脚本同级上一级）。运行前自动备份。
"""
import os
import sys
import shutil
import sqlite3
import datetime

WEB_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DB = os.path.join(WEB_DIR, 'trademark.db')


def main():
    db_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_DB
    if not os.path.isfile(db_path):
        print(f'数据库不存在：{db_path}')
        sys.exit(1)

    bak = f'{db_path}.bak.{datetime.date.today().strftime("%Y%m%d")}'
    shutil.copy2(db_path, bak)
    print(f'已备份：{bak}')

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row

    orphans = conn.execute(
        "SELECT id, case_no, renewal_monitor_id FROM cases "
        "WHERE renewal_monitor_id IS NOT NULL AND renewal_monitor_id != '' "
        "AND renewal_monitor_id NOT IN (SELECT id FROM renewal_monitor) "
        "ORDER BY id"
    ).fetchall()

    admin = conn.execute(
        "SELECT id, username FROM users WHERE role='admin' ORDER BY id LIMIT 1"
    ).fetchone()
    uid = admin['id'] if admin else 1
    uname = admin['username'] if admin else 'system'

    cleaned = 0
    for r in orphans:
        cid = r['id']
        old = r['renewal_monitor_id']
        conn.execute(
            "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
            "VALUES (?, ?, '清理孤儿监控引用', 'case', ?, ?)",
            (uid, uname, cid, f'原 renewal_monitor_id={old}')
        )
        conn.execute(
            "UPDATE cases SET renewal_monitor_id=NULL, updated_at=CURRENT_TIMESTAMP WHERE id=?",
            (cid,)
        )
        cleaned += 1
        print(f'  [清理] case_id={cid} {r["case_no"]} 原 renewal_monitor_id={old} -> NULL')

    conn.commit()

    remain = conn.execute(
        "SELECT COUNT(*) FROM cases WHERE renewal_monitor_id IS NOT NULL "
        "AND renewal_monitor_id != '' "
        "AND renewal_monitor_id NOT IN (SELECT id FROM renewal_monitor)"
    ).fetchone()[0]
    audit_cnt = conn.execute(
        "SELECT COUNT(*) FROM audit_log WHERE action='清理孤儿监控引用'"
    ).fetchone()[0]
    conn.close()

    print('—— 清理完成 ——')
    print(f'本次清理：{cleaned}')
    print(f'剩余孤儿：{remain}（应为 0）')
    print(f'audit 累计清理记录：{audit_cnt}（应为 4）')


if __name__ == '__main__':
    main()
