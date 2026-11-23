"""cases.categories 回填脚本（幂等可重跑）。

对 case_type='new' 且有 case_items 的案件，把 case_categories 重建为
case_items 的 distinct category（升序），消除「类别与商品明细不一致」的漂移
（如 case 31 的 0 商品类别 9/28/35）。续展/转让案件的类别来自注册号/监控，不处理。

用法：
    python scripts/backfill_categories.py [数据库路径]

默认数据库路径：web/trademark.db（本脚本同级上一级）。
运行前自动备份数据库到 <db>.bak.<YYYYMMDD>。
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

    rows = conn.execute(
        "SELECT id, case_no FROM cases WHERE case_type='new' ORDER BY id"
    ).fetchall()

    changed = unchanged = 0
    for r in rows:
        cid = r['id']
        # 当前 case_categories（升序）
        cur = conn.execute(
            "SELECT GROUP_CONCAT(category) x FROM "
            "(SELECT category FROM case_categories WHERE case_id=? ORDER BY category)",
            (cid,)
        ).fetchone()['x'] or ''
        # 目标 = items distinct（升序）
        target = conn.execute(
            "SELECT GROUP_CONCAT(category) x FROM "
            "(SELECT DISTINCT category FROM case_items WHERE case_id=? ORDER BY category)",
            (cid,)
        ).fetchone()['x'] or ''

        if cur == target:
            unchanged += 1
            print(f'  [不变] id={cid} {r["case_no"]} categories={cur!r}')
            continue

        # 重建
        conn.execute("DELETE FROM case_categories WHERE case_id=?", (cid,))
        conn.execute(
            "INSERT INTO case_categories (case_id, category) "
            "SELECT DISTINCT ?, category FROM case_items WHERE case_id=? ORDER BY category",
            (cid, cid)
        )
        changed += 1
        print(f'  [回填] id={cid} {r["case_no"]}  {cur!r} -> {target!r}')

    conn.commit()
    conn.close()

    print('—— 回填完成 ——')
    print(f'new 案件总数：{len(rows)}')
    print(f'回填（categories != items distinct）：{changed}')
    print(f'未变（已一致）：{unchanged}')


if __name__ == '__main__':
    main()
