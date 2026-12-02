#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J1A-2c mark_type 语义归一：case_marks.mark_type 只保留 文字/图形/文字及图形，其余非空值清空。

默认 dry-run 逐行打印；--apply 才写库。每行原值写 audit_log，全部单事务，异常整体回滚。
用法：python3 scripts/normalize_mark_type.py [--apply]   （TM_DB 可覆盖库路径，便于副本演练）
"""
import argparse
import json
import os
import sqlite3
import sys

DB = os.environ.get('TM_DB', '/opt/trademark-web/trademark.db')
ALLOWED = ('文字', '图形', '文字及图形')
INVALID_WHERE = ("mark_type IS NOT NULL AND TRIM(mark_type)<>'' "
                 "AND mark_type NOT IN ('文字','图形','文字及图形')")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--apply', action='store_true', help='真正写库（默认 dry-run）')
    args = ap.parse_args()

    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    rows = conn.execute(
        "SELECT id, case_id, mark_type FROM case_marks WHERE %s ORDER BY id" % INVALID_WHERE
    ).fetchall()
    for r in rows:
        print("id=%s case_id=%s 原值=%r" % (r['id'], r['case_id'], r['mark_type']))
    print("待改行数：%d" % len(rows))
    if not args.apply:
        print("dry-run：未写库（加 --apply 执行）")
        conn.close()
        return 0
    if not rows:
        print("无可改行，退出")
        conn.close()
        return 0

    try:
        conn.execute("BEGIN")
        for r in rows:
            details = json.dumps({'mark_id': r['id'], 'case_id': r['case_id'],
                                  'old': r['mark_type'], 'new': ''}, ensure_ascii=False)
            conn.execute(
                "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
                "VALUES (?,?,?,?,?,?)",
                (0, 'system:normalize_mark_type', 'mark_type归一', 'case_mark', r['id'], details))
            conn.execute("UPDATE case_marks SET mark_type='' WHERE id=?", (r['id'],))
        conn.execute("COMMIT")
    except Exception as e:
        conn.execute("ROLLBACK")
        conn.close()
        print("FAILED：%s" % e, file=sys.stderr)
        return 1

    left = conn.execute("SELECT COUNT(*) FROM case_marks WHERE %s" % INVALID_WHERE).fetchone()[0]
    conn.close()
    print("已写入 audit_log %d 行；剩余非规范 mark_type=%d" % (len(rows), left))
    return 0 if left == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
