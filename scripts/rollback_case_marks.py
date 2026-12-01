#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J1A-1 回滚：删三表 mark_id 列 + 删 case_marks 表（只在副本库执行）。

安全：TM_DB 路径硬校验（含 /tmp 或 /opt/tw_j1a_test，拒生产库）；事务包裹，异常整体回滚。
回滚后核对 5 个总数与回滚前完全一致。
"""
import os
import sqlite3
import sys

DB = os.environ.get("TM_DB")
if not DB:
    print("FATAL: 需注入 TM_DB 指向副本库", file=sys.stderr)
    sys.exit(2)
REAL = os.path.realpath(DB)
if REAL == "/opt/trademark-web/trademark.db" or not (
        "/tmp" in REAL or "/opt/tw_j1a_test" in REAL):
    print("FATAL: 拒绝在生产库执行（TM_DB=%s）" % REAL, file=sys.stderr)
    sys.exit(2)
if not os.path.exists(REAL):
    print("FATAL: 副本库不存在 %s" % REAL, file=sys.stderr)
    sys.exit(2)


def has_col(conn, table, col):
    return any(r[1] == col for r in conn.execute("PRAGMA table_info(%s)" % table))


def totals(conn):
    return {
        "cases": conn.execute("SELECT COUNT(*) FROM cases").fetchone()[0],
        "fees_sum": round(conn.execute("SELECT COALESCE(SUM(amount),0) FROM fees").fetchone()[0], 2),
        "case_items": conn.execute("SELECT COUNT(*) FROM case_items").fetchone()[0],
        "case_categories": conn.execute("SELECT COUNT(*) FROM case_categories").fetchone()[0],
        "case_registrations": conn.execute("SELECT COUNT(*) FROM case_registrations").fetchone()[0],
    }


def main():
    conn = sqlite3.connect(REAL)
    before = totals(conn)
    try:
        conn.execute("BEGIN")
        for tbl in ("case_categories", "case_items", "case_registrations"):
            if has_col(conn, tbl, "mark_id"):
                conn.execute("ALTER TABLE %s DROP COLUMN mark_id" % tbl)
        conn.execute("DROP TABLE IF EXISTS case_marks")
        after = totals(conn)
        diffs = {k: (before[k], after[k]) for k in before if before[k] != after[k]}
        if diffs:
            raise RuntimeError("回滚后总数变化：%s" % diffs)
        conn.execute("COMMIT")
    except Exception as e:
        conn.execute("ROLLBACK")
        conn.close()
        print("FATAL: 回滚失败：%s" % e, file=sys.stderr)
        sys.exit(1)

    # 确认列/表已消失
    leftover = []
    for tbl in ("case_categories", "case_items", "case_registrations"):
        if has_col(conn, tbl, "mark_id"):
            leftover.append("%s.mark_id" % tbl)
    has_tbl = conn.execute(
        "SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name='case_marks'").fetchone()[0]
    if has_tbl:
        leftover.append("case_marks 表")
    conn.close()
    if leftover:
        print("FATAL: 回滚不彻底，残留：%s" % leftover, file=sys.stderr)
        sys.exit(1)

    print("OK 回滚完成：mark_id 列与 case_marks 表已删除")
    for k in ["cases", "fees_sum", "case_items", "case_categories", "case_registrations"]:
        print("  %-20s before=%s after=%s" % (k, before[k], after[k]))


if __name__ == "__main__":
    main()
