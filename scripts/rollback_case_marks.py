#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J1A-1b 回滚：删 case_items/case_registrations 的 mark_id 列 + case_categories 主键反向重建 +
删除 case_marks 表（只在副本库）。

case_categories 反向重建：新 PK 恢复为 (case_id, category)，丢弃 mark_id，保留原 FK ON DELETE CASCADE。
安全：TM_DB 路径含 /tmp 或 /opt/tw_j1a_test（拒生产）；事务包裹，异常整体回滚；回滚后 5 总数与回滚前一致。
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


def has_table(conn, name):
    return conn.execute(
        "SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone()[0] > 0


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
        # 1) case_items / case_registrations 删除 mark_id 列
        for tbl in ("case_items", "case_registrations"):
            if has_col(conn, tbl, "mark_id"):
                conn.execute("ALTER TABLE %s DROP COLUMN mark_id" % tbl)

        # 2) case_categories 主键反向重建回 (case_id, category)
        if has_col(conn, "case_categories", "mark_id"):
            conn.execute("""
                CREATE TABLE case_categories_old(
                    case_id INTEGER NOT NULL,
                    category INTEGER NOT NULL,
                    PRIMARY KEY (case_id, category),
                    FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
                )""")
            conn.execute(
                "INSERT INTO case_categories_old(case_id, category) "
                "SELECT case_id, category FROM case_categories")
            n_old = conn.execute("SELECT COUNT(*) FROM case_categories_old").fetchone()[0]
            if n_old != before["case_categories"]:
                raise RuntimeError("case_categories 反向重建行数不符：%d vs %d"
                                   % (n_old, before["case_categories"]))
            conn.execute("DROP TABLE case_categories")
            conn.execute("ALTER TABLE case_categories_old RENAME TO case_categories")

        # 3) 删 case_marks 表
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

    # 确认列/表已消失 + 主键结构复原
    leftover = []
    for tbl in ("case_items", "case_registrations"):
        if has_col(conn, tbl, "mark_id"):
            leftover.append("%s.mark_id" % tbl)
    if has_col(conn, "case_categories", "mark_id"):
        leftover.append("case_categories.mark_id")
    if has_table(conn, "case_marks"):
        leftover.append("case_marks 表")

    # 校验 case_categories 主键恢复为 (case_id, category)
    pk = sorted([(r[5], r[1]) for r in conn.execute("PRAGMA table_info(case_categories)") if r[5] > 0])
    pk_cols = [c for _i, c in pk]
    conn.close()
    if leftover:
        print("FATAL: 回滚不彻底，残留：%s" % leftover, file=sys.stderr)
        sys.exit(1)
    if pk_cols != ["case_id", "category"]:
        print("FATAL: case_categories 主键未复原：%s" % pk_cols, file=sys.stderr)
        sys.exit(1)

    print("OK 回滚完成：mark_id 列已删、case_categories 主键复原为 (case_id,category)、case_marks 表已删")
    print("case_categories PK = %s" % pk_cols)
    for k in ["cases", "fees_sum", "case_items", "case_categories", "case_registrations"]:
        print("  %-20s before=%s after=%s" % (k, before[k], after[k]))


if __name__ == "__main__":
    main()
