#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J1A-1 迁移：一单多标表结构 case_marks + 三表 mark_id 回填（只在副本库执行）。

口径（已定）：一个 cases 行 = 1 个标（本批），case_categories/case_items 全部回填到该标；
case_registrations 按 trademark_name 精确匹配，匹配不上不猜 → unresolved_registrations.csv。

安全：开头硬校验 TM_DB 路径含 /tmp 或 /opt/tw_j1a_test，拒绝生产库；全流程事务，异常整体回滚。
"""
import csv
import os
import sqlite3
import sys
import time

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

OUTDIR = os.path.dirname(REAL)
CSV_PATH = os.path.join(OUTDIR, "unresolved_registrations.csv")
REPORT_PATH = os.path.join(OUTDIR, "migration_report.md")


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


def per_case(conn, cid):
    return {
        "cats": conn.execute("SELECT COUNT(*) FROM case_categories WHERE case_id=?", (cid,)).fetchone()[0],
        "items": conn.execute("SELECT COUNT(*) FROM case_items WHERE case_id=?", (cid,)).fetchone()[0],
        "regs": conn.execute("SELECT COUNT(*) FROM case_registrations WHERE case_id=?", (cid,)).fetchone()[0],
        "fee": round(conn.execute("SELECT COALESCE(SUM(amount),0) FROM fees WHERE case_id=?", (cid,)).fetchone()[0], 2),
    }


def main():
    conn = sqlite3.connect(REAL)
    conn.row_factory = sqlite3.Row
    before = totals(conn)
    cases = conn.execute("SELECT id, case_no, trademark_name, trademark_type, trademark_image FROM cases ORDER BY id").fetchall()
    before_pc = {c["id"]: per_case(conn, c["id"]) for c in cases}

    unresolved = []
    per_row = []
    try:
        conn.execute("BEGIN")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS case_marks(
                id INTEGER PRIMARY KEY,
                case_id INTEGER NOT NULL,
                trademark_name TEXT NOT NULL,
                mark_type TEXT,
                trademark_image TEXT,
                sort_order INTEGER DEFAULT 0,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(case_id) REFERENCES cases(id)
            )""")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_case_marks_case_id ON case_marks(case_id)")
        for tbl in ("case_categories", "case_items", "case_registrations"):
            if not has_col(conn, tbl, "mark_id"):
                conn.execute("ALTER TABLE %s ADD COLUMN mark_id INTEGER" % tbl)

        for c in cases:
            cid = c["id"]
            name = c["trademark_name"] or ""
            cur = conn.execute(
                "INSERT INTO case_marks(case_id, trademark_name, mark_type, trademark_image, sort_order) "
                "VALUES(?,?,?,?,0)", (cid, name, c["trademark_type"], c["trademark_image"]))
            mid = cur.lastrowid
            conn.execute("UPDATE case_categories SET mark_id=? WHERE case_id=?", (mid, cid))
            conn.execute("UPDATE case_items SET mark_id=? WHERE case_id=?", (mid, cid))
            for reg in conn.execute(
                    "SELECT id, registration_no, trademark_name FROM case_registrations WHERE case_id=?", (cid,)).fetchall():
                rname = reg["trademark_name"] or ""
                if rname == name:  # 精确相等（含双方皆空：单标单案下唯一候选，非猜测）
                    conn.execute("UPDATE case_registrations SET mark_id=? WHERE id=?", (mid, reg["id"]))
                else:
                    unresolved.append((cid, reg["registration_no"], rname, "name_mismatch"))
            pc = before_pc[cid]
            per_row.append({
                "id": cid, "case_no": c["case_no"], "name": name,
                "marks": 1, "cats": pc["cats"], "items": pc["items"],
                "regs": pc["regs"],
                "unresolved": sum(1 for u in unresolved if u[0] == cid),
                "fee": pc["fee"],
            })

        after = totals(conn)
        # 只增列/建表，不动行数；5 个总数必须一致
        diffs = {k: (before[k], after[k]) for k in before if before[k] != after[k]}
        if diffs:
            raise RuntimeError("迁移后总数变化，回滚：%s" % diffs)
        conn.execute("COMMIT")
    except Exception as e:
        conn.execute("ROLLBACK")
        conn.close()
        print("FATAL: 迁移失败已回滚：%s" % e, file=sys.stderr)
        sys.exit(1)

    # CSV
    with open(CSV_PATH, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["case_id", "registration_no", "name", "reason"])
        for u in unresolved:
            w.writerow(u)

    # 报告
    L = []
    L.append("# case_marks 迁移报告")
    L.append("")
    L.append("- 库：`%s`" % REAL)
    L.append("- 时间：%s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    L.append("")
    L.append("## 迁移前 / 迁移后 总数比对（只增列不删行，必须完全一致）")
    L.append("")
    L.append("| 指标 | 迁移前 | 迁移后 | 差异 |")
    L.append("|------|--------|--------|------|")
    for k in ["cases", "fees_sum", "case_items", "case_categories", "case_registrations"]:
        d = "一致" if before[k] == after[k] else "**不一致**"
        L.append("| %s | %s | %s | %s |" % (k, before[k], after[k], d))
    L.append("")
    L.append("## 逐案件")
    L.append("")
    L.append("| case_id | case_no | 商标名 | 标数 | 类别数 | 商品项数 | 注册号数 | 未匹配注册号数 | 费用金额 |")
    L.append("|---------|---------|--------|------|--------|----------|----------|----------------|----------|")
    for r in per_row:
        L.append("| %s | %s | %s | %s | %s | %s | %s | %s | %s |" % (
            r["id"], r["case_no"], r["name"] or "(空)", r["marks"], r["cats"],
            r["items"], r["regs"], r["unresolved"], r["fee"]))
    L.append("")
    L.append("## 总计")
    L.append("")
    L.append("- 生成 case_marks 行数 = %d（每案 1 标）" % len(cases))
    L.append("- 未匹配注册号 = %d（明细见 unresolved_registrations.csv）" % len(unresolved))
    L.append("")
    with open(REPORT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    conn.close()

    print("OK 迁移完成：cases=%d marks=%d unresolved=%d" % (after["cases"], len(cases), len(unresolved)))
    print("report=%s" % REPORT_PATH)
    print("csv=%s" % CSV_PATH)
    for k in ["cases", "fees_sum", "case_items", "case_categories", "case_registrations"]:
        print("  %-20s before=%s after=%s" % (k, before[k], after[k]))


if __name__ == "__main__":
    main()
