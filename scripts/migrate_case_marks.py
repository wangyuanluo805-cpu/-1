#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J1A-1b 迁移：一单多标（case_marks）+ 三表 mark_id + case_categories 主键重建（只在副本库）。

拆标规则（标来源优先级）：
  1) cases.trademark_name 非空        → 1 个标（名字=该值）
  2) 为空且 case_registrations 有行    → 按 distinct trademark_name 生成 N 个标
                                        （同名多注册号归同一标；多类同号不重复建标）
  3) 两者都空                          → 仍建 1 个空名标，并记入 unresolved_marks.csv（不猜）

registrations 归属：按 (case_id, trademark_name) 精确匹配挂 mark_id；匹配不上写 unresolved_registrations.csv。
case_categories：SQLite 无法改主键，故整表重建——新 PK (case_id, mark_id, category)，保留原 FK ON DELETE CASCADE，
                 mark_id 填该案唯一标（case 58 无 categories，不受影响）。

安全：TM_DB 路径必须含 /tmp 或 /opt/tw_j1a_test（拒生产库）；已迁移则拒跑；全流程事务，异常整体回滚。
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
CSV_UNRES_MARK = os.path.join(OUTDIR, "unresolved_marks.csv")
CSV_UNRES_REG = os.path.join(OUTDIR, "unresolved_registrations.csv")
REPORT_PATH = os.path.join(OUTDIR, "migration_report.md")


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
    conn.row_factory = sqlite3.Row

    if has_table(conn, "case_marks"):
        conn.close()
        print("FATAL: 该库已迁移（case_marks 已存在），请先重置为未迁移副本", file=sys.stderr)
        sys.exit(2)

    before = totals(conn)
    cases = conn.execute(
        "SELECT id, case_no, trademark_name, trademark_type, trademark_image FROM cases ORDER BY id").fetchall()

    unresolved_marks = []
    unresolved_regs = []
    per_case = {}      # cid -> {"marks":[...], "reg_total":n, "reg_attached":n, "name":..., "case_no":...}
    cat_rows = []      # (case_id, mark_id, category)

    try:
        conn.execute("BEGIN")
        conn.execute("""
            CREATE TABLE case_marks(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                case_id INTEGER NOT NULL,
                trademark_name TEXT NOT NULL,
                mark_type TEXT,
                trademark_image TEXT,
                sort_order INTEGER DEFAULT 0,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(case_id) REFERENCES cases(id) ON DELETE CASCADE
            )""")
        conn.execute("CREATE INDEX idx_case_marks_case_id ON case_marks(case_id)")

        for tbl in ("case_items", "case_registrations"):
            if not has_col(conn, tbl, "mark_id"):
                conn.execute("ALTER TABLE %s ADD COLUMN mark_id INTEGER" % tbl)

        for c in cases:
            cid = c["id"]
            cname = c["trademark_name"] or ""
            regs = conn.execute(
                "SELECT id, registration_no, trademark_name FROM case_registrations WHERE case_id=? ORDER BY id",
                (cid,)).fetchall()

            # 决定该案的标名列表（有序去重）
            if cname.strip() != "":
                mark_names = [cname]
            elif regs:
                seen = []
                for r in regs:
                    rn = r["trademark_name"] or ""
                    if rn not in seen:
                        seen.append(rn)
                mark_names = seen
            else:
                mark_names = [""]
                unresolved_marks.append((cid, c["case_no"], "no_name_no_registration"))

            name2mid = {}
            for idx, mn in enumerate(mark_names):
                cur = conn.execute(
                    "INSERT INTO case_marks(case_id, trademark_name, mark_type, trademark_image, sort_order) "
                    "VALUES(?,?,?,?,?)",
                    (cid, mn, c["trademark_type"], c["trademark_image"], idx))
                name2mid[mn] = cur.lastrowid
            single_mid = mark_names and name2mid[mark_names[0]] if len(mark_names) == 1 else None

            # 注册号归属
            attached = 0
            for r in regs:
                rn = r["trademark_name"] or ""
                mid = name2mid.get(rn)
                if mid is not None:
                    conn.execute("UPDATE case_registrations SET mark_id=? WHERE id=?", (mid, r["id"]))
                    attached += 1
                else:
                    unresolved_regs.append((cid, r["registration_no"], rn, "name_not_in_marks"))
            per_case[cid] = {
                "case_no": c["case_no"], "name": cname, "marks": mark_names,
                "reg_total": len(regs), "reg_attached": attached,
                "reg_names": [(r["registration_no"], r["trademark_name"]) for r in regs]}

            # case_items：仅当该案恰有 1 个标时归属；多标案若有 items 则无法拆分→保持 NULL 并记日志
            items_n = conn.execute("SELECT COUNT(*) FROM case_items WHERE case_id=?", (cid,)).fetchone()[0]
            if single_mid is not None:
                conn.execute("UPDATE case_items SET mark_id=? WHERE case_id=?", (single_mid, cid))
            elif items_n > 0:
                # 多标案却有 items：不猜归属，保持 NULL
                unresolved_regs.append((cid, "-", "case_items=%d" % items_n, "multi_mark_items_unattributed"))

        # case_categories 主键重建（必须先建 case_marks 与 mark_id 映射）
        # mark_id 填该案唯一标；多标案若有 categories → 无法归属，硬失败（不猜）
        for cid in [c["id"] for c in cases]:
            n_cat = conn.execute("SELECT COUNT(*) FROM case_categories WHERE case_id=?", (cid,)).fetchone()[0]
            if n_cat == 0:
                continue
            marks = per_case[cid]["marks"]
            if len(marks) != 1:
                raise RuntimeError("case %s 有 %d 个 categories 但有 %d 个标，无法归属（不猜）"
                                   % (cid, n_cat, len(marks)))
            mid = conn.execute("SELECT id FROM case_marks WHERE case_id=? ORDER BY id LIMIT 1",
                               (cid,)).fetchone()[0]
            cat_rows.append((cid, mid, n_cat))

        old_cat_count = before["case_categories"]
        conn.execute("""
            CREATE TABLE case_categories_new(
                case_id INTEGER NOT NULL,
                mark_id INTEGER,
                category INTEGER NOT NULL,
                PRIMARY KEY (case_id, mark_id, category),
                FOREIGN KEY (case_id) REFERENCES cases(id) ON DELETE CASCADE
            )""")
        for cid, mid, _n in cat_rows:
            conn.execute(
                "INSERT INTO case_categories_new(case_id, mark_id, category) "
                "SELECT case_id, ?, category FROM case_categories WHERE case_id=?", (mid, cid))
        new_cat_count = conn.execute("SELECT COUNT(*) FROM case_categories_new").fetchone()[0]
        if new_cat_count != old_cat_count:
            raise RuntimeError("case_categories 行数 29 校验失败：old=%d new=%d"
                               % (old_cat_count, new_cat_count))
        conn.execute("DROP TABLE case_categories")
        conn.execute("ALTER TABLE case_categories_new RENAME TO case_categories")

        after = totals(conn)
        diffs = {k: (before[k], after[k]) for k in before if before[k] != after[k]}
        if diffs:
            raise RuntimeError("迁移后总数变化，回滚：%s" % diffs)
        conn.execute("COMMIT")
    except Exception as e:
        conn.execute("ROLLBACK")
        conn.close()
        print("FATAL: 迁移失败已回滚：%s" % e, file=sys.stderr)
        sys.exit(1)

    marks_total = conn.execute("SELECT COUNT(*) FROM case_marks").fetchone()[0]

    # CSV：未解决标 / 未解决注册号
    with open(CSV_UNRES_MARK, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["case_id", "case_no", "reason"])
        for u in unresolved_marks:
            w.writerow(u)
    with open(CSV_UNRES_REG, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["case_id", "registration_no", "name", "reason"])
        for u in unresolved_regs:
            w.writerow(u)

    # 报告
    L = []
    L.append("# case_marks 迁移报告（J1A-1b）")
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
    L.append("## 逐案件（标数 / 注册号归属）")
    L.append("")
    L.append("| case_id | case_no | 商标名 | 标数 | 注册号数 | 已挂 | 未挂 |")
    L.append("|---------|---------|--------|------|----------|------|------|")
    for cid in sorted(per_case):
        p = per_case[cid]
        L.append("| %s | %s | %s | %s | %s | %s | %s |" % (
            cid, p["case_no"], p["name"] or "(空)", len(p["marks"]),
            p["reg_total"], p["reg_attached"], p["reg_total"] - p["reg_attached"]))
    L.append("")
    L.append("## 总计")
    L.append("")
    L.append("- case_marks 行数 = %d" % marks_total)
    L.append("- 未解决标 = %d（明细 unresolved_marks.csv）" % len(unresolved_marks))
    L.append("- 未解决注册号/项 = %d（明细 unresolved_registrations.csv）" % len(unresolved_regs))
    L.append("")
    L.append("## case 58 拆标明细")
    L.append("")
    p58 = per_case.get(58)
    if p58:
        L.append("标名（%d）：%s" % (len(p58["marks"]), "、".join("`%s`" % m for m in p58["marks"])))
        L.append("")
        L.append("| 注册号 | 商标名 |")
        L.append("|--------|--------|")
        for regno, rn in p58["reg_names"]:
            L.append("| %s | %s |" % (regno, rn or "(空)"))
    with open(REPORT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    conn.close()

    print("OK 迁移完成：cases=%d marks=%d unresolved_marks=%d unresolved_regs=%d"
          % (after["cases"], marks_total, len(unresolved_marks), len(unresolved_regs)))
    print("report=%s" % REPORT_PATH)
    print("csv_marks=%s" % CSV_UNRES_MARK)
    print("csv_regs=%s" % CSV_UNRES_REG)
    for k in ["cases", "fees_sum", "case_items", "case_categories", "case_registrations"]:
        print("  %-20s before=%s after=%s" % (k, before[k], after[k]))


if __name__ == "__main__":
    main()
