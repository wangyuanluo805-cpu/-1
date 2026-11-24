# -*- coding: utf-8 -*-
import sqlite3, sys, os, datetime

APPLY = '--apply' in sys.argv
BK = "/root/tm_backups/backup_goods_57zc_20261124_134038.db"
LIVE = "/opt/trademark-web/trademark.db"

RANGE28 = [str(i) for i in range(280238, 280254)]
RANGE34 = ['340001', '340002']
TARGETS = [(28, c) for c in RANGE28] + [(34, c) for c in RANGE34]

b = sqlite3.connect(BK)
c = sqlite3.connect(LIVE)
cur = c.cursor()

bkmap = {}
for cat, grp, code, name, std in b.execute("SELECT category, similar_group, code, name, is_standard FROM goods WHERE category IN (28,34) AND code>=? AND code<=?", ("280238", "280253")):
    key = (int(cat), str(code))
    bkmap.setdefault(key, []).append((grp, name, std))
for cat, grp, code, name, std in b.execute("SELECT category, similar_group, code, name, is_standard FROM goods WHERE category=34 AND code IN ('340001','340002')"):
    bkmap[(34, str(code))] = [(grp, name, std)]

print("备份侧目标键数:", len(bkmap))
ops = []
for cat, code in TARGETS:
    live_rows = cur.execute("SELECT rowid, similar_group, name, is_standard FROM goods WHERE category=? AND code=?", (cat, code)).fetchall()
    want = bkmap.get((cat, code))
    if want is None:
        for rid, g, n, s in live_rows:
            ops.append(('DEL', rid, cat, code, n))
        if not live_rows:
            ops.append(('MISS_BOTH', None, cat, code, ''))
        continue
    wg, wn, ws = want[0]
    for rid, g, n, s in live_rows:
        if n != wn or g != wg:
            ops.append(('UPD', rid, cat, code, "%s[%s] -> %s[%s]" % (n, g, wn, wg)))
    if not live_rows:
        ops.append(('INS', None, cat, code, "缺行 %s[%s]" % (wn, wg)))

print("待处理 %d 条：" % len(ops))
for o in ops:
    print("  %-9s %-5s %-7s %s" % (o[0], o[2], o[3], o[4]))

if not APPLY:
    print("\nDRY-RUN，未写库")
    sys.exit(0)

ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
NEWBK = "/root/tm_backups/backup_before_57ze_%s.db" % ts
src = sqlite3.connect(LIVE); dst = sqlite3.connect(NEWBK)
with dst: src.backup(dst)
dst.close(); print("\n备份 -> %s (%d bytes)" % (NEWBK, os.path.getsize(NEWBK)))

try:
    cur.execute("BEGIN IMMEDIATE")
    for op, rid, cat, code, desc in ops:
        if op == 'DEL':
            cur.execute("DELETE FROM goods WHERE rowid=?", (rid,))
        elif op == 'UPD':
            wg, wn, ws = bkmap[(cat, code)][0]
            cur.execute("UPDATE goods SET name=?, similar_group=?, is_standard=? WHERE rowid=?", (wn, wg, ws, rid))
        elif op == 'INS':
            wg, wn, ws = bkmap[(cat, code)][0]
            cur.execute("INSERT INTO goods (category, similar_group, code, name, is_standard) VALUES (?,?,?,?,?)", (cat, wg, code, wn, ws))
    c.commit()
    print("提交成功")
except Exception as e:
    c.rollback()
    print("!! 回滚:", repr(e))

print("\n验证：28类 280240-280252 现库值")
for i in range(280240, 280253):
    r = cur.execute("SELECT similar_group, name FROM goods WHERE category=28 AND code=?", (str(i),)).fetchall()
    print("  %s -> %s" % (i, r if r else '-'))
print("34类:")
for i in ('340001','340002'):
    r = cur.execute("SELECT similar_group, name FROM goods WHERE category=34 AND code=?", (i,)).fetchall()
    print("  %s -> %s" % (i, r))
print("\n总行数:", cur.execute("SELECT COUNT(*) FROM goods").fetchone()[0])
fp = cur.execute("SELECT (SELECT COUNT(*) FROM cases)||'|'||(SELECT COUNT(*) FROM customers)||'|'||(SELECT COUNT(*) FROM users)||'|'||(SELECT COUNT(*) FROM case_categories)||'|'||(SELECT ifnull(sum(amount),0) FROM fees)").fetchone()[0]
print("业务指纹:", fp)