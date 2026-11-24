#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
57ZC 商品分类库修复脚本  v1
基准：CNIPA 官方《尼斯分类 NCL13-2026 中日韩类似群编码对照表》
用途：把 goods 表与官方 2026 版对齐
用法：python3 fix_goods_57zc.py --dry-run      # 只打印，不改库
      python3 fix_goods_57zc.py --apply        # 备份后执行
固定脚本，请勿改写逻辑。
"""
import sys, os, re, shutil, sqlite3, collections, datetime
import openpyxl

BASE = '/opt/trademark-web'
OFF  = os.path.join(BASE, '分类数据', 'NCL13-2026_官方_中日韩对照表.xlsx')
DB   = os.environ.get('TM_DB') or os.path.join(BASE, 'trademark.db')
APPLY = '--apply' in sys.argv
DRY   = not APPLY

def norm(s):
    return re.sub(r'[\s*＊]', '', s or '')

# ---------- 读官方基准 ----------
wb = openpyxl.load_workbook(OFF, data_only=True)
ws = wb['NCL13-2026']
off = collections.defaultdict(list)          # (cls,code) -> [(name, group, acc)]
offname = collections.defaultdict(set)       # (cls,normed name) -> {group}
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r[0] or not r[1]:
        continue
    cls = str(r[0]).zfill(2); code = str(r[1]).zfill(6)
    name = (r[10] or '').strip(); grp = (r[11] or '').strip(); acc = (r[9] or '').strip()
    off[(cls, code)].append((name, grp, acc))
    if acc == '○' and grp and grp != '-':
        offname[(cls, norm(name))].add(grp)
wb.close()

# ---------- 读库 ----------
conn = sqlite3.connect(DB)
cur = conn.cursor()
rows = cur.execute("SELECT rowid, category, similar_group, code, name, is_standard FROM goods").fetchall()

dbk = collections.defaultdict(list)    # (cls,code) -> [(rowid, grp, name)]
dbname = collections.defaultdict(set)
for rid, cat, grp, code, name, isstd in rows:
    c = str(code).strip(); cls = str(cat).zfill(2)
    dbk[(cls, c)].append((rid, str(grp).strip(), name))
    dbname[(cls, norm(name))].add(str(grp).strip())

# ---------- 1 同名重复（真脏，删多余行） ----------
to_delete = []
for k, lst in dbk.items():
    if len(lst) > 1 and len({norm(x[2]) for x in lst}) == 1:
        to_delete += [x[0] for x in lst[1:]]

# ---------- 2 编码错位/更正（两步法防撞车） ----------
rename_pairs = []
for rid, cat, grp, code, name, isstd in rows:
    c = str(code).strip(); cls = str(cat).zfill(2)
    if c.startswith('N') or c.startswith('C'):
        continue                      # 扩展词/增补项不参与改名
    cand = offname.get((cls, norm(name)))
    if not cand:
        continue
    ok = [(k[1], v[0][1]) for k, v in off.items() if k[0] == cls and any(norm(x[0]) == norm(name) and x[2] == '○' for x in v)]
    if not ok:
        continue
    tgt_code, tgt_grp = ok[0]
    if c != tgt_code and re.fullmatch(r'\d{6}', tgt_code):
        rename_pairs.append((rid, cls, c, tgt_code, name, str(grp).strip(), tgt_grp))

# ---------- 3 相似群真错（官方单群、库单行、值合法） ----------
fix_grp = []
for rid, cat, grp, code, name, isstd in rows:
    c = str(code).strip(); cls = str(cat).zfill(2)
    if c.startswith('N') or c.startswith('C'):
        continue
    og = offname.get((cls, norm(name)))
    if not og or str(grp).strip() in og:
        continue
    if len(dbname[(cls, norm(name))]) > 1 or len(og) > 1:
        continue                      # 跨群保护项，不动
    if any((not re.fullmatch(r'\d{4}', g)) or g[:2] != cls for g in og):
        continue                      # 官方值本身脏，不采纳
    fix_grp.append((rid, cls, c, name, str(grp).strip(), sorted(og)[0]))

# ---------- 4 补缺（官方接受但库没有） ----------
# 注意：编码更正(rename)会把已有行搬到目标编码，这些目标键不能被重复 INSERT
rename_targets = set((p[1], p[3]) for p in rename_pairs)
missing = []
for k, v in off.items():
    if k in dbk or k in rename_targets:
        continue
    best = [x for x in v if x[2] == '○']
    if best:
        missing.append((k[0], best[0][1], k[1], best[0][0]))

# ---------- 5 is_standard 回填规则 ----------
def want_std(cat, code):
    c = str(code).strip()
    if c.startswith('N'):
        return 0                       # 自建扩展词
    if c.startswith('C'):
        return 1                       # 我国增补项，可报
    if re.fullmatch(r'\d{6}', c):
        k = (str(cat).zfill(2), c)
        if k not in off:
            return 0                   # 旧版淘汰/无官方依据
        return 1 if any(x[2] == '○' for x in off[k]) else 0
    return 0

std_flip = [(rid, cat, code, isstd, want_std(cat, code))
            for rid, cat, grp, code, name, isstd in rows
            if want_std(cat, code) != (isstd or 0)]

print('=' * 56)
print('57ZC 商品库修复  |  基准 NCL13-2026 官方  |  %s' % ('APPLY' if APPLY else 'DRY-RUN'))
print('=' * 56)
print('库现有行数            : %d' % len(rows))
print('1 同名重复 待删行     : %d（涉及 %d 个编码键）' % (len(to_delete), len({(str(r[1]).zfill(2), str(r[3]).strip()) for r in rows if r[0] in to_delete})))
print('2 编码错位/更正 条    : %d' % len(rename_pairs))
for p in rename_pairs:
    print('     %s %s -> %s  %s' % (p[1], p[2], p[3], p[4]))
print('3 相似群错 条         : %d' % len(fix_grp))
for g in fix_grp:
    print('     %s %s  %s  %s -> %s' % (g[1], g[2], g[3], g[4], g[5]))
print('4 补缺 条             : %d' % len(missing))
for m in missing:
    print('     %s %s %s  群%s' % m)
print('5 is_standard 需回填  : %d（现 %d 条全=1，其中应为 0 的组）' % (len(std_flip), len(rows)))
print('   -> 回填后 N 项=0 / C 项=1 / 官方○=1 / 官方×或无=0')

if DRY:
    print('\n[DRY-RUN] 未改动任何数据。确认无误后加 --apply 执行。')
    conn.close(); sys.exit(0)

# ---------- 备份 ----------
ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
bk = os.path.join(BASE, 'backup_goods_57zc_%s.db' % ts)
src = sqlite3.connect(DB); dst = sqlite3.connect(bk)
src.backup(dst); dst.close(); src.close()
print('\n备份 -> %s (%d bytes)' % (bk, os.path.getsize(bk)))

# ---------- 执行（单事务） ----------
try:
    cur.execute('BEGIN IMMEDIATE')

    # 1 删同名重复
    for rid in to_delete:
        cur.execute('DELETE FROM goods WHERE rowid=?', (rid,))

    # 2 两步改名
    for rid, cls, old, tgt, name, og, ng in rename_pairs:
        cur.execute("UPDATE goods SET code=? WHERE rowid=?", ('Z%06d' % (rid % 1000000), rid))
    for rid, cls, old, tgt, name, og, ng in rename_pairs:
        g = ng if re.fullmatch(r'\d{4}', ng or '') and ng[:2] == cls else og
        cur.execute("UPDATE goods SET code=?, similar_group=? WHERE rowid=?", (tgt, g, rid))

    # 3 修相似群
    for rid, cls, code, name, og, ng in fix_grp:
        cur.execute("UPDATE goods SET similar_group=? WHERE rowid=?", (ng, rid))

    # 4 补缺
    for cls, grp, code, name in missing:
        cur.execute("INSERT INTO goods (category, similar_group, code, name, is_standard) VALUES (?,?,?,?,?)",
                    (int(cls), grp, code, name, 1))

    # 5 回填 is_standard
    for rid, cat, code, old, new in std_flip:
        cur.execute("UPDATE goods SET is_standard=? WHERE rowid=?", (new, rid))

    conn.commit()
    print('事务提交成功')
except Exception as e:
    conn.rollback()
    print('!! 失败已回滚: %r' % e)
    raise

# ---------- 验证 ----------
print('\n' + '=' * 56)
print('验证')
print('=' * 56)
n = cur.execute("SELECT COUNT(*) FROM goods").fetchone()[0]
print('goods 行数        : %d' % n)
print('数字码行数        : %d' % cur.execute("SELECT COUNT(*) FROM goods WHERE code GLOB '[0-9][0-9][0-9][0-9][0-9][0-9]'").fetchone()[0])
print('C 项行数          : %d' % cur.execute("SELECT COUNT(*) FROM goods WHERE code LIKE 'C%'").fetchone()[0])
print('N 项行数          : %d' % cur.execute("SELECT COUNT(*) FROM goods WHERE code LIKE 'N%'").fetchone()[0])
print('is_standard=1     : %d' % cur.execute("SELECT COUNT(*) FROM goods WHERE is_standard=1").fetchone()[0])
print('is_standard=0     : %d' % cur.execute("SELECT COUNT(*) FROM goods WHERE is_standard=0").fetchone()[0])
print('\n第28类 280240-280252 现状：')
for r in cur.execute("SELECT code, similar_group, name FROM goods WHERE category=28 AND code BETWEEN '280240' AND '280252' ORDER BY code"):
    print('   %s %s %s' % r)

print('\n业务指纹（必须保持不变 23|14|4|29|34400.0）：')
fp = cur.execute("SELECT (SELECT COUNT(*) FROM cases)||'|'||(SELECT COUNT(*) FROM customers)||'|'||(SELECT COUNT(*) FROM users)||'|'||(SELECT COUNT(*) FROM case_categories)||'|'||(SELECT ifnull(sum(amount),0) FROM fees)").fetchone()[0]
print('   ' + fp)

print('\n与官方剩余差异（数字码）：')
miss = sum(1 for k, v in off.items() if k not in set((str(r[1]).zfill(2), str(r[3]).strip()) for r in cur.execute("SELECT rowid,category,similar_group,code,name,is_standard FROM goods")))
print('   官方接受但有缺 %d 条' % miss)
conn.close()
