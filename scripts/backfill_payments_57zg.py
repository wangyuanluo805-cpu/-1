#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""57ZG 历史收款补录：把 fees.paid > 0 的存量已收金额导入 payments。

默认 dry-run（只打印，不写库）。必须显式 --apply 才落库；落库前自动做
sqlite3 .backup 备份（<db>.57zg_backup_<ts>.db）。

口径：
  - 每条 fees.paid > 0 生成一条 payments 记录（status='confirmed',
    method='transfer', operator='backfill'）。
  - 无关联案件（case_id IS NULL）的费用无法归属，跳过并报告。
  - 幂等：已存在 notes 以 '历史补录 fee#<id> ' 开头的 payment 时跳过。

用法：
  TM_DB=/opt/trademark-web/trademark.db python3 scripts/backfill_payments_57zg.py          # dry-run
  TM_DB=/opt/trademark-web/trademark.db python3 scripts/backfill_payments_57zg.py --apply  # 落库
"""
import argparse
import os
import sqlite3
import sys
import time
from pathlib import Path


DEFAULT_DB = Path(__file__).resolve().parent.parent / 'web' / 'trademark.db'


def db_path():
    return os.environ.get('TM_DB') or str(DEFAULT_DB)


def main():
    ap = argparse.ArgumentParser(description='57ZG 历史收款补录（默认 dry-run）')
    ap.add_argument('--apply', action='store_true', help='实际写入 payments（默认只预览）')
    args = ap.parse_args()

    path = db_path()
    if not os.path.exists(path):
        print('数据库不存在: %s' % path)
        return 2

    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row

    rows = conn.execute(
        "SELECT id, case_id, description, amount, paid, fee_date, created_at, notes "
        "FROM fees WHERE paid > 0 ORDER BY id"
    ).fetchall()

    plan = []
    skipped_orphan = []
    skipped_done = []
    for r in rows:
        if not r['case_id']:
            skipped_orphan.append(r)
            continue
        marker = '历史补录 fee#%d ' % r['id']
        exists = conn.execute(
            "SELECT 1 FROM payments WHERE case_id=? AND notes LIKE ? LIMIT 1",
            (r['case_id'], marker + '%')
        ).fetchone()
        if exists:
            skipped_done.append(r)
            continue
        plan.append(r)

    total = sum((r['paid'] or 0) for r in plan)
    print('DB = %s' % path)
    print('MODE = %s' % ('APPLY' if args.apply else 'DRY-RUN'))
    print('待补录 %d 条 / ¥%.2f | 已补录跳过 %d 条 | 无案件跳过 %d 条'
          % (len(plan), total, len(skipped_done), len(skipped_orphan)))
    print('')
    if plan:
        print('%-6s %-8s %-10s %10s  %s' % ('fee_id', 'case_id', '日期', '已收', '费用说明'))
        for r in plan:
            print('%-6d %-8s %-10s %10.2f  %s'
                  % (r['id'], r['case_id'], (r['fee_date'] or (r['created_at'] or '')[:10] or '—'),
                     r['paid'] or 0, (r['description'] or '')[:30]))
    if skipped_orphan:
        print('')
        print('无关联案件（无法补录，需人工判断）:')
        for r in skipped_orphan:
            print('  fee#%d ¥%.2f %s' % (r['id'], r['paid'] or 0, r['description'] or ''))

    if not args.apply:
        print('')
        print('[DRY-RUN] 未写库。确认无误后加 --apply 执行。')
        conn.close()
        return 0

    # 备份
    ts = time.strftime('%Y%m%d_%H%M%S')
    backup = path + '.57zg_backup_' + ts + '.db'
    bck = sqlite3.connect(backup)
    with bck:
        conn.backup(bck)
    bck.close()
    print('')
    print('已备份 → %s' % backup)

    inserted = 0
    with conn:
        for r in plan:
            paid_at = r['fee_date'] or (r['created_at'] or '')[:10] or time.strftime('%Y-%m-%d')
            conn.execute(
                "INSERT INTO payments (case_id, amount, method, status, payer_name, operator, "
                "paid_at, confirmed_at, notes) "
                "VALUES (?, ?, 'transfer', 'confirmed', '', 'backfill', ?, CURRENT_TIMESTAMP, ?)",
                (r['case_id'], r['paid'] or 0, paid_at,
                 '历史补录 fee#%d %s' % (r['id'], r['description'] or ''))
            )
            inserted += 1
    conn.close()
    print('已写入 %d 条 payments，合计 ¥%.2f' % (inserted, total))
    return 0


if __name__ == '__main__':
    sys.exit(main())
