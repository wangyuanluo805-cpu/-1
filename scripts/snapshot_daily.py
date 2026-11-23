#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""案件每日快照：把当日计数写入 case_daily_snapshot（幂等）。

用法：
  python3 scripts/snapshot_daily.py                 # 写当天一行（INSERT OR REPLACE）
  python3 scripts/snapshot_daily.py --backfill 90   # 回填最近 N 天（含今天）

回填只写 new_today 与累计 total_cases；draft/confirmed/renewable/grace 一律 NULL，
不猜历史状态。已存在的行用 INSERT OR IGNORE 保留，不回写覆盖。
"""
import argparse
import datetime
import os
import sqlite3
import sys
from pathlib import Path

DEFAULT_DB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'trademark.db')
DB_PATH = os.environ.get('TM_DB', DEFAULT_DB)
GRACE_DAYS = 180  # 与 app.py /api/dashboard 的 renewal_grace 口径一致

SCHEMA = """
CREATE TABLE IF NOT EXISTS case_daily_snapshot (
    snap_date TEXT PRIMARY KEY,
    total_cases INTEGER,
    draft_cases INTEGER,
    confirmed_cases INTEGER,
    new_today INTEGER,
    renewable_active INTEGER,
    grace_count INTEGER,
    created_at TEXT
)
"""


def ro_connect(path):
    uri = Path(path).resolve().as_uri() + '?mode=ro'
    return sqlite3.connect(uri, uri=True)


def count_on(db, sql, params=()):
    row = db.execute(sql, params).fetchone()
    return int(row[0] or 0)


def counts_for_date(ro, day):
    """按日期统计累计口径（截至当天结束）。"""
    d = day.isoformat()
    next_d = (day + datetime.timedelta(days=1)).isoformat()
    new_today = count_on(ro, "SELECT COUNT(*) FROM cases WHERE date(created_at) = ?", (d,))
    total = count_on(ro, "SELECT COUNT(*) FROM cases WHERE created_at < ?", (next_d,))
    return new_today, total


def today_row(ro, today):
    d = today.isoformat()
    total = count_on(ro, "SELECT COUNT(*) FROM cases")
    draft = count_on(ro, "SELECT COUNT(*) FROM cases WHERE status='draft'")
    confirmed = count_on(ro, "SELECT COUNT(*) FROM cases WHERE status='confirmed'")
    new_today = count_on(ro, "SELECT COUNT(*) FROM cases WHERE date(created_at) = ?", (d,))
    renewable = count_on(ro, "SELECT COUNT(*) FROM renewal_monitor WHERE status='active'")
    grace_start = (today - datetime.timedelta(days=GRACE_DAYS)).isoformat()
    grace = count_on(
        ro,
        "SELECT COUNT(*) FROM renewal_monitor WHERE status='active' "
        "AND expiry_date >= ? AND expiry_date < ?",
        (grace_start, d))
    return (d, total, draft, confirmed, new_today, renewable, grace)


def run_backfill(rw, ro, days):
    today = datetime.date.today()
    inserted = 0
    for i in range(days - 1, -1, -1):
        day = today - datetime.timedelta(days=i)
        new_today, total = counts_for_date(ro, day)
        cur = rw.execute(
            "INSERT OR IGNORE INTO case_daily_snapshot "
            "(snap_date, total_cases, draft_cases, confirmed_cases, new_today, "
            " renewable_active, grace_count, created_at) "
            "VALUES (?, ?, NULL, NULL, ?, NULL, NULL, ?)",
            (day.isoformat(), total, new_today,
             datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        inserted += cur.rowcount
    rw.commit()
    return inserted


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--backfill', type=int, default=0,
                    help='回填最近 N 天（含今天），默认 0 只写当天')
    args = ap.parse_args()

    if not os.path.exists(DB_PATH):
        print('DB 不存在: %s' % DB_PATH)
        return 1

    ro = ro_connect(DB_PATH)
    rw = sqlite3.connect(DB_PATH)
    rw.execute(SCHEMA)

    today = datetime.date.today()
    if args.backfill > 0:
        n = run_backfill(rw, ro, args.backfill)
        print('回填 %d 天，新插入 %d 行（已存在行保留）' % (args.backfill, n))
    else:
        row = today_row(ro, today)
        rw.execute(
            "INSERT OR REPLACE INTO case_daily_snapshot "
            "(snap_date, total_cases, draft_cases, confirmed_cases, new_today, "
            " renewable_active, grace_count, created_at) VALUES (?,?,?,?,?,?,?,?)",
            row + (datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),))
        rw.commit()
        print('写入 %s: total=%d draft=%d confirmed=%d new=%d renewable=%d grace=%d'
              % (row[0], row[1], row[2], row[3], row[4], row[5], row[6]))

    ro.close()
    rw.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
