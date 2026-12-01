# -*- coding: utf-8 -*-
"""金额复算：从库按类取 case_items 项数，调真实 _calc_fee 复算，比对 fees.amount。

不硬编码「几类几项」描述——一律从库算。期望常量 4000 / 7040 作为回归锚点单独断言。
"""
import json
import os
import sqlite3

import pytest

CASES = {31: 4000.0, 108: 7040.0}


def _connect():
    d = sqlite3.connect(os.environ["TM_DB"])
    d.row_factory = sqlite3.Row
    return d


def _package(d, case_id):
    row = d.execute("SELECT form_extra FROM cases WHERE id=?", (case_id,)).fetchone()
    fe = (row["form_extra"] or "").strip() if row else ""
    if not fe:
        return ""
    try:
        return json.loads(fe).get("package", "") or ""
    except Exception:
        return ""


def _cat_counts(d, case_id):
    rows = d.execute(
        "SELECT category, COUNT(*) c FROM case_items WHERE case_id=? GROUP BY category",
        (case_id,)).fetchall()
    return {r["category"]: r["c"] for r in rows}


def _fees_sum(d, case_id):
    return d.execute(
        "SELECT COALESCE(SUM(amount),0) FROM fees WHERE case_id=?", (case_id,)).fetchone()[0]


@pytest.mark.parametrize("case_id,expected", sorted(CASES.items()))
def test_calc_fee_matches_fees(appmod, tm_db, case_id, expected):
    d = _connect()
    try:
        counts = _cat_counts(d, case_id)
        assert counts, "case %s 无 case_items" % case_id
        pkg = _package(d, case_id)
        recomputed = appmod._calc_fee(pkg, counts)
        stored = round(_fees_sum(d, case_id), 2)
    finally:
        d.close()
    # 复算值 = 库内 fees 合计（真实一致性）
    assert recomputed == stored, "case %s 复算 %s != fees %s (pkg=%r counts=%r)" % (
        case_id, recomputed, stored, pkg, counts)
    # 回归锚点
    assert stored == expected, "case %s fees=%s != 期望 %s" % (case_id, stored, expected)
