# -*- coding: utf-8 -*-
"""只读计数护栏：基线 23 案件 / 14 客户 / fees 金额合计 39840。"""
import os
import sqlite3


def _q(sql):
    d = sqlite3.connect(os.environ["TM_DB"])
    try:
        return d.execute(sql).fetchone()[0]
    finally:
        d.close()


def test_cases_count(tm_db):
    assert _q("SELECT COUNT(*) FROM cases") == 23


def test_customers_count(tm_db):
    assert _q("SELECT COUNT(*) FROM customers") == 14


def test_fees_sum(tm_db):
    assert round(_q("SELECT COALESCE(SUM(amount),0) FROM fees"), 2) == 39840.0
