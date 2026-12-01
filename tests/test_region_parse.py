# -*- coding: utf-8 -*-
"""地址解析：parse_region 对真实客户 id 4/5/8/9 的 contact_address 解析，
必须与库内已回填的 province/city/district/street 四列一致。"""
import os
import sqlite3

import pytest

from region_parse import parse_region

IDS = [4, 5, 8, 9]


def _row(cid):
    d = sqlite3.connect(os.environ["TM_DB"])
    d.row_factory = sqlite3.Row
    try:
        return d.execute(
            "SELECT contact_address, province, city, district, street "
            "FROM customers WHERE id=?", (cid,)).fetchone()
    finally:
        d.close()


@pytest.mark.parametrize("cid", IDS)
def test_parse_region_matches_stored(tm_db, cid):
    r = _row(cid)
    assert r is not None, "customer %s 不存在" % cid
    got = parse_region(r["contact_address"])
    stored = (r["province"], r["city"], r["district"], r["street"])
    assert got == stored, "id=%s addr=%r got=%r stored=%r" % (
        cid, r["contact_address"], got, stored)
