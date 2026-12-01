# -*- coding: utf-8 -*-
"""J1A-2a 多标后端读写回归（只作用于 /tmp 副本库；appmod 由 conftest 在 TM_DB 副本上 import）。

覆盖：单标兼容 / 多标Σ每标报价 / 级联删除 / 续展案 case 58 不动。
鉴权：用 auth.make_token 造管理员签名 cookie（同测试 secret，不接真密码、不走网络登录）。
"""
import json
import uuid

import pytest


def _admin_client(appmod, db):
    import auth
    uid = db.execute("SELECT id FROM users WHERE role='admin' ORDER BY id LIMIT 1").fetchone()[0]
    token = auth.make_token(uid, 'testadmin', 'admin')
    c = appmod.app.test_client()
    c.set_cookie('trademark_token', token)
    return c


def _base_payload(**over):
    p = {
        'case_no': 'TMK-' + uuid.uuid4().hex[:10],
        'applicant_name': '测试多标公司',
        'applicant_address': '吉林省长春市南关区测试路1号',
        'fill_date': '2026-12-01',
        'case_type': 'new',
        'trademark_name': '单标测试',
        'trademark_type': '文字',
        'trademark_image': '',
        'package': '标准',
        'credit_code': '',
        'id_number': '',
        'form_extra': json.dumps({'package': '标准'}),
    }
    p.update(over)
    return p


def _cleanup(db, cid):
    for t in ('case_items', 'case_categories', 'case_registrations', 'case_marks', 'case_status_log'):
        db.execute("DELETE FROM %s WHERE case_id=?" % t, (cid,))
    db.execute("DELETE FROM fees WHERE case_id=?", (cid,))
    db.execute("DELETE FROM cases WHERE id=?", (cid,))
    db.commit()


def test_single_mark_regression(appmod, tm_db):
    """单标：现有 classify payload（含 categories、无 marks）→ 1 标，金额与 _calc_fee 一致。"""
    db = appmod.get_db()
    client = _admin_client(appmod, db)
    cats = [29, 35]
    expected = appmod._calc_fee('标准', {c: 1 for c in cats})
    payload = _base_payload(categories=cats, fee_total=expected,
                            form_extra=json.dumps({'package': '标准', 'fee_total': expected}))
    r = client.post('/trademark/api/case', json=payload)
    assert r.status_code == 200, r.get_data(as_text=True)
    cid = r.get_json()['id']
    try:
        marks = db.execute(
            "SELECT id, trademark_name FROM case_marks WHERE case_id=? ORDER BY sort_order, id", (cid,)).fetchall()
        assert len(marks) == 1
        assert marks[0]['trademark_name'] == '单标测试'
        mid = marks[0]['id']
        catrows = db.execute(
            "SELECT category, mark_id FROM case_categories WHERE case_id=? ORDER BY category", (cid,)).fetchall()
        assert [x['category'] for x in catrows] == cats
        assert all(x['mark_id'] == mid for x in catrows), "单标路径类别必须挂到该标 mark_id"
        fee = db.execute("SELECT amount FROM fees WHERE case_id=?", (cid,)).fetchone()
        assert round(fee['amount'], 2) == round(expected, 2)
        # save 路径不写 items
        assert db.execute("SELECT COUNT(*) FROM case_items WHERE case_id=?", (cid,)).fetchone()[0] == 0
    finally:
        _cleanup(db, cid)
        db.close()


def test_multi_mark_fee(appmod, tm_db):
    """多标：3 标（2/3/1 类）→ marks=3，金额 = Σ 每标 _calc_fee，首标名回写 cases。"""
    db = appmod.get_db()
    client = _admin_client(appmod, db)
    mark_cats = [[29, 35], [30, 32, 43], [25]]
    expected = round(sum(appmod._calc_fee('标准', {c: 1 for c in cats}) for cats in mark_cats), 2)
    marks = [
        {'name': '标A', 'mark_type': '文字', 'image': '', 'categories': mark_cats[0]},
        {'name': '标B', 'mark_type': '文字', 'image': '', 'categories': mark_cats[1]},
        {'name': '标C', 'mark_type': '图形', 'image': '', 'categories': mark_cats[2]},
    ]
    payload = _base_payload(marks=marks, fee_total=expected,
                            form_extra=json.dumps({'package': '标准', 'fee_total': expected}))
    payload.pop('trademark_name', None)
    payload.pop('trademark_type', None)
    r = client.post('/trademark/api/case', json=payload)
    assert r.status_code == 200, r.get_data(as_text=True)
    cid = r.get_json()['id']
    try:
        mrows = db.execute(
            "SELECT id, trademark_name FROM case_marks WHERE case_id=? ORDER BY sort_order, id", (cid,)).fetchall()
        assert len(mrows) == 3
        assert [m['trademark_name'] for m in mrows] == ['标A', '标B', '标C']
        for m, cats in zip(mrows, mark_cats):
            got = [x['category'] for x in db.execute(
                "SELECT category FROM case_categories WHERE case_id=? AND mark_id=? ORDER BY category",
                (cid, m['id'])).fetchall()]
            assert got == sorted(cats)
        fee = db.execute("SELECT amount FROM fees WHERE case_id=?", (cid,)).fetchone()
        assert round(fee['amount'], 2) == expected
        cname = db.execute("SELECT trademark_name FROM cases WHERE id=?", (cid,)).fetchone()[0]
        assert cname == '标A'
    finally:
        _cleanup(db, cid)
        db.close()


def test_delete_cascade(appmod, tm_db):
    """删除多标案件后：cases/items/categories/registrations/marks/status_log 6 表残留全 0。"""
    db = appmod.get_db()
    client = _admin_client(appmod, db)
    mark_cats = [[29, 35], [30]]
    marks = [{'name': '删A', 'categories': mark_cats[0]}, {'name': '删B', 'categories': mark_cats[1]}]
    expected = round(sum(appmod._calc_fee('标准', {c: 1 for c in cats}) for cats in mark_cats), 2)
    payload = _base_payload(marks=marks, fee_total=expected,
                            form_extra=json.dumps({'package': '标准', 'fee_total': expected}))
    payload.pop('trademark_name', None)
    payload.pop('trademark_type', None)
    r = client.post('/trademark/api/case', json=payload)
    assert r.status_code == 200, r.get_data(as_text=True)
    cid = r.get_json()['id']
    db.execute("INSERT INTO case_registrations (case_id, registration_no, trademark_name) VALUES (?,?,?)",
               (cid, 'REGX', '删A'))
    db.commit()
    d = client.delete('/trademark/api/case/%d' % cid)
    assert d.status_code == 200, d.get_data(as_text=True)
    for t in ('cases', 'case_items', 'case_categories', 'case_registrations', 'case_marks', 'case_status_log'):
        col = 'id' if t == 'cases' else 'case_id'
        n = db.execute("SELECT COUNT(*) FROM %s WHERE %s=?" % (t, col), (cid,)).fetchone()[0]
        assert n == 0, "%s 残留 %d 行" % (t, n)
    # 费用作废不物理删除：清理本用例残留
    db.execute("DELETE FROM fees WHERE case_id=?", (cid,))
    db.commit()
    db.close()


def test_renewal_case58_untouched(appmod, tm_db):
    """续展聚合案 case 58：迁移后 9 标、无 categories、金额仍 8100.0（不被测试改写）。"""
    db = appmod.get_db()
    marks = db.execute("SELECT COUNT(*) FROM case_marks WHERE case_id=58").fetchone()[0]
    assert marks == 9
    cats = db.execute("SELECT COUNT(*) FROM case_categories WHERE case_id=58").fetchone()[0]
    assert cats == 0
    fee = db.execute("SELECT COALESCE(SUM(amount),0) FROM fees WHERE case_id=58").fetchone()[0]
    assert round(fee, 2) == 8100.0
    db.close()
