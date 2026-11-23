#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""指令57D-R：只读核算进度轴（不登录、不改库，复刻 app.py:932-948 逻辑）"""
import sqlite3

DB = 'file:/opt/trademark-web/trademark.db?mode=ro'
STEP_MAP = {
    'draft': 1, '草稿': 1, 'submitted': 1,
    'confirmed': 2, '已确认': 2,
    '已提交商标局': 3,
    '已受理': 4, '初审公告': 4, '注册公告': 4, '审查中': 4,
    '已注册': 5, 'registered': 5,
}
STEPS = ['提交申请', '顾问审核', '递交商标局', '审查公告', '注册完成']
CUR_DESC = ['资料待确认，顾问会在 1 个工作日内联系您', '资料已确认，正在准备递交材料',
            '已递交商标局，等待受理通知', '商标局审查中，留意驳回通知',
            '已核准注册，可在「我的商标」中下载证书']
FUTURE = {2: '资料确认后，顾问将准备递交材料', 3: '递交后将收到受理通知',
          4: '受理后进入审查，留意驳回通知', 5: '核准注册后可在此下载证书'}
DONE = {1: '资料已提交', 2: '资料审核已完成',
        3: '已递交商标局，已收到受理通知', 4: '审查已通过，已核准注册'}

conn = sqlite3.connect(DB, uri=True)
for cid in (28, 33, 154):
    row = conn.execute('SELECT status FROM cases WHERE id=?', (cid,)).fetchone()
    logs = conn.execute('SELECT to_status FROM case_status_log WHERE case_id=? ORDER BY id', (cid,)).fetchall()
    prog = STEP_MAP.get((row[0] or 'draft').strip(), 1)
    for (ts,) in logs:
        si = STEP_MAP.get((ts or '').strip())
        if si:
            prog = max(prog, si)
    classes, texts = [], []
    for i, name in enumerate(STEPS, 1):
        cls = 'p-step done' if i < prog else ('p-step cur' if i == prog else 'p-step ')
        if i > prog:
            desc = FUTURE[i]
        elif i < prog:
            desc = DONE[i]
        else:
            desc = CUR_DESC[i - 1]
        classes.append(cls)
        texts.append('%d %s · %s' % (i, name, desc))
    print('CASE=%d status=%s progress=%d' % (cid, row[0], prog))
    print('CLASSES=' + repr(classes))
    for t in texts:
        print('TEXT=' + t)
conn.close()
