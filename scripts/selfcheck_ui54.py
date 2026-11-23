#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""指令-57A 自检：A1-A42 断言 + 截图 + 结果落盘服务器。

用法：python scripts/selfcheck_ui54.py
退出码 = FAIL 数量。
"""
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tempfile
from datetime import datetime

import requests
from PIL import Image
from playwright.sync_api import sync_playwright

BASE = os.environ.get('TM_BASE', 'https://tianshengzhihe.com.cn:15443/trademark')
PUBLIC = os.environ.get('TM_PUBLIC', 'https://tianshengzhihe.com.cn/trademark')
USER = os.environ.get('TM_USER', 'beyondream')
PWD = os.environ.get('TM_PWD', 'beyondream')
SSH_HOST = os.environ.get('TM_SSH', 'root@8.160.164.152')
SERVER_DIR = '/opt/trademark-web'
TMP = os.environ.get('TEMP') or tempfile.gettempdir()

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILES = ['models.py', 'app.py', 'templates/index.html', 'templates/orders.html',
         'templates/case_detail.html', 'templates/classify.html',
         'scripts/order_alert.py', 'scripts/selfcheck_ui54.py',
         'static/js/timelocal.js', 'static/css/ui.css', 'templates/case_form.html',
         'templates/customer_home.html', 'templates/customer_detail.html',
         'templates/admin_users.html']

SHOTS = {
    'm375': os.path.join(TMP, 'ui54s_m375.png'),
    'm375full': os.path.join(TMP, 'ui54s_m375full.png'),
    'd1280': os.path.join(TMP, 'ui54s_d1280.png'),
    'calendar': os.path.join(TMP, 'ui54s_calendar.png'),
    'case_d1280': os.path.join(TMP, 'ui55a_case_d1280.png'),
    'case_m375': os.path.join(TMP, 'ui55a_case_m375.png'),
    'fee_filter': os.path.join(TMP, 'ui56a_fee_pending_d1280.png'),
    'classify_1280': os.path.join(TMP, 'ui56b_threecol_1280.png'),
    'classify_sum12': os.path.join(TMP, 'ui56b_sum12_sticky_1280.png'),
    'classify_m375': os.path.join(TMP, 'ui56b_m375.png'),
    't57_cust': os.path.join(TMP, 'ui57a_cust_1280.png'),
    't57_monitor': os.path.join(TMP, 'ui57a_monitor_1280.png'),
    't57_fee': os.path.join(TMP, 'ui57a_fee_1280.png'),
    't57_audit': os.path.join(TMP, 'ui57a_audit_1280.png'),
    't57_users': os.path.join(TMP, 'ui57a_users_1280.png'),
    't57_cust_m': os.path.join(TMP, 'ui57a_cust_375.png'),
    't57_fee_m': os.path.join(TMP, 'ui57a_fee_375.png'),
}

# 2.2 日历真值（2026-11 ~ 2027-10）
CAL_EXPECT = ['到期0/宽展1', '—', '—', '—', '—', '—',
              '到期1', '—', '—', '—', '到期1', '到期2']
CAL_MONTHS = ['11月', '12月', '1月', '2月', '3月', '4月',
              '5月', '6月', '7月', '8月', '9月', '10月']


def md5_hex(path):
    h = hashlib.md5()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def local_md5s():
    out = {}
    for rel in FILES:
        out[rel] = md5_hex(os.path.join(ROOT, rel))
    return out


def server_md5s():
    out = {}
    try:
        cmd = 'cd %s && md5sum %s' % (SERVER_DIR, ' '.join(FILES))
        r = subprocess.run(['ssh', '-o', 'ConnectTimeout=10', SSH_HOST, cmd],
                           capture_output=True, text=True, timeout=40)
        for line in r.stdout.splitlines():
            parts = line.split()
            if len(parts) == 2:
                out[parts[1]] = parts[0]
        if not out:
            for rel in FILES:
                out[rel] = 'SSH_FAIL: %s' % (r.stderr.strip()[:120] or 'no output')
    except Exception as e:
        for rel in FILES:
            out[rel] = 'SSH_FAIL: %s' % str(e)[:120]
    return out


def login(page):
    page.goto(BASE + '/login', wait_until='domcontentloaded')
    status = page.evaluate(
        """async (u) => {
            const r = await fetch('/trademark/login', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({username: u.username, password: u.password})
            });
            return r.status;
        }""", {'username': USER, 'password': PWD})
    if status != 200:
        raise RuntimeError('login failed status=%s' % status)
    page.goto(BASE + '/', wait_until='domcontentloaded')
    # 等 Alpine 渲染 + x-init 数据就绪
    page.wait_for_function(
        """() => document.querySelectorAll('.ui-cal-month').length === 12
              && document.querySelectorAll('.dash-stat').length === 11
              && !!document.querySelector('.ui-metric')""", timeout=20000)
    page.wait_for_timeout(1500)


def collect_errors(page, pageerrors, console_errors):
    page.on('pageerror', lambda e: pageerrors.append('%s: %s' % (e.name, e.message)))
    page.on('console', lambda m: console_errors.append(m.text) if m.type == 'error' else None)


def read_calendar(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('.ui-cal-month')).map(el => {
            const t = el.innerText.replace(/\\s+/g, ' ').trim();
            const m = t.match(/^(\\d+)月/);
            const month = m ? m[1] + '月' : '?';
            const exp = t.match(/到期(\\d+)/);
            const grace = t.match(/宽展(\\d+)/);
            let val;
            if (exp && grace) val = '到期' + exp[1] + '/宽展' + grace[1];
            else if (exp) val = '到期' + exp[1];
            else if (grace) val = '宽展' + grace[1];
            else if (t.includes('—')) val = '—';
            else val = 'EMPTY:' + t;
            return month + '|' + val;
        })""")


def count_dash(page):
    return page.evaluate(
        """() => {
            let n = 0;
            const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
            while (w.nextNode()) {
                if (w.currentNode.textContent.trim() !== '-') continue;
                const el = w.currentNode.parentElement;
                if (!el) continue;
                const r = el.getBoundingClientRect();
                const cs = getComputedStyle(el);
                if (r.width > 0 && r.height > 0 && cs.visibility !== 'hidden'
                    && cs.display !== 'none' && el.offsetParent !== null) n++;
            }
            return n;
        }""")


def read_subtitle(page):
    return page.evaluate(
        """() => {
            const cards = Array.from(document.querySelectorAll('.ui-metric'));
            const card = cards.find(c => c.innerText.includes('可续展期'));
            return card ? card.innerText.replace(/\\s+/g, ' ').trim() : '';
        }""")


def stat_widths(page):
    return page.evaluate(
        """() => {
            const bar = document.querySelector('.ui-stat-bar');
            if (!bar) return [];
            return Array.from(bar.querySelectorAll('.dash-stat')).map(el => {
                const r = el.getBoundingClientRect();
                return {text: el.innerText.replace(/\\s+/g, ''), w: +r.width.toFixed(1), h: +r.height.toFixed(1)};
            });
        }""")


def recent_cards(page):
    return page.evaluate(
        """() => {
            const wrap = document.querySelector('.ui-recent-cards');
            const table = document.querySelector('.ui-recent-table');
            const visible = el => el && getComputedStyle(el).display !== 'none'
                && el.getBoundingClientRect().height > 0;
            const cards = Array.from(document.querySelectorAll('.ui-recent-card'))
                .map(c => +c.getBoundingClientRect().height.toFixed(1));
            return {cardsVisible: visible(wrap), tableVisible: visible(table), heights: cards};
        }""")


def narrow_texts(page):
    return page.evaluate(
        """() => {
            const hits = [];
            for (const el of document.querySelectorAll('body *')) {
                if (el.children.length) continue;
                const t = (el.textContent || '').trim();
                if (t.length < 4) continue;
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') continue;
                const r = el.getBoundingClientRect();
                if (r.width > 0 && r.width < 40) hits.push(t.slice(0, 20) + '|' + r.width.toFixed(1));
            }
            return hits;
        }""")


def read_subs(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('.ui-metric')).map(c => {
            const sub = c.querySelector('.ui-metric-sub');
            const label = (c.querySelector('.ui-metric-label') || {}).innerText || '';
            if (!sub) return {label: label.trim(), text: null, h: null, w: null};
            const r = sub.getBoundingClientRect();
            return {label: label.trim(), text: sub.innerText.trim(),
                    h: +r.height.toFixed(1), w: +r.width.toFixed(1)};
        })""")


def recent_category_cells(page):
    return page.evaluate(
        """() => {
            const rows = Array.from(document.querySelectorAll('.ui-recent-table tbody tr'));
            const out = [];
            for (const tr of rows) {
                const tds = tr.querySelectorAll('td');
                if (tds.length !== 8) continue;
                if (tr.getBoundingClientRect().height === 0) continue;
                out.push(tds[4].innerText.trim());
            }
            return out;
        }""")


def iframe_geom(page):
    return page.evaluate(
        """() => {
            const f = document.querySelector('.wb-iframe');
            const t = document.querySelector('.wb-bottom-tab');
            if (!f) return null;
            const a = f.getBoundingClientRect();
            const c = t ? t.getBoundingClientRect() : null;
            return {top: +a.top.toFixed(1), bottom: +a.bottom.toFixed(1),
                    h: +a.height.toFixed(1), rightGap: +(window.innerWidth - a.right).toFixed(1),
                    tabTop: c ? +c.top.toFixed(1) : null,
                    gapToTab: c ? +(c.top - a.bottom).toFixed(1) : null};
        }""")


def read_case_list(page):
    return page.evaluate(
        """() => {
            const wrap = document.querySelector('.case-table-wrap');
            const tbl = wrap ? wrap.querySelector('table') : null;
            if (!tbl) return {exists: false};
            const ths = Array.from(tbl.querySelectorAll('thead th'));
            const tr = tbl.querySelector('tbody tr');
            const btn = tr ? tr.querySelector('.case-more-btn') : null;
            const edit = tr ? tr.querySelector('.case-edit-btn') : null;
            const br = btn ? btn.getBoundingClientRect() : null;
            const er = edit ? edit.getBoundingClientRect() : null;
            const t = tbl.getBoundingClientRect();
            return {exists: true,
                    headers: ths.map(th => ({t: th.innerText.trim().replace(/\\s+/g, ''),
                                             w: +th.getBoundingClientRect().width.toFixed(1)})),
                    tableW: +t.width.toFixed(1),
                    wrapClientW: +wrap.clientWidth.toFixed(1),
                    wrapScrollW: +wrap.scrollWidth.toFixed(1),
                    overflowX: getComputedStyle(wrap).overflowX,
                    docScrollW: document.documentElement.scrollWidth,
                    innerW: window.innerWidth,
                    btn: br ? {w: +br.width.toFixed(1), h: +br.height.toFixed(1)} : null,
                    edit: er ? {w: +er.width.toFixed(1), h: +er.height.toFixed(1)} : null,
                    rows: tbl.querySelectorAll('tbody tr').length};
        }""")


_MEASURE_BODY = """
  if (!tbl) return {exists: false};
  const wrap = tbl.closest('.table-wrap') || tbl.closest('.users-table-wrap') || tbl.parentElement;
  const ths = Array.from(tbl.querySelectorAll('thead th'));
  const rows = Array.from(tbl.querySelectorAll('tbody tr')).filter(r => !r.querySelector('.empty-state'));
  const vis = e => !!e && getComputedStyle(e).display !== 'none'
                   && e.getBoundingClientRect().width > 0;
  let tr = null, more = null, main = null;
  for (const r of rows) {
    const m = Array.from(r.querySelectorAll('.ops-more')).find(vis);
    if (m) { tr = r; more = m;
             main = Array.from(r.querySelectorAll('.ops-main')).find(vis) || null;
             break; }
  }
  if (!tr) tr = rows[0] || null;
  const mr = more ? more.getBoundingClientRect() : null;
  const ar = main ? main.getBoundingClientRect() : null;
  const t = tbl.getBoundingClientRect();
  const ellips = Array.from(tbl.querySelectorAll('tbody td .ellip'));
  const truncated = ellips.filter(e => e.scrollWidth > e.clientWidth + 1);
  const titled = ellips.filter(e => {
    const td = e.closest('td');
    return td && (td.getAttribute('title') || '') !== '';
  });
  const t0 = truncated[0] || null;
  const t0td = t0 ? t0.closest('td') : null;
  return {exists: true,
    headers: ths.map(th => ({t: (th.innerText || '').trim().replace(/\\s+/g, ''),
                             w: +th.getBoundingClientRect().width.toFixed(1)})),
    tableW: +t.width.toFixed(1),
    wrapClientW: +wrap.clientWidth.toFixed(1),
    wrapScrollW: +wrap.scrollWidth.toFixed(1),
    docScrollW: document.documentElement.scrollWidth,
    innerW: window.innerWidth,
    rows: rows.length,
    opThW: ths.length ? +ths[ths.length - 1].getBoundingClientRect().width.toFixed(1) : null,
    main: ar ? {w: +ar.width.toFixed(1), h: +ar.height.toFixed(1)} : null,
    more: mr ? {w: +mr.width.toFixed(1), h: +mr.height.toFixed(1)} : null,
    ellipTotal: ellips.length,
    ellipTruncated: truncated.length,
    ellipTitled: titled.length,
    tip: (t0 && t0td) ? {text: (t0.innerText || '').trim(), title: (t0td.getAttribute('title') || '')} : null,
    samples: rows.slice(0, 3).map(r => Array.from(r.children).map(
      td => (td.innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 36)))};
"""

_MENU_BODY = """
  const vis = e => !!e && getComputedStyle(e).display !== 'none'
                   && e.getBoundingClientRect().width > 0;
  const rows = Array.from(tbl.querySelectorAll('tbody tr'));
  const tr = rows.find(r => Array.from(r.querySelectorAll('.ops-more')).some(vis));
  if (!tr) return {exists: false};
  const m = tr.querySelector('.ops-menu');
  if (!m) return {exists: false};
  const cs = getComputedStyle(m);
  const r = m.getBoundingClientRect();
  const items = Array.from(m.querySelectorAll('a,button'))
    .filter(e => getComputedStyle(e).display !== 'none');
  return {exists: true, visible: cs.display !== 'none', position: cs.position,
          rect: {x: +r.x.toFixed(1), y: +r.y.toFixed(1),
                 w: +r.width.toFixed(1), h: +r.height.toFixed(1)},
          inViewport: r.left >= 0 && r.right <= window.innerWidth
                      && r.top >= 0 && r.bottom <= window.innerHeight,
          count: items.length,
          texts: items.map(e => (e.innerText || '').trim()),
          heights: items.map(e => +e.getBoundingClientRect().height.toFixed(1))};
"""


def measure_tbl(page, sel):
    """ctx 可为 Page 或 Frame；多实例（如续展表按客户分组）取首个可见表。"""
    js = ("() => { const all = Array.from(document.querySelectorAll(%r));"
          " const tbl = all.find(e => e.getBoundingClientRect().width > 0) || all[0] || null;%s}"
          % (sel, _MEASURE_BODY))
    return page.evaluate(js)


def _click_visible_more(page, sel):
    page.locator(sel + ' tbody tr').first.wait_for(state='attached', timeout=8000)
    box = page.evaluate(
        """(sel) => {
            const vis = e => !!e && getComputedStyle(e).display !== 'none'
                             && e.getBoundingClientRect().width > 0;
            const tbl = Array.from(document.querySelectorAll(sel))
                             .find(e => e.getBoundingClientRect().width > 0);
            if (!tbl) return null;
            const rows = Array.from(tbl.querySelectorAll('tbody tr'));
            for (let i = 0; i < rows.length; i++) {
                const btns = Array.from(rows[i].querySelectorAll('.ops-more'));
                for (let j = 0; j < btns.length; j++) {
                    if (vis(btns[j])) return {r: i, b: j};
                }
            }
            return null;
        }""", sel)
    if not box:
        return False
    page.evaluate(
        """([sel, r, b]) => {
            const tbl = Array.from(document.querySelectorAll(sel))
                             .find(e => e.getBoundingClientRect().width > 0);
            const rows = Array.from(tbl.querySelectorAll('tbody tr'));
            const btns = Array.from(rows[r].querySelectorAll('.ops-more'));
            btns[b].scrollIntoView({block: 'center'});
        }""", [sel, box['r'], box['b']])
    page.evaluate(
        """([sel, r, b]) => {
            const tbl = Array.from(document.querySelectorAll(sel))
                             .find(e => e.getBoundingClientRect().width > 0);
            const rows = Array.from(tbl.querySelectorAll('tbody tr'));
            const btns = Array.from(rows[r].querySelectorAll('.ops-more'));
            btns[b].click();
        }""", [sel, box['r'], box['b']])
    return True


def open_tbl_menu(page, sel):
    page.locator(sel).first.wait_for(state='attached', timeout=8000)
    if not _click_visible_more(page, sel):
        return {'exists': False}
    page.wait_for_timeout(320)
    js = ("() => { const all = Array.from(document.querySelectorAll(%r));"
          " const tbl = all.find(e => e.getBoundingClientRect().width > 0) || all[0] || null;%s}"
          % (sel, _MENU_BODY))
    return page.evaluate(js)


# (key, 中文名, (按钮说明, 期望操作列宽))
FIVE_TABLES_EXPECT = [
    ('customers', '客户总览', ('2按钮', 110)),
    ('monitor', '续展提醒', ('2行内+5项菜单', 200)),
    ('fees', '费用台账', ('2按钮(互斥)', 110)),
    ('audit', '操作日志', ('2按钮', 110)),
    ('users', '用户管理', ('2按钮', 110)),
]

_CLOSE_MENUS = """() => {
  const d = window.Alpine.$data(document.body);
  if (!d) return;
  d.custMoreId = null; d.monitorMoreId = null;
  d.feeMoreId = null; d.auditMoreId = null;
}"""


def _users_frame(page):
    for _ in range(40):
        for f in page.frames:
            if 'admin/users' in (f.url or ''):
                try:
                    if f.evaluate("() => !!document.querySelector('.users-table')"):
                        return f
                except Exception:
                    pass
        page.wait_for_timeout(250)
    return None


def read_five_tables(page, shoot=None):
    """57A：五表列宽/溢出/操作列/省略号悬停/⋯菜单实测。"""
    out = {}

    def grab(key, view, sel, dates, shot_key=None, ctx=None):
        target = ctx or page
        m = measure_tbl(target, sel)
        menu = open_tbl_menu(target, sel)
        m['menu'] = menu
        if ctx is None:
            page.evaluate(_CLOSE_MENUS)
            page.wait_for_timeout(120)
        m['dateCols'] = []
        for h in m.get('headers') or []:
            if h['t'] in dates:
                m['dateCols'].append(h)
        if shot_key and shoot:
            page.screenshot(path=SHOTS[shot_key], full_page=True)
            page.evaluate(
                "() => { const m = document.querySelector('.wb-main'); if (m) m.scrollTop = 0; window.scrollTo(0, 0); }")
            page.wait_for_timeout(200)
        out[key] = m

    # 1 客户总览（表格视图）
    page.evaluate("() => window.Alpine.$data(document.body).switchView('customers')")
    page.wait_for_timeout(900)
    page.evaluate("() => { window.Alpine.$data(document.body).customerView = 'table'; }")
    page.wait_for_timeout(700)
    grab('customers', 'customers', '.cust-table', ['最早到期'], 't57_cust')

    # 2 续展提醒（展开全部分组，取首个可见表）
    page.evaluate("() => window.Alpine.$data(document.body).switchView('alerts')")
    page.wait_for_timeout(1200)
    page.evaluate("() => { const d = window.Alpine.$data(document.body); d.expandAllGroups(); }")
    page.wait_for_timeout(800)
    grab('monitor', 'alerts', '.monitor-table', ['注册日期', '截止日期'], 't57_monitor')

    # A43 续展表列开关：勾选三列后测 12 列 + 横向滚动
    page.evaluate("() => { const d = window.Alpine.$data(document.body); d.renewalCols = {addr:true, agent:true, notes:true}; }")
    page.wait_for_timeout(500)
    out['monitor_toggled'] = measure_tbl(page, '.monitor-table')
    page.evaluate("() => { const d = window.Alpine.$data(document.body); d.renewalCols = {addr:false, agent:false, notes:false}; }")
    page.wait_for_timeout(300)

    # 3 费用台账
    page.evaluate("() => window.Alpine.$data(document.body).switchView('fees')")
    page.wait_for_timeout(1000)
    grab('fees', 'fees', '.fee-table', ['日期'], 't57_fee')

    # 4 操作日志
    page.evaluate("() => window.Alpine.$data(document.body).switchView('audit')")
    page.wait_for_timeout(1000)
    grab('audit', 'audit', '.audit-table', ['时间'], 't57_audit')

    # 5 用户管理（iframe）
    page.evaluate("() => window.Alpine.$data(document.body).switchView('users')")
    try:
        page.wait_for_selector('.wb-iframe', state='visible', timeout=10000)
    except Exception:
        pass
    page.wait_for_timeout(900)
    uf = _users_frame(page)
    if uf is None:
        out['users'] = {'exists': False, 'frame': False}
    else:
        grab('users', 'users', '.users-table', ['注册时间'], 't57_users', ctx=uf)
        out['users']['frame'] = True
    return out


def read_fee_card(page):
    """57B：首页费用概览卡渲染文本 + /api/fees/summary 真值。"""
    card = page.evaluate(
        """() => {
            const cards = Array.from(document.querySelectorAll('.ui-card'));
            const feeCard = cards.find(c => (c.innerText || '').includes('费用概览'));
            if (!feeCard) return {exists: false};
            return {exists: true, text: (feeCard.innerText || '').trim().replace(/\\s+/g, ' ')};
        }""")
    api = page.evaluate(
        """async () => {
            const r = await fetch('/trademark/api/fees/summary');
            const j = await r.json();
            return {reviewed_amount: j.reviewed_amount, reviewed_count: j.reviewed_count,
                    pending_review_amount: j.pending_review_amount, pending_review_count: j.pending_review_count};
        }""")
    return {'card': card, 'api': api}


def read_fee_void_row(page):
    """57B：费用台账作废行标识。"""
    return page.evaluate(
        """() => {
            const rows = Array.from(document.querySelectorAll('.fee-table tbody tr'));
            const voidRow = rows.find(r => (r.innerText || '').includes('已作废'));
            if (!voidRow) return {exists: false, hasVoidTag: false, hasWuzhu: false, text: ''};
            return {exists: true,
                    hasVoidTag: !!voidRow.querySelector('.fee-void-tag'),
                    hasWuzhu: (voidRow.innerText || '').includes('（无主费用）'),
                    text: (voidRow.innerText || '').trim().replace(/\\s+/g, ' ')};
        }""")


def scan_number_fallbacks():
    """57B：扫描 index.html 内 ||非0数字兜底（排除布局尺寸 168/234/96/44/48）。"""
    import re
    path = os.path.join(ROOT, 'templates', 'index.html')
    with open(path, encoding='utf-8') as f:
        content = f.read()
    matches = re.findall(r'\|\|\s*([0-9]+)', content)
    layout_ok = {'0', '168', '234', '96', '44', '48'}
    bad = [m for m in matches if m not in layout_ok]
    return {'matches': matches, 'bad': bad}


def read_case_menu(page):
    return page.evaluate(
        """() => {
            const tr = document.querySelector('.case-list-table tbody tr');
            const m = tr ? tr.querySelector('.case-more-menu') : null;
            if (!m) return {exists: false, count: null, visible: false, heights: []};
            const cs = getComputedStyle(m);
            const r = m.getBoundingClientRect();
            const items = Array.from(m.querySelectorAll('a,button'));
            return {exists: true, visible: cs.display !== 'none', position: cs.position,
                    rect: {x: +r.x.toFixed(1), y: +r.y.toFixed(1),
                           w: +r.width.toFixed(1), h: +r.height.toFixed(1)},
                    inViewport: r.left >= 0 && r.right <= window.innerWidth
                                && r.top >= 0 && r.bottom <= window.innerHeight,
                    count: items.length,
                    texts: items.map(e => e.innerText.trim()),
                    heights: items.map(e => +e.getBoundingClientRect().height.toFixed(1))};
        }""")


def read_case_card(page):
    return page.evaluate(
        """() => {
            const list = document.querySelector('.case-card-list');
            const c = list ? list.querySelector('.case-card') : null;
            if (!c) return {exists: false, count: null, heights: []};
            const btn = c.querySelector('.cc-more');
            const br = btn ? btn.getBoundingClientRect() : null;
            const m = c.querySelector('.cc-more-menu');
            const cs = m ? getComputedStyle(m) : null;
            const shown = m ? cs.display !== 'none' : false;
            const r = m && shown ? m.getBoundingClientRect() : null;
            const items = m ? Array.from(m.querySelectorAll('a,button')) : [];
            return {exists: true,
                    listVisible: getComputedStyle(list).display !== 'none',
                    tableVisible: getComputedStyle(document.querySelector('.case-table-wrap')).display !== 'none',
                    btn: br ? {w: +br.width.toFixed(1), h: +br.height.toFixed(1)} : null,
                    menuVisible: shown,
                    menuRect: r ? {x: +r.x.toFixed(1), y: +r.y.toFixed(1),
                                   w: +r.width.toFixed(1), h: +r.height.toFixed(1)} : null,
                    inViewportX: r ? (r.left >= 0 && r.right <= window.innerWidth) : null,
                    count: items.length,
                    texts: items.map(e => e.innerText.trim()),
                    heights: items.map(e => +e.getBoundingClientRect().height.toFixed(1))};
        }""")


def read_badges(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('.wb-alert-cards .alert-card')).map(c => {
            const r = c.getBoundingClientRect();
            const cs = getComputedStyle(c);
            return {id: c.id || '', cls: c.className,
                    text: (c.innerText || '').trim().replace(/\\s+/g, ' '),
                    w: +r.width.toFixed(1), h: +r.height.toFixed(1),
                    cursor: cs.cursor, tabindex: c.getAttribute('tabindex'),
                    role: c.getAttribute('role')};
        })""")


def read_alert_state(page):
    return page.evaluate(
        """() => { const d = window.Alpine.$data(document.body);
            return {view: d.activeView, filter: d.monitorStatusFilter}; }""")


def read_fee_state(page):
    return page.evaluate(
        """() => { const d = window.Alpine.$data(document.body);
            const bar = document.querySelector('#fee-filter-info');
            return {filter: d.feeFilter, rows: d.filteredFees.length,
                    amount: d.filteredFeeAmount,
                    infoVisible: bar ? getComputedStyle(bar).display !== 'none' : false,
                    infoText: bar ? (bar.innerText || '').trim().replace(/\\s+/g, ' ') : '',
                    statCount: document.querySelectorAll('.fee-stat').length,
                    activeStat: document.querySelectorAll('.fee-stat-on').length}; }""")


def scan_blue_usage():
    """硬编码蓝（#1E6FFF 及相近色）只允许主按钮与选中/焦点态。"""
    pat = re.compile(r'#(?:1E6FFF|1A66F5|155CE0|1E5AB8)\b', re.I)
    allow = ('.btn-primary', '.wb-nav-item.active', ':focus', '.fee-stat-on',
             '.wb-bottom-tab button.on', '.cc-edit', '--ui-blue')
    hits, bad = [], []
    for rel in ('static/css/style.css', 'static/css/ui.css',
                'static/css/mobile.css', 'templates/index.html'):
        with open(os.path.join(ROOT, rel), encoding='utf-8') as f:
            for i, line in enumerate(f, 1):
                if not pat.search(line):
                    continue
                hits.append('%s:%d' % (rel, i))
                if not any(tok in line for tok in allow):
                    bad.append('%s:%d %s' % (rel, i, line.strip()[:80]))
    return hits, bad


def read_state_colors():
    with open(os.path.join(ROOT, 'static/css/style.css'), encoding='utf-8') as f:
        css = f.read()
    want = [('--st-draft', '#64748B'), ('--st-progress', '#2563EB'),
            ('--st-success', '#10B981'), ('--st-warning', '#F59E0B'),
            ('--st-danger', '#EF4444')]
    defs = {}
    for k, _v in want:
        m = re.search(re.escape(k) + r'\s*:\s*([^;]+);', css)
        defs[k] = m.group(1).strip().upper() if m else None
    with open(os.path.join(ROOT, 'templates/index.html'), encoding='utf-8') as f:
        tpl = f.read().upper()
    used = {v: tpl.count(v) for _, v in want}
    return want, defs, used


def read_classify_56b(page, shoot=None):
    """56B：三级分类树（类别/类似群/商品）+ 汇总条 + 搜索高亮。"""
    page.goto(BASE + '/classify', wait_until='domcontentloaded')
    page.wait_for_function(
        "() => window.Alpine && document.querySelectorAll('.gcol').length === 3", timeout=20000)
    page.wait_for_function(
        "() => Object.keys((window.Alpine.$data(document.body).groupNames) || {}).length > 0",
        timeout=15000)
    page.wait_for_timeout(400)
    empty_sum = page.evaluate(
        "() => ((document.querySelector('#sumBar') || {}).innerText || '').replace(/\\s+/g, ' ').trim()")
    page.click('#colCat .cat-node[data-cat="29"] .cat-row')
    page.wait_for_function(
        "() => { const d = window.Alpine.$data(document.body);"
        " return d.activeCat === 29 && d.groupGoods[d.activeGroup]"
        " && d.groupGoods[d.activeGroup].length > 0; }", timeout=15000)
    page.wait_for_timeout(400)
    cols = page.evaluate("""() => ['#colCat', '#colGrp', '#colGood'].map(s => {
        const e = document.querySelector(s); const r = e.getBoundingClientRect();
        return {sel: s, w: +r.width.toFixed(1), h: +r.height.toFixed(1)};
    })""")
    base = page.evaluate("""() => {
        const d = window.Alpine.$data(document.body);
        return {cats: d.categories.length, groups: d.currentGroups.length,
                groupCodes: d.currentGroups.map(g => g.code),
                goods: document.querySelectorAll('#colGood .good-row').length,
                firstGroupName: d.groupName(d.currentGroups[0].code),
                overflow: {scrollW: document.documentElement.scrollWidth,
                           clientW: document.documentElement.clientWidth}};
    }""")
    if shoot:
        page.screenshot(path=SHOTS['classify_1280'])
    rows = page.locator('#colGood .good-row')
    for i in range(12):
        rows.nth(i).click()
    page.wait_for_timeout(400)
    sel12 = page.evaluate("""() => {
        const d = window.Alpine.$data(document.body);
        return {fee: d.fee, selected: d.selectedGoods.length,
                sum: document.querySelector('#sumBar').innerText.replace(/\\s+/g, ' ').trim()};
    }""")
    page.evaluate("() => window.scrollTo(0, 500)")
    page.wait_for_timeout(300)
    sticky = page.evaluate("""() => {
        const bar = document.querySelector('#sumBar'); const r = bar.getBoundingClientRect();
        const cs = getComputedStyle(bar);
        return {top: +r.top.toFixed(1), bottom: +r.bottom.toFixed(1),
                visible: cs.display !== 'none' && r.bottom > 0 && r.top < innerHeight,
                scrollY: window.scrollY};
    }""")
    if shoot:
        page.screenshot(path=SHOTS['classify_sum12'])
    page.evaluate("() => { window.scrollTo(0, 0); window.Alpine.$data(document.body).clearGoods(); }")
    page.fill('.gsearch input', '罐头')
    page.wait_for_timeout(1800)
    search = page.evaluate("""() => {
        const d = window.Alpine.$data(document.body);
        return {q: d.goodSearch, hits: d.searchHitCount,
                marks: document.querySelectorAll('#colGood mark.gs-mark').length,
                rows: document.querySelectorAll('#colGood .good-row').length,
                hitText: ((document.querySelector('.gsearch .hit') || {}).innerText || '').trim()};
    }""")
    return {'cols': cols, 'base': base, 'sel12': sel12, 'sticky': sticky, 'search': search,
            'empty_sum': empty_sum}


def read_classify_56b_mobile(page, shoot=None):
    """56B：375 下分步切换，三列不并排。"""
    page.goto(BASE + '/classify', wait_until='domcontentloaded')
    page.wait_for_function(
        "() => window.Alpine && document.querySelectorAll('.gcol').length === 3", timeout=20000)
    page.wait_for_timeout(400)

    def snap():
        return page.evaluate("""() => {
            const d = window.Alpine.$data(document.body);
            return {step: d.mobileStep,
                    vis: ['#colCat', '#colGrp', '#colGood'].map(
                        s => [s, getComputedStyle(document.querySelector(s)).display]),
                    overflow: {scrollW: document.documentElement.scrollWidth,
                               clientW: document.documentElement.clientWidth}};
        }""")

    s0 = snap()
    page.click('#colCat .cat-node[data-cat="29"] .cat-row')
    page.wait_for_timeout(900)
    s1 = snap()
    page.click('#colGrp .group-row')
    page.wait_for_timeout(700)
    s2 = snap()
    if shoot:
        page.screenshot(path=SHOTS['classify_m375'], full_page=True)
    return {'start': s0, 'after_cat': s1, 'after_group': s2}


def run_round(shoot=None):
    """跑一个完整轮次（1280 + 375），返回原始测量值。"""
    pageerrors = []
    console_errors = []
    res = {}
    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel=os.environ.get('TM_CHANNEL', 'chrome'),
            args=['--host-resolver-rules=MAP tianshengzhihe.com.cn 127.0.0.1'])

        # ── 1280 桌面 ──
        dc = browser.new_context(viewport={'width': 1280, 'height': 900},
                                 ignore_https_errors=True)
        dp = dc.new_page()
        collect_errors(dp, pageerrors, console_errors)
        login(dp)
        res['cal'] = read_calendar(dp)
        res['dash_desktop'] = count_dash(dp)
        res['subtitle'] = read_subtitle(dp)
        res['cat_cells'] = recent_category_cells(dp)
        res['dashstat_count'] = dp.evaluate("() => document.querySelectorAll('.dash-stat').length")
        res['spark_count'] = dp.evaluate("() => document.querySelectorAll('.ui-spark').length")
        res['subs_desktop'] = read_subs(dp)
        res['dash_api'] = dp.evaluate(
            """async () => {
                const r = await fetch('/trademark/api/dashboard');
                const j = await r.json();
                return {week_new_cases: j.week_new_cases,
                        week_new_draft_cases: j.week_new_draft_cases,
                        week_new_confirmed_cases: j.week_new_confirmed_cases};
            }""")
        res['badges'] = read_badges(dp)
        res['fee_card'] = read_fee_card(dp)
        res['fee_stat_count'] = dp.evaluate("() => document.querySelectorAll('.fee-stat').length")
        if shoot:
            dp.screenshot(path=SHOTS['d1280'], full_page=True)
            cal_card = dp.locator('.ui-card').filter(has_text='到期日历').first
            cal_card.screenshot(path=SHOTS['calendar'])
            # 截图会滚动 .wb-main，复位以免两轮菜单坐标不一致
            dp.evaluate("() => { const m = document.querySelector('.wb-main'); if (m) m.scrollTop = 0; window.scrollTo(0, 0); }")
            dp.wait_for_timeout(300)
        # 56A 徽标可点：键盘 Enter → alerts 视图 + 对应筛选
        dp.focus('#badge-renewal')
        dp.keyboard.press('Enter')
        dp.wait_for_timeout(500)
        res['alert_after_renewal'] = read_alert_state(dp)
        dp.evaluate("() => window.Alpine.$data(document.body).switchView('dashboard')")
        dp.wait_for_timeout(400)
        dp.click('#badge-grace')
        dp.wait_for_timeout(500)
        res['alert_after_grace'] = read_alert_state(dp)
        dp.evaluate("() => window.Alpine.$data(document.body).switchView('dashboard')")
        dp.wait_for_timeout(400)
        # 56A 费用台账金额可点筛选
        dp.evaluate("() => window.Alpine.$data(document.body).switchView('fees')")
        dp.wait_for_timeout(800)
        res['fee_base'] = read_fee_state(dp)
        dp.click('.fee-stat[data-fee-filter="pending"]')
        dp.wait_for_timeout(400)
        res['fee_pending'] = read_fee_state(dp)
        if shoot:
            dp.screenshot(path=SHOTS['fee_filter'], full_page=True)
            dp.evaluate("() => { const m = document.querySelector('.wb-main'); if (m) m.scrollTop = 0; window.scrollTo(0, 0); }")
            dp.wait_for_timeout(300)
        dp.click('.fee-stat[data-fee-filter="reviewed"]')
        dp.wait_for_timeout(400)
        res['fee_reviewed'] = read_fee_state(dp)
        dp.click('.fee-filter-clear')
        dp.wait_for_timeout(300)
        res['fee_cleared'] = read_fee_state(dp)
        res['fee_void'] = read_fee_void_row(dp)
        # 55A 案件列表：8 列宽度 + 「编辑 ⋯」下拉
        dp.evaluate("() => window.Alpine.$data(document.body).switchView('list')")
        dp.wait_for_function(
            "() => document.querySelectorAll('.case-more-btn').length > 0", timeout=15000)
        dp.wait_for_timeout(400)
        res['case_list'] = read_case_list(dp)
        res['case_menu_closed'] = read_case_menu(dp)
        dp.locator('.case-more-btn').first.click()
        dp.wait_for_timeout(350)
        res['case_menu'] = read_case_menu(dp)
        if shoot:
            dp.screenshot(path=SHOTS['case_d1280'])
        dp.keyboard.press('Escape')
        dp.wait_for_timeout(200)
        res['case_menu_after_esc'] = read_case_menu(dp)
        # 57A 五表列宽/溢出/操作列/省略号
        res['five_tables'] = read_five_tables(dp, shoot=shoot)
        # 56B 选品页三级树 + 汇总条 + 搜索高亮
        res['classify56b'] = read_classify_56b(dp, shoot=shoot)
        dc.close()

        # ── 375 移动 ──
        mc = browser.new_context(viewport={'width': 375, 'height': 667},
                                 ignore_https_errors=True)
        mp = mc.new_page()
        collect_errors(mp, pageerrors, console_errors)
        login(mp)
        res['dash_mobile'] = count_dash(mp)
        res['badges_mobile'] = read_badges(mp)
        res['subs_mobile'] = read_subs(mp)
        res['stat'] = stat_widths(mp)
        res['cards'] = recent_cards(mp)
        res['narrow'] = narrow_texts(mp)
        if shoot:
            mp.screenshot(path=SHOTS['m375'])
            mp.screenshot(path=SHOTS['m375full'], full_page=True)
        # 55A 375 卡片形态下的下拉
        mp.evaluate("() => window.Alpine.$data(document.body).switchView('list')")
        mp.wait_for_function(
            """() => { const c = document.querySelector('.case-card-list .case-card .cc-more');
                       return !!c && getComputedStyle(document.querySelector('.case-card-list')).display !== 'none'; }""",
            timeout=15000)
        mp.wait_for_timeout(400)
        res['case_card'] = read_case_card(mp)
        mp.locator('.case-card-list .case-card .cc-more').first.click()
        mp.wait_for_timeout(350)
        res['case_card_open'] = read_case_card(mp)
        if shoot:
            mp.locator('.case-card-list .case-card .cc-more-menu').first.evaluate(
                "el => el.scrollIntoView({block: 'center'})")
            mp.wait_for_timeout(300)
            mp.screenshot(path=SHOTS['case_m375'])
        mp.keyboard.press('Escape')
        mp.wait_for_timeout(200)
        res['case_card_after_esc'] = read_case_card(mp)
        mp.evaluate("() => { const m = document.querySelector('.wb-main'); if (m) m.scrollTop = 0; window.scrollTo(0, 0); }")
        mp.wait_for_timeout(200)
        # 57A 375：客户总览 + 费用台账 移动形态截图
        if shoot:
            mp.evaluate("() => window.Alpine.$data(document.body).switchView('customers')")
            mp.wait_for_timeout(1000)
            mp.screenshot(path=SHOTS['t57_cust_m'], full_page=True)
            mp.evaluate("() => window.Alpine.$data(document.body).switchView('fees')")
            mp.wait_for_timeout(1000)
            mp.screenshot(path=SHOTS['t57_fee_m'], full_page=True)
            mp.evaluate("() => { const m = document.querySelector('.wb-main'); if (m) m.scrollTop = 0; window.scrollTo(0, 0); }")
            mp.wait_for_timeout(200)
        # 切到 iframe 视图测几何
        mp.evaluate("() => window.Alpine.$data(document.body).switchView('users')")
        try:
            mp.wait_for_selector('.wb-iframe', state='visible', timeout=10000)
        except Exception:
            pass
        mp.wait_for_timeout(1200)
        res['geom'] = iframe_geom(mp)
        # 56B 375 分步切换
        res['classify56b_m'] = read_classify_56b_mobile(mp, shoot=shoot)
        mc.close()

        browser.close()
    return res, pageerrors, console_errors


def build_assertions(r, pageerrors, console_errors):
    a = []

    def add(i, name, expect, actual, ok):
        a.append({'id': i, 'name': name, 'expect': str(expect),
                  'actual': str(actual), 'pass': bool(ok)})

    # A1 pageerror
    add('A1', 'pageerror 总数', '0', len(pageerrors), len(pageerrors) == 0)
    # A2 console.error
    add('A2', 'console.error 总数', '0', len(console_errors), len(console_errors) == 0)
    # A3 日历 12 格
    cells = r.get('cal') or []
    vals = [c.split('|', 1)[1] for c in cells]
    months = [c.split('|', 1)[0] for c in cells]
    cal_ok = vals == CAL_EXPECT and months == CAL_MONTHS
    add('A3', '日历 12 格真值', '12格全匹配', '%d/12匹配 %s' % (sum(1 for x, y in zip(vals, CAL_EXPECT) if x == y),
                                                          '|'.join(vals)), cal_ok)
    # A4 「-」占位符
    dash = max(r.get('dash_desktop') or 0, r.get('dash_mobile') or 0)
    add('A4', '"-" 占位符数量', '0', dash, dash == 0)
    # A5 副标题
    sub = r.get('subtitle') or ''
    add('A5', '指标卡副标题', '含 最早 2027-05-20', sub if sub else '缺失',
        '最早 2027-05-20' in sub)
    # A6 统计条三个节点 width > height
    stat = r.get('stat') or []
    targets = [x for x in stat if x['text'].startswith(('监控中', '已失效', '已收'))]
    a6_ok = len(targets) >= 3 and all(x['w'] > x['h'] for x in targets)
    add('A6', '375 统计条节点 宽>高', '3节点均宽>高',
        ';'.join('%s w=%s h=%s' % (x['text'][:5], x['w'], x['h']) for x in targets), a6_ok)
    # A7 375 卡片高度
    cards = r.get('cards') or {}
    heights = cards.get('heights') or []
    a7_ok = (cards.get('cardsVisible') and not cards.get('tableVisible')
             and len(heights) > 0 and all(h <= 110 for h in heights))
    add('A7', '375 最近案件卡片', '卡片形态且每卡<=110',
        'visible=%s/table_hidden=%s/heights=%s' % (cards.get('cardsVisible'),
                                                   not cards.get('tableVisible'), heights), a7_ok)
    # A8 窄文字
    narrow = r.get('narrow') or []
    add('A8', '375 宽度<40px 文字节点', '0', len(narrow),
        len(narrow) == 0)
    # A9 dash-stat
    n9 = r.get('dashstat_count') or 0
    add('A9', '.dash-stat 数量', '11', n9, n9 == 11)
    # A10 iframe 几何
    g = r.get('geom') or {}
    a10_ok = (g and abs(g['top'] - 167.2) <= 1 and abs(g['bottom'] - 607) <= 1
              and abs(g['h'] - 439.8) <= 1)
    add('A10', '375 iframe 几何', 'top167.2±1/bottom607±1/h439.8±1',
        'top=%s bottom=%s h=%s gap=%s' % (g.get('top'), g.get('bottom'), g.get('h'),
                                          g.get('gapToTab')), bool(a10_ok))
    # A11 类别列
    cats = r.get('cat_cells') or []
    a11_ok = len(cats) > 0 and all(c != '-' for c in cats) and any(c for c in cats)
    add('A11', '最近案件类别列', "无'-'且至少一行真实值",
        'rows=%d dash=%d nonempty=%d' % (len(cats), sum(1 for c in cats if c == '-'),
                                         sum(1 for c in cats if c and c != '-')), a11_ok)
    # A14 六卡副标题 ≤22px（1280 + 375）
    subs_d = r.get('subs_desktop') or []
    subs_m = r.get('subs_mobile') or []
    d_h = [x.get('h') for x in subs_d]
    m_h = [x.get('h') for x in subs_m]
    a14_ok = (len(subs_d) == 6 and len(subs_m) == 6
              and all(h is not None and h <= 22 for h in d_h)
              and all(h is not None and h <= 22 for h in m_h))
    add('A14', '六卡副标题高度<=22', '6+6 全 <=22',
        '1280=%s 375=%s' % (d_h, m_h), a14_ok)
    # A15 副标题文本无 NaN/undefined/Infinity/+0%
    texts = [x.get('text') or '' for x in subs_d] + [x.get('text') or '' for x in subs_m]
    bad = [t for t in texts if any(k in t for k in ('NaN', 'undefined', 'Infinity', '+0%'))]
    add('A15', '副标题无异常值', '0 个含 NaN/undefined/Infinity/+0%',
        '%d 个: %s' % (len(bad), '|'.join(bad[:3])), len(bad) == 0)
    # A37 classify 未选类别分母兜底为 10
    empty_sum = ((r.get('classify56b') or {}).get('empty_sum') or '')
    add('A37', 'classify 未选类别分母为 10', '含「已选 0/10 项」',
        empty_sum[:50] or '缺失', '已选 0/10 项' in empty_sum)

    # ── 57A 五表（每表一行明细，四类断言全表合取）──
    ft = r.get('five_tables') or {}
    r39, r40, r41, r42 = [], [], [], []
    ok39 = ok40 = ok41 = ok42 = True
    for tid, name, want_op in FIVE_TABLES_EXPECT:
        d = ft.get(tid) or {}
        ex = bool(d.get('exists'))
        t39 = (ex and bool(d.get('tableW')) and d.get('wrapClientW') is not None
               and d['tableW'] <= d['wrapClientW']
               and (d.get('wrapScrollW') or 0) <= d['wrapClientW'])
        r39.append('%s %s<=%s 溢%s%s' % (name, d.get('tableW'), d.get('wrapClientW'),
                                         round((d.get('tableW') or 0) - (d.get('wrapClientW') or 0), 1),
                                         '' if ex else '(缺表)'))
        t40 = d.get('opThW') == want_op[1]
        r40.append('%s %s应%s%s' % (name, d.get('opThW'), want_op[1],
                                    '' if t40 else '✗'))
        mn = d.get('main') or {}
        mor = d.get('more') or {}
        mh = (d.get('menu') or {}).get('heights') or []
        t41 = (mn.get('w', 0) >= 44 and mn.get('h', 0) >= 44
               and mor.get('w') == 44 and mor.get('h') == 44 and bool(mh)
               and all(h >= 44 for h in mh))
        r41.append('%s 主%sx%s ⋯%sx%s/%d项%s' % (name, mn.get('w'), mn.get('h'),
                                                  mor.get('w'), mor.get('h'), len(mh),
                                                  '' if t41 else '✗'))
        dts = d.get('dateCols') or []
        t42 = bool(dts) and all((x.get('w') or 0) >= 90 for x in dts)
        r42.append('%s %s%s' % (name,
                                '/'.join('%s:%s' % (x['t'], x['w']) for x in dts) or '无日期列',
                                '' if t42 else '✗'))
        ok39 = ok39 and t39
        ok40 = ok40 and t40
        ok41 = ok41 and t41
        ok42 = ok42 and t42
    add('A39', '五表表宽<=容器(溢出0)', '五表全 tableW<=wrap 且 scrollW<=wrap',
        ' | '.join(r39), ok39)
    add('A40', '五表操作列匹配分档', '≥5→200 / 3-4→160 / 1-2→110 / 仅详情→80',
        ' | '.join(r40), ok40)
    add('A41', '五表操作按钮>=44', '主按钮+⋯+下拉项 min(宽,高)>=44',
        ' | '.join(r41), ok41)
    add('A42', '五表日期列>=90', '所有日期列 w>=90',
        ' | '.join(r42), ok42)

    # ── 57A-R2：A43 续展表列开关 ──
    def vis_cols(d):
        return [h for h in (d.get('headers') or []) if (h.get('w') or 0) > 0]
    mdef = ft.get('monitor') or {}
    mtog = ft.get('monitor_toggled') or {}
    mdef_vis = len(vis_cols(mdef))
    mtog_vis = len(vis_cols(mtog))
    mdef_ok = (mdef_vis == 9 and bool(mdef.get('tableW')) and mdef.get('wrapClientW') is not None
               and mdef['tableW'] <= mdef['wrapClientW']
               and (mdef.get('wrapScrollW') or 0) <= mdef['wrapClientW'])
    mtog_ok = (mtog_vis == 12 and mtog.get('wrapScrollW') is not None
               and mtog.get('wrapClientW') is not None
               and mtog['wrapScrollW'] > mtog['wrapClientW'])
    add('A43', '续展表列开关(默认9列+勾选12列横滚)',
        '默认9列溢出0 且 勾选后12列 scrollW>clientW',
        '默认列=%s 表宽=%s 容器=%s 溢=%s | 勾选列=%s scrollW=%s clientW=%s'
        % (mdef_vis, mdef.get('tableW'), mdef.get('wrapClientW'),
           round((mdef.get('tableW') or 0) - (mdef.get('wrapClientW') or 0), 1),
           mtog_vis, mtog.get('wrapScrollW'), mtog.get('wrapClientW')),
        mdef_ok and mtog_ok)

    # ── 57B：A44-A46 ──
    fc = r.get('fee_card') or {}
    card_text = (fc.get('card') or {}).get('text') or ''
    api = fc.get('api') or {}
    ra = api.get('reviewed_amount')
    rc = api.get('reviewed_count')
    ra_fmt = ('{:,}'.format(int(round(ra))) if ra is not None else None)
    a44_ok = (ra is not None and rc is not None and bool(card_text)
              and ra_fmt is not None and ra_fmt in card_text and str(rc) in card_text)
    add('A44', '首页费用卡=费用台账同源', '已核定金额/笔数与 fees/summary 逐位一致',
        'reviewed_amount=%s(%s) reviewed_count=%s | card=%s' % (ra, ra_fmt, rc, card_text[:80]), a44_ok)

    nf = scan_number_fallbacks()
    a45_ok = len(nf['bad']) == 0
    add('A45', 'index.html数字兜底=0', '非0非布局 ||数字 = 0',
        '兜底总数=%s bad=%s' % (len(nf['matches']), nf['bad']), a45_ok)

    fv = r.get('fee_void') or {}
    a46_ok = (fv.get('exists') is True and fv.get('hasVoidTag') is True and fv.get('hasWuzhu') is True)
    add('A46', '费用台账作废行标识', '含已作废标签 + （无主费用）',
        'exists=%s hasVoidTag=%s hasWuzhu=%s text=%s' % (fv.get('exists'), fv.get('hasVoidTag'), fv.get('hasWuzhu'), (fv.get('text') or '')[:60]), a46_ok)
    return a


def _raw_cookie(username, password):
    """requests 的 cookie 处理会破坏本系统的转义 token，直接回放原始 Set-Cookie 头"""
    r = requests.post(PUBLIC + '/login', json={'username': username, 'password': password},
                      timeout=20)
    return r.headers.get('set-cookie', '').split(';')[0]


def _api(cookie, method, path, **kw):
    kw.setdefault('timeout', 30)
    return requests.request(method, PUBLIC + path, headers={'Cookie': cookie}, **kw)


def _ssh(cmd, timeout=60):
    return subprocess.run(['ssh', '-o', 'ConnectTimeout=10', SSH_HOST, cmd],
                          capture_output=True, text=True, timeout=timeout)


def run_digest_test():
    """57B A47：在服务器跑 daily_digest --test，确认走 dry-run 分支未发群。"""
    r = _ssh('cd %s && /usr/bin/python3 scripts/daily_digest.py --test 2>&1' % SERVER_DIR, timeout=90)
    out = (r.stdout or '') + (r.stderr or '')
    sent = ('消息发送成功' in out) or ('消息发送失败' in out and '重试' in out and 'webhook=' in out)
    dry_run = ('不发送消息' in out) or ('DRY-RUN' in out)
    return {'sent': sent, 'dry_run': dry_run, 'tail': out[-600:]}


def run_order_checks():
    """A31-A34：orders 表结构 / 双写 / 接单 / 推送日志脱敏。自建一条自检订单，结束后清理。"""
    out = []
    db = SERVER_DIR + '/trademark.db'
    order_id = None
    case_id = None

    # A31 orders 表结构
    req_fields = ['id', 'order_no', 'customer_id', 'case_id', 'case_type', 'subject',
                  'categories', 'remark', 'source', 'status', 'assignee', 'seen_at',
                  'accepted_at', 'created_at', 'updated_at']
    try:
        q = _ssh("sqlite3 %s \"PRAGMA table_info(orders);\"" % db)
        names = [line.split('|')[1] for line in q.stdout.splitlines() if '|' in line]
        missing = [f for f in req_fields if f not in names]
        a31_ok = len(names) > 0 and not missing
        a31_actual = 'cols=%d 缺失=%s' % (len(names), ','.join(missing) or '无')
    except Exception as e:
        a31_ok, a31_actual = False, 'SSH_FAIL: %s' % str(e)[:80]
    out.append({'id': 'A31', 'name': 'orders 表字段齐全',
                'expect': '含 %d 个约定字段' % len(req_fields),
                'actual': a31_actual, 'pass': a31_ok})

    # A35 orders 新增字段
    new_fields = ['alerted_at', 'sla_alerted_at', 'reassigned_at']
    try:
        q = _ssh("sqlite3 %s \"PRAGMA table_info(orders);\"" % db)
        names = [line.split('|')[1] for line in q.stdout.splitlines() if '|' in line]
        missing = [f for f in new_fields if f not in names]
        a35_ok = not missing
        a35_actual = 'cols=%d 缺失=%s' % (len(names), ','.join(missing) or '无')
    except Exception as e:
        a35_ok, a35_actual = False, 'SSH_FAIL: %s' % str(e)[:80]
    out.append({'id': 'A35', 'name': 'orders 新增字段齐全',
                'expect': '含 alerted_at/sla_alerted_at/reassigned_at',
                'actual': a35_actual, 'pass': a35_ok})

    try:
        cookie = _raw_cookie(USER, PWD)
        # A38 费用台账恢复目标值（在自检建单之前读，避免自检费用干扰）
        try:
            fs = _api(cookie, 'GET', '/api/fees/summary').json()
            fees = fs.get('fees') or []
            n_pending = sum(1 for f in fees if f.get('caliber') == '待核定')
            n_reviewed = sum(1 for f in fees if f.get('caliber') == '已核定')
            a38_ok = (round(fs.get('pending_review_amount') or 0, 2) == 8100.0
                      and round(fs.get('reviewed_amount') or 0, 2) == 28700.0
                      and n_pending == 9 and n_reviewed == 16)
            a38_actual = '待核定 %.0f/%d笔 已核定 %.0f/%d笔 合计 %.0f' % (
                fs.get('pending_review_amount') or 0, n_pending,
                fs.get('reviewed_amount') or 0, n_reviewed,
                fs.get('total_amount') or 0)
        except Exception as e:
            a38_ok, a38_actual = False, 'EXC: %s' % str(e)[:80]
        out.append({'id': 'A38', 'name': '费用台账恢复 8100/28700',
                    'expect': '待核定8100/9笔 已核定28700/16笔',
                    'actual': a38_actual, 'pass': a38_ok})

        cases_before = len(_api(cookie, 'GET', '/api/cases').json())
        orders_before = len((_api(cookie, 'GET', '/api/orders').json().get('orders') or []))

        buf = io.BytesIO()
        Image.new('RGB', (500, 500), 'white').save(buf, 'PNG')
        buf.seek(0)
        up = _api(cookie, 'POST', '/api/classify/upload-image',
                  files={'file': ('a32_selfcheck.png', buf, 'image/png')}).json()
        payload = {
            'trademark_name': '56C1自检商标',
            'mark_type': '文字',
            'trademark_desc': '56C1 自检临时订单',
            'package': '普通',
            'fee_total': 800,
            'image': up.get('url'),
            'categories': [{'category': '29', 'goods': [
                {'code': '290002', 'name': '食用海藻提取物', 'similar_group': '2902'}]}],
        }
        d = _api(cookie, 'POST', '/api/portal/demand', json=payload).json()
        case_id = d.get('id')
        cases_after = len(_api(cookie, 'GET', '/api/cases').json())
        orders_list = _api(cookie, 'GET', '/api/orders').json().get('orders') or []
        orders_after = len(orders_list)
        new_order = next((o for o in orders_list if o.get('case_id') == case_id), None)
        order_id = (new_order or {}).get('id')
        a32_ok = (bool(d.get('ok')) and bool(case_id) and bool(new_order)
                  and cases_after == cases_before + 1 and orders_after == orders_before + 1)
        out.append({'id': 'A32', 'name': '客户下单双写 cases+1/orders+1',
                    'expect': 'cases+1 且 orders+1 且 orders.case_id=新案',
                    'actual': 'cases %s→%s orders %s→%s 新案=%s order=%s'
                              % (cases_before, cases_after, orders_before, orders_after,
                                 case_id, order_id), 'pass': a32_ok})

        # A34 干跑（此时存在 pending 自检订单）→ 日志脱敏
        try:
            q = _ssh('cd %s && python3 scripts/order_alert.py --dry-run --hours -1 >/dev/null 2>&1; '
                     'tail -n 80 /var/log/trademark-order-alert.log' % SERVER_DIR)
            log = q.stdout
            name_hits = re.findall(r'[一-龥]{2,}(?:有限公司|有限责任公司|事务所|集团)', log)
            key_hits = re.findall(r'key=[0-9a-fA-F-]{20,}', log)
            a34_ok = ('OVERDUE' in log) and not name_hits and not key_hits
            out.append({'id': 'A34', 'name': '干跑日志不含客户名称',
                        'expect': '日志有 OVERDUE 行且无公司名/明文key',
                        'actual': '行数=%d 公司名命中=%d 明文key命中=%d'
                                  % (len(log.splitlines()), len(name_hits), len(key_hits)),
                        'pass': a34_ok})
        except Exception as e:
            out.append({'id': 'A34', 'name': '干跑日志不含客户名称',
                        'expect': '日志有 OVERDUE 行且无公司名/明文key',
                        'actual': 'SSH_FAIL: %s' % str(e)[:80], 'pass': False})

        # A33 接单
        if order_id:
            acc = _api(cookie, 'POST', '/api/orders/%s/accept' % order_id)
            o = (acc.json() or {}).get('order') or {}
            a33_ok = (acc.status_code == 200 and o.get('status') == 'accepted'
                      and bool(o.get('assignee')))
            a33_actual = 'status=%s assignee=%s accepted_at=%s' % (
                o.get('status'), o.get('assignee'), o.get('accepted_at'))
        else:
            a33_ok, a33_actual = False, '无自检订单可接单'
        out.append({'id': 'A33', 'name': '接单后 accepted 且处理人非空',
                    'expect': 'status=accepted 且 assignee 非空',
                    'actual': a33_actual, 'pass': a33_ok})

        # A36 提醒去重：临时订单连续跑两次，第二次必须 0 单
        test_no = 'BY-DDTEST56C2'
        try:
            _ssh("sqlite3 %s \"DELETE FROM orders WHERE order_no='%s';\"" % (db, test_no))
            _ssh("sqlite3 %s \"INSERT INTO orders (order_no, customer_id, case_id, case_type, "
                 "subject, categories, remark, source, status, created_at, updated_at) VALUES "
                 "('%s', NULL, NULL, 'new', '56C2自检', '29', '', 'self', 'pending', "
                 "datetime('now','-3 hours'), datetime('now'));\"" % (db, test_no))
            qid = _ssh("sqlite3 %s \"SELECT id FROM orders WHERE order_no='%s';\"" % (db, test_no))
            tid = (qid.stdout or '').strip()
            run1 = _ssh('cd %s && python3 scripts/order_alert.py --order-id %s' % (SERVER_DIR, tid),
                        timeout=90)
            run2 = _ssh('cd %s && python3 scripts/order_alert.py --order-id %s' % (SERVER_DIR, tid),
                        timeout=90)
            first = ((run1.stdout or '').strip().splitlines() or [''])[0]
            second = ((run2.stdout or '').strip().splitlines() or [''])[0]
            a36_ok = bool(tid) and first.startswith('1 单待提醒') and second.startswith('0 单待提醒')
            a36_actual = '首次=%s 第二次=%s' % (first[:30], second[:30])
        except Exception as e:
            a36_ok, a36_actual = False, 'EXC: %s' % str(e)[:80]
        finally:
            _ssh("sqlite3 %s \"DELETE FROM orders WHERE order_no='%s';\"" % (db, test_no))
        out.append({'id': 'A36', 'name': '连续两次提醒第二次 0 单',
                    'expect': '首次「1 单待提醒」 第二次「0 单待提醒」',
                    'actual': a36_actual, 'pass': a36_ok})
    except Exception as e:
        for i, n in (('A32', '客户下单双写 cases+1/orders+1'),
                     ('A33', '接单后 accepted 且处理人非空'),
                     ('A34', '干跑日志不含客户名称'),
                     ('A36', '连续两次提醒第二次 0 单')):
            if not any(x['id'] == i for x in out):
                out.append({'id': i, 'name': n, 'expect': '-',
                            'actual': 'EXC: %s' % str(e)[:80], 'pass': False})
    finally:
        # 清理自检数据（订单/费用/商品/类别/状态日志/案件）
        if case_id:
            # fees.case_id 有 ON DELETE SET NULL，先记 id 再删案件，否则费用会变无主残留
            fee_ids = ''
            try:
                fee_ids = (_ssh("sqlite3 %s \"SELECT GROUP_CONCAT(id) FROM fees WHERE case_id=%s;\"" % (db, case_id)).stdout or '').strip()
            except Exception:
                pass
            try:
                _api(_raw_cookie(USER, PWD), 'DELETE', '/api/case/%s' % case_id)
            except Exception:
                pass
            fee_orphan = "DELETE FROM fees WHERE id IN (%s); " % fee_ids if fee_ids else ''
            audit_clean = ("DELETE FROM audit_log WHERE (target_type='case' AND target_id=%s) "
                           "OR (target_type='order' AND target_id=%s) "
                           "OR (target_type='file' AND details LIKE 'filename=a32_selfcheck.png%%'); "
                           % (case_id, order_id if order_id is not None else -1))
            _ssh("sqlite3 %s \"DELETE FROM orders WHERE case_id=%s; DELETE FROM fees WHERE case_id=%s; "
                 "%sDELETE FROM case_items WHERE case_id=%s; DELETE FROM case_categories WHERE case_id=%s; "
                 "DELETE FROM case_status_log WHERE case_id=%s; DELETE FROM cases WHERE id=%s; %s\""
                 % (db, case_id, case_id, fee_orphan, case_id, case_id, case_id, case_id, audit_clean))
        _ssh("sqlite3 %s \"DELETE FROM orders WHERE order_no='BY-DDTEST56C2';\"" % db)
    return out


def main():
    print('=== selfcheck 指令-57A ===')
    print('BASE:', BASE)

    r1, e1, ce1 = run_round(shoot=True)
    r2, e2, ce2 = run_round(shoot=None)

    asserts = build_assertions(r1, e1, ce1)
    # A31-A34 订单表/双写/接单/推送脱敏
    asserts.extend(run_order_checks())
    # A47 daily_digest --test 未发群
    a47 = run_digest_test()
    asserts.append({'id': 'A47', 'name': 'daily_digest --test 未发群',
                    'expect': 'sends=0 且 dry-run 分支',
                    'actual': 'sent=%s dry_run=%s tail=%s' % (a47['sent'], a47['dry_run'], a47['tail'][-120:]),
                    'pass': (not a47['sent']) and a47['dry_run']})
    # A12 两轮一致性
    stable_keys = ['cal', 'dash_desktop', 'dash_mobile', 'subtitle', 'cat_cells',
                   'dashstat_count', 'spark_count', 'subs_desktop', 'subs_mobile',
                   'dash_api', 'stat', 'cards', 'narrow', 'geom',
                   'case_list', 'case_menu', 'case_card', 'case_card_open',
                   'badges', 'badges_mobile', 'alert_after_renewal', 'alert_after_grace',
                   'fee_base', 'fee_pending', 'fee_reviewed', 'fee_cleared',
                   'classify56b', 'classify56b_m', 'five_tables']
    same = all(json.dumps(r1.get(k), sort_keys=True) == json.dumps(r2.get(k), sort_keys=True)
               for k in stable_keys)
    same = same and e1 == e2 and ce1 == ce2
    asserts.append({'id': 'A12', 'name': '两轮结果一致', 'expect': 'round1==round2',
                    'actual': '一致' if same else '不一致', 'pass': same})

    # A13 sparkline 物理删除
    n13 = r1.get('spark_count')
    asserts.append({'id': 'A13', 'name': '页面中 .ui-spark 数量', 'expect': '0',
                    'actual': str(n13), 'pass': n13 == 0})

    # A16 快照表当日行数 == 1（走 SSH 只读查询，日期取服务器本地）
    sql = "SELECT COUNT(*) FROM case_daily_snapshot WHERE snap_date=date('now','localtime')"
    try:
        q = subprocess.run(
            ['ssh', '-o', 'ConnectTimeout=10', SSH_HOST,
             "sqlite3 %s/trademark.db \"%s\"" % (SERVER_DIR, sql)],
            capture_output=True, text=True, timeout=40)
        actual16 = (q.stdout.strip() or q.stderr.strip()[:80] or 'EMPTY')
    except Exception as e:
        actual16 = 'SSH_FAIL: %s' % str(e)[:80]
    asserts.append({'id': 'A16', 'name': 'case_daily_snapshot 当日行数', 'expect': '1',
                    'actual': actual16, 'pass': actual16 == '1'})

    # A17 本周新增按状态拆分无重叠
    api = r1.get('dash_api') or {}
    wd = api.get('week_new_draft_cases')
    wc = api.get('week_new_confirmed_cases')
    wt = api.get('week_new_cases')
    a17_ok = wd is not None and wc is not None and wt is not None and (wd + wc == wt)
    asserts.append({'id': 'A17', 'name': 'draft+confirmed==week_new',
                    'expect': 'draft+confirmed == week_new',
                    'actual': 'draft=%s confirmed=%s total=%s 和=%s'
                              % (wd, wc, wt, (wd or 0) + (wc or 0)), 'pass': a17_ok})

    # A18 已确认卡副标题逐字比对
    confirm_sub = ''
    for s in (r1.get('subs_desktop') or []):
        if s.get('label') == '已确认':
            confirm_sub = s.get('text') or ''
            break
    expect18 = '本周新增 %s 件' % wc
    asserts.append({'id': 'A18', 'name': '已确认卡副标题', 'expect': expect18,
                    'actual': confirm_sub, 'pass': confirm_sub == expect18})

    # ── 55A ──
    cl = r1.get('case_list') or {}
    hs = cl.get('headers') or []
    op_w = hs[-1]['w'] if hs else None
    asserts.append({'id': 'A19', 'name': '案件列表操作列宽', 'expect': '200',
                    'actual': str(op_w), 'pass': op_w == 200})
    a20_ok = (bool(cl.get('tableW')) and cl.get('wrapClientW') is not None
              and cl['tableW'] <= cl['wrapClientW']
              and (cl.get('wrapScrollW') or 0) <= cl['wrapClientW'])
    asserts.append({'id': 'A20', 'name': '案件列表表宽<=容器',
                    'expect': 'tableW<=wrapClientW 且无横向溢出',
                    'actual': 'tableW=%s wrap=%s scrollW=%s overflowX=%s docScrollW=%s'
                              % (cl.get('tableW'), cl.get('wrapClientW'), cl.get('wrapScrollW'),
                                 cl.get('overflowX'), cl.get('docScrollW')),
                    'pass': a20_ok})
    cm = r1.get('case_menu') or {}
    a21_ok = cm.get('visible') is True and cm.get('count') == 5
    asserts.append({'id': 'A21', 'name': '下拉菜单项数', 'expect': '5 且可见',
                    'actual': 'count=%s texts=%s'
                              % (cm.get('count'), '|'.join(cm.get('texts') or [])),
                    'pass': a21_ok})
    btn = cl.get('btn') or {}
    mh = cm.get('heights') or []
    a22_ok = (btn.get('w') == 44 and btn.get('h') == 44
              and len(mh) == 5 and all(h >= 44 for h in mh))
    asserts.append({'id': 'A22', 'name': '⋯按钮44×44 + 项高>=44',
                    'expect': 'btn 44×44 / 5 项均 >=44',
                    'actual': 'btn=%sx%s heights=%s' % (btn.get('w'), btn.get('h'), mh),
                    'pass': a22_ok})

    # ── 56A ──
    # A23 两个徽标高>=44、pointer、tabindex=0（1280 + 375）
    def badge_ok(rows):
        m = {x.get('id'): x for x in (rows or [])}
        a = m.get('badge-renewal') or {}
        b = m.get('badge-grace') or {}
        ok = (a.get('h', 0) >= 44 and b.get('h', 0) >= 44
              and a.get('cursor') == 'pointer' and b.get('cursor') == 'pointer'
              and a.get('tabindex') == '0' and b.get('tabindex') == '0')
        return ok, a, b

    ok_d, ad, bd = badge_ok(r1.get('badges'))
    ok_m, am, bm = badge_ok(r1.get('badges_mobile'))
    asserts.append({'id': 'A23', 'name': '徽标高>=44 且可点',
                    'expect': '两徽标 h>=44/pointer/tabindex=0（1280+375）',
                    'actual': '1280 renewal h=%s grace h=%s | 375 renewal h=%s grace h=%s'
                              % (ad.get('h'), bd.get('h'), am.get('h'), bm.get('h')),
                    'pass': ok_d and ok_m})
    # A24 点击徽标 → activeView=alerts + 对应筛选
    ar = r1.get('alert_after_renewal') or {}
    ag = r1.get('alert_after_grace') or {}
    a24_ok = (ar.get('view') == 'alerts' and ar.get('filter') == 'renewal'
              and ag.get('view') == 'alerts' and ag.get('filter') == 'grace')
    asserts.append({'id': 'A24', 'name': '徽标跳转 alerts',
                    'expect': "view=alerts + filter=renewal/grace",
                    'actual': '续展期内=%s/%s 宽展期=%s/%s'
                              % (ar.get('view'), ar.get('filter'), ag.get('view'), ag.get('filter')),
                    'pass': a24_ok})
    # A25 待核定筛选 9 笔 ¥8,100
    fp = r1.get('fee_pending') or {}
    a25_ok = (fp.get('filter') == 'pending' and fp.get('rows') == 9
              and fp.get('amount') == 8100 and fp.get('infoVisible') is True)
    asserts.append({'id': 'A25', 'name': '待核定筛选 9 笔', 'expect': 'rows=9 amount=8100 且提示条可见',
                    'actual': 'rows=%s amount=%s visible=%s text=%s'
                              % (fp.get('rows'), fp.get('amount'), fp.get('infoVisible'),
                                 fp.get('infoText')),
                    'pass': a25_ok})
    # A26 硬编码蓝只出现在主按钮/选中/焦点态
    bhits, bbad = scan_blue_usage()
    asserts.append({'id': 'A26', 'name': '硬编码蓝仅主按钮/选中态',
                    'expect': '不在白名单的蓝色行 = 0',
                    'actual': 'hits=%d bad=%d %s' % (len(bhits), len(bbad),
                                                    '||'.join(bbad[:3])),
                    'pass': len(bbad) == 0})
    # A27 状态五色定义一致且各至少出现 1 次
    swant, sdefs, sused = read_state_colors()
    a27_ok = all(sdefs.get(k) == v for k, v in swant) and all(c >= 1 for c in sused.values())
    asserts.append({'id': 'A27', 'name': '状态五色定义/使用', 'expect': '5 色定义一致且各>=1次',
                    'actual': ';'.join('%s=%s(%s次)' % (k, sdefs.get(k), sused.get(v))
                                       for k, v in swant),
                    'pass': a27_ok})

    # ── 56B ──
    c56 = r1.get('classify56b') or {}
    # A28 三列均存在且宽>0
    cols56 = c56.get('cols') or []
    a28_ok = (len(cols56) == 3 and all((c.get('w') or 0) > 0 for c in cols56))
    b56 = c56.get('base') or {}
    asserts.append({'id': 'A28', 'name': '选品页三列宽>0', 'expect': '3 列均 w>0 且无横向溢出',
                    'actual': 'cols=%s cats=%s groups=%s goods=%s scrollW=%s clientW=%s'
                              % ('/'.join('%s:%sx%s' % (x['sel'], x['w'], x['h']) for x in cols56),
                                 b56.get('cats'), b56.get('groups'), b56.get('goods'),
                                 (b56.get('overflow') or {}).get('scrollW'),
                                 (b56.get('overflow') or {}).get('clientW')),
                    'pass': a28_ok})
    # A29 汇总条滚动 500px 后仍可见
    st56 = c56.get('sticky') or {}
    a29_ok = (st56.get('visible') is True and st56.get('top') is not None
              and st56.get('top') >= 0 and (st56.get('scrollY') or 0) >= 500)
    asserts.append({'id': 'A29', 'name': '汇总条滚动后仍可见', 'expect': 'scrollY>=500 时 visible=True top>=0',
                    'actual': 'top=%s bottom=%s visible=%s scrollY=%s'
                              % (st56.get('top'), st56.get('bottom'), st56.get('visible'),
                                 st56.get('scrollY')),
                    'pass': a29_ok})
    # A30 选 12 项：合计 == 10 项内价格 + 2×80
    f56 = (c56.get('sel12') or {}).get('fee') or {}
    need30 = (f56.get('base') or 0) + (f56.get('extraCount') or 0) * (f56.get('extraPrice') or 0)
    a30_ok = (f56.get('itemCount') == 12 and f56.get('extraCount') == 2
              and f56.get('total') == need30 and f56.get('total') == 960)
    asserts.append({'id': 'A30', 'name': '选12项合计 == 10项价+2×80',
                    'expect': 'itemCount=12 extraCount=2 total=960',
                    'actual': 'itemCount=%s extraCount=%s base=%s extra=%s total=%s 应=%s'
                              % (f56.get('itemCount'), f56.get('extraCount'), f56.get('base'),
                                 f56.get('extra'), f56.get('total'), need30),
                    'pass': a30_ok})

    fail_count = sum(1 for x in asserts if not x['pass'])
    for x in asserts:
        print('[%s] %-28s expect=%-30s actual=%-60s %s'
              % (x['id'], x['name'], x['expect'], x['actual'][:60],
                 'PASS' if x['pass'] else 'FAIL'))
    if e1 or e2:
        print('--- pageerrors (round1) ---')
        for msg in e1:
            print('  ', msg)
    if ce1 or ce2:
        print('--- console.error (round1) ---')
        for msg in ce1[:10]:
            print('  ', msg[:200])

    # 截图清单（真实落盘）
    shots = []
    for name, path in SHOTS.items():
        exists = os.path.exists(path)
        shots.append({'name': name, 'path': path,
                      'bytes': os.path.getsize(path) if exists else 0,
                      'exists': exists})
        print('SHOT %-9s exists=%s bytes=%s %s' % (name, exists,
                                                   shots[-1]['bytes'], path))

    result = {
        'round': '指令-57B',
        'ts': datetime.now().astimezone().isoformat(timespec='seconds'),
        'files_local': local_md5s(),
        'files_server': server_md5s(),
        'assertions': asserts,
        'fail_count': fail_count,
        'screenshots': shots,
    }

    local_json = os.path.join(TMP, '_selfcheck.json')
    with open(local_json, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print('JSON 本地:', local_json)

    # 上传服务器 + 公网验证
    try:
        up = subprocess.run(['scp', '-o', 'ConnectTimeout=10', local_json,
                             '%s:%s/static/_selfcheck.json' % (SSH_HOST, SERVER_DIR)],
                            capture_output=True, text=True, timeout=60)
        print('UPLOAD:', 'OK' if up.returncode == 0 else ('FAIL ' + up.stderr[:200]))
    except Exception as e:
        print('UPLOAD: FAIL', str(e)[:200])
    try:
        resp = requests.get(PUBLIC + '/static/_selfcheck.json', timeout=15)
        print('PUBLIC GET:', resp.status_code,
              resp.headers.get('Content-Type'))
    except Exception as e:
        print('PUBLIC GET: FAIL', str(e)[:200])

    print('RESULT: %d assertions, %d failed' % (len(asserts), fail_count))
    return fail_count


if __name__ == '__main__':
    sys.exit(main())
