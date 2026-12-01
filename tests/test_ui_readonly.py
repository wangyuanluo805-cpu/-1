# -*- coding: utf-8 -*-
"""UI 只读冒烟（不登录、不填密码、不构造登录态）。

- 未登录 GET /trademark/            → 302（跳登录）
- 登录页 /trademark/login           → 200 且含用户名/密码输入框
- 未登录 GET /trademark/customer/4  → 302
- 未登录 GET /trademark/portal      → 302

HTTP 302 用无重定向 opener 判；输入框用 Playwright 真实渲染判。全部打测试副本服务器。
"""
import urllib.error
import urllib.request


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def _get_noredir(url):
    op = urllib.request.build_opener(_NoRedirect())
    try:
        r = op.open(url, timeout=15)
        return r.getcode(), r.headers.get("Location", "")
    except urllib.error.HTTPError as e:
        return e.code, e.headers.get("Location", "")


def test_unauth_index_302(test_server):
    code, loc = _get_noredir(test_server + "/")
    assert code == 302 and "/login" in loc, "index 未登录 code=%s loc=%r" % (code, loc)


def test_unauth_customer4_302(test_server):
    code, loc = _get_noredir(test_server + "/customer/4")
    assert code == 302, "customer/4 未登录 code=%s loc=%r" % (code, loc)


def test_unauth_portal_302(test_server):
    code, loc = _get_noredir(test_server + "/portal")
    assert code == 302, "portal 未登录 code=%s loc=%r" % (code, loc)


def test_login_page_has_inputs(test_server):
    # 登录页 200
    code, _ = _get_noredir(test_server + "/login")
    assert code == 200, "登录页 code=%s" % code
    # 真实渲染查输入框
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        resp = page.goto(test_server + "/login", wait_until="domcontentloaded")
        assert resp is not None and resp.status == 200, "登录页渲染 status=%s" % (resp and resp.status)
        pw = page.query_selector('input[type="password"]')
        un = page.query_selector('input[type="text"]')
        assert pw is not None, "登录页缺密码输入框"
        assert un is not None, "登录页缺用户名输入框"
        browser.close()
