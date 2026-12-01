# -*- coding: utf-8 -*-
"""权限矩阵护栏。

红线：不构造登录态。因此：
- 未登录 admin 路由 → 动态实测 302/401/403
- 未登录公开路由 → 动态实测 200
- client 访问 admin 路由 → 无法造登录态，改为**静态断言**每个 admin 路由都被
  admin 门禁装饰器（role_required('admin')/admin_required/api_admin_required）覆盖，
  结构上保证非管理员（含 client）只能拿到 302/403。
"""
import urllib.error
import urllib.request

from gen_permission_matrix import parse_routes

APP_PY = "/opt/trademark-web/app.py"


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def _get(url):
    op = urllib.request.build_opener(_NoRedirect())
    try:
        r = op.open(url, timeout=15)
        return r.getcode()
    except urllib.error.HTTPError as e:
        return e.code


def _routes():
    with open(APP_PY, encoding="utf-8") as f:
        return parse_routes(f.read())


# ─── 静态：门禁覆盖 ───────────────────────────────────
def test_admin_routes_all_gated_static():
    rows = _routes()
    assert rows, "未解析到路由"
    bad = [r["route"] for r in rows if r["role"] == "admin" and r["public"]]
    assert not bad, "admin 路由却被判公开：%s" % bad
    # 每个 admin 路由都必须挂着门禁装饰器
    ungated = [r["route"] for r in rows
               if r["role"] == "admin" and r["decorators"] == "—"]
    assert not ungated, "admin 路由无门禁装饰器：%s" % ungated


def test_known_sensitive_routes_are_admin():
    rows = _routes()
    by_route = {}
    for r in rows:
        by_route.setdefault(r["route"], []).append(r)
    expected_admin = [
        "/trademark/",
        "/trademark/admin/users",
        "/trademark/api/customers",
        "/trademark/customer/<int:customer_id>",
    ]
    for path in expected_admin:
        assert path in by_route, "矩阵缺路由 %s" % path
        roles = [r["role"] for r in by_route[path]]
        assert "admin" in roles, "%s 角色=%s 非 admin" % (path, roles)


# ─── 动态：未登录访问 ─────────────────────────────────
def test_unauth_admin_pages_redirect(test_server):
    for path in ["/", "/admin/users", "/orders", "/customer/4"]:
        code = _get(test_server + path)
        assert code == 302, "未登录 %s → %s（应 302）" % (path, code)


def test_unauth_admin_apis_blocked(test_server):
    for path in ["/api/customers", "/api/customer/4", "/api/fees/summary"]:
        code = _get(test_server + path)
        assert code in (401, 403), "未登录 %s → %s（应 401/403）" % (path, code)


def test_unauth_public_routes_open(test_server):
    for path in ["/login", "/register", "/api/pricing"]:
        code = _get(test_server + path)
        assert code == 200, "公开 %s → %s（应 200）" % (path, code)
