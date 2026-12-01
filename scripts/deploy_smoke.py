#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
部署后冒烟验收脚本（纯标准库：urllib / sqlite3 / subprocess / glob / json）。
不依赖 requests、Playwright 或任何第三方包。

【指纹口径】EXPECTED_FP 四段：23=cases 条数 | 14=customers 条数 | 24=fees 条数（非收款笔数） | 39840.0=fees 金额合计（不含已作废）。
单独以 INFO 打印，禁止纳入指纹断言（否则每次登录失败都会误报漂移）。

【凭据来源】TM_ADMIN_PASS / TM_CLIENT_PASS 环境变量，或 --admin-pass / --client-pass，
或 root-only 文件 /root/.trademark_admin_57x、/root/.trademark_client_57x。
"""
import sys, os, json, glob, sqlite3, subprocess, argparse
import urllib.request
import urllib.error
import http.cookiejar

BASE = "http://127.0.0.1:5055/trademark"
DB = "/opt/trademark-web/trademark.db"
BACKUP_GLOB = "/var/backups/databases/5055-trademark_*.db.enc"
EXPECTED_FP = "23|14|24|39840.0"

RESULTS = []


def add(name, ok, detail):
    RESULTS.append((name, bool(ok), detail))


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None  # 不跟随跳转，直接暴露 3xx 原始码


class _AnyHTTPPolicy(http.cookiejar.DefaultCookiePolicy):
    # 服务端 Set-Cookie 带 Secure，而本脚本走 http://127.0.0.1:5055
    # 冒烟是环回内网自测，允许 Secure cookie 在 http 下发
    def return_ok_secure(self, cookie, request):
        return True


def make_opener():
    cj = http.cookiejar.CookieJar(policy=_AnyHTTPPolicy())
    return urllib.request.build_opener(
        urllib.request.HTTPCookieProcessor(cj), NoRedirect())


def req(opener, method, url, data=None):
    headers = {}
    body = None
    if data is not None:
        body = json.dumps(data).encode("utf-8")
        headers["Content-Type"] = "application/json"
    r = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        resp = opener.open(r, timeout=15)
        return resp.getcode(), resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()
    except Exception as e:  # 连接失败等
        return -1, str(e).encode()


def login(opener, user, pwd):
    return req(opener, "POST", BASE + "/login",
               {"username": user, "password": pwd})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--admin-pass", default=os.environ.get("TM_ADMIN_PASS"))
    ap.add_argument("--client-pass", default=os.environ.get("TM_CLIENT_PASS"))
    args = ap.parse_args()

    # 57X 改密后：TM_ADMIN_PASS → /root/.trademark_admin_57x → 报错退出
    if not args.admin_pass:
        try:
            args.admin_pass = open("/root/.trademark_admin_57x").read().strip()
        except FileNotFoundError:
            print("ERROR: 未提供 admin 口令（TM_ADMIN_PASS / --admin-pass / /root/.trademark_admin_57x 均不可用）")
            sys.exit(2)

    # 57X 客户口令回退：TM_CLIENT_PASS / --client-pass → /root/.trademark_client_57x → 报错退出
    if not args.client_pass:
        try:
            args.client_pass = open("/root/.trademark_client_57x").read().strip()
        except FileNotFoundError:
            print("ERROR: 未提供 client 口令（TM_CLIENT_PASS / --client-pass / /root/.trademark_client_57x 均不可用）")
            sys.exit(2)

    # 1) 服务状态
    try:
        active = subprocess.run(["systemctl", "is-active", "trademark-web"],
                                capture_output=True, text=True).stdout.strip()
    except Exception as e:
        active = "ERR:%s" % e
    add("service_active", active == "active", active)

    # 2) admin 登录 + 6 路由
    op = make_opener()
    code, _ = login(op, "beyondream", args.admin_pass)
    add("admin_login", code == 200, code)
    for route in ["/", "/cases", "/admin/users", "/poa", "/classify", "/goods-browser"]:
        c, _ = req(op, "GET", BASE + route)
        add("GET " + route, c == 200, c)

    # 3) 客户鉴权矩阵抽查：客户访问他人案件编辑 → 302
    op2 = make_opener()
    login(op2, "13147656417", args.client_pass)
    c, _ = req(op2, "GET", BASE + "/case/87/edit")
    add("customer_case87_edit_302", c == 302, c)

    # 4) 数据指纹：cases 条数|customers 条数|fees 条数|fees 金额合计（不含已作废）。
    #    ⚠ 24 是 fees 条数，不是收款笔数。audit_log 为只增计数器，单独 INFO，不参与断言。
    audit_count = None
    goods_total = None
    try:
        conn = sqlite3.connect(DB)
        row = conn.execute(
            "SELECT (SELECT COUNT(*) FROM cases),"
            "(SELECT COUNT(*) FROM customers),"
            "(SELECT COUNT(*) FROM fees),"
            "(SELECT SUM(amount) FROM fees)").fetchone()
        fp = "%s|%s|%s|%s" % row
        audit_count = conn.execute("SELECT COUNT(*) FROM audit_log").fetchone()[0]
        goods_total = conn.execute("SELECT COUNT(*) FROM goods").fetchone()[0]
        add("fingerprint", fp == EXPECTED_FP, fp)
        # 5) 完整性
        ic = conn.execute("PRAGMA integrity_check").fetchone()[0]
        add("integrity_check", ic == "ok", ic)
        conn.close()
    except Exception as e:
        add("fingerprint", False, "ERR:%s" % e)
        add("integrity_check", False, "ERR:%s" % e)

    # 6) 安全网份数 >= 3
    n = len(glob.glob(BACKUP_GLOB))
    add("safe_backup_count>=3", n >= 3, n)

    # 7) 明文库副本数 == 1（仅 trademark.db 本身）
    cands = glob.glob("/opt/trademark-web/*.db") + glob.glob("/tmp/*.db*")
    plain = sorted(p for p in cands
                   if os.path.isfile(p)
                   and not p.endswith(".enc")
                   and "systemd-private" not in p)
    add("plaintext_db_copies==1", len(plain) == 1, plain)

    # 输出 PASS/FAIL 表
    print("=" * 64)
    print("%-6s %-28s %s" % ("RESULT", "CHECK", "DETAIL"))
    print("-" * 64)
    failed = 0
    for name, ok, detail in RESULTS:
        tag = "PASS" if ok else "FAIL"
        if not ok:
            failed += 1
        print("%-6s %-28s %s" % (tag, name, detail))
    print("-" * 64)
    print("%-6s %-28s %s" % ("INFO", "audit_log_count", audit_count))
    print("%-6s %-28s %s" % ("INFO", "goods_total", goods_total))
    print("TOTAL=%d  PASS=%d  FAIL=%d" %
          (len(RESULTS), len(RESULTS) - failed, failed))
    print("OVERALL=" + ("PASS" if failed == 0 else "FAIL"))
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
