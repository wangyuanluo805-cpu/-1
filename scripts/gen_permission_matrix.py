#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""解析 app.py 的 @app.route + 鉴权装饰器，输出 docs/api-permission-matrix.md。

只读源码（ast），不改任何业务代码。越权候选仅列清单，交人工定夺。
"""
import ast
import os
import sys

PROJECT = "/opt/trademark-web"
APP_PY = os.path.join(PROJECT, "app.py")
OUT_MD = os.path.join(PROJECT, "docs", "api-permission-matrix.md")

AUTH_NAMES = {"login_required", "admin_required", "api_login_required", "api_admin_required"}
SENSITIVE_HINTS = ("/case", "/customer", "/bill", "/portal", "/uploads", "/file/", "/order")


def _const(node):
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    return None


def parse_routes(src):
    tree = ast.parse(src)
    rows = []
    for node in tree.body:
        if not isinstance(node, ast.FunctionDef):
            continue
        routes = []          # [(path, [methods])]
        auth = []            # decorator display strings
        role = None          # from role_required
        for dec in node.decorator_list:
            if isinstance(dec, ast.Call) and isinstance(dec.func, ast.Attribute) \
                    and dec.func.attr == "route" and isinstance(dec.func.value, ast.Name) \
                    and dec.func.value.id == "app":
                path = _const(dec.args[0]) if dec.args else None
                methods = ["GET"]
                for kw in dec.keywords:
                    if kw.arg == "methods" and isinstance(kw.value, (ast.List, ast.Tuple)):
                        ms = [_const(e) for e in kw.value.elts]
                        methods = [m for m in ms if m]
                if path:
                    routes.append((path, methods))
            elif isinstance(dec, ast.Name) and dec.id in AUTH_NAMES:
                auth.append(dec.id)
            elif isinstance(dec, ast.Call) and isinstance(dec.func, ast.Name) \
                    and dec.func.id == "role_required":
                r = _const(dec.args[0]) if dec.args else None
                if r:
                    role = r
                    auth.append("role_required('%s')" % r)
        if not routes:
            continue
        # 角色归类
        if role == "admin" or "admin_required" in auth or "api_admin_required" in auth:
            role_key = "admin"
        elif role == "client":
            role_key = "client"
        elif "login_required" in auth or "api_login_required" in auth:
            role_key = "any"
        else:
            role_key = "public"
        for path, methods in routes:
            is_api = "/trademark/api/" in path
            if role_key == "public":
                note = "无鉴权"
            elif is_api:
                note = "API JSON 401/403"
            else:
                note = "页面 302 跳转"
            rows.append({
                "route": path,
                "methods": ",".join(methods),
                "decorators": " & ".join(auth) if auth else "—",
                "role": role_key,
                "public": (role_key == "public"),
                "note": note,
                "func": node.name,
                "is_api": is_api,
            })
    return rows


def render(rows):
    lines = []
    lines.append("# API / 路由 权限矩阵")
    lines.append("")
    lines.append("> 自动生成：`python3 scripts/gen_permission_matrix.py`（只读解析 app.py）。")
    lines.append("> 角色：admin=仅管理员；client=仅客户端；any=任意登录用户；public=公开。")
    lines.append("> 页面鉴权不符 → 302 跳转；API 鉴权不符 → 401/403 JSON。")
    lines.append("")
    total = len(rows)
    pub = sum(1 for r in rows if r["public"])
    adm = sum(1 for r in rows if r["role"] == "admin")
    lines.append("路由总数=%d｜公开=%d｜仅admin=%d" % (total, pub, adm))
    lines.append("")
    lines.append("| 路由 | 方法 | 装饰器 | 角色 | 公开? | 备注 |")
    lines.append("|------|------|--------|------|-------|------|")
    for r in sorted(rows, key=lambda x: (x["route"], x["methods"])):
        lines.append("| `%s` | %s | %s | %s | %s | %s |" % (
            r["route"], r["methods"], r["decorators"], r["role"],
            "是" if r["public"] else "否", r["note"]))
    # 越权候选
    cand = [r for r in rows if r["role"] == "any"
            and any(h in r["route"] for h in SENSITIVE_HINTS)]
    lines.append("")
    lines.append("## 待人工确认：仅 login_required 的数据路由")
    lines.append("")
    lines.append("> `login_required`/`api_login_required` 不区分角色，client 登录态也可能进入。")
    lines.append("> 这些路由涉及案件/客户/账单/上传数据，需确认函数内是否做了归属校验（如 `_case_access_allowed`）。")
    lines.append("> **本清单仅为候选，未改任何代码，交元哥定夺。**")
    lines.append("")
    if cand:
        lines.append("| 路由 | 方法 | 装饰器 | 备注 |")
        lines.append("|------|------|--------|------|")
        for r in sorted(cand, key=lambda x: x["route"]):
            lines.append("| `%s` | %s | %s | %s |" % (
                r["route"], r["methods"], r["decorators"], r["func"]))
    else:
        lines.append("（无）")
    lines.append("")
    return "\n".join(lines)


def main():
    with open(APP_PY, encoding="utf-8") as f:
        src = f.read()
    rows = parse_routes(src)
    md = render(rows)
    os.makedirs(os.path.dirname(OUT_MD), exist_ok=True)
    with open(OUT_MD, "w", encoding="utf-8") as f:
        f.write(md)
    print("wrote %s (%d routes)" % (OUT_MD, len(rows)))
    cand = [r for r in rows if r["role"] == "any"
            and any(h in r["route"] for h in SENSITIVE_HINTS)]
    print("待人工确认候选=%d" % len(cand))
    for r in cand:
        print("  %-40s %s  (%s)" % (r["route"], r["decorators"], r["func"]))


if __name__ == "__main__":
    main()
