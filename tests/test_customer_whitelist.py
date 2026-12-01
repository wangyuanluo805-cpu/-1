# -*- coding: utf-8 -*-
"""接口白名单护栏：api_customer_update 的 fields 白名单必须包含 4 个结构地址列。

静态解析 app.py 源码（ast），不连库、不改业务代码。
"""
import ast

import pytest

APP_PY = "/opt/trademark-web/app.py"
REQUIRED = {"province", "city", "district", "street"}


def _extract_fields():
    with open(APP_PY, encoding="utf-8") as f:
        tree = ast.parse(f.read())
    for node in tree.body:
        if isinstance(node, ast.FunctionDef) and node.name == "api_customer_update":
            for sub in ast.walk(node):
                if isinstance(sub, ast.Assign):
                    for tgt in sub.targets:
                        if isinstance(tgt, ast.Name) and tgt.id == "fields":
                            if isinstance(sub.value, ast.List):
                                vals = []
                                for elt in sub.value.elts:
                                    if isinstance(elt, ast.Constant) and isinstance(elt.value, str):
                                        vals.append(elt.value)
                                return set(vals)
    return set()


def test_whitelist_has_region_cols():
    fields = _extract_fields()
    assert fields, "未在 api_customer_update 中解析到 fields 白名单"
    missing = REQUIRED - fields
    assert not missing, "白名单缺列：%s（实际=%s）" % (sorted(missing), sorted(fields))
