#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 tests/manifest.json：核心文件的 md5 清单，用于「漂移提醒」。

定位是提醒，不是防改锁：文件合法变更后手动重跑本脚本更新清单即可。
"""
import hashlib
import json
import os
import sys

PROJECT = "/opt/trademark-web"

FILES = [
    "app.py",
    "models.py",
    "auth.py",
    "templates/index.html",
    "templates/login.html",
    "templates/case_detail.html",
    "templates/case_form.html",
    "templates/confirm.html",
    "templates/customer_detail.html",
    "templates/customer_home.html",
    "templates/classify.html",
    "scripts/deploy_smoke.py",
]

MANIFEST = os.path.join(PROJECT, "tests", "manifest.json")


def md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def build():
    data = {"files": {}}
    for rel in FILES:
        full = os.path.join(PROJECT, rel)
        if not os.path.exists(full):
            print("WARN missing: %s" % rel, file=sys.stderr)
            continue
        data["files"][rel] = md5(full)
    return data


def main():
    data = build()
    os.makedirs(os.path.dirname(MANIFEST), exist_ok=True)
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2, sort_keys=True)
        f.write("\n")
    print("wrote %s (%d files)" % (MANIFEST, len(data["files"])))
    for rel, dig in sorted(data["files"].items()):
        print("  %s  %s" % (dig, rel))


if __name__ == "__main__":
    main()
