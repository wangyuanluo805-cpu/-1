# -*- coding: utf-8 -*-
"""md5 manifest 漂移比对。文件合法变更后：python3 scripts/gen_manifest.py 更新即可。"""
import hashlib
import json
import os

PROJECT = "/opt/trademark-web"
MANIFEST = os.path.join(PROJECT, "tests", "manifest.json")


def _md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def test_manifest_matches():
    assert os.path.exists(MANIFEST), "缺 tests/manifest.json，先跑 scripts/gen_manifest.py"
    with open(MANIFEST, encoding="utf-8") as f:
        data = json.load(f)
    files = data.get("files", {})
    assert files, "manifest 为空"
    drift = []
    for rel, expected in files.items():
        full = os.path.join(PROJECT, rel)
        if not os.path.exists(full):
            drift.append("%s 缺失" % rel)
            continue
        actual = _md5(full)
        if actual != expected:
            drift.append("%s md5 %s→%s" % (rel, expected[:8], actual[:8]))
    assert not drift, "文件漂移（合法变更请重跑 scripts/gen_manifest.py）：%s" % "; ".join(drift)
