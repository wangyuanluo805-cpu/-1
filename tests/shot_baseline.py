#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""未登录可见页截图基线 + pixel diff。

用法：
  python3 tests/shot_baseline.py         # 首轮：只建基线，不判定
  python3 tests/shot_baseline.py --diff  # 后续：截新图与基线比，差异>1% 判失败(exit 1)

会自起一个 /tmp 副本库上的测试服务器（127.0.0.1:5064），绝不碰生产库。
"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import server_util  # noqa: E402

PORT = 5064
BASE = "http://127.0.0.1:%d/trademark" % PORT
BASELINE = os.path.join(HERE, "baseline")
PAGES = [
    ("login", "/login"),
    ("404", "/__i2_notfound__"),
    ("customer_home_unauth", "/customer/"),
    ("classify_unauth", "/classify"),
    ("bill_unauth", "/customer/case/31/bill"),
]
DIFF_THRESHOLD = 0.01  # 1%


def _diff_pct(a, b):
    from PIL import Image, ImageChops
    ia = Image.open(a).convert("RGB")
    ib = Image.open(b).convert("RGB")
    if ia.size != ib.size:
        return 1.0
    diff = ImageChops.difference(ia, ib)
    # 任一通道差值 >16 视为不同像素
    gray = diff.convert("L")
    hist = gray.histogram()
    changed = sum(hist[17:])
    total = ia.size[0] * ia.size[1]
    return changed / float(total)


def main():
    do_diff = "--diff" in sys.argv
    os.makedirs(BASELINE, exist_ok=True)
    db = server_util.make_copy()
    proc = server_util.start_server(db, PORT)
    failed = []
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            ctx = browser.new_context(viewport={"width": 1280, "height": 720})
            for name, path in PAGES:
                page = ctx.new_page()
                page.goto(BASE + path, wait_until="networkidle")
                time.sleep(0.3)
                shot = os.path.join(BASELINE, name + ".png")
                if do_diff and os.path.exists(shot):
                    tmp = "/tmp/shot_%s_%d.png" % (name, os.getpid())
                    page.screenshot(path=tmp, full_page=True)
                    pct = _diff_pct(shot, tmp)
                    status = "FAIL" if pct > DIFF_THRESHOLD else "OK"
                    print("%-22s diff=%.2f%% %s" % (name, pct * 100, status))
                    if pct > DIFF_THRESHOLD:
                        failed.append((name, pct))
                    os.remove(tmp)
                else:
                    page.screenshot(path=shot, full_page=True)
                    print("%-22s saved %s" % (name, shot))
                page.close()
            browser.close()
    finally:
        server_util.stop_server(proc)
        if os.path.exists(db):
            os.remove(db)
    if do_diff:
        if failed:
            print("PIXEL DIFF FAIL:", failed)
            sys.exit(1)
        print("PIXEL DIFF OK (all <= %.0f%%)" % (DIFF_THRESHOLD * 100))
    else:
        print("基线已建立（首轮不判定）。后续用 --diff 比对。")


if __name__ == "__main__":
    main()
