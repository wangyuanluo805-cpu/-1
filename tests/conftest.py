# -*- coding: utf-8 -*-
"""pytest 全局夹具：所有用例只连 /tmp 副本库，绝不连生产库。

- tm_db（session autouse）：复制生产 trademark.db 到 /tmp/tm_test_<pid>.db，
  把 TM_DB 指过去；session 结束删除。
- test_server（session）：在该副本库上起真实 gunicorn（127.0.0.1:5063），
  供 Playwright / HTTP 只读用例使用；结束关闭。

红线：不处理密码、不构造登录态；只读访问。
"""
import os
import sys

import pytest

sys.path.insert(0, "/opt/trademark-web")
sys.path.insert(0, "/opt/trademark-web/scripts")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # 便于 import server_util

import server_util  # noqa: E402

TEST_PORT = 5063


@pytest.fixture(scope="session", autouse=True)
def tm_db():
    db = server_util.make_copy()
    os.environ["TM_DB"] = db
    os.environ.setdefault("TRADEMARK_SECRET", "i2-test-secret-not-prod")
    yield db
    # 保证生产库从未被打开
    if os.path.exists(db):
        try:
            os.remove(db)
        except OSError:
            pass


@pytest.fixture(scope="session")
def test_server(tm_db):
    proc = server_util.start_server(tm_db, TEST_PORT)
    yield "http://127.0.0.1:%d/trademark" % TEST_PORT
    server_util.stop_server(proc)


@pytest.fixture(scope="session")
def appmod(tm_db):
    """在 TM_DB 已指向副本后再 import app，避免模块级 init_db 打到生产库。"""
    import importlib
    return importlib.import_module("app")
