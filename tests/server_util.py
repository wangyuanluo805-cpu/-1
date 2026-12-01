# -*- coding: utf-8 -*-
"""测试用启动器：在 /tmp 副本库上跑真实 gunicorn，绝不碰生产库。"""
import os
import shutil
import socket
import subprocess
import sys
import time

PROJECT = "/opt/trademark-web"
PROD_DB = os.path.join(PROJECT, "trademark.db")


def make_copy(pid=None):
    pid = pid or os.getpid()
    dst = "/tmp/tm_test_%s.db" % pid
    if os.path.exists(dst):
        os.remove(dst)
    shutil.copyfile(PROD_DB, dst)
    return dst


def _port_open(port, host="127.0.0.1", timeout=0.5):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(timeout)
        return s.connect_ex((host, port)) == 0


def wait_port(port, host="127.0.0.1", deadline=40.0):
    end = time.time() + deadline
    while time.time() < end:
        if _port_open(port, host):
            return True
        time.sleep(0.2)
    return False


def start_server(db_path, port):
    env = dict(os.environ)
    env["TM_DB"] = db_path
    env["TRADEMARK_SECRET"] = "i2-test-secret-not-prod"
    env["PRODUCTION"] = "1"
    out = open("/tmp/tm_test_srv_%d.log" % port, "wb")
    proc = subprocess.Popen(
        [sys.executable, "-m", "gunicorn", "-w", "1",
         "-b", "127.0.0.1:%d" % port, "--timeout", "120", "app:app"],
        cwd=PROJECT, env=env, stdout=out, stderr=subprocess.STDOUT,
    )
    if not wait_port(port):
        proc.terminate()
        try:
            proc.wait(5)
        except Exception:
            proc.kill()
        raise RuntimeError("test server failed to start on %d (see /tmp/tm_test_srv_%d.log)" % (port, port))
    return proc


def stop_server(proc):
    if proc is None:
        return
    try:
        proc.terminate()
        proc.wait(8)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass
