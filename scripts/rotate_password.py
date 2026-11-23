#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""管理员重置某账号口令。

安全约束：
  - 必须显式 --user <username>，无默认目标、严禁无参运行
  - 新口令仅在终端打印一次，绝不写入文件 / 日志 / 数据库明文
  - --dry-run 只显示将重置谁，不改库
用法：
  python3 scripts/rotate_password.py --dry-run --user 13147656417
  python3 scripts/rotate_password.py --user 13147656417
"""
import os, sys, argparse, sqlite3, secrets

os.environ.setdefault('TRADEMARK_SECRET', 'dummy-hash-only')
sys.path.insert(0, '/opt/trademark-web')
from auth import hash_password

DB = '/opt/trademark-web/trademark.db'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--user', required=True, help='要重置口令的用户名（必须显式指定）')
    ap.add_argument('--dry-run', action='store_true', help='只显示将重置谁，不改库')
    args = ap.parse_args()

    db = sqlite3.connect(DB)
    row = db.execute("SELECT id FROM users WHERE username=?", (args.user,)).fetchone()
    if not row:
        db.close()
        print("ERROR: 用户不存在: %s" % args.user)
        return 2
    uid = row[0]

    if args.dry_run:
        db.close()
        print("将重置 %s(id=%d)" % (args.user, uid))
        return 0

    pw = secrets.token_urlsafe(15)
    h = hash_password(pw)
    db.execute("UPDATE users SET password_hash=? WHERE id=?", (h, uid))
    db.execute(
        "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
        "VALUES (?,?,?,?,?,?)",
        (0, args.user, '管理员重置口令', 'user', uid, 'rotate_password.py'))
    db.commit()
    db.close()
    print("已重置 %s(id=%d) 新口令: %s" % (args.user, uid, pw))
    print("请立即抄录，切勿写入任何文件 / 日志。")
    return 0


if __name__ == '__main__':
    sys.exit(main())
