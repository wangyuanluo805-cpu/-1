"""查重哈希重算迁移脚本（一次性，幂等可重跑）。

customers.credit_code 已用 TSZH_FIELD_KEY 加密（v1. 前缀），本脚本：
  1. 用 TSZH_FIELD_KEY 解密 credit_code 得明文
  2. 用新的 TSZH_DEDUP_KEY 对明文重算 credit_code_hash
  3. 单事务回填，重跑结果一致（HMAC-SHA256 确定性）

用法：
    python scripts/rebuild_lookup_hash.py [数据库路径]

默认数据库路径：web/trademark.db（本脚本同级上一级）。
两把 key 均从环境变量读取；未设置时尝试读 web/.env。
运行前自动备份数据库到 <db>.bak.<YYYYMMDD>。

注意：customers 表仅 credit_code_hash 一列查重哈希（无 id_number_hash），
本脚本只重建该列，不新增列。
"""
import os
import sys
import shutil
import sqlite3
import datetime

WEB_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DB = os.path.join(WEB_DIR, 'trademark.db')


def load_env_key(env_name):
    """从环境变量读取；未设置则解析 web/.env。返回 32 字节 bytes。"""
    import base64
    b64 = os.environ.get(env_name, '')
    if not b64:
        env_path = os.path.join(WEB_DIR, '.env')
        if os.path.isfile(env_path):
            for line in open(env_path, encoding='utf-8'):
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                k, v = line.split('=', 1)
                if k.strip() == env_name:
                    b64 = v.strip().strip('"').strip("'")
                    break
    if not b64:
        raise RuntimeError(f'{env_name} 未设置（环境变量或 web/.env 中都没有），拒绝运行')
    raw = base64.b64decode(b64)
    if len(raw) != 32:
        raise RuntimeError(f'{env_name} 必须为 32 字节 base64')
    return raw


def main():
    db_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_DB
    if not os.path.isfile(db_path):
        print(f'数据库不存在：{db_path}')
        sys.exit(1)

    field_key = load_env_key('TSZH_FIELD_KEY')
    dedup_key = load_env_key('TSZH_DEDUP_KEY')
    os.environ['TSZH_FIELD_KEY'] = os.environ.get('TSZH_FIELD_KEY') or _b64_from_key(field_key)
    os.environ['TSZH_DEDUP_KEY'] = os.environ.get('TSZH_DEDUP_KEY') or _b64_from_key(dedup_key)

    sys.path.insert(0, WEB_DIR)
    from utils.crypto import decrypt_field, lookup_hash

    # 备份
    bak = f'{db_path}.bak.{datetime.date.today().strftime("%Y%m%d")}'
    shutil.copy2(db_path, bak)
    print(f'已备份：{bak}')

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    rows = conn.execute('SELECT id, credit_code FROM customers').fetchall()

    recomputed = skipped_empty = failed = 0
    for r in rows:
        raw_cc = r['credit_code'] or ''
        if not raw_cc.strip():
            skipped_empty += 1
            continue
        plaintext = decrypt_field(raw_cc)
        if not plaintext:
            # 解密失败（非 v1. 明文可能是旧数据，或密文损坏）——明文可用的仍可重算
            if not str(raw_cc).startswith('v1.'):
                plaintext = str(raw_cc).strip()
            else:
                print(f'  [警告] customers.id={r["id"]} credit_code 解密失败，无法重算 hash，跳过')
                failed += 1
                continue
        new_hash = lookup_hash(plaintext)
        conn.execute('UPDATE customers SET credit_code_hash=? WHERE id=?', (new_hash, r['id']))
        recomputed += 1

    conn.commit()
    total = len(rows)
    conn.close()

    print('—— 重算完成 ——')
    print(f'客户总数：{total}')
    print(f'重算 credit_code_hash：{recomputed}')
    print(f'跳过（空 credit_code）：{skipped_empty}')
    print(f'失败（解密失败）：{failed}')


def _b64_from_key(key: bytes) -> str:
    import base64
    return base64.b64encode(key).decode('ascii')


if __name__ == '__main__':
    main()
