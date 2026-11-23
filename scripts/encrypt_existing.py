"""存量证件字段加密迁移脚本（一次性，幂等可重跑）。

对 customers 表的 credit_code / id_number 做 AES-GCM 加密，并回填 credit_code_hash
（确定性 HMAC-SHA256，用于按信用代码查重）。已加密的（v1. 前缀）自动跳过，空值跳过。

用法：
    python scripts/encrypt_existing.py [数据库路径]

默认数据库路径：web/trademark.db（本脚本同级上一级）。
密钥从环境变量 TSZH_FIELD_KEY 读取；未设置时尝试读 web/.env。
运行前自动备份数据库到 <db>.bak.<YYYYMMDD>。
"""
import os
import sys
import shutil
import sqlite3
import datetime

WEB_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DB = os.path.join(WEB_DIR, 'trademark.db')


def load_key():
    """从环境变量读取密钥；未设置则解析 web/.env。返回 32 字节 bytes。"""
    import base64
    b64 = os.environ.get('TSZH_FIELD_KEY', '')
    if not b64:
        env_path = os.path.join(WEB_DIR, '.env')
        if os.path.isfile(env_path):
            for line in open(env_path, encoding='utf-8'):
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                k, v = line.split('=', 1)
                if k.strip() == 'TSZH_FIELD_KEY':
                    b64 = v.strip().strip('"').strip("'")
                    break
    if not b64:
        raise RuntimeError('TSZH_FIELD_KEY 未设置（环境变量或 web/.env 中都没有），拒绝运行')
    raw = base64.b64decode(b64)
    if len(raw) != 32:
        raise RuntimeError('TSZH_FIELD_KEY 必须为 32 字节 base64')
    return raw


def main():
    db_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_DB
    if not os.path.isfile(db_path):
        print(f'数据库不存在：{db_path}')
        sys.exit(1)

    key = load_key()
    os.environ['TSZH_FIELD_KEY'] = os.environ.get('TSZH_FIELD_KEY') or _b64_from_key(key)

    sys.path.insert(0, WEB_DIR)
    from utils.crypto import encrypt_field, lookup_hash

    # 备份
    bak = f'{db_path}.bak.{datetime.date.today().strftime("%Y%m%d")}'
    shutil.copy2(db_path, bak)
    print(f'已备份：{bak}')

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    # 确保 credit_code_hash 列存在（老库可能没有）
    try:
        conn.execute("ALTER TABLE customers ADD COLUMN credit_code_hash TEXT DEFAULT ''")
        conn.commit()
        print('已新增列 credit_code_hash')
    except sqlite3.OperationalError:
        pass
    rows = conn.execute('SELECT id, credit_code, id_number, credit_code_hash FROM customers').fetchall()

    enc_cc = enc_id = hash_filled = skipped = 0
    for r in rows:
        cid = r['id']
        cc = (r['credit_code'] or '').strip()
        idn = (r['id_number'] or '').strip()
        updates = []
        params = []

        if cc and not cc.startswith('v1.'):
            updates.append('credit_code=?')
            params.append(encrypt_field(cc))
            enc_cc += 1
        if idn and not idn.startswith('v1.'):
            updates.append('id_number=?')
            params.append(encrypt_field(idn))
            enc_id += 1
        # 回填 hash（用明文算；已经是加密的无法反推，跳过）
        if cc and not cc.startswith('v1.') and not (r['credit_code_hash'] or '').strip():
            updates.append('credit_code_hash=?')
            params.append(lookup_hash(cc))
            hash_filled += 1

        if updates:
            conn.execute(f"UPDATE customers SET {', '.join(updates)} WHERE id=?", params + [cid])
        else:
            skipped += 1

    conn.commit()
    total = len(rows)
    conn.close()

    print('—— 迁移完成 ——')
    print(f'客户总数：{total}')
    print(f'加密 credit_code：{enc_cc}')
    print(f'加密 id_number：{enc_id}')
    print(f'回填 credit_code_hash：{hash_filled}')
    print(f'跳过（已加密或无数据）：{skipped}')


def _b64_from_key(key: bytes) -> str:
    import base64
    return base64.b64encode(key).decode('ascii')


if __name__ == '__main__':
    main()
