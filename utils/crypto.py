"""字段级加密工具：AES-GCM 加解密 + 显示脱敏 + 确定性查重哈希。

两把密钥（均 32 字节 base64，各自独立、禁止互相回退）：
  - TSZH_FIELD_KEY：AES-GCM 字段加密（encrypt_field / decrypt_field）
  - TSZH_DEDUP_KEY：HMAC-SHA256 查重哈希（lookup_hash）
任一缺失或不足 32 字节均直接 raise，拒绝启动。禁止在日志/异常中打印明文。
"""
import os
import base64
import hashlib
import hmac

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

_PREFIX = 'v1.'
_FIELD_KEY = None
_DEDUP_KEY = None


def _load_key(env_name):
    b64 = os.environ.get(env_name, '')
    if not b64:
        raise RuntimeError(f'{env_name} 环境变量未设置，拒绝启动')
    raw = base64.b64decode(b64)
    if len(raw) != 32:
        raise RuntimeError(f'{env_name} 必须为 32 字节 base64')
    return raw


def _get_field_key():
    global _FIELD_KEY
    if _FIELD_KEY is None:
        _FIELD_KEY = _load_key('TSZH_FIELD_KEY')
    return _FIELD_KEY


def _get_dedup_key():
    global _DEDUP_KEY
    if _DEDUP_KEY is None:
        _DEDUP_KEY = _load_key('TSZH_DEDUP_KEY')
    return _DEDUP_KEY


def encrypt_field(plaintext):
    """加密字符串，返回 'v1.<base64url(nonce+ct)>'；空串原样返回空串。"""
    if not plaintext:
        return ''
    key = _get_field_key()
    nonce = os.urandom(12)
    ct = AESGCM(key).encrypt(nonce, plaintext.encode('utf-8'), None)
    return _PREFIX + base64.urlsafe_b64encode(nonce + ct).decode('ascii')


def decrypt_field(ciphertext):
    """解密；未加密的旧明文原样返回；解密失败返回空串（不抛异常、不泄露）。"""
    if not ciphertext:
        return ''
    s = str(ciphertext)
    if not s.startswith(_PREFIX):
        return s
    try:
        raw = base64.urlsafe_b64decode(s[len(_PREFIX):])
        nonce, ct = raw[:12], raw[12:]
        return AESGCM(_get_field_key()).decrypt(nonce, ct, None).decode('utf-8')
    except Exception:
        return ''


def mask_field(plaintext):
    """脱敏：前 4 后 4，中间 *；不足 8 位只留前 2。"""
    if not plaintext:
        return ''
    s = str(plaintext)
    if len(s) <= 8:
        return s[:2] + '*' * max(len(s) - 2, 0)
    return s[:4] + '*' * (len(s) - 8) + s[-4:]


def lookup_hash(plaintext):
    """确定性 HMAC-SHA256 哈希，用于 credit_code 查重（不可逆）。"""
    if not plaintext:
        return ''
    return hmac.new(_get_dedup_key(), ('credit_code:' + plaintext).encode('utf-8'),
                    hashlib.sha256).hexdigest()
