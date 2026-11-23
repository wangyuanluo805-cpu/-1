import hashlib
import hmac
import json
import time
import os
from functools import wraps
from flask import request, redirect, url_for, make_response, jsonify
from werkzeug.security import generate_password_hash, check_password_hash

SECRET = os.environ.get('TRADEMARK_SECRET', '')
if not SECRET:
    if os.environ.get('FLASK_DEBUG', '0') == '1' and os.environ.get('PRODUCTION', '0') != '1':
        SECRET = 'tiansheng-trademark-2026-dev-only'
    else:
        raise RuntimeError('TRADEMARK_SECRET 环境变量未设置，拒绝启动。')
TOKEN_DURATION = 24 * 3600  # 24 hours

# 旧格式兼容：原始 SHA256（64位hex，无盐）。登录成功后自动升级为 werkzeug 格式。


def hash_password(password):
    """生成密码哈希（werkzeug scrypt，带盐）"""
    return generate_password_hash(password)


def is_legacy_hash(stored_hash):
    """判断是否为旧格式 SHA256（64位纯hex）"""
    return len(stored_hash) == 64 and all(c in '0123456789abcdef' for c in stored_hash)


def verify_password(password, stored_hash):
    """验证密码，兼容旧格式 SHA256（自动升级）"""
    if is_legacy_hash(stored_hash):
        expected = hashlib.sha256(password.encode()).hexdigest()
        return stored_hash == expected
    return check_password_hash(stored_hash, password)


def make_token(user_id, username, role):
    payload = {
        'user_id': user_id,
        'username': username,
        'role': role,
        'exp': int(time.time()) + TOKEN_DURATION
    }
    payload_json = json.dumps(payload)
    sig = hmac.new(SECRET.encode(), payload_json.encode(), hashlib.sha256).hexdigest()
    token = f"{payload_json}|{sig}"
    return token


def verify_token(token):
    try:
        payload_json, sig = token.split('|', 1)
        expected_sig = hmac.new(SECRET.encode(), payload_json.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        payload = json.loads(payload_json)
        if payload['exp'] < time.time():
            return None
        # v2.2 兼容：旧 token 无 user_id/role，需重新登录
        if 'user_id' not in payload or 'role' not in payload:
            return None
        return payload
    except (ValueError, KeyError, json.JSONDecodeError):
        return None


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return redirect(url_for('login_page'))
        payload = verify_token(token)
        if not payload:
            resp = make_response(redirect(url_for('login_page')))
            resp.delete_cookie('trademark_token')
            return resp
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return redirect(url_for('login_page'))
        payload = verify_token(token)
        if not payload or payload.get('role') != 'admin':
            return redirect(url_for('index'))
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated


def api_login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return jsonify({'error': '未登录'}), 401
        payload = verify_token(token)
        if not payload:
            return jsonify({'error': '登录已过期'}), 401
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated


def api_admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return jsonify({'error': '未登录'}), 401
        payload = verify_token(token)
        if not payload or payload.get('role') != 'admin':
            return jsonify({'error': '需要管理员权限'}), 403
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated


def role_required(role):
    """角色校验：未登录→登录页；角色不符→该角色自己的首页；相符→放行。
    页面请求用 302 跳转（不给客户看 403 而误以为网站坏了）；API 请求返回 401/403 JSON。"""
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            is_api = '/api/' in request.path
            token = request.cookies.get('trademark_token')
            if not token:
                if is_api:
                    return jsonify({'error': '未登录'}), 401
                return redirect(url_for('login_page'))
            payload = verify_token(token)
            if not payload:
                if is_api:
                    return jsonify({'error': '登录已过期'}), 401
                resp = make_response(redirect(url_for('login_page')))
                resp.delete_cookie('trademark_token')
                return resp
            if payload.get('role') != role:
                if is_api:
                    return jsonify({'error': '无权访问'}), 403
                if payload.get('role') == 'client':
                    return redirect(url_for('customer_home'))
                return redirect(url_for('index'))
            request.current_user = payload
            return f(*args, **kwargs)
        return decorated
    return decorator
