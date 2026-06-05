import hashlib
import hmac
import json
import time
import os
from functools import wraps
from flask import request, redirect, url_for, make_response, jsonify

SECRET = os.environ.get('TRADEMARK_SECRET', 'tiansheng-trademark-2026')
TOKEN_DURATION = 24 * 3600  # 24 hours


def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()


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
            return {'error': '未登录'}, 401
        payload = verify_token(token)
        if not payload:
            return {'error': '登录已过期'}, 401
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated


def api_admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return {'error': '未登录'}, 401
        payload = verify_token(token)
        if not payload or payload.get('role') != 'admin':
            return {'error': '需要管理员权限'}, 403
        request.current_user = payload
        return f(*args, **kwargs)
    return decorated
