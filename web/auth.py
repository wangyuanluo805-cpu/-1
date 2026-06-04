import hashlib
import hmac
import json
import time
import os
from functools import wraps
from flask import request, redirect, url_for, make_response

SECRET = os.environ.get('TRADEMARK_SECRET', 'tiansheng-trademark-2026')
TOKEN_DURATION = 24 * 3600  # 24 hours


def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()


def make_token(username):
    payload = {
        'username': username,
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
        return payload['username']
    except (ValueError, KeyError, json.JSONDecodeError):
        return None


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return redirect(url_for('login_page'))
        username = verify_token(token)
        if not username:
            resp = make_response(redirect(url_for('login_page')))
            resp.delete_cookie('trademark_token')
            return resp
        request.current_user = username
        return f(*args, **kwargs)
    return decorated


def api_login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        token = request.cookies.get('trademark_token')
        if not token:
            return {'error': '未登录'}, 401
        username = verify_token(token)
        if not username:
            return {'error': '登录已过期'}, 401
        request.current_user = username
        return f(*args, **kwargs)
    return decorated
