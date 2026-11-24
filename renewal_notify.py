#!/usr/bin/env python3
"""商标续展提醒推送 — 服务器 cron 每天 8:30 执行，推送到企业微信群"""
import sqlite3
import os
import json
import urllib.request
from datetime import date, timedelta


def _load_env():
    """加载同目录 .env（KEY=VALUE 每行），已存在的环境变量不覆盖"""
    env_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '.env')
    if not os.path.exists(env_path):
        return
    with open(env_path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            k, v = line.split('=', 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k and k not in os.environ:
                os.environ[k] = v


_load_env()

DB_PATH = os.environ.get('TM_DB') or os.path.join(os.path.dirname(os.path.abspath(__file__)), 'trademark.db')
WEBHOOK_URL = os.environ.get('WECHAT_RENEWAL_WEBHOOK', '')

if not WEBHOOK_URL:
    WEBHOOK_URL = os.environ.get('WECHAT_WEBHOOK', '')
    if not WEBHOOK_URL:
        print('[FATAL] WECHAT_RENEWAL_WEBHOOK 和 WECHAT_WEBHOOK 均未设置，无法推送续展提醒')
        import sys
        sys.exit(1)


def get_alerts():
    """查询 renewal_monitor 表中需要提醒的商标"""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row

    rows = conn.execute(
        "SELECT * FROM renewal_monitor WHERE status='active' ORDER BY expiry_date ASC"
    ).fetchall()
    conn.close()

    today = date.today()
    one_year_later = today + timedelta(days=365)

    renewal_period = []  # 续展期
    expired = []         # 已过期

    for row in rows:
        r = dict(row)
        if not r['expiry_date']:
            continue
        try:
            expiry = date.fromisoformat(r['expiry_date'])
        except (ValueError, TypeError):
            continue

        if expiry < today:
            expired.append(r)
        elif expiry <= one_year_later:
            renewal_period.append(r)

    return renewal_period, expired


def build_message(renewal_period, expired):
    """构建推送消息"""
    today_str = date.today().strftime('%Y-%m-%d')
    lines = [f'📋 商标续展监控日报（{today_str}）', '']

    if expired:
        lines.append(f'🔴 已过期（宽展期/已失效）：共 {len(expired)} 件')
        for r in expired:
            lines.append(f'  · {r["registration_no"]} {r["trademark_name"] or "(无名称)"} '
                        f'第{r["category"] or "-"}类 - {r["expiry_date"]} 到期')
            if r.get('applicant_name'):
                lines.append(f'    申请人：{r["applicant_name"]}')
        lines.append('')

    if renewal_period:
        lines.append(f'🟡 续展期内（即将到期）：共 {len(renewal_period)} 件')
        for r in renewal_period:
            lines.append(f'  · {r["registration_no"]} {r["trademark_name"] or "(无名称)"} '
                        f'第{r["category"] or "-"}类 - {r["expiry_date"]} 到期')
            if r.get('applicant_name'):
                lines.append(f'    申请人：{r["applicant_name"]}')
        lines.append('')

    if not renewal_period and not expired:
        return None

    lines.append(f'共监控 {len(renewal_period) + len(expired)} 件需关注的商标')
    lines.append('— 天盛知合 · 商标续展监控')
    return '\n'.join(lines)


def send_wechat(text):
    """发送企业微信机器人消息"""
    if not WEBHOOK_URL:
        print('[WARN] 未配置 WECHAT_WEBHOOK 环境变量，跳过推送')
        print('消息内容:\n' + text)
        return False

    payload = json.dumps({
        'msgtype': 'text',
        'text': {'content': text}
    }).encode('utf-8')

    req = urllib.request.Request(
        WEBHOOK_URL,
        data=payload,
        headers={'Content-Type': 'application/json'}
    )

    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            result = json.loads(resp.read())
            if result.get('errcode') == 0:
                print('[OK] 推送成功')
                return True
            else:
                print(f'[ERR] 推送失败: {result}')
                return False
    except Exception as e:
        print(f'[ERR] 推送异常: {e}')
        return False


def main():
    renewal_period, expired = get_alerts()
    msg = build_message(renewal_period, expired)
    if msg:
        send_wechat(msg)
    else:
        print(f'[{date.today()}] 无需要关注商标，所有商标状态正常')


if __name__ == '__main__':
    main()
