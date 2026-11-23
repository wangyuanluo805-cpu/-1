#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""商标系统每日待办摘要脚本（只读）"""
import os
import sys
import json
import time
import sqlite3
import argparse
import datetime
import logging
import requests
from logging.handlers import RotatingFileHandler

# 路径配置
CONFIG_PATH = '/opt/trademark-web/config/notify.json'
LOG_PATH = '/var/log/trademark-digest.log'
DB_PATH = '/opt/trademark-web/trademark.db?mode=ro'  # 只读模式打开
WEBHOOK_TIMEOUT = 10
RETRY_TIMES = 3
RETRY_INTERVAL = 10
MAX_MSG_LEN = 3800

WEEKDAYS = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']

def mask_webhook(url):
    """webhook打码：key前6位+***+后4位，隐藏完整key"""
    if not url:
        return ''
    if 'key=' not in url:
        return '***'
    key = url.split('key=')[1]
    if len(key) <= 10:
        return f'{key[:3]}***{key[-2:]}'
    return f'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key={key[:6]}***{key[-4:]}'

def mask_order_no(text):
    """订单号脱敏：保留前 6 位 + ***（订单号形如 BY-IP2026111701、TSZH-20261110-001）。"""
    import re
    def repl(m):
        s = m.group(0)
        return (s[:6] + '***') if len(s) > 6 else s
    return re.sub(r'[A-Z]{2,6}-[A-Z0-9]{1,8}[0-9]{4,}[0-9-]*', repl, text)

def init_logger():
    """初始化日志，按大小轮转，保留30天"""
    logger = logging.getLogger('digest')
    logger.setLevel(logging.INFO)
    # 轮转：单文件最大2M，保留5个备份，足够存30天日志
    handler = RotatingFileHandler(LOG_PATH, maxBytes=2*1024*1024, backupCount=5, encoding='utf-8')
    formatter = logging.Formatter('%(asctime)s [%(levelname)s] %(message)s', datefmt='%Y-%m-%d %H:%M:%S')
    handler.setFormatter(formatter)
    logger.addHandler(handler)
    # 同时输出到stdout
    stdout_handler = logging.StreamHandler(sys.stdout)
    stdout_handler.setFormatter(formatter)
    logger.addHandler(stdout_handler)
    return logger

def load_config(logger):
    """加载配置，返回(config, is_dry_run)"""
    config = {'enabled': False, 'webhook': '', 'send_time': '08:30'}
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                loaded = json.load(f)
                config.update(loaded)
    except Exception as e:
        logger.warning(f'配置文件加载失败，使用默认dry-run模式: {str(e)}')

    is_dry_run = args.dry_run or args.test or (not config.get('enabled')) or (not config.get('webhook', '').strip())
    if is_dry_run:
        logger.info(f'运行模式: DRY-RUN (dry_run={args.dry_run}, enabled={config.get("enabled")}, webhook_empty={not bool(config.get("webhook", "").strip())})')
    else:
        logger.info(f'运行模式: 正式发送, webhook={mask_webhook(config["webhook"])}')
    return config, is_dry_run

def get_db_data(logger):
    """只读查询数据库获取所有统计数据"""
    data = {}
    try:
        conn = sqlite3.connect(f'file:{DB_PATH}', uri=True, timeout=10)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        today = datetime.date.today()
        today_str = today.isoformat()
        yesterday_str = (today - datetime.timedelta(days=1)).isoformat()
        in_30d_str = (today + datetime.timedelta(days=30)).isoformat()
        six_months_ago_str = (today - datetime.timedelta(days=183)).isoformat()  # 近似6个月
        data['today'] = today_str
        data['weekday'] = WEEKDAYS[today.weekday()]

        # 1. 30天内到期预警（最多10条）
        cur.execute("""
            SELECT applicant_name, trademark_name, expiry_date,
                   julianday(expiry_date) - julianday(?) AS days_left
            FROM renewal_monitor
            WHERE status='active' AND expiry_date >= ? AND expiry_date <= ?
            ORDER BY days_left ASC
            LIMIT 10
        """, (today_str, today_str, in_30d_str))
        expiring = cur.fetchall()
        data['expiring_count'] = cur.execute("""
            SELECT COUNT(*) FROM renewal_monitor
            WHERE status='active' AND expiry_date >= ? AND expiry_date <= ?
        """, (today_str, in_30d_str)).fetchone()[0]
        data['expiring_list'] = [
            f"{r['applicant_name'] or '无客户'} - {r['trademark_name'] or '无名称'} - {r['expiry_date']} - 剩{int(r['days_left'])}天"
            for r in expiring
        ]

        # 2. 宽展期（到期后6个月内），最多取10条
        cur.execute("""
            SELECT applicant_name, trademark_name, expiry_date,
                   julianday(?) - julianday(expiry_date) AS days_over
            FROM renewal_monitor
            WHERE status='active' AND expiry_date < ? AND expiry_date >= ?
            ORDER BY expiry_date DESC
            LIMIT 10
        """, (today_str, today_str, six_months_ago_str))
        grace_list = cur.fetchall()
        data['grace_count'] = cur.execute("""
            SELECT COUNT(*) FROM renewal_monitor
            WHERE status='active' AND expiry_date < ? AND expiry_date >= ?
        """, (today_str, six_months_ago_str)).fetchone()[0]
        data['grace_list'] = [
            f"{r['applicant_name'] or '无客户'} - {r['trademark_name'] or '无名称'} - {r['expiry_date']} - 已过期{int(r['days_over'])}天"
            for r in grace_list
        ]

        # 3. 到期预警为0时，取最近一件到期
        data['nearest_expiry'] = None
        if data['expiring_count'] == 0:
            cur.execute("""
                SELECT expiry_date, trademark_name,
                       julianday(expiry_date) - julianday(?) AS days_left
                FROM renewal_monitor
                WHERE status='active' AND expiry_date > ?
                ORDER BY expiry_date ASC
                LIMIT 1
            """, (today_str, today_str))
            nearest = cur.fetchone()
            if nearest:
                data['nearest_expiry'] = {
                    'date': nearest['expiry_date'],
                    'name': nearest['trademark_name'],
                    'days_left': int(nearest['days_left'])
                }

        # 4. 待确认草稿（案号 · 客户简称 · 商标名，最多5条）
        cur.execute("""
            SELECT c.case_no, COALESCE(cu.name, c.applicant_name, '无客户') as customer_name, c.trademark_name
            FROM cases c LEFT JOIN customers cu ON c.customer_id = cu.id
            WHERE c.status='draft' ORDER BY c.created_at DESC LIMIT 5
        """)
        drafts = cur.fetchall()
        data['draft_count'] = cur.execute("SELECT COUNT(*) FROM cases WHERE status='draft'").fetchone()[0]
        data['draft_list'] = [
            f"{r['case_no']} · {r['customer_name']} · {r['trademark_name'] or '无名称'}"
            for r in drafts
        ]

        # 5. 费用统计：按caliber字段区分待核定/已核定
        cur.execute("""
            SELECT
                COUNT(CASE WHEN caliber='待核定' THEN 1 END) as pending_cnt,
                COALESCE(SUM(CASE WHEN caliber='待核定' THEN amount END), 0) as pending_total,
                COUNT(CASE WHEN caliber='已核定' THEN 1 END) as confirmed_cnt,
                COALESCE(SUM(CASE WHEN caliber='已核定' THEN amount END), 0) as confirmed_total,
                COUNT(CASE WHEN caliber!='已作废' THEN 1 END) as total_cnt,
                COALESCE(SUM(CASE WHEN caliber!='已作废' THEN amount END), 0) as total_amount
            FROM fees
        """)
        fee_row = cur.fetchone()
        data['pending_fee_cnt'] = fee_row['pending_cnt']
        data['pending_fee_total'] = round(fee_row['pending_total'], 2)
        data['confirmed_fee_cnt'] = fee_row['confirmed_cnt']
        data['confirmed_fee_total'] = round(fee_row['confirmed_total'], 2)
        data['total_fee_cnt'] = fee_row['total_cnt']
        data['total_fee_amount'] = round(fee_row['total_amount'], 2)
        logger.info(f'CALIBER 待核定={data["pending_fee_cnt"]}笔/{data["pending_fee_total"]} 已核定={data["confirmed_fee_cnt"]}笔/{data["confirmed_fee_total"]} 合计={data["total_fee_cnt"]}笔/{data["total_fee_amount"]}')

        # 6. 昨日新增案件（案号 · 客户简称，最多5条）
        cur.execute("""
            SELECT c.case_no, COALESCE(cu.name, c.applicant_name, '无客户') as customer_name
            FROM cases c LEFT JOIN customers cu ON c.customer_id = cu.id
            WHERE date(c.created_at) = ? ORDER BY c.created_at DESC LIMIT 5
        """, (yesterday_str,))
        yesterday_list = cur.fetchall()
        data['yesterday_new'] = cur.execute("SELECT COUNT(*) FROM cases WHERE date(created_at) = ?", (yesterday_str,)).fetchone()[0]
        data['yesterday_list'] = [
            f"{r['case_no']} · {r['customer_name']}"
            for r in yesterday_list
        ]

        # 7. 汇总
        data['total_cases'] = cur.execute("SELECT COUNT(*) FROM cases").fetchone()[0]
        data['total_customers'] = cur.execute("SELECT COUNT(*) FROM customers").fetchone()[0]

        conn.close()
        # 日志脱敏摘要，不记录客户名/商标名/案号
        logger.info(f'DIGEST 到期预警={data["expiring_count"]}件 宽展期={data["grace_count"]}件 待确认={data["draft_count"]}件 待核定={data["pending_fee_cnt"]}笔/{data["pending_fee_total"]} 昨日新增={data["yesterday_new"]}件 在办={data["total_cases"]}件 客户={data["total_customers"]}位')
        return data
    except Exception as e:
        logger.error(f'数据库查询失败: {str(e)}', exc_info=True)
        sys.exit(1)

def fmt_money(num):
    """千分位格式化金额，去掉多余小数零"""
    s = f"{num:,.0f}" if num == int(num) else f"{num:,.2f}".rstrip('0').rstrip('.')
    return s

def build_message(data):
    """构建markdown消息体"""
    lines = []
    lines.append(f"# 天盛知合 · 今日待办")
    lines.append(f"**{data['today']} {data['weekday']}**")
    lines.append("")

    # 到期预警（橙色warning标色）
    lines.append(f"### ⏰ <font color=\"warning\">到期预警：{data['expiring_count']}件（30天内）</font>")
    if data['expiring_count'] == 0:
        if data['nearest_expiry']:
            lines.append(f"> 30天内无到期；最近一件 {data['nearest_expiry']['date']}（{data['nearest_expiry']['name']}，剩{data['nearest_expiry']['days_left']}天）")
        else:
            lines.append("> 无")
    else:
        for item in data['expiring_list']:
            lines.append(f"- <font color=\"warning\">{item}</font>")
        if data['expiring_count'] > 10:
            lines.append(f"- <font color=\"warning\">...另有{data['expiring_count'] - 10}条</font>")
    lines.append("")

    # 宽展期（逐条列出）
    lines.append(f"### ⚠️ 宽展期：{data['grace_count']}件")
    if data['grace_count'] == 0:
        lines.append("> 无")
    else:
        for item in data['grace_list']:
            lines.append(f"- {item}")
        if data['grace_count'] > 10:
            lines.append(f"- ...另有{data['grace_count'] - 10}条")
    lines.append("")

    # 待确认草稿
    lines.append(f"### 📝 待确认：{data['draft_count']}件草稿")
    if data['draft_count'] == 0:
        lines.append("> 无")
    else:
        for no in data['draft_list']:
            lines.append(f"- {no}")
        if data['draft_count'] > 5:
            lines.append(f"- ...等共{data['draft_count']}件")
    lines.append("")

    # 待核定费用
    lines.append(f"### 💰 待核定费用：{data['pending_fee_cnt']}笔 ¥{fmt_money(data['pending_fee_total'])}（已核定 {data['confirmed_fee_cnt']}笔 ¥{fmt_money(data['confirmed_fee_total'])}）")
    if data['pending_fee_cnt'] == 0 and data['confirmed_fee_cnt'] == 0:
        lines.append("> 无")
    lines.append("")

    # 昨日新增
    lines.append(f"### 📥 昨日新增：{data['yesterday_new']}件")
    if data['yesterday_new'] == 0:
        lines.append("> 无")
    else:
        for item in data['yesterday_list']:
            lines.append(f"- {item}")
        if data['yesterday_new'] > 5:
            lines.append(f"- ...等共{data['yesterday_new']}件")
    lines.append("")

    # 汇总行
    lines.append(f"---\n当前在办 **{data['total_cases']}** 件 / 客户 **{data['total_customers']}** 位")

    msg = '\n'.join(lines)
    # 长度截断
    if len(msg) > MAX_MSG_LEN:
        msg = msg[:MAX_MSG_LEN - 50] + "\n\n（内容过长已截断，完整数据请登录系统查看）"
    return msg

def send_webhook(webhook, msg, logger):
    """发送企微消息，重试3次"""
    masked = mask_webhook(webhook)
    payload = {
        'msgtype': 'markdown',
        'markdown': {'content': msg}
    }
    for i in range(RETRY_TIMES):
        try:
            resp = requests.post(webhook, json=payload, timeout=WEBHOOK_TIMEOUT)
            resp_json = resp.json()
            if resp.status_code == 200 and resp_json.get('errcode') == 0:
                logger.info(f'消息发送成功, webhook={masked}, 尝试次数={i+1}')
                return True
            else:
                logger.warning(f'发送失败(尝试{i+1}/{RETRY_TIMES}): status={resp.status_code}, resp={resp.text}')
        except Exception as e:
            logger.warning(f'发送异常(尝试{i+1}/{RETRY_TIMES}): {str(e)}')
        if i < RETRY_TIMES - 1:
            time.sleep(RETRY_INTERVAL)
    logger.error(f'消息发送失败，已重试{RETRY_TIMES}次, webhook={masked}')
    return False

def main():
    global args
    parser = argparse.ArgumentParser(description='商标系统每日待办摘要')
    parser.add_argument('--dry-run', action='store_true', help='只打印消息不发送')
    parser.add_argument('--test', action='store_true', help='同 --dry-run，只打印不发送')
    args = parser.parse_args()

    logger = init_logger()
    logger.info('='*50)
    logger.info('每日摘要脚本启动')

    # 加载配置
    config, is_dry_run = load_config(logger)

    # 查询数据
    data = get_db_data(logger)

    # 构建消息
    msg = build_message(data)
    logger.info(f'消息构建完成，长度={len(msg.encode("utf-8"))}字节')

    if is_dry_run:
        logger.info('DRY-RUN模式，不发送消息')
        masked_msg = mask_order_no(msg)
        print('\n' + '='*60)
        print(masked_msg)
        print('='*60 + '\n')
        sys.exit(0)

    # 正式发送
    success = send_webhook(config['webhook'], msg, logger)
    sys.exit(0 if success else 1)

if __name__ == '__main__':
    main()
