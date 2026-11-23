#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""商标系统订单提醒脚本（只读查询）：两条规则 + 推送去重。

规则1：pending 超过 2 小时未接单（alerted_at 为空才推）
规则2：accepted 超过 48 小时未完成（sla_alerted_at 为空才推）

库内时间统一存 UTC，消息展示统一转 Asia/Shanghai（+8）。
日志脱敏：只记录订单号/数量/时间，绝不写客户名称（沿用 53R3 口径）。
"""
import os
import sys
import json
import time
import sqlite3
import argparse
import logging
import requests
from logging.handlers import RotatingFileHandler

CONFIG_PATH = '/opt/trademark-web/config/notify.json'
LOG_PATH = '/var/log/trademark-order-alert.log'
DB_RO = '/opt/trademark-web/trademark.db?mode=ro'
DB_RW = '/opt/trademark-web/trademark.db'
WEBHOOK_TIMEOUT = 10
RETRY_TIMES = 3
RETRY_INTERVAL = 10
MAX_MSG_LEN = 3800
OVERDUE_HOURS = 2
SLA_HOURS = 48

TYPE_LABELS = {
    'new': '注册申请', 'renewal': '续展', 'change': '变更',
    'transfer': '转让', 'poa': '委托书',
}


def mask_webhook(url):
    if not url:
        return ''
    if 'key=' not in url:
        return '***'
    key = url.split('key=')[1]
    if len(key) <= 10:
        return f'{key[:3]}***{key[-2:]}'
    return f'https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key={key[:6]}***{key[-4:]}'


def init_logger():
    logger = logging.getLogger('order_alert')
    logger.setLevel(logging.INFO)
    handler = RotatingFileHandler(LOG_PATH, maxBytes=2 * 1024 * 1024,
                                  backupCount=5, encoding='utf-8')
    handler.setFormatter(logging.Formatter(
        '%(asctime)s [%(levelname)s] %(message)s', datefmt='%Y-%m-%d %H:%M:%S'))
    logger.addHandler(handler)
    return logger


def load_config(logger, dry_run):
    config = {'enabled': False, 'webhook': ''}
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                config.update(json.load(f))
    except Exception as e:
        logger.warning(f'配置文件加载失败，使用默认dry-run模式: {str(e)}')
    is_dry_run = dry_run or (not config.get('enabled')) or (not config.get('webhook', '').strip())
    if is_dry_run:
        logger.info(f'运行模式: DRY-RUN (dry_run={dry_run}, enabled={config.get("enabled")}, '
                    f'webhook_empty={not bool(config.get("webhook", "").strip())})')
    else:
        logger.info(f'运行模式: 正式发送, webhook={mask_webhook(config["webhook"])}')
    return config, is_dry_run


def _query(logger, sql, params, label):
    try:
        conn = sqlite3.connect(f'file:{DB_RO}', uri=True, timeout=10)
        conn.row_factory = sqlite3.Row
        rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
        conn.close()
        logger.info(f'{label} 待提醒={len(rows)}单 '
                    f'order_no={",".join(r["order_no"] for r in rows) or "-"}')
        return rows
    except Exception as e:
        logger.error(f'数据库查询失败({label}): {str(e)}', exc_info=True)
        sys.exit(1)


def fetch_overdue(logger, hours, order_id=None):
    """pending 且提交超过 hours 小时、尚未推送过提醒的订单"""
    extra = ' AND o.id = ?' if order_id else ''
    params = (f'-{hours} hours',) + ((order_id,) if order_id else ())
    return _query(logger, """
        SELECT o.id, o.order_no, o.case_type,
               o.created_at, datetime(o.created_at, '+8 hours') AS created_local,
               COALESCE(cu.name, '') AS customer_name
        FROM orders o
        LEFT JOIN customers cu ON o.customer_id = cu.id
        WHERE o.status = 'pending'
          AND COALESCE(o.source, '') <> 'test'
          AND o.created_at < datetime('now', ?)
          AND o.alerted_at IS NULL
    """ + extra + """
        ORDER BY o.created_at ASC
    """, params, 'OVERDUE')


def fetch_sla(logger, hours, order_id=None):
    """accepted 超过 hours 小时未完成、尚未推送过 SLA 提醒的订单"""
    extra = ' AND o.id = ?' if order_id else ''
    params = (f'-{hours} hours',) + ((order_id,) if order_id else ())
    return _query(logger, """
        SELECT o.id, o.order_no, o.case_type, o.assignee,
               o.accepted_at, datetime(o.accepted_at, '+8 hours') AS accepted_local,
               COALESCE(cu.name, '') AS customer_name
        FROM orders o
        LEFT JOIN customers cu ON o.customer_id = cu.id
        WHERE o.status = 'accepted'
          AND COALESCE(o.source, '') <> 'test'
          AND o.accepted_at IS NOT NULL
          AND o.accepted_at < datetime('now', ?)
          AND o.sla_alerted_at IS NULL
    """ + extra + """
        ORDER BY o.accepted_at ASC
    """, params, 'SLA')


def build_overdue_message(rows, hours):
    lines = ['# 天盛知合 · 订单超时提醒', f'**{time.strftime("%Y-%m-%d %H:%M")}**', '']
    lines.append(f'以下 **{len(rows)}** 笔订单提交超过 {hours} 小时仍未接单：')
    lines.append('')
    for r in rows:
        tlabel = TYPE_LABELS.get(r.get('case_type') or '', r.get('case_type') or '—')
        lines.append(f'- **{r["order_no"]}** · {r["customer_name"] or "未知客户"}')
        lines.append(f'  提交 {r["created_local"] or "—"} · 类型 {tlabel}')
    lines.append('')
    lines.append('> 请登录工作台 → 订单 接单处理')
    return _trim('\n'.join(lines))


def build_sla_message(rows, hours):
    lines = ['# 天盛知合 · 订单 SLA 预警', f'**{time.strftime("%Y-%m-%d %H:%M")}**', '']
    lines.append(f'以下 **{len(rows)}** 笔订单已接单超过 {hours} 小时仍未完成：')
    lines.append('')
    for r in rows:
        lines.append(f'- **{r["order_no"]}** · {r["customer_name"] or "未知客户"}')
        lines.append(f'  接单 {r["accepted_local"] or "—"} · 处理人 {r["assignee"] or "未填写"}')
    lines.append('')
    lines.append('> 请登录工作台 → 订单 跟进处理或转派')
    return _trim('\n'.join(lines))


def _trim(msg):
    if len(msg) > MAX_MSG_LEN:
        return msg[:MAX_MSG_LEN - 50] + '\n\n（内容过长已截断，请登录系统查看）'
    return msg


def send_webhook(webhook, msg, logger):
    masked = mask_webhook(webhook)
    payload = {'msgtype': 'markdown', 'markdown': {'content': msg}}
    for i in range(RETRY_TIMES):
        try:
            resp = requests.post(webhook, json=payload, timeout=WEBHOOK_TIMEOUT)
            resp_json = resp.json()
            if resp.status_code == 200 and resp_json.get('errcode') == 0:
                logger.info(f'消息发送成功, webhook={masked}, 尝试次数={i + 1}')
                return True
            logger.warning(f'发送失败(尝试{i + 1}/{RETRY_TIMES}): status={resp.status_code}, resp={resp.text}')
        except Exception as e:
            logger.warning(f'发送异常(尝试{i + 1}/{RETRY_TIMES}): {str(e)}')
        if i < RETRY_TIMES - 1:
            time.sleep(RETRY_INTERVAL)
    logger.error(f'消息发送失败，已重试{RETRY_TIMES}次, webhook={masked}')
    return False


def mark_alerted(column, ids, logger):
    """推送成功后落去重标记（同一单只推一次）"""
    if not ids:
        return
    try:
        conn = sqlite3.connect(DB_RW, timeout=10)
        conn.execute(
            f"UPDATE orders SET {column}=datetime('now') WHERE id IN ({','.join('?' * len(ids))})",
            ids
        )
        conn.commit()
        conn.close()
        logger.info(f'已写入 {column}: {len(ids)} 单')
    except Exception as e:
        logger.error(f'写入 {column} 失败: {str(e)}', exc_info=True)


def main():
    parser = argparse.ArgumentParser(description='商标系统订单提醒')
    parser.add_argument('--dry-run', action='store_true', help='只打印消息不发送、不写去重标记')
    parser.add_argument('--hours', type=int, default=OVERDUE_HOURS,
                        help=f'未接单超时阈值（小时，默认 {OVERDUE_HOURS}；仅测试时调小）')
    parser.add_argument('--sla-hours', type=int, default=SLA_HOURS,
                        help=f'已接单未完成阈值（小时，默认 {SLA_HOURS}）')
    parser.add_argument('--order-id', type=int, default=None,
                        help='只处理指定订单（人工补推/自检用）')
    parser.add_argument('--test', action='store_true',
                        help='自检模式：只查询并打印，绝不发群、不写 alerted_at/sla_alerted_at')
    args = parser.parse_args()

    logger = init_logger()
    logger.info('=' * 50)
    logger.info('订单提醒脚本启动')

    config, is_dry_run = load_config(logger, args.dry_run)
    overdue = fetch_overdue(logger, args.hours, args.order_id)
    sla = fetch_sla(logger, args.sla_hours, args.order_id)

    total = len(overdue) + len(sla)
    if args.test:
        print(f'DRY_RUN: 命中 {total} 条')
        for r in overdue:
            print(f'DRY_RUN: OVERDUE {r["order_no"]}')
        for r in sla:
            print(f'DRY_RUN: SLA {r["order_no"]}')
        logger.info(f'--test 自检模式，命中 {total} 单，不发送、不写去重标记')
        return

    print(f'{total} 单待提醒')
    if not overdue and not sla:
        logger.info('0 单待提醒，跳过发送')
        return

    if overdue:
        msg = build_overdue_message(overdue, args.hours)
        logger.info(f'超时消息构建完成，订单={len(overdue)}单，长度={len(msg.encode("utf-8"))}字节')
        if is_dry_run:
            logger.info('DRY-RUN模式，不发送消息（超时规则）')
            print('\n' + '=' * 60)
            print(msg)
            print('=' * 60 + '\n')
        elif send_webhook(config['webhook'], msg, logger):
            mark_alerted('alerted_at', [r['id'] for r in overdue], logger)
        else:
            sys.exit(1)

    if sla:
        msg = build_sla_message(sla, args.sla_hours)
        logger.info(f'SLA消息构建完成，订单={len(sla)}单，长度={len(msg.encode("utf-8"))}字节')
        if is_dry_run:
            logger.info('DRY-RUN模式，不发送消息（SLA规则）')
            print('\n' + '=' * 60)
            print(msg)
            print('=' * 60 + '\n')
        elif send_webhook(config['webhook'], msg, logger):
            mark_alerted('sla_alerted_at', [r['id'] for r in sla], logger)
        else:
            sys.exit(1)


if __name__ == '__main__':
    main()
