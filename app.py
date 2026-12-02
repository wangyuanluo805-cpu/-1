from flask import Flask, render_template, request, redirect, url_for, make_response, jsonify, send_file
from models import (get_db, init_db, import_goods_from_xlsx, ensure_customer,
                    generate_deadlines, backfill_customers, get_case_marks, replace_case_marks)
from auth import hash_password, verify_password, is_legacy_hash, make_token, verify_token, login_required, admin_required, api_login_required, api_admin_required, role_required
from utils.crypto import encrypt_field, decrypt_field, mask_field, lookup_hash
from werkzeug.utils import secure_filename
from PIL import Image
import hashlib
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, Color
from openpyxl.utils import get_column_letter
import io
import os
import zipfile
import re
import time
import random
import json
import uuid
import secrets
import datetime


# ─── 57ZF 价格唯一真源（前端经 GET /trademark/api/pricing 取同一份口径）───
PRICING = {
    '标准': {'base': 800, 'extra': 80, 'included': 10},
    '无忧': {'base': 1300, 'extra': 130, 'included': 10},
}


def _price_plan(package):
    return PRICING['无忧'] if (package or '').strip() == '无忧' else PRICING['标准']


def _calc_fee(package, cat_counts):
    """cat_counts = {category: 项数}；只算不读写库。"""
    plan = _price_plan(package)
    total = 0.0
    for n in (cat_counts or {}).values():
        n = int(n or 0)
        total += plan['base'] + max(0, n - plan['included']) * plan['extra']
    return round(total, 2)


# ─── 57X 登录失败限流（内存滑动窗口 + 失败审计，按 ip+username 组合）───
_LOGIN_FAILS = {}          # key = "ip|username" -> [窗口内失败时间戳, ...]
_LOGIN_LOCKED = {}         # key = "ip|username" -> 解锁时间戳
LOGIN_MAX_FAILS = 5
LOGIN_WINDOW_SEC = 600
LOGIN_LOCK_SEC = 900


def _client_ip():
    # caddy 默认追加 X-Forwarded-For，第一段可被客户端伪造，故取末段（caddy 追加段才可信）；
    # 直连（无上游追加）时末段即客户端自报值，属已知局限——生产流量一律经 caddy，实际风险已消除。
    xff = request.headers.get('X-Forwarded-For', '')
    if xff:
        return xff.split(',')[-1].strip()
    return request.remote_addr or ''


def _login_key(username):
    return "%s|%s" % (_client_ip(), username)


def _login_fails_pruned(key):
    """返回窗口内失败时间戳，并剔除超过 LOGIN_WINDOW_SEC 的旧记录"""
    now = time.time()
    lst = _LOGIN_FAILS.get(key)
    if not lst:
        return []
    lst = [t for t in lst if now - t < LOGIN_WINDOW_SEC]
    if lst:
        _LOGIN_FAILS[key] = lst
    else:
        _LOGIN_FAILS.pop(key, None)
    return lst


def _audit_login_fail(ip, username):
    """写一条登录失败审计（user_id=0，FK 未启用可写 0）"""
    try:
        db = get_db()
        db.execute(
            "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
            "VALUES (?,?,?,?,?,?)",
            (0, username or '', '登录失败', 'user', 0,
             json.dumps({'ip': ip, 'username': username}, ensure_ascii=False))
        )
        db.commit()
        db.close()
    except Exception:
        pass

app = Flask(__name__, static_url_path='/trademark/static')
_secret = os.environ.get('TRADEMARK_SECRET', '')
_is_production = os.environ.get('PRODUCTION', '0') == '1'
_is_debug = os.environ.get('FLASK_DEBUG', '0') == '1'
if not _secret:
    if _is_debug and not _is_production:
        _secret = 'tiansheng-trademark-2026-dev-only'
        print('[WARN] TRADEMARK_SECRET 未设置，使用开发默认值。生产环境请务必设置环境变量。')
    else:
        raise RuntimeError('TRADEMARK_SECRET 环境变量未设置，拒绝启动。生产环境请务必设置强随机密钥。')
app.secret_key = _secret


@app.route('/trademark/api/pricing')
def api_pricing():
    """57ZF 价格唯一真源（只读，无需登录）"""
    return jsonify(PRICING)


@app.after_request
def add_security_headers(resp):
    resp.headers['X-Content-Type-Options'] = 'nosniff'
    resp.headers['X-Frame-Options'] = 'SAMEORIGIN'
    resp.headers['Referrer-Policy'] = 'strict-origin-when-cross-origin'
    resp.headers['Content-Security-Policy'] = "default-src 'self'; script-src 'self' 'unsafe-inline' 'unsafe-eval'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self'; frame-src 'self'; connect-src 'self'"
    return resp


@app.teardown_appcontext
def close_db(error):
    """每个请求结束后自动关闭数据库连接"""
    from flask import g
    db = g.pop('_trademark_db', None)
    if db is not None:
        db.close()

_goods_paths = [
    os.path.join(os.path.dirname(__file__), '分类数据', 'goods_database_new.xlsx'),
    os.path.join(os.path.dirname(__file__), '..', '分类数据', 'goods_database_new.xlsx'),
]
GOODS_XLSX = next((p for p in _goods_paths if os.path.exists(p)), _goods_paths[0])
PRIVATE_DIR = os.path.join(os.path.dirname(__file__), 'private')
UPLOAD_FOLDER = os.path.join(PRIVATE_DIR, 'attachments')
LEGACY_UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')  # 历史图样遗留目录（只读回退，不对外公开）
CERTS_DIR = os.path.join(PRIVATE_DIR, 'certs')
STATIC_FOLDER = os.path.join(os.path.dirname(__file__), 'static')
CLASSIFY_IMAGE_DIR = UPLOAD_FOLDER  # 下单页图样也进 private/attachments（脱离 static）
CLASSIFY_IMAGE_URL_PREFIX = '/trademark/classify-image/'
ALLOWED_EXTENSIONS = {'jpg', 'jpeg', 'png', 'pdf'}
MAX_FILE_SIZE = 200 * 1024  # 200KB（图片）
PDF_MAX_SIZE = 5 * 1024 * 1024  # 5MB（PDF）

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CERTS_DIR, exist_ok=True)


def _encrypt_case_creds(d):
    """对 cases 行 dict 的 credit_code/id_number 加密，返回新 dict（不污染原 dict）。

    已加密（v1. 前缀）或空值保持原样，避免二次加密。
    """
    out = dict(d)
    cc = (out.get('credit_code') or '')
    if cc and not str(cc).startswith('v1.'):
        out['credit_code'] = encrypt_field(str(cc).strip())
    idn = (out.get('id_number') or '')
    if idn and not str(idn).startswith('v1.'):
        out['id_number'] = encrypt_field(str(idn).strip())
    return out


def _decrypt_case_creds(d):
    """对 cases 行 dict 的 credit_code/id_number 解密，返回新 dict。

    decrypt_field 对非 v1. 明文幂等返回原值，故可安全用于所有读取点。
    """
    out = dict(d)
    if out.get('credit_code'):
        out['credit_code'] = decrypt_field(out['credit_code'])
    if out.get('id_number'):
        out['id_number'] = decrypt_field(out['id_number'])
    return out


@app.route('/favicon.ico')
@app.route('/trademark/favicon.ico')
def favicon_ico():
    return send_file(os.path.join(STATIC_FOLDER, 'favicon.ico'))


@app.route('/favicon.svg')
@app.route('/trademark/favicon.svg')
def favicon_svg():
    return send_file(os.path.join(STATIC_FOLDER, 'favicon.svg'), mimetype='image/svg+xml')


@app.errorhandler(404)
def handle_404(e):
    token = request.cookies.get('trademark_token')
    payload = verify_token(token) if token else None
    home_url = '/trademark/customer/' if payload and payload.get('role') == 'client' else '/trademark/'
    return render_template('404.html', home_url=home_url), 404

# SMS: DEV_MODE 下直接返回验证码，正式环境需配 ALIBABA_CLOUD_ACCESS_KEY_ID / ALIBABA_CLOUD_ACCESS_KEY_SECRET
SMS_DEV_MODE = not (os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_ID') and os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_SECRET'))
SMS_SIGN_NAME = os.environ.get('SMS_SIGN_NAME', '天盛知合')
SMS_TEMPLATE_CODE = os.environ.get('SMS_TEMPLATE_CODE', 'SMS_335075303')


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def _image_filepath(value):
    """商标图样磁盘路径：兼容 token URL(/trademark/file/)、旧文件名(uploads/)、下单页图样 URL(classify-image/)"""
    value = str(value or '').strip()
    if not value:
        return ''
    if value.startswith('/trademark/file/'):
        token = value.rsplit('/', 1)[-1]
        db = get_db()
        row = db.execute("SELECT filepath FROM file_tokens WHERE token=?", (token,)).fetchone()
        db.close()
        return row['filepath'] if row else ''
    if value.startswith(CLASSIFY_IMAGE_URL_PREFIX):
        rel = value[len(CLASSIFY_IMAGE_URL_PREFIX):]
        parts = [p for p in rel.replace('\\', '/').split('/') if p and p not in ('.', '..')]
        return os.path.join(CLASSIFY_IMAGE_DIR, *parts)
    fname = secure_filename(value)
    primary = os.path.join(UPLOAD_FOLDER, fname)
    if os.path.isfile(primary):
        return primary
    legacy = os.path.join(LEGACY_UPLOAD_FOLDER, fname)
    if os.path.isfile(legacy):
        return legacy
    return primary


def _image_url(value):
    value = str(value or '').strip()
    if not value:
        return ''
    if value.startswith('/') or value.startswith('http://') or value.startswith('https://'):
        return value
    return '/trademark/uploads/' + value


app.jinja_env.filters['img_url'] = _image_url


def _process_image_file(file, filename, max_px=800):
    """保存并处理商标图样：尺寸校验(≥400px)、等比缩放、转JPG、清EXIF、控200KB。
    返回 (最终文件名, 错误信息)；成功时错误信息为 None。"""
    file.seek(0, 2)
    size = file.tell()
    file.seek(0)
    if size > MAX_FILE_SIZE:
        return None, f'文件不能超过 200KB（当前 {size//1024}KB）'

    ext = filename.rsplit('.', 1)[-1].lower()
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    file.save(filepath)

    try:
        img = Image.open(filepath)
        w, h = img.size
        if w < 400 or h < 400:
            os.remove(filepath)
            return None, f'图片尺寸不足（当前 {w}×{h}px），商标图样各边须 ≥400px'
        if w > max_px or h > max_px:
            ratio = min(max_px / w, max_px / h)
            img = img.resize((int(w * ratio), int(h * ratio)), Image.LANCZOS)
        if img.mode in ('RGBA', 'LA', 'P', 'CMYK'):
            img = img.convert('RGB')
        elif img.mode == 'L':
            img = img.convert('RGB')

        jpg_filename = filename.rsplit('.', 1)[0] + '.jpg'
        jpg_filepath = os.path.join(UPLOAD_FOLDER, jpg_filename)
        if ext != 'jpg':
            os.remove(filepath)
            filepath = jpg_filepath
            filename = jpg_filename
        elif jpg_filepath != filepath:
            os.rename(filepath, jpg_filepath)
            filepath = jpg_filepath

        for quality in [92, 80, 70, 60]:
            img.save(filepath, 'JPEG', quality=quality)
            if os.path.getsize(filepath) <= MAX_FILE_SIZE:
                break
        if os.path.getsize(filepath) > MAX_FILE_SIZE:
            os.remove(filepath)
            return None, '图片处理后仍超过200KB，请使用更小的图片'
    except Exception as e:
        if os.path.exists(filepath):
            os.remove(filepath)
        return None, f'图片处理失败：{str(e)}'

    return filename, None


def _check_magic(file, ext):
    """校验文件头 magic number 与扩展名一致。JPEG=FFD8FF、PNG=89504E47、PDF=25504446"""
    expect = {'jpg': b'\xff\xd8\xff', 'jpeg': b'\xff\xd8\xff',
              'png': b'\x89PNG', 'pdf': b'%PDF'}.get((ext or '').lower())
    if not expect:
        return False, '不支持的文件类型'
    file.seek(0)
    head = file.read(4)
    file.seek(0)
    if not head.startswith(expect):
        return False, f'文件内容与 .{ext} 扩展名不符，已拒绝'
    return True, None


def _store_upload(file, customer_id, max_px=1500, kind='brand'):
    """校验魔数 → 落盘 private（UUID4 名）→ 建 token。返回 (url, 错误)；失败 url 为 None。
    kind='brand'   商标图样：≥400px / ≤200KB / 转 JPG（原行为，不得改动）
    kind='voucher' 收款凭证：保留原图（PNG/JPG 不转换不压缩、PDF 原样），上限 5MB"""
    user = getattr(request, 'current_user', None)
    ip = request.remote_addr or ''
    ua = (request.headers.get('User-Agent') or '')[:200]
    original = file.filename or ''
    ext = original.rsplit('.', 1)[-1].lower() if '.' in original else ''
    file.seek(0, 2)
    size = file.tell()
    file.seek(0)

    def _reject(err):
        if user:
            _audit(user, '上传拒绝', 'file', None,
                   f'reason={err} filename={original} size={size} content_type={ext} ip={ip} ua={ua}')
        return None, err

    if ext not in ALLOWED_EXTENSIONS:
        return _reject('仅支持 JPG / PNG / PDF 格式')
    ok, err = _check_magic(file, ext)
    if not ok:
        return _reject(err)

    if ext == 'pdf':
        if size > PDF_MAX_SIZE:
            return _reject('文件超过 5MB，请压缩后重试')
        fname = uuid.uuid4().hex + '.pdf'
        fpath = os.path.join(CERTS_DIR, fname)
        file.save(fpath)
    elif kind == 'voucher':
        if size > PDF_MAX_SIZE:
            return _reject('凭证文件超过 5MB，请压缩后重试')
        fname = uuid.uuid4().hex + '.' + ('jpg' if ext == 'jpeg' else ext)
        fpath = os.path.join(CERTS_DIR, fname)
        file.save(fpath)
    else:
        fname = uuid.uuid4().hex + '.jpg'
        final_name, err = _process_image_file(file, fname, max_px=max_px)
        if err:
            return _reject(err)
        fpath = os.path.join(UPLOAD_FOLDER, final_name)

    token = secrets.token_hex(16)
    db = get_db()
    db.execute("INSERT INTO file_tokens (token, filepath, customer_id, original_name) VALUES (?,?,?,?)",
               (token, fpath, customer_id, original))
    db.commit()
    db.close()
    if user:
        _audit(user, '文件上传', 'file', token,
               f'filename={original} size={size} content_type={ext} ip={ip} ua={ua}')
    return '/trademark/file/' + token, None


def next_case_no(agent_org='', case_type='new'):
    """智能编号：{机构前缀}-{类型}{YYYYMMDD}{日流水号:02d}"""
    # 机构前缀
    if '智享' in (agent_org or ''):
        prefix = 'ZX'
    else:
        prefix = 'BY'
    # 类型
    type_map = {'renewal': 'XZ', 'new': 'IP', 'change': 'BG', 'transfer': 'ZR'}
    type_code = type_map.get(case_type, 'IP')
    today = time.strftime('%Y%m%d')
    prefix_today = f'{prefix}-{type_code}{today}'

    db = get_db()
    row = db.execute(
        "SELECT case_no FROM cases WHERE case_no LIKE ? ORDER BY case_no DESC LIMIT 1",
        (f'{prefix_today}%',)
    ).fetchone()
    db.close()

    if row:
        m = re.search(r'(\d{2})$', row['case_no'])
        if m:
            num = int(m.group(1)) + 1
        else:
            num = 1
    else:
        num = 1
    return f'{prefix_today}{num:02d}'


def next_order_no(db=None):
    """订单编号：BY-DD{YYYYMMDD}{日流水号:03d}（可传入调用方连接，避免写事务期间另开连接）"""
    own = db is None
    if own:
        db = get_db()
    prefix_today = 'BY-DD' + time.strftime('%Y%m%d')
    row = db.execute(
        "SELECT order_no FROM orders WHERE order_no LIKE ? ORDER BY order_no DESC LIMIT 1",
        (f'{prefix_today}%',)
    ).fetchone()
    if own:
        db.close()
    num = 1
    if row:
        m = re.search(r'(\d{3})$', row['order_no'])
        if m:
            num = int(m.group(1)) + 1
    if num >= 1000:
        print('当日流水溢出，需人工处理')
        raise ValueError('当日流水溢出，需人工处理')
    return f'{prefix_today}{num:03d}'


def to_local_str(ts):
    """UTC 时间字符串 → Asia/Shanghai（+8）展示字符串（YYYY-MM-DD HH:MM）"""
    if not ts:
        return ''
    try:
        from datetime import datetime as _dt, timedelta as _td
        return (_dt.strptime(str(ts)[:19], '%Y-%m-%d %H:%M:%S') + _td(hours=8)).strftime('%Y-%m-%d %H:%M')
    except ValueError:
        return str(ts)[:16]


# ─── 审计日志辅助 ─────────────────────────────

def _audit(user, action, target_type, target_id=None, details=''):
    """记录操作审计日志（内部函数，非阻塞）"""
    try:
        db = get_db()
        db.execute(
            "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) VALUES (?, ?, ?, ?, ?, ?)",
            (user['user_id'], user.get('username', ''), action, target_type, target_id, details)
        )
        db.commit()
        db.close()
    except Exception:
        pass


# ─── 费用自动入账辅助 ───────────────────────────

def _auto_case_fee(db, case_id, fee_total, package='', mark_type='',
                   cat_count=None, item_count=None):
    """建单时按前端提交的应付总额写一条应收；已有记录则跳过。57X 观察模式：复算仅审计不改金额。"""
    try:
        amount = float(fee_total)
    except (TypeError, ValueError):
        return
    if amount <= 0:
        return
    if db.execute("SELECT 1 FROM fees WHERE case_id=? LIMIT 1", (case_id,)).fetchone():
        return
    if cat_count is None:
        cat_count = db.execute(
            "SELECT COUNT(*) FROM case_categories WHERE case_id=?", (case_id,)).fetchone()[0]
    if item_count is None:
        item_count = db.execute(
            "SELECT COUNT(*) FROM case_items WHERE case_id=?", (case_id,)).fetchone()[0]
    # 57X 服务端金额复算（观察模式，仅审计不改金额）
    # 57ZF 口径统一走 PRICING + _calc_fee（与 GET /trademark/api/pricing 同源）
    # J1A-2a：多标案按「每标 category→项数」分别 _calc_fee 后求和；无 case_marks 时退回全案口径
    _pkg = '无忧' if (package or '').strip() == '无忧' else '标准'
    _marks = db.execute(
        "SELECT id FROM case_marks WHERE case_id=? ORDER BY sort_order, id", (case_id,)).fetchall()
    if _marks:
        _cat_count = 0
        _item_count = 0
        _expected = 0.0
        for _m in _marks:
            _rows = db.execute(
                "SELECT category, COUNT(*) c FROM case_items WHERE case_id=? AND mark_id=? GROUP BY category",
                (case_id, _m['id'])).fetchall()
            _cat_count += len(_rows)
            _item_count += sum(r['c'] for r in _rows)
            _expected += _calc_fee(_pkg, {r['category']: r['c'] for r in _rows})
        _expected = round(_expected, 2)
    else:
        _rows = db.execute(
            "SELECT category, COUNT(*) c FROM case_items WHERE case_id=? GROUP BY category",
            (case_id,)).fetchall()
        _cat_count = len(_rows)
        _item_count = sum(r['c'] for r in _rows)
        _expected = _calc_fee(_pkg, {r['category']: r['c'] for r in _rows})
    # 57X-R3 守卫：无商品明细则无法复算（api_case_save 路径不写 case_items/case_categories），
    # 此时任何复算都是伪值，一律跳过审计，避免假差异污染 audit_log。
    _can_recalc = (_cat_count > 0 and _item_count > 0)
    if _can_recalc and abs(_expected - round(amount, 2)) > 0.01:
        try:
            _urow = db.execute("SELECT user_id FROM cases WHERE id=?", (case_id,)).fetchone()
            _uid = (_urow['user_id'] if _urow else 0) or 0
        except Exception:
            _uid = 0
        db.execute(
            "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
            "VALUES (?,?,?,?,?,?)",
            (_uid, '', '金额不一致', 'case', case_id,
             json.dumps({'传入值': round(amount, 2), '复算值': _expected, 'package': _pkg,
                         'cat_count': _cat_count, 'item_count': _item_count}, ensure_ascii=False))
        )
    if cat_count and item_count:
        desc = "{}套餐·商标注册代理费（{}类{}项，{}）".format(
            package or '标准', cat_count, item_count, mark_type or '文字')
    else:
        desc = "{}套餐·商标注册代理费（类别项数待补录，{}）".format(
            package or '标准', mark_type or '文字')
    db.execute(
        "INSERT INTO fees (case_id, description, fee_type, amount, paid, notes, fee_date) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (case_id, desc, '代理费', round(amount, 2), 0, '订单提交自动生成',
         datetime.date.today().isoformat())
    )


def _primary_mark_id(db, case_id, create_if_missing=True):
    """取案件首标 id；无标且 create_if_missing 时按 cases 现有商标信息补建 1 个标。

    用于写入 case_categories / case_items 时保证 mark_id 非空（新 PK 语义下 NULL 会破坏唯一性）。
    """
    row = db.execute(
        "SELECT id FROM case_marks WHERE case_id=? ORDER BY sort_order, id LIMIT 1",
        (case_id,)).fetchone()
    if row:
        return row['id']
    if not create_if_missing:
        return None
    c = db.execute(
        "SELECT trademark_name, trademark_type, trademark_image FROM cases WHERE id=?",
        (case_id,)).fetchone()
    if not c:
        return None
    cur = db.execute(
        "INSERT INTO case_marks (case_id, trademark_name, mark_type, trademark_image, sort_order) "
        "VALUES (?,?,?,?,0)",
        (case_id, c['trademark_name'] or '', '', c['trademark_image'] or ''))
    return cur.lastrowid


# ─── DOCX 生成辅助 ──────────────────────────────

def _gen_confirm_docx(case, items, category):
    """生成确认书 DOCX，返回 BytesIO"""
    from docx import Document
    from docx.shared import Cm, Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(14)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('商标注册确认书')
    run.font.name = '黑体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(18)
    run.bold = True

    # 编号（右对齐）
    no = doc.add_paragraph()
    no.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    no.add_run(f'编号：{case["case_no"]}-{category}').font.size = Pt(12)

    # 申请人信息
    doc.add_paragraph(f'申请人名称：{case["applicant_name"] or ""}')
    doc.add_paragraph(f'申请人地址：{case["applicant_address"] or ""}')

    # 类别 + 商标名称
    p = doc.add_paragraph()
    p.add_run(f'以下是您需注册的第{category}类商标（名称）')
    r = p.add_run(case['trademark_name'] or '')
    r.underline = True

    doc.add_paragraph('所选择使用商品列表及商标图样：')

    # 双栏表格
    table = doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    # 左栏：商品
    left = table.cell(0, 0)
    left.width = Cm(8)
    for i, item in enumerate(items, 1):
        p = left.add_paragraph(f'{i}. {item["goods_name"]}  {item["goods_code"]}')
        if i == len(items):
            p.add_run('（截止）')
    # 右栏：商标图样
    right = table.cell(0, 1)
    right.width = Cm(11)
    tp = right.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = tp.add_run('商标样稿')
    tr.font.name = '黑体'
    tr.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    tr.font.size = Pt(14)
    if case.get('trademark_image'):
        img_path = _image_filepath(case['trademark_image'])
        if os.path.exists(img_path):
            rp = right.add_paragraph()
            rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rp.add_run().add_picture(img_path, width=Inches(2.76))
    elif case.get('trademark_name') and str(case['trademark_name']).strip():
        rp = right.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        tr2 = rp.add_run(str(case['trademark_name']).strip())
        tr2.font.name = '黑体'
        tr2.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        tr2.font.size = Pt(36)
        tr2.bold = True

    # 签章
    doc.add_paragraph('请商标申请人确认无修改意见后，请签章：')
    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sr = sp.add_run('________________________')

    p = doc.add_paragraph('备注：以自然人名义申请的须本人签字；以企业名义申请的须加盖公章。')
    p.runs[0].font.size = Pt(12)
    doc.add_paragraph('')

    # 代理机构 + 日期
    ap = doc.add_paragraph()
    ap.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ap.add_run('吉林省博元天盛知识产权服务有限公司')
    dp = doc.add_paragraph()
    dp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fd = case.get('fill_date', '')
    if fd:
        dp.add_run(f'日期：{fd[:4]}年{fd[5:7]}月{fd[8:10]}日')
    else:
        dp.add_run('日期：________年____月____日')

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def _gen_power_attorney_docx(case):
    """基于模板生成委托书 DOCX，返回 BytesIO"""
    from docx import Document
    from docx.shared import Pt
    from docx.oxml.ns import qn

    template_path = os.path.join(os.path.dirname(__file__), 'templates', '百慕达24类-委托书.docx')
    doc = Document(template_path)
    table = doc.tables[0]

    # 委托人 [0,1]
    table.cell(0, 1).text = case.get('applicant_name', '')
    # 代理机构 [1,3]
    table.cell(1, 3).text = case.get('agent_org', '')
    # 代理商标名 [1,9] - 图形→图形商标
    tm_name = case.get('trademark_name', '')
    if not tm_name and case.get('trademark_image'):
        tm_name = '图形商标'
    table.cell(1, 9).text = tm_name
    # 委托人地址 [25,2]
    table.cell(25, 2).text = case.get('applicant_address', '')
    # 联系人 [26,2]
    table.cell(26, 2).text = case.get('contact_person', '')
    # 电话 [27,2]
    table.cell(27, 2).text = case.get('contact_phone', '')
    # 邮编 [28,2]
    table.cell(28, 2).text = case.get('zip_code', '')
    # 日期 [28,7]
    fd = case.get('fill_date', '')
    if fd:
        table.cell(28, 7).text = f'{fd[:4]}年{int(fd[5:7])}月{int(fd[8:10])}日'
    else:
        table.cell(28, 7).text = ''

    # 统一字体：表格全部单元格设为宋体
    font_name = '宋体'
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = font_name
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def _docx_to_pdf(docx_bytes):
    """LibreOffice headless 转 PDF，失败返回 None"""
    import subprocess
    import tempfile
    import logging

    docx_path = None
    outdir = None
    try:
        with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
            tmp.write(docx_bytes)
            docx_path = tmp.name

        outdir = tempfile.mkdtemp()
        result = subprocess.run(
            ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx_path],
            timeout=30, capture_output=True
        )

        pdf_name = os.path.basename(docx_path).replace('.docx', '.pdf')
        pdf_path = os.path.join(outdir, pdf_name)

        if not os.path.exists(pdf_path):
            logging.error(f"LibreOffice PDF 转换失败: {result.stderr.decode() if result.stderr else 'PDF 文件未生成'}")
            return None

        with open(pdf_path, 'rb') as f:
            pdf_bytes = f.read()
        return pdf_bytes

    except (subprocess.TimeoutExpired, FileNotFoundError, OSError) as e:
        logging.error(f"LibreOffice PDF 转换异常: {e}")
        return None
    finally:
        if docx_path and os.path.exists(docx_path):
            try: os.unlink(docx_path)
            except OSError: pass
        if outdir and os.path.exists(outdir):
            try: os.unlink(os.path.join(outdir, os.path.basename(docx_path or 'x').replace('.docx', '.pdf')))
            except OSError: pass
            try: os.rmdir(outdir)
            except OSError: pass


# ─── 页面路由 ───────────────────────────────────

@app.route('/trademark/login')
def login_page():
    token = request.cookies.get('trademark_token')
    if token:
        payload = verify_token(token)
        if payload:
            if payload.get('role') == 'client':
                return redirect(url_for('customer_home'))
            return redirect(url_for('index'))
    return render_template('login.html')


@app.route('/trademark/login', methods=['POST'])
def login_action():
    data = request.get_json()
    username = data.get('username', '')
    password = data.get('password', '')
    # 57X 登录失败限流（按 ip+username 组合，内存滑动窗口）
    _key = _login_key(username)
    _ip = _client_ip()
    _locked_until = _LOGIN_LOCKED.get(_key, 0)
    if _locked_until > time.time():
        _wait = max(1, int(_locked_until - time.time()))
        _resp = jsonify({'ok': False, 'error': '尝试过于频繁，请 %d 分钟后再试' % ((_wait + 59) // 60),
                         'retry_after': _wait})
        _resp.status_code = 429
        return _resp
    _fails = _login_fails_pruned(_key)
    if len(_fails) >= LOGIN_MAX_FAILS:
        _LOGIN_LOCKED[_key] = time.time() + LOGIN_LOCK_SEC
        _wait = LOGIN_LOCK_SEC
        _resp = jsonify({'ok': False, 'error': '尝试过于频繁，请 %d 分钟后再试' % ((_wait + 59) // 60),
                         'retry_after': _wait})
        _resp.status_code = 429
        return _resp
    db = get_db()
    user = db.execute(
        "SELECT id, username, password_hash, role, disabled FROM users WHERE username=?",
        (username,)
    ).fetchone()
    db.close()

    if not user or not verify_password(password, user['password_hash']):
        _LOGIN_FAILS.setdefault(_key, []).append(time.time())
        _audit_login_fail(_ip, username)
        return jsonify({'ok': False, 'error': '用户名或密码错误'}), 401
    if user['disabled']:
        return jsonify({'ok': False, 'error': '账号已被禁用，请联系管理员'}), 403

    _LOGIN_FAILS.pop(_key, None)
    _LOGIN_LOCKED.pop(_key, None)

    # 旧格式自动升级
    if is_legacy_hash(user['password_hash']):
        db = get_db()
        db.execute("UPDATE users SET password_hash=? WHERE id=?", (hash_password(password), user['id']))
        db.commit()
        db.close()

    token = make_token(user['id'], user['username'], user['role'])
    redirect_to = '/trademark/' if user['role'] == 'admin' else '/trademark/customer/'
    resp = make_response(jsonify({'ok': True, 'role': user['role'], 'redirect': redirect_to}))
    resp.set_cookie('trademark_token', token, max_age=86400, httponly=True, samesite='Lax', secure=_is_production)
    return resp


@app.route('/trademark/register')
def register_page():
    """独立注册页面"""
    token = request.cookies.get('trademark_token')
    if token:
        payload = verify_token(token)
        if payload:
            if payload.get('role') == 'client':
                return redirect(url_for('customer_home'))
            return redirect(url_for('index'))
    return render_template('register.html')


def _is_valid_mobile(phone):
    """手机号：11 位、以 1 开头"""
    return bool(re.match(r'^1\d{10}$', (phone or '').strip()))


@app.route('/trademark/register', methods=['POST'])
def register_action():
    """手机号+验证码注册 + 客户建档"""
    data = request.get_json()
    phone = (data.get('phone') or '').strip()
    code = (data.get('code') or '').strip()
    password = (data.get('password') or '').strip()
    confirm_password = (data.get('confirm_password') or '').strip()
    applicant_type = (data.get('applicant_type') or '').strip()   # '企业' / '个人'
    name = (data.get('name') or '').strip()                       # 公司名称 / 姓名
    credit_code = (data.get('credit_code') or '').strip()         # 统一社会信用代码（企业）
    id_number = (data.get('id_number') or '').strip()             # 身份证号（个人）
    address = (data.get('address') or '').strip()                 # 营业执照地址 / 地址
    contact_person = (data.get('contact_person') or '').strip()   # 联系人姓名
    contact_phone = (data.get('contact_phone') or '').strip()     # 联系电话
    industry = (data.get('industry') or '').strip()               # 行业（19+ 预设）

    if not phone or not code or not password:
        return jsonify({'ok': False, 'error': '手机号、验证码和密码不能为空'}), 400
    if len(password) < 6:
        return jsonify({'ok': False, 'error': '密码至少6位'}), 400
    if password != confirm_password:
        return jsonify({'ok': False, 'error': '两次输入的密码不一致'}), 400
    if applicant_type not in ('企业', '个人'):
        return jsonify({'ok': False, 'error': '请选择申请人类型'}), 400
    if not name:
        label = '公司名称' if applicant_type == '企业' else '姓名'
        return jsonify({'ok': False, 'error': f'请填写{label}'}), 400
    if not industry:
        return jsonify({'ok': False, 'error': '请选择您的行业'}), 400
    if contact_phone and not _is_valid_mobile(contact_phone):
        return jsonify({'ok': False, 'error': '手机号应为 11 位，以 1 开头'}), 400

    db = get_db()
    # 校验验证码
    row = db.execute(
        "SELECT id FROM sms_codes WHERE phone=? AND code=? AND expires_at > datetime('now') AND used=0 ORDER BY id DESC LIMIT 1",
        (phone, code)
    ).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '验证码错误或已过期'}), 400

    # 检查手机号是否已注册
    existing = db.execute("SELECT id FROM users WHERE phone=?", (phone,)).fetchone()
    if existing:
        db.close()
        return jsonify({'ok': False, 'error': '该手机号已注册'}), 409

    # 标记验证码已使用
    db.execute("UPDATE sms_codes SET used=1 WHERE id=?", (row['id'],))

    # 创建用户
    cur = db.execute(
        "INSERT INTO users (username, password_hash, role, phone) VALUES (?, ?, 'client', ?)",
        (phone, hash_password(password), phone)
    )
    user_id = cur.lastrowid

    # 建档：创建/复用客户档案（企业用信用代码，个人用身份证号）
    if applicant_type == '企业':
        c_credit_code, c_id_number = credit_code, ''
    else:
        c_credit_code, c_id_number = '', id_number
    cid = ensure_customer(db, credit_code=c_credit_code, name=name,
                          contact_person=contact_person, contact_phone=contact_phone or phone,
                          contact_address=address, email='', agent_org='',
                          applicant_type=applicant_type, industry=industry, id_number=c_id_number)
    if cid:
        db.execute("UPDATE users SET customer_id=? WHERE id=?", (cid, user_id))

    db.commit()
    db.close()

    # 注册成功直接登录进客户自助端
    token = make_token(user_id, phone, 'client')
    resp = make_response(jsonify({'ok': True, 'redirect': '/trademark/customer/'}))
    resp.set_cookie('trademark_token', token, max_age=86400, httponly=True, samesite='Lax', secure=_is_production)
    return resp


@app.route('/trademark/api/sms/send', methods=['POST'])
def api_sms_send():
    """发送短信验证码"""
    data = request.get_json()
    phone = data.get('phone', '').strip()
    if not phone or not re.match(r'^1\d{10}$', phone):
        return jsonify({'ok': False, 'error': '手机号格式不正确'}), 400

    code = f"{random.randint(0, 999999):06d}"
    db = get_db()
    db.execute(
        "INSERT INTO sms_codes (phone, code, expires_at) VALUES (?, ?, datetime('now','+5 minutes'))",
        (phone, code)
    )
    db.commit()
    db.close()

    if SMS_DEV_MODE:
        print(f"\n[SMS DEV_MODE] 手机号: {phone}  验证码: {code}\n")
        return jsonify({'ok': True, 'dev_code': code})

    try:
        from aliyunsdkcore.client import AcsClient
        from aliyunsdkdysmsapi.request.v20170525 import SendSmsRequest

        access_key = os.environ['ALIBABA_CLOUD_ACCESS_KEY_ID']
        access_secret = os.environ['ALIBABA_CLOUD_ACCESS_KEY_SECRET']

        client = AcsClient(access_key, access_secret, "cn-hangzhou")
        req = SendSmsRequest.SendSmsRequest()
        req.set_PhoneNumbers(phone)
        req.set_SignName(SMS_SIGN_NAME)
        req.set_TemplateCode(SMS_TEMPLATE_CODE)
        req.set_TemplateParam(json.dumps({"code": code}))

        resp = client.do_action_with_exception(req)
        result = json.loads(resp)
        if result.get("Code") == "OK":
            return jsonify({'ok': True})
        else:
            print(f"[SMS ERROR] {result}", flush=True)
            return jsonify({'ok': False, 'error': '短信发送失败，请稍后重试'}), 500
    except Exception as e:
        print(f"[SMS ERROR] {e}", flush=True)
        return jsonify({'ok': False, 'error': '短信服务异常，请联系管理员'}), 500


@app.route('/trademark/logout')
def logout():
    resp = make_response(redirect(url_for('login_page')))
    resp.delete_cookie('trademark_token')
    return resp


def _workbench_cases(user, filter_user=''):
    db = get_db()
    try:
        if user['role'] == 'admin':
            if filter_user and filter_user.isdigit():
                rows = db.execute(
                    "SELECT c.*, u.username AS owner_name, "
                    "COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=c.id ORDER BY category) cc), (SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=c.id AND cr.category != '')) AS categories, "
                    "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                    "FROM cases c LEFT JOIN users u ON c.user_id=u.id WHERE c.user_id=? ORDER BY c.updated_at DESC",
                    (int(filter_user),)
                ).fetchall()
            else:
                rows = db.execute(
                    "SELECT c.*, u.username AS owner_name, "
                    "COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=c.id ORDER BY category) cc), (SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=c.id AND cr.category != '')) AS categories, "
                    "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                    "FROM cases c LEFT JOIN users u ON c.user_id=u.id ORDER BY c.updated_at DESC"
                ).fetchall()
        else:
            rows = db.execute(
                "SELECT c.*, COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=c.id ORDER BY category) cc), (SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=c.id AND cr.category != '')) AS categories, "
                "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                "FROM cases c WHERE c.user_id=? ORDER BY c.updated_at DESC",
                (user['user_id'],)
            ).fetchall()
    finally:
        db.close()
    return [_decrypt_case_creds(dict(r)) for r in rows]


@app.route('/trademark/')
@role_required('admin')
def index():
    filter_user = request.args.get('user', '').strip()
    return render_template('index.html', cases=_workbench_cases(request.current_user, filter_user),
                           user=request.current_user, initial_view='dashboard')


WORKBENCH_VIEW_MAP = {
    'dashboard': 'dashboard',
    'customers': 'customers',
    'cases': 'list',
    'fees': 'fees',
    'renewals': 'alerts',
    'logs': 'audit',
    'users': 'users',
}


@app.route('/trademark/dashboard')
@app.route('/trademark/customers')
@app.route('/trademark/cases')
@app.route('/trademark/fees')
@app.route('/trademark/renewals')
@app.route('/trademark/logs')
@app.route('/trademark/users')
@role_required('admin')
def workbench_module():
    slug = request.path.rstrip('/').rsplit('/', 1)[-1]
    return render_template('index.html', cases=_workbench_cases(request.current_user),
                           user=request.current_user,
                           initial_view=WORKBENCH_VIEW_MAP.get(slug, 'dashboard'))


@app.route('/trademark/case/new')
@login_required
def case_new():
    # 新建入口统一到下单页；老表单 case_form.html 仅保留编辑用途
    target = url_for('classify_page')
    if request.args.get('embed') == '1':
        target += '?embed=1'
    return redirect(target)


@app.route('/trademark/classify')
@login_required
def classify_page():
    embed = request.args.get('embed') == '1'
    return render_template('classify.html', embed=embed, user=request.current_user)


@app.route('/trademark/goods-browser')
@login_required
def goods_browser_page():
    if request.current_user.get('role') != 'admin':
        return redirect('/trademark/')
    embed = request.args.get('embed') == '1'
    return render_template('goods_browser.html', embed=embed, user=request.current_user)


def _case_access_allowed(db, case, user):
    """admin 或案件归属者（含同客户）可访问。"""
    if user['role'] == 'admin':
        return True
    if case.get('user_id') == user['user_id']:
        return True
    owner = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    own_cid = owner['customer_id'] if owner else None
    return bool(own_cid) and case.get('customer_id') == own_cid


@app.route('/trademark/case/<int:case_id>')
@login_required
def case_detail(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if not _case_access_allowed(db, case, user):
        db.close()
        return redirect('/trademark/customer/')
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    orig_cats = [c['category'] for c in cats]
    case['categories'] = orig_cats
    if not case['categories']:
        # 续展聚合案类别在 case_registrations（case_categories 为空）→ 回落展示
        _reg_cats = set()
        for _r in db.execute(
                "SELECT DISTINCT category FROM case_registrations "
                "WHERE case_id=? AND category!=''", (case_id,)).fetchall():
            for _part in (_r['category'] or '').replace('，', ',').replace('、', ',').split(','):
                _part = _part.strip()
                if _part.isdigit():
                    _reg_cats.add(int(_part))
        case['categories'] = sorted(_reg_cats)
    order_row = db.execute(
        "SELECT id, order_no, status, assignee, accepted_at, seen_at FROM orders "
        "WHERE case_id=? ORDER BY id DESC LIMIT 1", (case_id,)
    ).fetchone()
    order_info = dict(order_row) if order_row else None
    rows = db.execute(
        "SELECT category, goods_name FROM case_items WHERE case_id=? ORDER BY category, sort_order",
        (case_id,)
    ).fetchall()
    item_groups = []
    for cat in orig_cats:
        item_groups.append({
            'category': cat,
            'goods': [r['goods_name'] for r in rows if str(r['category']) == str(cat)]
        })
    # 56C1 订单状态（不暴露内部备注/seen_at）
    order_info = ({k: order_info.get(k) for k in
                   ('order_no', 'status', 'assignee', 'accepted_at')}
                  if order_info else None)
    if order_info:
        order_info['accepted_at_local'] = to_local_str(order_info.get('accepted_at'))
    status_log = [dict(r) for r in db.execute(
        "SELECT id, from_status, to_status, operator, note, created_at "
        "FROM case_status_log WHERE case_id=? ORDER BY created_at ASC, id ASC", (case_id,)
    ).fetchall()]
    # 57ZG 收款情况（只读展示）
    pay_due, pay_paid, pay_pend_amt, pay_pend_cnt = _case_due_paid(db, case_id)
    pay_rows = db.execute(
        "SELECT id, amount, method, status, payer_name, paid_at, created_at, voucher_url, "
        "reject_reason, operator FROM payments WHERE case_id=? ORDER BY created_at DESC, id DESC",
        (case_id,)
    ).fetchall()
    marks_rows = db.execute(
        "SELECT m.id, m.trademark_name, m.mark_type, m.trademark_image, m.sort_order, "
        "  COALESCE(NULLIF((SELECT COUNT(DISTINCT cc.category) FROM case_categories cc "
        "     WHERE cc.case_id=m.case_id AND cc.mark_id=m.id),0), "
        "    (SELECT COUNT(DISTINCT cr.category) FROM case_registrations cr "
        "     WHERE cr.case_id=m.case_id AND cr.mark_id=m.id AND cr.category!='')) AS cat_count, "
        "  (SELECT COUNT(*) FROM case_items ci "
        "     WHERE ci.case_id=m.case_id AND ci.mark_id=m.id) AS item_count "
        "FROM case_marks m WHERE m.case_id=? ORDER BY m.sort_order, m.id", (case_id,)
    ).fetchall()
    db.close()
    marks = []
    for _m in marks_rows:
        _d = dict(_m)
        _img = _d.get('trademark_image') or ''
        _d['image_url'] = ((_img if _img.startswith('/') else '/trademark/uploads/' + _img)
                           if _img else '')
        marks.append(_d)
    payments = []
    for p in pay_rows:
        d = dict(p)
        d['method_label'] = PAYMENT_METHODS.get(d.get('method') or '', d.get('method') or '')
        d['created_at_local'] = to_local_str(d.get('created_at'))
        payments.append(d)
    pay_summary = {'due': round(pay_due, 2), 'paid': round(pay_paid, 2),
                   'unpaid': round(max(pay_due - pay_paid, 0), 2),
                   'pending_amount': round(pay_pend_amt, 2), 'pending_count': pay_pend_cnt}
    for sl in status_log:
        sl['created_at_local'] = to_local_str(sl.get('created_at'))
    img = case.get('trademark_image') or ''
    if img:
        case['image_url'] = img if img.startswith('/') else '/trademark/uploads/' + img
    # 进度步取「status 映射」与「日志已到达步骤」的较大者；
    # 日志优先，因为 57D 之前的存量案件 status 与日志可能不一致；
    # 「顾问接单(assigned)」不推进进度轴，客户可见的下一步由真实递交动作决定
    step_map = {
        'draft': 1, '草稿': 1, 'submitted': 1,
        'confirmed': 2, '已确认': 2,
        '已提交商标局': 3,
        '已受理': 4, '初审公告': 4, '注册公告': 4, '审查中': 4,
        '已注册': 5, 'registered': 5,
    }
    progress_step = step_map.get((case.get('status') or 'draft').strip(), 1)
    # 指令57C：进度轴读真实流转记录，计算每步最早到达的本地时间
    step_times = {}
    for sl in status_log:
        si = step_map.get((sl.get('to_status') or '').strip())
        if si:
            progress_step = max(progress_step, si)
            if si not in step_times:
                step_times[si] = to_local_str(sl.get('created_at'))
    case['latest_status'] = (status_log[-1]['to_status'] if status_log else None)
    display_status = _customer_display_status(case)
    return render_template('case_detail.html', case=case, item_groups=item_groups,
                           progress_step=progress_step, order_info=order_info,
                           status_log=status_log, step_times=step_times,
                           display_status=display_status,
                           created_at_local=to_local_str(case.get('created_at')),
                           payments=payments, pay_summary=pay_summary,
                           marks=marks, user=user)


@app.route('/trademark/api/case/<int:case_id>/goods-import-xlsx')
@api_login_required
def api_case_goods_import_xlsx(case_id):
    """57ZC 导出「商标局网上申请系统」商品导入表。
    列结构严格对齐官方模板（templates/导入商品信息模板.xlsx）：
    序号 | 商品类别 | 类似群 | 商品名称，表头与样式不动，仅从第 2 行填数据。
    """
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    case = dict(row)
    if not _case_access_allowed(db, case, user):
        db.close()
        return jsonify({'ok': False, 'error': '无权访问该案件'}), 403
    items = db.execute(
        "SELECT category, similar_group, goods_name FROM case_items "
        "WHERE case_id=? ORDER BY category, sort_order, id", (case_id,)
    ).fetchall()
    db.close()
    if not items:
        return jsonify({'ok': False, 'error': '该案件还没有商品/服务项'}), 400

    tpl_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            'templates', '导入商品信息模板.xlsx')
    if not os.path.isfile(tpl_path):
        return jsonify({'ok': False, 'error': '导入模板文件缺失'}), 500

    wb = openpyxl.load_workbook(tpl_path)
    ws = wb['导入商品信息']
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)   # 只留表头行

    for i, it in enumerate(items, start=1):
        r = i + 1
        ws.cell(r, 1, i)
        cat = it['category']
        ws.cell(r, 2, int(cat) if str(cat).isdigit() else cat)
        c3 = ws.cell(r, 3, str(it['similar_group'] or ''))
        c3.number_format = '@'              # 文本格式，保住 0919 这类前导零
        ws.cell(r, 4, str(it['goods_name'] or ''))
        for c in (1, 2, 3, 4):
            ws.cell(r, c).font = Font(name='宋体', size=14)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    case_no = (case.get('case_no') or 'case%d' % case_id).strip()
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='%s_导入商品信息.xlsx' % case_no,
    )


@app.route('/trademark/case/<int:case_id>/edit')
@login_required
def case_edit(case_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if not _case_access_allowed(db, case, user):
        db.close()
        return redirect('/trademark/customer/')
    order_row = db.execute(
        "SELECT id, order_no, status, assignee, accepted_at, seen_at FROM orders "
        "WHERE case_id=? ORDER BY id DESC LIMIT 1", (case_id,)
    ).fetchone()
    order_info = dict(order_row) if order_row else None
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    case['categories'] = [int(c['category']) for c in cats]
    db.close()
    # 根据 case_type 选择对应模板
    ct = case.get('case_type', 'new')
    template_map = {
        'renewal': 'renewal_form.html',
        'change': 'change_form.html',
        'transfer': 'transfer_form.html',
    }
    tmpl = template_map.get(ct, 'case_form.html')
    # 57U 返回来源白名单（枚举，不接受任意 URL）
    from_key = (request.args.get('from') or '').strip()
    if from_key == 'detail':
        back_url, back_label = '/trademark/case/%d' % case_id, '返回案件详情'
    elif from_key == 'cases':
        back_url, back_label = '/trademark/cases', '返回案件列表'
    elif from_key == 'customer' and case.get('customer_id'):
        back_url, back_label = '/trademark/customer/%s' % case['customer_id'], '返回客户档案'
    else:
        back_url, back_label = '/trademark/', ''   # 空标签=模板用自己的默认词
    return render_template(tmpl, case=case, case_no=case['case_no'], embed=embed,
                           order_info=order_info, back_url=back_url, back_label=back_label)


@app.route('/trademark/renewal/new')
@login_required
def renewal_new():
    embed = request.args.get('embed') == '1'
    case_no = next_case_no(request.args.get('agent_org', ''), 'renewal')
    case = _customer_prefill(request.args.get('customer_id', ''))
    if case:
        case['case_no'] = case_no
    return render_template('renewal_form.html', case=case,
                         case_no=case_no, embed=embed)


@app.route('/trademark/renewal/<int:case_id>')
@login_required
def renewal_edit(case_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    regs = db.execute(
        "SELECT registration_no, trademark_name, category FROM case_registrations WHERE case_id=? ORDER BY sort_order",
        (case_id,)
    ).fetchall()
    if regs:
        case['registrations'] = [{'registration_no': r[0], 'trademark_name': r[1], 'category': r[2] or ''} for r in regs]
    db.close()
    return render_template('renewal_form.html', case=case, case_no=case['case_no'], embed=embed)


@app.route('/trademark/change/new')
@login_required
def change_new():
    embed = request.args.get('embed') == '1'
    return render_template('change_form.html', case=None,
                         case_no=next_case_no(request.args.get('agent_org', ''), 'change'), embed=embed)


@app.route('/trademark/change/<int:case_id>')
@login_required
def change_edit(case_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    case['categories'] = [c['category'] for c in cats]
    db.close()
    return render_template('change_form.html', case=case, case_no=case['case_no'], embed=embed)


@app.route('/trademark/transfer/new')
@login_required
def transfer_new():
    embed = request.args.get('embed') == '1'
    return render_template('transfer_form.html', case=None,
                         case_no=next_case_no(request.args.get('agent_org', ''), 'transfer'), embed=embed)


@app.route('/trademark/transfer/<int:case_id>')
@login_required
def transfer_edit(case_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    regs = db.execute(
        "SELECT registration_no, trademark_name, category FROM case_registrations WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    case['registrations'] = [{'registration_no': r['registration_no'], 'trademark_name': r['trademark_name'], 'category': r['category'] or ''} for r in regs]
    db.close()
    return render_template('transfer_form.html', case=case, case_no=case['case_no'], embed=embed)


@app.route('/trademark/poa')
@login_required
def poa_form():
    embed = request.args.get('embed') == '1'
    return render_template('poa_form.html', embed=embed)


@app.route('/trademark/api/poa/generate', methods=['POST'])
@role_required('admin')
def api_poa_generate():
    from docx_generator import fill_power_of_attorney_generic
    data = request.get_json(silent=True) or {}
    buf = fill_power_of_attorney_generic(
        applicant_name=data.get('applicant_name', ''),
        applicant_type=data.get('applicant_type', '法人'),
        agent_org=data.get('agent_org', ''),
        trademark_name=data.get('trademark_name', ''),
        applicant_address=data.get('applicant_address', ''),
        contact_person=data.get('contact_person', ''),
        contact_phone=data.get('contact_phone', ''),
        contact_zip=data.get('contact_zip', ''),
        checked_items=data.get('checked_items', [])
    )
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                     as_attachment=True, download_name='商标代理委托书.docx')


@app.route('/trademark/confirm')
def legacy_confirm_entry():
    """历史孤立模板入口 → 案件列表（现行路径 /trademark/case/<id>/confirm）"""
    return redirect('/trademark/cases')


@app.route('/trademark/goods_select')
def legacy_goods_select_entry():
    """历史孤立模板入口 → 分类下单页（现行路径 /trademark/case/<id>/goods）"""
    return redirect('/trademark/classify')


@app.route('/trademark/case/<int:case_id>/goods')
@login_required
def goods_select(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = dict(row)
    if not _case_access_allowed(db, case, user):
        db.close()
        return "无权查看此案件", 403
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    selected = db.execute(
        "SELECT goods_code FROM case_items WHERE case_id=?", (case_id,)
    ).fetchall()
    db.close()
    case['categories'] = [c['category'] for c in cats]
    selected_codes = [r['goods_code'] for r in selected]
    return render_template('goods_select.html', case=case, selected_codes=selected_codes)


@app.route('/trademark/case/<int:case_id>/confirm')
@login_required
def confirm(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = dict(row)
    if not _case_access_allowed(db, case, user):
        db.close()
        return "无权查看此案件", 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    case_categories = [c['category'] for c in cats]
    # fallback: 从 registrations 汇总（新案件不再写入 case_categories）
    if not case_categories:
        regs_data = db.execute(
            "SELECT category FROM case_registrations WHERE case_id=?", (case_id,)
        ).fetchall()
        cats_set = set()
        for r in regs_data:
            c = (r['category'] or '').strip()
            if c:
                for part in c.replace('，', ',').replace('、', ',').split(','):
                    part = part.strip()
                    if part.isdigit():
                        cats_set.add(int(part))
        if cats_set:
            case_categories = sorted(cats_set)
    db.close()
    return render_template('confirm.html', case=case, items=items, case_categories=case_categories)


# ─── 管理员页面 ──────────────────────────────────

@app.route('/trademark/admin/users')
@admin_required
def admin_users():
    embed = request.args.get('embed') == '1'
    db = get_db()
    users = db.execute("SELECT * FROM users ORDER BY created_at DESC").fetchall()
    db.close()
    return render_template('admin_users.html', users=[dict(u) for u in users], embed=embed)


# ─── 静态文件 ────────────────────────────────────

@app.route('/trademark/uploads/<filename>')
@role_required('admin')
def uploaded_file(filename):
    fname = secure_filename(filename)
    primary = os.path.join(UPLOAD_FOLDER, fname)
    if not os.path.isfile(primary):
        legacy = os.path.join(LEGACY_UPLOAD_FOLDER, fname)
        if os.path.isfile(legacy):
            primary = legacy
        else:
            return "图片不存在", 404
    return send_file(primary)


@app.route('/trademark/file/<token>')
@api_login_required
def serve_file(token):
    """统一取文件：未登录 401；客户只能取自己 customer_id 下的文件；管理员全部；写 audit_log"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM file_tokens WHERE token=?", (token,)).fetchone()
    if not row:
        db.close()
        return jsonify({'error': '文件不存在'}), 404
    if user.get('role') != 'admin':
        uc = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
        if not uc or not row['customer_id'] or uc['customer_id'] != row['customer_id']:
            db.close()
            return jsonify({'error': '无权访问'}), 403
    filepath = row['filepath']
    original_name = row['original_name'] or ''
    db.close()
    if not os.path.isfile(filepath):
        return jsonify({'error': '文件不存在'}), 404
    try:
        db2 = get_db()
        db2.execute(
            "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) VALUES (?,?,?,?,?,?)",
            (user['user_id'], user.get('username', ''), '文件下载', 'file', None,
             json.dumps({'token': token, 'filename': original_name,
                         'ip': request.remote_addr, 'ua': (request.user_agent.string or '')[:200]},
                        ensure_ascii=False))
        )
        db2.commit()
        db2.close()
    except Exception:
        pass
    return send_file(filepath)


# ─── API 路由 ───────────────────────────────────

@app.route('/trademark/api/case', methods=['POST'])
@role_required('admin')
def api_case_save():
    db = get_db()
    try:
        data = request.get_json()
        case_id = data.get('id')
        user = request.current_user
        fields = [
            'case_no', 'applicant_name', 'applicant_address', 'trademark_name',
            'trademark_type', 'is_sound', 'is_3d', 'is_color',
            'trademark_desc', 'applicant_type', 'credit_code',
            'id_number', 'original_address',
            'contact_person', 'contact_phone', 'fill_date',
            'agent_org', 'agent_contact', 'agent_phone', 'zip_code',
            'case_type', 'registration_no', 'registration_date',
            'is_shared', 'contact_address', 'contact_zip', 'email', 'form_extra'
        ]
        bool_fields = ('is_sound', 'is_3d', 'is_color')

        if case_id:
            # 部分更新：只写请求体携带的字段，未出现的列保持原值
            row = db.execute("SELECT id, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
            if not row:
                return jsonify({'ok': False, 'error': '案件不存在'}), 404
            if user['role'] != 'admin' and row['user_id'] != user['user_id']:
                return jsonify({'ok': False, 'error': '无权修改此案件'}), 403

            provided = {f: (data[f] if data[f] is not None else '') for f in fields if f in data}
            for bf in bool_fields:
                if bf in provided:
                    provided[bf] = 1 if str(provided[bf]) == '1' else 0

            # 只校验本次实际提交的字段
            if 'case_no' in provided:
                existing = db.execute(
                    "SELECT id FROM cases WHERE case_no=? AND id!=?",
                    (provided['case_no'], case_id)
                ).fetchone()
                if existing:
                    return jsonify({'ok': False, 'error': '案件编号已存在，请使用其他编号'}), 409
            if 'applicant_address' in provided and not (provided['applicant_address'] or '').strip():
                return jsonify({'ok': False, 'error': '申请人地址为必填项'}), 400
            if 'fill_date' in provided and not (provided['fill_date'] or '').strip():
                return jsonify({'ok': False, 'error': '日期为必填项'}), 400
            for zip_key, zip_label in (('zip_code', '申请人地址邮编'), ('contact_zip', '联系地址邮编')):
                if zip_key in provided:
                    zip_val = (provided[zip_key] or '').strip()
                    if zip_val and (len(zip_val) != 6 or not zip_val.isdigit()):
                        return jsonify({'ok': False, 'error': f'{zip_label}应为6位数字，请核对后填写'}), 400

            if provided:
                provided_enc = _encrypt_case_creds(provided)
                sets = ', '.join(f'{f}=?' for f in provided)
                db.execute(f'UPDATE cases SET {sets}, updated_at=CURRENT_TIMESTAMP WHERE id=?', (*[provided_enc[f] for f in provided], case_id))
            values = provided
            new_id = case_id
        else:
            values = {f: data.get(f, '') for f in fields}
            if not (values.get('case_type') or '').strip():
                values['case_type'] = 'new'
            for bf in bool_fields:
                values[bf] = 1 if str(values[bf]) == '1' else 0

            # case_no 唯一性检查
            existing = db.execute(
                "SELECT id FROM cases WHERE case_no=? AND id!=?",
                (values['case_no'], 0)
            ).fetchone()
            if existing:
                return jsonify({'ok': False, 'error': '案件编号已存在，请使用其他编号'}), 409

            # 必填项后端校验
            if not values.get('applicant_address', '').strip():
                return jsonify({'ok': False, 'error': '申请人地址为必填项'}), 400
            if not values.get('fill_date', '').strip():
                return jsonify({'ok': False, 'error': '日期为必填项'}), 400

            # 邮政编码格式校验：非空时须为6位数字，与所填地址对应
            for zip_key, zip_label in (('zip_code', '申请人地址邮编'), ('contact_zip', '联系地址邮编')):
                zip_val = values.get(zip_key, '').strip()
                if zip_val and (len(zip_val) != 6 or not zip_val.isdigit()):
                    return jsonify({'ok': False, 'error': f'{zip_label}应为6位数字，请核对后填写'}), 400

            values_enc = _encrypt_case_creds(values)
            cur = db.execute('''
                INSERT INTO cases (case_no, applicant_name, applicant_address,
                trademark_name, trademark_type, is_sound, is_3d, is_color,
                trademark_desc, applicant_type, credit_code,
                id_number, original_address,
                contact_person, contact_phone, fill_date,
                agent_org, agent_contact, agent_phone, zip_code,
                case_type, registration_no, registration_date,
                is_shared, contact_address, contact_zip, email, form_extra, user_id, monitor_origin)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ''', (*[values_enc[f] for f in fields], user['user_id'], 'manual'))
            new_id = cur.lastrowid

            # 指令57C 新建案件：写状态流转日志（to_status='draft' note='案件创建'）
            db.execute(
                "INSERT INTO case_status_log (case_id, from_status, to_status, operator, note) VALUES (?, NULL, 'draft', ?, '案件创建')",
                (new_id, user.get('username', ''))
            )

        # 同步多注册号（含每行商标的类别）
        registrations = data.get('registrations', [])
        if isinstance(registrations, list) and registrations:
            db.execute("DELETE FROM case_registrations WHERE case_id=?", (new_id,))
            for i, reg in enumerate(registrations):
                if isinstance(reg, dict) and reg.get('registration_no', '').strip():
                    db.execute(
                        "INSERT INTO case_registrations (case_id, registration_no, trademark_name, category, sort_order) VALUES (?,?,?,?,?)",
                        (new_id, reg.get('registration_no', '').strip(), reg.get('trademark_name', '').strip(), reg.get('category', '').strip(), i)
                    )

        # 聚合客户：仅新建时按信用代码/名称 ensure_customer，写回 customer_id
        # （编辑走部分更新，customer_id 不在请求体内则保持原值不动）
        if not case_id:
            cid = ensure_customer(db, values.get('credit_code', ''), values.get('applicant_name', ''),
                                  values.get('contact_person', ''), values.get('contact_phone', ''),
                                  values.get('contact_address', ''), values.get('email', ''),
                                  values.get('agent_org', ''))
            if cid:
                db.execute("UPDATE cases SET customer_id=? WHERE id=?", (cid, new_id))

        # 管理员建单：仅当本次提交带应付总额时生成应收（与订单同一事务）
        fee_total = data.get('fee_total')
        package = (data.get('package') or '').strip()
        if fee_total is None:
            try:
                fe = json.loads(values.get('form_extra') or '{}')
                fee_total = fe.get('fee_total')
                package = package or (fe.get('package') or '')
            except Exception:
                fee_total = None
        if fee_total is not None:
            # 本入口 payload 含 categories（{...form} 展开），但**不含商品明细 items**；
            # 项数无法在提交时刻取得，仍走 _auto_case_fee 内部库查询（若库中无明细则被 _can_recalc 守卫跳过）；
            # 仅在提交时点生效，不回溯历史。
            _auto_case_fee(db, new_id, fee_total, package, values.get('trademark_type') or '')

        _cid = case_id or new_id
        _ct = (values.get('case_type') or '').strip()

        # ── J1A-2a 一单多标接入 ──
        # 路径 a：payload 含 marks 数组（长度≥1）→ 多标模式
        # 路径 b：不含 marks → 新建时用 trademark_name/mark_type/image 造 1 个标（单标兼容）
        # 编辑且未传 marks：不动既有 case_marks（保护多标案，如续展聚合案 case 58）
        marks_payload = data.get('marks') if (isinstance(data.get('marks'), list) and len(data.get('marks')) > 0) else None
        mark_defs = []
        if marks_payload:
            for i, m in enumerate(marks_payload):
                if not isinstance(m, dict):
                    continue
                mark_defs.append({
                    'name': (m.get('name') or m.get('trademark_name') or ''),
                    'mark_type': m.get('mark_type'),
                    'image': (m.get('image') or m.get('trademark_image') or ''),
                    'sort_order': i,
                    'categories': m.get('categories') if isinstance(m.get('categories'), list) else None,
                    'items': m.get('items') if isinstance(m.get('items'), list) else None,
                })
        elif not case_id:
            mark_defs = [{
                'name': values.get('trademark_name', '') or '',
                'mark_type': '',
                'image': values.get('trademark_image', '') or '',
                'sort_order': 0,
                'categories': data.get('categories') if isinstance(data.get('categories'), list) else None,
                'items': None,
            }]

        _marks_wrote_cats = False
        if mark_defs:
            _mids = replace_case_marks(db, _cid, mark_defs)
            if _mids:
                # cases 首标值回写（向后兼容旧读取）
                db.execute("UPDATE cases SET trademark_name=?, trademark_image=? WHERE id=?",
                           (mark_defs[0]['name'], mark_defs[0]['image'], _cid))
            for _mi, _md in enumerate(mark_defs):
                _mid = _mids[_mi] if _mi < len(_mids) else None
                _mcats = _md.get('categories')
                if isinstance(_mcats, list):
                    _marks_wrote_cats = True
                    db.execute("DELETE FROM case_categories WHERE case_id=? AND mark_id=?", (_cid, _mid))
                    for _c in _mcats:
                        try:
                            _v = int(_c)
                        except (TypeError, ValueError):
                            continue
                        if 1 <= _v <= 45:
                            db.execute(
                                "INSERT OR IGNORE INTO case_categories (case_id, mark_id, category) VALUES (?,?,?)",
                                (_cid, _mid, _v))
                _items = _md.get('items')
                if isinstance(_items, list):
                    for _j, _it in enumerate(_items):
                        if not isinstance(_it, dict):
                            continue
                        _code = (_it.get('goods_code') or _it.get('code') or '').strip()
                        if not _code:
                            continue
                        _g = db.execute(
                            "SELECT category, similar_group, name FROM goods WHERE code=? LIMIT 1",
                            (_code,)).fetchone()
                        if _g:
                            db.execute(
                                "INSERT INTO case_items (case_id, mark_id, goods_code, goods_name, category, similar_group, sort_order) "
                                "VALUES (?,?,?,?,?,?,?)",
                                (_cid, _mid, _code, _g['name'], _g['category'], _g['similar_group'], _j))

        # 注册类案件类别同步（未由 marks 写入时）：'categories' 未出现→不动；出现→按提交值重建（带首标 mark_id）
        # 续展/转让类别来自注册号，严禁覆盖
        if (not _marks_wrote_cats) and _ct in ('', 'new') and 'categories' in data and isinstance(data.get('categories'), list):
            _cats = []
            for _c in data.get('categories'):
                try:
                    _v = int(_c)
                except (TypeError, ValueError):
                    continue
                if 1 <= _v <= 45:
                    _cats.append(_v)
            _pmid = _primary_mark_id(db, _cid)
            db.execute("DELETE FROM case_categories WHERE case_id=?", (_cid,))
            for _c in _cats:
                db.execute("INSERT OR IGNORE INTO case_categories (case_id, mark_id, category) VALUES (?,?,?)",
                           (_cid, _pmid, _c))

        db.commit()

        # 变更案件「连带变更」检测：同一申请人名下其他注册商标须一并变更（《商标法》第41条）
        warning = None
        if values.get('case_type') == 'change' and not case_id:
            names = []
            an = (values.get('applicant_name') or '').strip()
            if an:
                names.append(an)
            try:
                fe = json.loads(values.get('form_extra') or '{}')
                on = (fe.get('original_name') or '').strip()
                if on and on not in names:
                    names.append(on)
            except Exception:
                pass
            if names:
                ph = ','.join('?' * len(names))
                cnt = db.execute(
                    "SELECT COUNT(*) FROM cases WHERE applicant_name IN ({}) AND id!=?".format(ph),
                    (*names, new_id)
                ).fetchone()[0]
                if cnt > 0:
                    warning = '同一申请人名下还有其他注册商标案件，依据《商标法》第41条需一并办理变更，请确认是否已全部提交变更申请'

        resp = {'ok': True, 'id': new_id}
        if warning:
            resp['warning'] = warning
        return jsonify(resp)
    except Exception as e:
        db.rollback()
        app.logger.exception('api_case_save failed: %s', e)
        return jsonify({'ok': False, 'error': '保存失败，请稍后重试'}), 500
    finally:
        db.close()


@app.route('/trademark/api/category/suggest', methods=['GET'])
@role_required('admin')
def api_category_suggest():
    '''按商标名称 + 同客户历史 + 全库常用，给出建议类别。纯建议，前端不自动勾选。'''
    name = (request.args.get('name') or '').strip()
    customer_id = request.args.get('customer_id', type=int)
    db = get_db()
    out = []
    seen = set()

    def add(cat, reason):
        try:
            c = int(cat)
        except (TypeError, ValueError):
            return
        if 1 <= c <= 45 and c not in seen and len(out) < 6:
            seen.add(c)
            out.append({'category': c, 'reason': reason})

    if customer_id:
        rows = db.execute(
            "SELECT cc.category AS category, COUNT(*) AS c FROM case_categories cc "
            "JOIN cases c2 ON c2.id = cc.case_id WHERE c2.customer_id = ? "
            "GROUP BY cc.category ORDER BY c DESC LIMIT 4", (customer_id,)).fetchall()
        for r in rows:
            add(r['category'], '同客户历史')

    rules = [
        ('食品|零食|饮料|茶|酒|餐饮', [29, 30, 32, 33, 43]),
        ('服装|衣|鞋|帽|服饰', [25]),
        ('科技|软件|网络|信息|数据|智能', [9, 42]),
        ('商贸|贸易|销售|电商|百货', [35]),
        ('医药|药|健康|医疗', [5, 44]),
        ('教育|培训|学校|学院', [41]),
        ('化妆|美容|护肤', [3, 44]),
        ('机械|设备|制造|工业', [7]),
        ('物流|运输|快递|仓储', [39]),
        ('建筑|装修|工程', [37, 19]),
        ('农业|种植|养殖', [31]),
    ]
    for pat, cats in rules:
        if name and re.search(pat, name):
            for c in cats:
                add(c, '名称关键词')

    if len(out) < 6:
        rows = db.execute(
            "SELECT category, COUNT(*) AS c FROM case_categories GROUP BY category ORDER BY c DESC LIMIT 3").fetchall()
        for r in rows:
            add(r['category'], '常用类别')

    db.close()
    return jsonify({'ok': True, 'suggestions': out})


@app.route('/trademark/api/case/<int:case_id>/upload-image', methods=['POST'])
@role_required('admin')
def api_upload_image(case_id):
    user = request.current_user
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    db = get_db()
    row = db.execute("SELECT id, status, user_id, customer_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    if user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权修改此案件'}), 403
    if row['status'] == 'confirmed':
        db.close()
        return jsonify({'ok': False, 'error': '案件已确认，不可修改'}), 403

    old = db.execute("SELECT trademark_image FROM cases WHERE id=?", (case_id,)).fetchone()
    customer_id = row['customer_id']
    db.close()

    url, err = _store_upload(file, customer_id, max_px=1500)
    if err:
        return jsonify({'ok': False, 'error': err}), 400

    db = get_db()
    db.execute("UPDATE cases SET trademark_image=?, updated_at=CURRENT_TIMESTAMP WHERE id=?", (url, case_id))
    db.commit()

    if old and old['trademark_image']:
        old_path = _image_filepath(old['trademark_image'])
        if os.path.exists(old_path):
            os.remove(old_path)

    db.close()
    return jsonify({'ok': True, 'filename': url})


@app.route('/trademark/api/case/<int:case_id>/lock', methods=['POST'])
@role_required('admin')
def api_lock_case(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT id, status, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    if user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权修改此案件'}), 403
    db.execute("UPDATE cases SET status='confirmed', updated_at=CURRENT_TIMESTAMP WHERE id=?", (case_id,))
    if row['status'] != 'confirmed':
        db.execute(
            "INSERT INTO case_status_log (case_id, from_status, to_status, operator, note) VALUES (?, ?, 'confirmed', ?, '资料审核确认')",
            (case_id, row['status'], user.get('username', ''))
        )
    db.commit()
    db.close()
    return jsonify({'ok': True, 'status': 'confirmed'})


@app.route('/trademark/api/case/<int:case_id>', methods=['DELETE'])
@role_required('admin')
def api_case_delete(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT trademark_image, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    if user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权删除此案件'}), 403
    if row and row['trademark_image']:
        img_path = _image_filepath(row['trademark_image'])
        if os.path.exists(img_path):
            os.remove(img_path)
    # J1A-2a 级联清理：子表先行（case_items → case_categories → case_registrations → case_marks）再删主表
    db.execute("DELETE FROM case_items WHERE case_id=?", (case_id,))
    db.execute("DELETE FROM case_categories WHERE case_id=?", (case_id,))
    db.execute("DELETE FROM case_registrations WHERE case_id=?", (case_id,))
    db.execute("DELETE FROM case_marks WHERE case_id=?", (case_id,))
    db.execute("DELETE FROM case_status_log WHERE case_id=?", (case_id,))
    db.execute("DELETE FROM cases WHERE id=?", (case_id,))
    # 费用不做物理删除，沿用 #155 处置范本：置零 + 标记作废 + 留痕
    db.execute("""UPDATE fees SET amount=0, paid=0, caliber='已作废',
                  notes = COALESCE(notes,'') || '｜[作废 ' || date('now') || '] 对应案件#' || ? || '已删除，无主残留'
                  WHERE case_id=?""", (case_id, case_id))
    db.commit()
    db.close()
    return jsonify({'ok': True})


# ─── 编号预览 + 案件列表 API ──────────────────────

@app.route('/trademark/api/next-case-no')
@role_required('admin')
def api_next_case_no():
    agent_org = request.args.get('agent_org', '')
    case_type = request.args.get('case_type', 'new')
    return jsonify({'case_no': next_case_no(agent_org, case_type)})


@app.route('/trademark/api/cases')
@role_required('admin')
def api_cases():
    user = request.current_user
    db = get_db()
    if user['role'] == 'admin':
        rows = db.execute(
            "SELECT c.*, u.username AS owner_name, "
            "COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=c.id ORDER BY category) cc), (SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=c.id AND cr.category != '')) AS categories, "
            "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count, "
            "(SELECT COUNT(*) FROM case_marks WHERE case_id=c.id) AS mark_count, "
            "(SELECT trademark_name FROM case_marks WHERE case_id=c.id ORDER BY sort_order, id LIMIT 1) AS first_mark_name "
            "FROM cases c LEFT JOIN users u ON c.user_id=u.id ORDER BY c.updated_at DESC"
        ).fetchall()
    else:
        rows = db.execute(
            "SELECT c.*, COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=c.id ORDER BY category) cc), (SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=c.id AND cr.category != '')) AS categories, "
            "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count, "
            "(SELECT COUNT(*) FROM case_marks WHERE case_id=c.id) AS mark_count, "
            "(SELECT trademark_name FROM case_marks WHERE case_id=c.id ORDER BY sort_order, id LIMIT 1) AS first_mark_name "
            "FROM cases c WHERE c.user_id=? ORDER BY c.updated_at DESC",
            (user['user_id'],)
        ).fetchall()
    db.close()
    return jsonify([_decrypt_case_creds(dict(r)) for r in rows])


# ─── 客户档案复用 API ─────────────────────────

@app.route('/trademark/api/customer/lookup')
@role_required('admin')
def api_customer_lookup():
    credit_code = (request.args.get('credit_code') or '').strip()
    name = (request.args.get('name') or '').strip()
    db = get_db()
    c = None
    if credit_code:
        # cases.credit_code 已加密，改查 customers 表（lookup_hash + credit_code_hash）
        cc_hash = lookup_hash(credit_code)
        crow = db.execute(
            "SELECT * FROM customers WHERE credit_code_hash=? AND credit_code_hash!='' LIMIT 1",
            (cc_hash,)
        ).fetchone()
        if crow:
            c = dict(crow)
    elif name:
        row = db.execute(
            "SELECT * FROM cases WHERE applicant_name=? AND applicant_name!='' ORDER BY updated_at DESC LIMIT 1",
            (name,)
        ).fetchone()
        if row:
            c = dict(row)
    db.close()
    if not c:
        return jsonify({'found': False})
    if credit_code:
        # 来自 customers 表：name/contact_address 映射到案件字段名
        result = {
            'applicant_name': c.get('name', ''),
            'applicant_address': c.get('contact_address', ''),
            'contact_person': c.get('contact_person', ''),
            'contact_phone': c.get('contact_phone', ''),
            'zip_code': '',
            'credit_code': decrypt_field(c.get('credit_code', '')),
            'applicant_type': c.get('applicant_type', ''),
            'id_number': decrypt_field(c.get('id_number', '')),
            'email': c.get('email', ''),
        }
    else:
        # 来自 cases 表（name 匹配），解密证件字段
        result = {
            'applicant_name': c.get('applicant_name', ''),
            'applicant_address': c.get('applicant_address', ''),
            'contact_person': c.get('contact_person', ''),
            'contact_phone': c.get('contact_phone', ''),
            'zip_code': c.get('zip_code', ''),
            'credit_code': decrypt_field(c.get('credit_code', '')),
            'applicant_type': c.get('applicant_type', ''),
            'id_number': decrypt_field(c.get('id_number', '')),
            'email': c.get('email', ''),
        }
    result['found'] = True
    return jsonify(result)


# ─── 客户档案 API（商标 CRM 二期） ─────────

DEADLINE_TYPE_LABEL = {
    'renewal': '商标续展',
    'three_year': '三年使用证据',
    'change': '变更备案',
    'reply': '答辩/复审',
}


def _deadline_meta(due_date, status, dtype=''):
    """期限事件分级：返回 (level, label, tone)。level 用于前端配色，label 给客户看。"""
    if status != 'pending':
        return ('done', '已处理', 'gray')
    if not due_date:
        return ('none', '—', 'gray')
    # 三年使用证据是持续性商机，不是一次性到期日，永远按「商机」呈现，不判失效
    if dtype == 'three_year':
        return ('watch', '商机', 'gold')
    try:
        days_left = (datetime.datetime.strptime(due_date[:10], '%Y-%m-%d').date()
                     - datetime.date.today()).days
    except (ValueError, TypeError):
        return ('none', '—', 'gray')
    if days_left < 0:
        if days_left >= -180:
            return ('grace', '宽展期', 'red')
        return ('expired', '已失效', 'gray')
    if days_left <= 7:
        return ('urgent', '超紧急', 'red')
    if days_left <= 30:
        return ('emergency', '紧急', 'darkorange')
    if days_left <= 90:
        return ('near', '临近', 'orange')
    if days_left <= 180:
        return ('watch', '关注', 'gold')
    return ('normal', '正常', 'green')


def _customer_prefill(customer_id):
    """按客户 ID 预填表单：返回 dict 或 None。用于「发起新申请/续展」时带入客户档案信息。"""
    customer_id = (customer_id or '').strip()
    if not customer_id:
        return None
    db = get_db()
    row = db.execute("SELECT * FROM customers WHERE id=?", (customer_id,)).fetchone()
    db.close()
    if not row:
        return None
    return {
        'applicant_name': row['name'] or '',
        'credit_code': decrypt_field(row['credit_code'] or ''),
        'contact_person': row['contact_person'] or '',
        'contact_phone': row['contact_phone'] or '',
        'contact_address': row['contact_address'] or '',
        'email': row['email'] or '',
        'agent_org': row['agent_org'] or '',
    }


@app.route('/trademark/api/customers')
@role_required('admin')
def api_customers():
    db = get_db()
    rows = db.execute('''
        SELECT c.*,
          (SELECT COUNT(*) FROM renewal_monitor rm WHERE rm.customer_id=c.id AND rm.status='active') AS trademark_count,
          (SELECT COUNT(*) FROM renewal_monitor rm WHERE rm.customer_id=c.id AND rm.status='active' AND rm.expiry_date >= date('now', '-180 days')) AS renewal_urgent_count,
          (SELECT COUNT(*) FROM cases ca WHERE ca.customer_id=c.id) AS case_count,
          (SELECT COUNT(*) FROM deadlines d WHERE d.customer_id=c.id AND d.status='pending') AS pending_deadline_count,
          (SELECT MIN(d.due_date) FROM deadlines d WHERE d.customer_id=c.id AND d.status='pending' AND d.due_date >= date('now', '-180 days')) AS earliest_due_date,
          (SELECT COALESCE(SUM(f.amount - f.paid), 0) FROM fees f JOIN cases ca ON f.case_id=ca.id WHERE ca.customer_id=c.id) AS unpaid_amount
        FROM customers c
        ORDER BY (SELECT MIN(d.due_date) FROM deadlines d WHERE d.customer_id=c.id AND d.status='pending' AND d.due_date >= date('now', '-180 days')) IS NULL,
                 (SELECT MIN(d.due_date) FROM deadlines d WHERE d.customer_id=c.id AND d.status='pending' AND d.due_date >= date('now', '-180 days')) ASC,
                 c.name ASC
    ''').fetchall()
    db.close()
    result = []
    for r in rows:
        c = dict(r)
        c['credit_code'] = mask_field(decrypt_field(c.get('credit_code') or ''))
        c['id_number'] = mask_field(decrypt_field(c.get('id_number') or ''))
        result.append(c)
    return jsonify(result)


@app.route('/trademark/api/customer/<int:customer_id>')
@role_required('admin')
def api_customer_detail(customer_id):
    db = get_db()
    c = db.execute("SELECT * FROM customers WHERE id=?", (customer_id,)).fetchone()
    if not c:
        db.close()
        return jsonify({'ok': False, 'error': '客户不存在'}), 404

    trademarks = [dict(r) for r in db.execute(
        "SELECT * FROM renewal_monitor WHERE customer_id=? ORDER BY expiry_date ASC", (customer_id,)
    ).fetchall()]

    deadline_rows = db.execute('''
        SELECT d.*, rm.registration_no, rm.trademark_name, rm.category, rm.expiry_date
        FROM deadlines d LEFT JOIN renewal_monitor rm ON d.monitor_id=rm.id
        WHERE d.customer_id=?
        ORDER BY d.status='pending' DESC, d.due_date ASC
    ''', (customer_id,)).fetchall()

    deadlines = []
    today = datetime.date.today()
    for dr in deadline_rows:
        d = dict(dr)
        level, label, tone = _deadline_meta(d.get('due_date'), d.get('status'), d.get('deadline_type'))
        days_left = None
        if d.get('due_date'):
            try:
                days_left = (datetime.datetime.strptime(d['due_date'][:10], '%Y-%m-%d').date() - today).days
            except (ValueError, TypeError):
                pass
        d.update({
            'level': level, 'label': label, 'tone': tone, 'days_left': days_left,
            'type_label': DEADLINE_TYPE_LABEL.get(d.get('deadline_type'), d.get('deadline_type')),
        })
        deadlines.append(d)

    cases = [_decrypt_case_creds(dict(r)) for r in db.execute(
        "SELECT * FROM cases WHERE customer_id=? ORDER BY updated_at DESC", (customer_id,)
    ).fetchall()]

    fees = [dict(r) for r in db.execute('''
        SELECT f.*, ca.case_no, ca.applicant_name
        FROM fees f LEFT JOIN cases ca ON f.case_id=ca.id
        WHERE ca.customer_id=? ORDER BY f.created_at DESC
    ''', (customer_id,)).fetchall()]

    followups = [dict(r) for r in db.execute(
        "SELECT * FROM followups WHERE customer_id=? ORDER BY created_at DESC", (customer_id,)
    ).fetchall()]

    db.close()

    cust = dict(c)
    cust['credit_code'] = mask_field(decrypt_field(cust.get('credit_code') or ''))
    cust['id_number'] = mask_field(decrypt_field(cust.get('id_number') or ''))
    return jsonify({
        'customer': cust,
        'trademarks': trademarks,
        'deadlines': deadlines,
        'cases': cases,
        'fees': fees,
        'followups': followups,
        'summary': {
            'trademark_count': len([t for t in trademarks if t.get('status') == 'active']),
            'case_count': len(cases),
            'pending_deadline_count': len([d for d in deadlines if d.get('status') == 'pending']),
            'unpaid_amount': sum((f.get('amount', 0) or 0) - (f.get('paid', 0) or 0) for f in fees),
        },
    })


@app.route('/trademark/api/customer/<int:customer_id>', methods=['POST'])
@role_required('admin')
def api_customer_update(customer_id):
    user = request.current_user
    data = request.get_json() or {}
    if (data.get('contact_phone') or '').strip() and not _is_valid_mobile(data.get('contact_phone')):
        return jsonify({'ok': False, 'error': '手机号应为 11 位，以 1 开头'}), 400
    fields = ['name', 'credit_code', 'contact_person', 'contact_phone',
              'contact_address', 'email', 'agent_org', 'level',
              'province', 'city', 'district', 'street']
    updates = []
    params = []
    for f in fields:
        if f in data:
            val = (data[f] or '').strip()
            if f == 'credit_code':
                updates.append("credit_code=?")
                params.append(encrypt_field(val))
                updates.append("credit_code_hash=?")
                params.append(lookup_hash(val) if val else '')
            else:
                updates.append(f"{f}=?")
                params.append(val)
    if not updates:
        return jsonify({'ok': False, 'error': '没有可更新的字段'}), 400
    updates.append("updated_at=CURRENT_TIMESTAMP")
    db = get_db()
    db.execute("UPDATE customers SET " + ", ".join(updates) + " WHERE id=?", params + [customer_id])
    db.commit()
    db.close()
    _audit(user, '更新客户档案', 'customer', customer_id)
    return jsonify({'ok': True})


@app.route('/trademark/api/customer/<int:customer_id>/followup', methods=['POST'])
@role_required('admin')
def api_customer_followup(customer_id):
    user = request.current_user
    data = request.get_json() or {}
    channel = (data.get('channel') or '电话').strip()
    content = (data.get('content') or '').strip()
    if not content:
        return jsonify({'ok': False, 'error': '跟进内容不能为空'}), 400
    db = get_db()
    c = db.execute("SELECT id FROM customers WHERE id=?", (customer_id,)).fetchone()
    if not c:
        db.close()
        return jsonify({'ok': False, 'error': '客户不存在'}), 404
    db.execute("INSERT INTO followups (customer_id, channel, content) VALUES (?,?,?)",
               (customer_id, channel, content))
    db.commit()
    db.close()
    _audit(user, '记跟进', 'customer', customer_id, f'{channel}: {content}')
    return jsonify({'ok': True})


@app.route('/trademark/api/deadline/<int:deadline_id>/status', methods=['POST'])
@role_required('admin')
def api_deadline_status(deadline_id):
    user = request.current_user
    data = request.get_json() or {}
    status = data.get('status')
    if status not in ('pending', 'done', 'dismissed'):
        return jsonify({'ok': False, 'error': '状态不合法'}), 400
    db = get_db()
    db.execute("UPDATE deadlines SET status=? WHERE id=?", (status, deadline_id))
    db.commit()
    db.close()
    _audit(user, '更新期限状态', 'deadline', deadline_id, status)
    return jsonify({'ok': True})


@app.route('/trademark/customer/<int:customer_id>')
@role_required('admin')
def customer_detail_page(customer_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    return render_template('customer_detail.html', customer_id=customer_id, embed=embed, user=user)


# ─── 客户自助端口（v5.4） ─────────────────────────

@app.route('/trademark/customer/')
@role_required('client')
def customer_home():
    """客户自助端首页：我的档案 + 我的商标 + 新建申请入口"""
    user = request.current_user
    db = get_db()
    r = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    cid = r['customer_id'] if r else None
    if cid:
        cnt = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=? OR customer_id=?",
                         (user['user_id'], cid)).fetchone()[0]
    else:
        cnt = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=?", (user['user_id'],)).fetchone()[0]
    db.close()
    return render_template('customer_home.html', user=user, has_cases=(cnt > 0))


@app.route('/trademark/api/customer/profile')
@api_login_required
def api_customer_profile():
    """当前客户自己的档案"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    if not row or not row['customer_id']:
        db.close()
        return jsonify({'ok': False, 'error': '尚未建立客户档案'}), 404
    c = db.execute("SELECT * FROM customers WHERE id=?", (row['customer_id'],)).fetchone()
    db.close()
    if not c:
        return jsonify({'ok': False, 'error': '客户档案不存在'}), 404
    profile = dict(c)
    profile.pop('credit_code_hash', None)  # 内部查重哈希，不下发客户
    profile['credit_code'] = mask_field(decrypt_field(profile.get('credit_code') or ''))
    profile['id_number'] = mask_field(decrypt_field(profile.get('id_number') or ''))
    return jsonify({'ok': True, 'profile': profile})


@app.route('/trademark/api/customer/profile', methods=['POST'])
@api_login_required
def api_customer_profile_update():
    """客户编辑自己的档案（联系信息 + 行业）"""
    user = request.current_user
    data = request.get_json() or {}
    db = get_db()
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    if not row or not row['customer_id']:
        db.close()
        return jsonify({'ok': False, 'error': '尚未建立客户档案'}), 404
    cid = row['customer_id']
    fields = {
        'contact_person': (data.get('contact_person') or '').strip(),
        'contact_phone': (data.get('contact_phone') or '').strip(),
        'contact_address': (data.get('contact_address') or '').strip(),
        'industry': (data.get('industry') or '').strip(),
    }
    if fields['contact_phone'] and not _is_valid_mobile(fields['contact_phone']):
        db.close()
        return jsonify({'ok': False, 'error': '手机号应为 11 位，以 1 开头'}), 400
    db.execute(
        "UPDATE customers SET contact_person=?, contact_phone=?, contact_address=?, industry=?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
        (fields['contact_person'], fields['contact_phone'], fields['contact_address'], fields['industry'], cid)
    )
    db.commit()
    db.close()
    return jsonify({'ok': True})


def _customer_display_status(case):
    """客户视角案件状态：草稿 / 已确认 / 审核中 / 已下证"""
    latest = (case.get('latest_status') or '').strip()
    if latest == '已注册':
        return '已下证'
    if latest in ('已提交商标局', '已受理', '初审公告', '注册公告'):
        return '审核中'
    st = (case.get('status') or '').strip()
    if st == 'submitted':
        return '已提交'
    if (case.get('status') or '') == 'confirmed':
        return '已确认'
    return '草稿'


@app.route('/trademark/api/case/auto-desc')
@api_login_required
def api_case_auto_desc():
    name = (request.args.get('name') or '').strip()
    mark_type = (request.args.get('type') or '普通').strip()
    is_color = request.args.get('color', '0') in ('1', 'true', 'yes')
    has_image = request.args.get('image', '0') in ('1', 'true', 'yes')
    if not name:
        return jsonify({'ok': False, 'error': '请提供商标名称'}), 422
    desc = '商标由中文\'' + name + '\'构成。'
    if has_image:
        desc += '图样为指定图形，'
    if is_color:
        desc += '指定颜色。'
    else:
        desc += '不指定颜色。'
    return jsonify({'ok': True, 'desc': desc})


@app.route('/trademark/api/customer/industry-recommend')
@api_login_required
def api_customer_industry_recommend():
    """根据客户建档时填写的行业，返回推荐保护类别"""
    user = request.current_user
    db = get_db()
    industry = (request.args.get('industry') or '').strip()
    if not industry:
        if user['role'] == 'admin':
            ind_row = db.execute("SELECT industry FROM customers WHERE industry IS NOT NULL AND industry!='' ORDER BY id LIMIT 1").fetchone()
            if ind_row:
                industry = (ind_row['industry'] or '').strip()
        else:
            row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
            if row and row['customer_id']:
                c = db.execute("SELECT industry FROM customers WHERE id=?", (row['customer_id'],)).fetchone()
                if c:
                    industry = (c['industry'] or '').strip()
    if not industry:
        db.close()
        return jsonify({'ok': True, 'industry': '', 'categories': [], 'empty': True}), 200
    cats = db.execute(
        "SELECT category, cat_level, reason FROM industry_categories "
        "WHERE industry=? ORDER BY sort_order",
        (industry,)
    ).fetchall()
    db.close()
    return jsonify({'ok': True, 'industry': industry, 'categories': [dict(c) for c in cats]})


@app.route('/trademark/api/customer/my-cases')
@api_login_required
def api_customer_my_cases():
    """客户自己的商标案件列表（自己提交的 + 关联到本人档案的）"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    cid = row['customer_id'] if row else None
    sql = '''
        SELECT c.id, c.case_no, c.trademark_name, c.status, c.created_at, c.updated_at, c.case_type,
               (SELECT GROUP_CONCAT(DISTINCT cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories,
               (SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count,
               (SELECT sl.to_status FROM case_status_log sl WHERE sl.case_id=c.id ORDER BY sl.id DESC LIMIT 1) AS latest_status,
               (SELECT o.order_no FROM orders o WHERE o.case_id=c.id ORDER BY o.id DESC LIMIT 1) AS order_no,
               (SELECT o.assignee FROM orders o WHERE o.case_id=c.id ORDER BY o.id DESC LIMIT 1) AS assignee,
               (SELECT o.accepted_at FROM orders o WHERE o.case_id=c.id ORDER BY o.id DESC LIMIT 1) AS accepted_at,
               (SELECT IFNULL(SUM(f.amount),0) FROM fees f WHERE f.case_id=c.id AND f.caliber<>'已作废') AS fee_amount,
               (SELECT IFNULL(SUM(p.amount),0) FROM payments p WHERE p.case_id=c.id AND p.status='confirmed') AS fee_paid
        FROM cases c
        WHERE {cond}
        ORDER BY c.updated_at DESC
    '''
    if cid:
        rows = db.execute(sql.format(cond="c.user_id=? OR c.customer_id=?"), (user['user_id'], cid)).fetchall()
    else:
        rows = db.execute(sql.format(cond="c.user_id=?"), (user['user_id'],)).fetchall()
    db.close()
    result = []
    _step = {'draft': 1, '草稿': 1, 'submitted': 1, 'confirmed': 2, '已确认': 2,
             '已提交商标局': 3, '已受理': 4, '初审公告': 4, '注册公告': 4, '审查中': 4,
             '已注册': 5, 'registered': 5}
    _pct = {1: 0, 2: 25, 3: 50, 4: 75, 5: 100}
    for r in rows:
        d = dict(r)
        d['display_status'] = _customer_display_status(d)
        st = _step.get((d.get('status') or 'draft').strip(), 1)
        st = max(st, _step.get((d.get('latest_status') or '').strip(), 1))
        d['progress_step'] = st
        d['progress_pct'] = _pct.get(st, 0)
        result.append(d)
    return jsonify({'ok': True, 'cases': result})


@app.route('/trademark/customer/case/<int:case_id>/bill')
@login_required
def customer_bill(case_id):
    """57ZG 客户账单页：费用明细 + 收款信息 + 上传付款凭证。"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = _decrypt_case_creds(dict(row))
    if not _case_access_allowed(db, case, user):
        db.close()
        return redirect('/trademark/customer/')
    fees = []
    for r in db.execute(
        "SELECT * FROM fees WHERE case_id=? ORDER BY created_at ASC, id ASC", (case_id,)
    ).fetchall():
        d = dict(r)
        notes = d.get('notes') or ''
        if '作废' in notes:
            d['caliber'] = '已作废'
        elif '待人工核定' in notes:
            d['caliber'] = '待核定'
        else:
            d['caliber'] = '已核定'
        fees.append(d)
    due, paid, pend_amt, pend_cnt = _case_due_paid(db, case_id)
    pay_rows = db.execute(
        "SELECT id, amount, method, status, payer_name, paid_at, created_at, voucher_url, reject_reason "
        "FROM payments WHERE case_id=? ORDER BY created_at DESC, id DESC", (case_id,)
    ).fetchall()
    cfg = db.execute("SELECT * FROM payment_config WHERE id=1").fetchone()
    mark_rows = db.execute(
        "SELECT trademark_name FROM case_marks WHERE case_id=? ORDER BY sort_order, id", (case_id,)
    ).fetchall()
    db.close()
    mark_names = [r['trademark_name'] for r in mark_rows]
    mark_count = len(mark_names)
    first_mark_name = mark_names[0] if mark_names else ''
    payments = []
    for p in pay_rows:
        d = dict(p)
        d['method_label'] = PAYMENT_METHODS.get(d.get('method') or '', d.get('method') or '')
        d['created_at_local'] = to_local_str(d.get('created_at'))
        payments.append(d)
    config = dict(cfg) if cfg else {}
    config['complete'] = all((config.get(k) or '').strip() for k in PAYMENT_CONFIG_FIELDS)
    return render_template('bill.html', case=case, fees=fees,
                           due=round(due, 2), paid=round(paid, 2),
                           unpaid=round(max(due - paid, 0), 2),
                           pending_amount=round(pend_amt, 2), pending_count=pend_cnt,
                           mark_count=mark_count, first_mark_name=first_mark_name,
                           payments=payments, config=config, user=user)


@app.route('/trademark/api/customer/payments', methods=['POST'])
@api_login_required
def api_customer_payments_add():
    """客户上传付款凭证 → 建 pending 收款记录，等待管理员核对。"""
    user = request.current_user
    try:
        case_id = int(request.form.get('case_id') or 0)
    except (TypeError, ValueError):
        case_id = 0
    if case_id <= 0:
        return jsonify({'ok': False, 'error': '请选择案件'}), 400
    try:
        amount = float(request.form.get('amount') or 0)
    except (TypeError, ValueError):
        amount = 0
    if amount <= 0:
        return jsonify({'ok': False, 'error': '金额必须大于 0'}), 400
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    case = _decrypt_case_creds(dict(row))
    if not _case_access_allowed(db, case, user):
        db.close()
        return jsonify({'ok': False, 'error': '无权操作该案件'}), 403
    cid_row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    cid = cid_row['customer_id'] if cid_row else None
    db.close()
    voucher_url = ''
    file = request.files.get('voucher')
    if file and file.filename:
        url, err = _store_upload(file, cid, kind='voucher')
        if err:
            return jsonify({'ok': False, 'error': err}), 400
        voucher_url = url
    db = get_db()
    cur = db.execute(
        "INSERT INTO payments (case_id, amount, method, status, payer_name, voucher_url, "
        "operator, paid_at, notes) VALUES (?, ?, 'transfer', 'pending', ?, ?, ?, ?, ?)",
        (case_id, amount, (request.form.get('payer_name') or '').strip(), voucher_url,
         user.get('username', ''),
         (request.form.get('paid_at') or '').strip() or datetime.date.today().isoformat(),
         (request.form.get('notes') or '').strip())
    )
    db.commit()
    pid = cur.lastrowid
    db.close()
    _audit(user, '客户上传付款凭证', 'payment', pid, f'案件{case_id} ¥{amount}')
    return jsonify({'ok': True, 'id': pid})


@app.route('/trademark/portal')
@login_required
def client_portal():
    """[已废弃] 客户自助门户并入客户中心。
    模板 client_portal.html 已移出至 /root/tm_backups/deprecated/（57ZB5）；
    路由保留 302，仅用于兼容历史收藏链接，不要新增引用。"""
    return redirect('/trademark/customer/', code=302)


@app.route('/trademark/api/industry/recommend')
@api_login_required
def api_industry_recommend():
    """行业推荐：关键词 → 推荐类别组合。优先行业知识库匹配，fallback 商品反查。"""
    kw = (request.args.get('kw') or '').strip()
    if not kw:
        return jsonify({'ok': False, 'error': '请输入您的业务关键词'}), 400

    db = get_db()
    # 1) 行业知识库匹配（keywords 字段）
    rows = db.execute(
        "SELECT DISTINCT industry FROM industry_categories WHERE keywords LIKE ?",
        (f'%{kw}%',)
    ).fetchall()
    industries = [r['industry'] for r in rows]

    if industries:
        # 取第一个匹配行业（可扩展为多行业聚合），返回其类别组合
        industry = industries[0]
        cats = db.execute(
            "SELECT category, cat_level, reason FROM industry_categories "
            "WHERE industry=? ORDER BY sort_order",
            (industry,)
        ).fetchall()
        db.close()
        return jsonify({
            'ok': True, 'matched': 'industry', 'industry': industry,
            'categories': [dict(c) for c in cats]
        })

    # 2) 商品/服务反查（goods 表）
    goods_rows = db.execute(
        "SELECT DISTINCT category, name FROM goods WHERE name LIKE ? ORDER BY LENGTH(name) LIMIT 20",
        (f'%{kw}%',)
    ).fetchall()
    db.close()
    cats_map = {}
    for g in goods_rows:
        cats_map.setdefault(g['category'], []).append(g['name'])
    categories = []
    for cat, names in cats_map.items():
        categories.append({
            'category': cat,
            'cat_level': 'core',
            'reason': f"第{cat}类：包含 {('、'.join(names[:4]))} 等商品/服务",
            'goods_hint': names[:4]
        })
    return jsonify({
        'ok': True, 'matched': 'goods', 'industry': None,
        'categories': categories
    })


@app.route('/trademark/api/classify/upload-image', methods=['POST'])
@api_login_required
def api_classify_upload_image():
    """下单页商标图样上传：校验魔数 + 落盘 private/attachments + 返回受登录保护的 token URL"""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400
    file = request.files['file']
    if not file.filename:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    user = request.current_user
    db = get_db()
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    db.close()
    customer_id = row['customer_id'] if row else None

    url, err = _store_upload(file, customer_id, max_px=800)
    if err:
        return jsonify({'ok': False, 'error': err}), 400
    return jsonify({'ok': True, 'url': url, 'filename': file.filename})


@app.route('/trademark/classify-image/<path:subpath>')
@login_required
def classify_image(subpath):
    parts = [p for p in subpath.replace('\\', '/').split('/') if p and p not in ('.', '..')]
    filepath = os.path.join(CLASSIFY_IMAGE_DIR, *parts)
    if not os.path.isfile(filepath):
        return "图片不存在", 404
    return send_file(filepath)


@app.route('/trademark/api/upload-temp-image', methods=['POST'])
@api_login_required
def api_upload_temp_image():
    """下单页图样上传：校验魔数 + 落盘 private + 返回 token URL（随订单一起落库）"""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    user = request.current_user
    db = get_db()
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    db.close()
    customer_id = row['customer_id'] if row else None

    url, err = _store_upload(file, customer_id, max_px=800)
    if err:
        return jsonify({'ok': False, 'error': err}), 400
    return jsonify({'ok': True, 'filename': url})


@app.route('/trademark/api/portal/demand', methods=['POST'])
@api_login_required
def api_portal_demand():
    """提交客户自助需求单：存 cases（draft + source='client'）+ 类别 + 商品 + 套餐费用"""
    user = request.current_user
    data = request.get_json() or {}
    package = (data.get('package') or '普通').strip()           # 普通/无忧
    fee_total = data.get('fee_total')

    _ENUM_TYPES = ('文字', '图形', '文字及图形')

    def _norm_mark(m, idx, strict):
        """归一化并校验单个标；返回 (dict, None) 或 (None, 错误文案)。"""
        name = (m.get('name') or m.get('trademark_name') or '').strip()
        mtype = (m.get('mark_type') or '文字').strip()
        if strict and mtype not in _ENUM_TYPES:
            return None, '第%d个商标类型不合法' % (idx + 1)
        if mtype not in _ENUM_TYPES:
            mtype = '文字'                                       # 单标兼容：非法类型回落
        if mtype != '图形' and not name:
            return None, ('请填写商标名称' if idx == 0 else '第%d个商标请填写名称' % (idx + 1))
        image = (m.get('image') or '').strip()
        if not image:
            return None, ('请先上传商标图样' if idx == 0 else '第%d个商标请上传图样' % (idx + 1))
        if not os.path.isfile(_image_filepath(image)):
            return None, ('商标图样无效，请重新上传' if idx == 0 else '第%d个商标图样无效' % (idx + 1))
        cats = m.get('categories') or []
        if not isinstance(cats, list) or not cats:
            return None, ('请至少选择一个类别' if idx == 0 else '第%d个商标请至少选择一个类别' % (idx + 1))
        return {'name': name, 'type': mtype, 'image': image,
                'desc': (m.get('desc') or m.get('trademark_desc') or '').strip(),
                'categories': cats}, None

    marks_payload = data.get('marks') if isinstance(data.get('marks'), list) and len(data.get('marks')) > 0 else None
    mark_defs = []
    if marks_payload:
        for i, m in enumerate(marks_payload):
            if not isinstance(m, dict):
                return jsonify({'ok': False, 'error': '第%d个商标数据格式错误' % (i + 1)}), 400
            nd, err = _norm_mark(m, i, True)
            if err:
                return jsonify({'ok': False, 'error': err}), 400
            mark_defs.append(nd)
    else:
        nd, err = _norm_mark({
            'name': data.get('trademark_name'),
            'mark_type': data.get('mark_type'),
            'image': data.get('image'),
            'desc': data.get('trademark_desc'),
            'categories': data.get('categories'),
        }, 0, False)
        if err:
            return jsonify({'ok': False, 'error': err}), 400
        mark_defs.append(nd)

    # 首标值写入 cases（向后兼容旧字段读取）
    first = mark_defs[0]
    trademark_name = first['name']
    mark_type = first['type']
    image = first['image']
    trademark_desc = first['desc']

    db = get_db()
    # 关联客户档案，并按档案带出申请人信息
    customer_id = None
    row = db.execute("SELECT customer_id FROM users WHERE id=?", (user['user_id'],)).fetchone()
    if row:
        customer_id = row['customer_id']
    cust = {}
    if customer_id:
        crow = db.execute(
            "SELECT name, credit_code, contact_person, contact_phone, contact_address, "
            "email, agent_org, applicant_type, id_number FROM customers WHERE id=?",
            (customer_id,)
        ).fetchone()
        if crow:
            cust = dict(crow)
            cust['credit_code'] = decrypt_field(cust.get('credit_code') or '')
            cust['id_number'] = decrypt_field(cust.get('id_number') or '')

    def _cv(key):
        return (cust.get(key) or '').strip()

    form_extra = json.dumps({'package': package, 'fee_total': fee_total,
                             'mark_type': mark_type, 'order_step': 1}, ensure_ascii=False)

    case_no = next_case_no('', 'new')
    cur = db.execute(
        "INSERT INTO cases (case_no, user_id, customer_id, applicant_name, applicant_address, "
        "credit_code, applicant_type, id_number, email, agent_org, "
        "trademark_name, trademark_type, trademark_desc, trademark_image, status, case_type, source, "
        "contact_person, contact_phone, form_extra, monitor_origin) "
        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (case_no, user['user_id'], customer_id, _cv('name'), _cv('contact_address'),
         encrypt_field(_cv('credit_code')), _cv('applicant_type'), encrypt_field(_cv('id_number')), _cv('email'), _cv('agent_org'),
         trademark_name, '普通', trademark_desc, image,
         'draft', 'new', 'client',
         (data.get('contact_person') or '').strip() or _cv('contact_person'),
         (data.get('contact_phone') or '').strip() or _cv('contact_phone'), form_extra, 'manual')
    )
    case_id = cur.lastrowid

    # 逐标写入（单标即 1 轮，输出与原逻辑一致）
    item_order = 0
    per_mark_counts = []          # [(mark_id, {category: 项数}), ...]
    for sort_i, md in enumerate(mark_defs):
        cur_m = db.execute(
            "INSERT INTO case_marks (case_id, trademark_name, mark_type, trademark_image, sort_order) "
            "VALUES (?,?,?,?,?)",
            (case_id, md['name'], md['type'], md['image'], sort_i))
        mid = cur_m.lastrowid
        m_counts = {}
        for c in md['categories']:
            if not isinstance(c, dict):
                continue
            cat = c.get('category')
            if cat is None:
                continue
            db.execute(
                "INSERT OR IGNORE INTO case_categories (case_id, mark_id, category) VALUES (?,?,?)",
                (case_id, mid, cat)
            )
            goods = c.get('goods') or []
            if isinstance(goods, list):
                for g in goods:
                    if not isinstance(g, dict):
                        continue
                    db.execute(
                        "INSERT INTO case_items (case_id, mark_id, goods_code, goods_name, category, similar_group, sort_order) "
                        "VALUES (?,?,?,?,?,?,?)",
                        (case_id, mid, (g.get('code') or '').strip(), (g.get('name') or '').strip(),
                         cat, (g.get('similar_group') or '').strip(), item_order)
                    )
                    item_order += 1
                    m_counts[cat] = m_counts.get(cat, 0) + 1
        per_mark_counts.append((mid, m_counts))

    # 客户下单：57ZF 以 case_items 实库数据强制复算，前端值仅用于比对
    if len(mark_defs) == 1:
        _fee_rows = db.execute(
            "SELECT category, COUNT(*) c FROM case_items WHERE case_id=? GROUP BY category",
            (case_id,)).fetchall()
        cat_counts = {r['category']: r['c'] for r in _fee_rows}
        server_total = _calc_fee(package, cat_counts)
    else:
        server_total = round(sum(_calc_fee(package, mc) for _mid, mc in per_mark_counts), 2)
        cat_counts = {}
        for _mid, mc in per_mark_counts:
            for _k, _v in mc.items():
                cat_counts[_k] = cat_counts.get(_k, 0) + _v
    try:
        client_total = float(fee_total) if fee_total not in (None, '') else None
    except (TypeError, ValueError):
        client_total = None
    if client_total is not None and abs(client_total - server_total) > 0.01:
        db.rollback()
        try:
            db.execute(
                "INSERT INTO audit_log (user_id, username, action, target_type, target_id, details) "
                "VALUES (?,?,?,?,?,?)",
                (user['user_id'], user.get('username', ''), '金额校验拒绝', 'case', 0,
                 json.dumps({'传入值': round(client_total, 2), '复算值': server_total,
                             '套餐': package, '类数': len(cat_counts),
                             '项数': sum(cat_counts.values())}, ensure_ascii=False)))
            db.commit()
        except Exception:
            pass
        db.close()
        return jsonify({'ok': False, 'code': 'PRICE_MISMATCH',
                        'error': '价格已更新，请确认后重新提交',
                        'server_total': server_total}), 400
    _payload_cat_count = len(cat_counts)
    _auto_case_fee(db, case_id, server_total, package, mark_type,
                   cat_count=_payload_cat_count, item_count=item_order)

    # 56C1 双写：案件照旧生成，额外留一条待接单订单（同一事务，不改动上面任何建单逻辑）
    _all_cats = []
    for md in mark_defs:
        for c in md['categories']:
            if isinstance(c, dict) and c.get('category') is not None:
                _all_cats.append(str(c.get('category')))
    cat_list = ','.join(_all_cats)
    order_subject = trademark_name or ('（图形商标）' if mark_type == '图形' else '')
    db.execute(
        "INSERT INTO orders (order_no, customer_id, case_id, case_type, subject, categories, "
        "remark, source, status, amount, created_at, updated_at) "
        "VALUES (?,?,?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP,CURRENT_TIMESTAMP)",
        (next_order_no(db), customer_id, case_id, 'new', order_subject, cat_list,
         (data.get('remark') or '').strip(), 'self', 'pending', server_total)
    )

    # 指令57C 客户提交：写状态流转日志（to_status='submitted' note='客户提交'）
    db.execute(
        "INSERT INTO case_status_log (case_id, from_status, to_status, operator, note) VALUES (?, NULL, 'submitted', ?, '客户提交')",
        (case_id, user.get('username', ''))
    )
    # 指令57E：提交即落 cases.status，消除「日志说 submitted、表里仍是 draft」的双轨
    db.execute("UPDATE cases SET status='submitted', updated_at=CURRENT_TIMESTAMP WHERE id=?", (case_id,))

    db.commit()
    db.close()
    _audit(user, '提交自助需求单', 'case', case_id, f'{trademark_name or "(未命名)"} · {case_no}')
    return jsonify({'ok': True, 'id': case_id, 'case_no': case_no})


@app.route('/trademark/api/portal/my-demands')
@api_login_required
def api_my_demands():
    """我的需求单列表（客户自助提交的）"""
    user = request.current_user
    db = get_db()
    rows = db.execute(
        "SELECT c.id, c.case_no, c.trademark_name, c.status, c.created_at, "
        "(SELECT GROUP_CONCAT(DISTINCT cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories "
        "FROM cases c WHERE c.user_id=? AND c.source='client' ORDER BY c.created_at DESC",
        (user['user_id'],)
    ).fetchall()
    db.close()
    return jsonify({'ok': True, 'demands': [dict(r) for r in rows]})


# ─── 56C1 客户订单（管理员接单） ───────────────

@app.route('/trademark/orders')
@role_required('admin')
def orders_page():
    embed = request.args.get('embed') == '1'
    return render_template('orders.html', embed=embed, user=request.current_user)


@app.route('/trademark/api/orders')
@api_admin_required
def api_orders():
    """订单列表：先取快照（保留未读红点），再把可见 pending 的 seen_at 补写一次（不覆盖已有值）"""
    db = get_db()
    rows = db.execute(
        "SELECT o.*, "
        "       COALESCE(cu.name, c.applicant_name, '') AS customer_name, "
        "       c.case_no AS case_no "
        "FROM orders o "
        "LEFT JOIN customers cu ON cu.id = o.customer_id "
        "LEFT JOIN cases c ON c.id = o.case_id "
        "ORDER BY o.created_at DESC, o.id DESC"
    ).fetchall()
    result = [dict(r) for r in rows]
    db.execute("UPDATE orders SET seen_at=datetime('now') "
               "WHERE status='pending' AND seen_at IS NULL")
    db.commit()
    db.close()
    return jsonify({'ok': True, 'orders': result})


@app.route('/trademark/api/orders/pending-count')
@api_admin_required
def api_orders_pending_count():
    db = get_db()
    n = db.execute("SELECT COUNT(*) FROM orders WHERE status='pending'").fetchone()[0]
    db.close()
    return jsonify({'ok': True, 'count': n})


@app.route('/trademark/api/orders/<int:order_id>/accept', methods=['POST'])
@api_admin_required
def api_order_accept(order_id):
    user = request.current_user
    db = get_db()
    cur = db.execute(
        "UPDATE orders SET status='accepted', assignee=?, "
        "accepted_at=datetime('now'), updated_at=datetime('now') "
        "WHERE id=? AND status='pending'",
        (user.get('username', ''), order_id)
    )
    if cur.rowcount == 0:
        db.close()
        return jsonify({'ok': False, 'error': '订单不存在或已被接单'}), 409
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    # 指令57C 接单：写状态流转日志（to_status 不变，note='顾问已接单 assigned=<assignee>'）
    if row and row['case_id']:
        cstat = db.execute("SELECT status FROM cases WHERE id=?", (row['case_id'],)).fetchone()
        cur_status = cstat['status'] if cstat else None
        db.execute(
            "INSERT INTO case_status_log (case_id, from_status, to_status, operator, note) VALUES (?, ?, ?, ?, ?)",
            (row['case_id'], cur_status, cur_status, user.get('username', ''),
             '顾问已接单 assigned=' + (user.get('username', '') or ''))
        )
    db.commit()
    db.close()
    _audit(user, '接单', 'order', order_id, row['order_no'] if row else '')
    return jsonify({'ok': True, 'order': dict(row)})


@app.route('/trademark/api/orders/<int:order_id>/status', methods=['POST'])
@api_admin_required
def api_order_status(order_id):
    data = request.get_json() or {}
    status = (data.get('status') or '').strip()
    if status not in ('processing', 'done'):
        return jsonify({'ok': False, 'error': '状态只能是 processing / done'}), 400
    user = request.current_user
    db = get_db()
    cur = db.execute(
        "UPDATE orders SET status=?, updated_at=datetime('now') "
        "WHERE id=? AND status IN ('accepted','processing','done')",
        (status, order_id)
    )
    db.commit()
    if cur.rowcount == 0:
        db.close()
        return jsonify({'ok': False, 'error': '订单尚未接单或不存在'}), 409
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    db.close()
    _audit(user, '更新订单状态', 'order', order_id,
           '%s → %s' % (row['order_no'] if row else '', status))
    return jsonify({'ok': True, 'order': dict(row)})


@app.route('/trademark/api/orders/handlers')
@api_admin_required
def api_order_handlers():
    """可指派的处理人：从用户表读在职管理员（不写死姓名）"""
    db = get_db()
    rows = db.execute(
        "SELECT username FROM users WHERE role='admin' AND IFNULL(disabled,0)=0 ORDER BY username"
    ).fetchall()
    db.close()
    return jsonify({'ok': True, 'handlers': [r['username'] for r in rows]})


def _valid_handler(db, username):
    return db.execute(
        "SELECT 1 FROM users WHERE username=? AND role='admin' AND IFNULL(disabled,0)=0",
        (username,)
    ).fetchone() is not None


@app.route('/trademark/api/orders/<int:order_id>/assign', methods=['POST'])
@api_admin_required
def api_order_assign(order_id):
    """分配：pending / accepted 订单指定处理人，留痕进 audit_log"""
    data = request.get_json() or {}
    assignee = (data.get('assignee') or '').strip()
    if not assignee:
        return jsonify({'ok': False, 'error': '请选择处理人'}), 400
    user = request.current_user
    db = get_db()
    if not _valid_handler(db, assignee):
        db.close()
        return jsonify({'ok': False, 'error': '处理人不存在或不可用'}), 400
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if not row or row['status'] not in ('pending', 'accepted'):
        db.close()
        return jsonify({'ok': False, 'error': '订单不存在或当前状态不可分配'}), 409
    db.execute("UPDATE orders SET assignee=?, updated_at=datetime('now') WHERE id=?",
               (assignee, order_id))
    db.commit()
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    db.close()
    _audit(user, '分配订单', 'order', order_id,
           '%s 分配给 %s' % (row['order_no'], assignee))
    return jsonify({'ok': True, 'order': dict(row)})


@app.route('/trademark/api/orders/<int:order_id>/reassign', methods=['POST'])
@api_admin_required
def api_order_reassign(order_id):
    """转派：仅 accepted，保留首次 accepted_at，写 reassigned_at"""
    data = request.get_json() or {}
    assignee = (data.get('assignee') or '').strip()
    if not assignee:
        return jsonify({'ok': False, 'error': '请选择处理人'}), 400
    user = request.current_user
    db = get_db()
    if not _valid_handler(db, assignee):
        db.close()
        return jsonify({'ok': False, 'error': '处理人不存在或不可用'}), 400
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if not row or row['status'] != 'accepted':
        db.close()
        return jsonify({'ok': False, 'error': '仅已接单订单可转派'}), 409
    old = row['assignee'] or ''
    db.execute(
        "UPDATE orders SET assignee=?, reassigned_at=datetime('now'), "
        "updated_at=datetime('now') WHERE id=? AND status='accepted'",
        (assignee, order_id)
    )
    db.commit()
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    db.close()
    _audit(user, '转派订单', 'order', order_id,
           '%s 转派：%s → %s' % (row['order_no'], old or '(空)', assignee))
    return jsonify({'ok': True, 'order': dict(row)})


@app.route('/trademark/api/orders/<int:order_id>/return', methods=['POST'])
@api_admin_required
def api_order_return(order_id):
    """退回：accepted → pending，清空 assignee / alerted_at / sla_alerted_at"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if not row or row['status'] != 'accepted':
        db.close()
        return jsonify({'ok': False, 'error': '仅已接单订单可退回'}), 409
    old = row['assignee'] or ''
    db.execute(
        "UPDATE orders SET status='pending', assignee='', alerted_at=NULL, "
        "sla_alerted_at=NULL, updated_at=datetime('now') "
        "WHERE id=? AND status='accepted'",
        (order_id,)
    )
    db.commit()
    row = db.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    db.close()
    _audit(user, '退回订单', 'order', order_id,
           '%s 退回待接单（原处理人 %s）' % (row['order_no'], old or '(空)'))
    return jsonify({'ok': True, 'order': dict(row)})


# ─── 案件生命周期 API ─────────────────────────

@app.route('/trademark/api/case/<int:case_id>/status-log')
@role_required('admin')
def api_case_status_log(case_id):
    db = get_db()
    rows = db.execute(
        "SELECT * FROM case_status_log WHERE case_id=? ORDER BY created_at ASC, id ASC", (case_id,)
    ).fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


@app.route('/trademark/api/case/<int:case_id>/status-log', methods=['POST'])
@role_required('admin')
def api_case_status_log_add(case_id):
    user = request.current_user
    data = request.get_json()
    to_status = (data.get('status') or data.get('to_status') or '').strip()
    notes = (data.get('notes') or data.get('note') or '').strip()
    if not to_status:
        return jsonify({'ok': False, 'error': '状态不能为空'}), 400
    allowed = ['draft', '草稿', 'submitted', '已提交', 'confirmed', '已确认',
               '已提交商标局', '已受理', '初审公告', '注册公告', '审查中',
               '已注册', 'registered']
    if to_status not in allowed:
        return jsonify({'ok': False, 'error': '非法状态', 'allowed': allowed}), 400
    db = get_db()
    old = db.execute("SELECT status FROM cases WHERE id=?", (case_id,)).fetchone()
    from_status = old['status'] if old else None
    # 日志写入与 cases.status 更新同事务；日志失败则整体回滚
    db.execute(
        "INSERT INTO case_status_log (case_id, from_status, to_status, operator, note) VALUES (?, ?, ?, ?, ?)",
        (case_id, from_status, to_status, user.get('username', ''), notes or '状态变更')
    )
    # 同步更新 cases.status
    db.execute("UPDATE cases SET status=?, updated_at=CURRENT_TIMESTAMP WHERE id=?", (to_status, case_id))
    db.commit()
    db.close()
    _audit(user, '更新案件状态', 'case', case_id, f'{from_status}→{to_status}: {notes}')
    return jsonify({'ok': True})


# ─── 费用台账 API ─────────────────────────────

@app.route('/trademark/api/case/<int:case_id>/fees')
@role_required('admin')
def api_case_fees(case_id):
    db = get_db()
    rows = db.execute(
        "SELECT * FROM fees WHERE case_id=? ORDER BY created_at DESC", (case_id,)
    ).fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


@app.route('/trademark/api/case/<int:case_id>/fees', methods=['POST'])
@role_required('admin')
def api_case_fees_add(case_id):
    user = request.current_user
    data = request.get_json()
    description = (data.get('description') or '').strip()
    if not description:
        return jsonify({'ok': False, 'error': '费用说明不能为空'}), 400
    db = get_db()
    db.execute(
        "INSERT INTO fees (case_id, description, fee_type, amount, paid, notes, fee_date) VALUES (?, ?, ?, ?, ?, ?, ?)",
        (case_id if case_id > 0 else None, description, data.get('fee_type', '代理费'), float(data.get('amount', 0)),
         float(data.get('paid', 0)), data.get('notes', ''), data.get('fee_date', ''))
    )
    db.commit()
    db.close()
    _audit(user, '添加费用', 'case', case_id if case_id > 0 else None, f'{description}: ¥{data.get("amount", 0)}')
    return jsonify({'ok': True})


@app.route('/trademark/api/fees/<int:fee_id>', methods=['DELETE'])
@role_required('admin')
def api_fee_delete(fee_id):
    user = request.current_user
    db = get_db()
    db.execute("DELETE FROM fees WHERE id=?", (fee_id,))
    db.commit()
    db.close()
    _audit(user, '删除费用', 'fee', fee_id)
    return jsonify({'ok': True})


@app.route('/trademark/api/fees/summary')
@role_required('admin')
def api_fees_summary():
    user = request.current_user
    db = get_db()
    if user['role'] == 'admin':
        rows = db.execute(
            "SELECT f.*, c.case_no, c.applicant_name FROM fees f LEFT JOIN cases c ON f.case_id=c.id ORDER BY f.created_at DESC"
        ).fetchall()
        total = db.execute(
            "SELECT COALESCE(SUM(CASE WHEN caliber='已作废' THEN 0 ELSE amount END),0) FROM fees"
        ).fetchone()
        paid = db.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE status='confirmed'").fetchone()[0]
    else:
        rows = db.execute(
            "SELECT f.*, c.case_no, c.applicant_name FROM fees f LEFT JOIN cases c ON f.case_id=c.id "
            "WHERE c.user_id=? ORDER BY f.created_at DESC", (user['user_id'],)
        ).fetchall()
        total = db.execute(
            "SELECT COALESCE(SUM(CASE WHEN f.caliber='已作废' THEN 0 ELSE f.amount END),0) FROM fees f "
            "LEFT JOIN cases c ON f.case_id=c.id WHERE c.user_id=?", (user['user_id'],)
        ).fetchone()
        paid = db.execute(
            "SELECT COALESCE(SUM(p.amount),0) FROM payments p "
            "LEFT JOIN cases c ON p.case_id=c.id WHERE p.status='confirmed' AND c.user_id=?",
            (user['user_id'],)
        ).fetchone()[0]
    db.close()
    fee_list = []
    for r in rows:
        d = dict(r)
        notes = d.get('notes') or ''
        if '作废' in notes:
            d['caliber'] = '已作废'
        elif '待人工核定' in notes:
            d['caliber'] = '待核定'
        else:
            d['caliber'] = '已核定'
        fee_list.append(d)
    pending = sum((f.get('amount') or 0) for f in fee_list if f['caliber'] == '待核定')
    reviewed = sum((f.get('amount') or 0) for f in fee_list if f['caliber'] == '已核定')
    pending_count = sum(1 for f in fee_list if f['caliber'] == '待核定')
    reviewed_count = sum(1 for f in fee_list if f['caliber'] == '已核定')
    return jsonify({
        'fees': fee_list,
        'total_amount': round(total[0], 2),
        'total_paid': round(paid, 2),
        'unpaid': round(total[0] - paid, 2),
        'pending_review_amount': round(pending, 2),
        'pending_review_count': pending_count,
        'reviewed_amount': round(reviewed, 2),
        'reviewed_count': reviewed_count,
    })


# ─── 57ZG 收款登记 API（线下转账 / 现金等，管理员核对）─────────

PAYMENT_METHODS = {'transfer': '对公转账', 'cash': '现金', 'wechat': '微信',
                   'alipay': '支付宝', 'other': '其他'}
PAYMENT_CONFIG_FIELDS = ('payee_name', 'bank_name', 'account_no', 'tax_no', 'contact_phone')


def _case_due_paid(db, case_id):
    """案件应收（排除作废）/ 已收（payments 已确认）/ 待核对（pending）。"""
    due = db.execute(
        "SELECT COALESCE(SUM(CASE WHEN caliber='已作废' THEN 0 ELSE amount END),0) "
        "FROM fees WHERE case_id=?", (case_id,)
    ).fetchone()[0]
    paid = db.execute(
        "SELECT COALESCE(SUM(amount),0) FROM payments WHERE case_id=? AND status='confirmed'",
        (case_id,)
    ).fetchone()[0]
    pend = db.execute(
        "SELECT COALESCE(SUM(amount),0), COUNT(*) FROM payments WHERE case_id=? AND status='pending'",
        (case_id,)
    ).fetchone()
    return due, paid, pend[0], pend[1]


@app.route('/trademark/api/case/<int:case_id>/payments')
@role_required('admin')
def api_case_payments(case_id):
    db = get_db()
    rows = db.execute(
        "SELECT * FROM payments WHERE case_id=? ORDER BY created_at DESC, id DESC", (case_id,)
    ).fetchall()
    due, paid, pend_amt, pend_cnt = _case_due_paid(db, case_id)
    db.close()
    out = []
    for r in rows:
        d = dict(r)
        d['method_label'] = PAYMENT_METHODS.get(d.get('method') or '', d.get('method') or '')
        out.append(d)
    return jsonify({'ok': True, 'payments': out, 'due': round(due, 2), 'paid': round(paid, 2),
                    'unpaid': round(max(due - paid, 0), 2),
                    'pending_amount': round(pend_amt, 2), 'pending_count': pend_cnt})


@app.route('/trademark/api/case/<int:case_id>/payments', methods=['POST'])
@role_required('admin')
def api_case_payments_add(case_id):
    user = request.current_user
    data = request.get_json(silent=True) or {}
    try:
        amount = float(data.get('amount') or 0)
    except (TypeError, ValueError):
        amount = 0
    if amount <= 0:
        return jsonify({'ok': False, 'error': '金额必须大于 0'}), 400
    method = (data.get('method') or 'transfer').strip()
    if method not in PAYMENT_METHODS:
        method = 'other'
    db = get_db()
    if not db.execute("SELECT id FROM cases WHERE id=?", (case_id,)).fetchone():
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    cur = db.execute(
        "INSERT INTO payments (case_id, amount, method, status, payer_name, voucher_url, voucher_note, "
        "operator, paid_at, confirmed_at, notes) "
        "VALUES (?, ?, ?, 'confirmed', ?, ?, ?, ?, ?, CURRENT_TIMESTAMP, ?)",
        (case_id, amount, method, (data.get('payer_name') or '').strip(),
         data.get('voucher_url') or '', data.get('voucher_note') or '',
         user.get('username', ''),
         (data.get('paid_at') or '').strip() or datetime.date.today().isoformat(),
         (data.get('notes') or '').strip())
    )
    db.commit()
    pid = cur.lastrowid
    db.close()
    _audit(user, '登记收款', 'case', case_id, f'¥{amount} {PAYMENT_METHODS[method]}')
    return jsonify({'ok': True, 'id': pid})


@app.route('/trademark/api/payments/<int:pid>/confirm', methods=['POST'])
@role_required('admin')
def api_payment_confirm(pid):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM payments WHERE id=?", (pid,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '收款记录不存在'}), 404
    if row['status'] == 'confirmed':
        db.close()
        return jsonify({'ok': True, 'already': True})
    db.execute(
        "UPDATE payments SET status='confirmed', confirmed_at=CURRENT_TIMESTAMP, operator=?, reject_reason=NULL "
        "WHERE id=?", (user.get('username', ''), pid)
    )
    db.commit()
    db.close()
    _audit(user, '确认收款', 'payment', pid, f'案件{row["case_id"]} ¥{row["amount"]}')
    return jsonify({'ok': True})


@app.route('/trademark/api/payments/<int:pid>/reject', methods=['POST'])
@role_required('admin')
def api_payment_reject(pid):
    user = request.current_user
    data = request.get_json(silent=True) or {}
    reason = (data.get('reason') or '').strip()
    if not reason:
        return jsonify({'ok': False, 'error': '请填写驳回原因'}), 400
    db = get_db()
    row = db.execute("SELECT * FROM payments WHERE id=?", (pid,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '收款记录不存在'}), 404
    db.execute(
        "UPDATE payments SET status='rejected', reject_reason=?, operator=?, confirmed_at=CURRENT_TIMESTAMP "
        "WHERE id=?", (reason, user.get('username', ''), pid)
    )
    db.commit()
    db.close()
    _audit(user, '驳回收款', 'payment', pid, f'案件{row["case_id"]} ¥{row["amount"]} 原因={reason}')
    return jsonify({'ok': True})


@app.route('/trademark/api/payments/pending')
@role_required('admin')
def api_payments_pending():
    db = get_db()
    rows = db.execute(
        "SELECT p.*, c.case_no, c.applicant_name FROM payments p "
        "LEFT JOIN cases c ON p.case_id=c.id WHERE p.status='pending' "
        "ORDER BY p.created_at ASC, p.id ASC"
    ).fetchall()
    db.close()
    out = []
    for r in rows:
        d = dict(r)
        d['method_label'] = PAYMENT_METHODS.get(d.get('method') or '', d.get('method') or '')
        out.append(d)
    total = sum((r['amount'] or 0) for r in rows)
    return jsonify({'ok': True, 'payments': out, 'count': len(rows), 'amount': round(total, 2)})


@app.route('/trademark/api/payment-config')
@role_required('admin')
def api_payment_config_get():
    db = get_db()
    row = db.execute("SELECT * FROM payment_config WHERE id=1").fetchone()
    db.close()
    return jsonify({'ok': True, 'config': dict(row) if row else {}})


@app.route('/trademark/api/payment-config', methods=['POST'])
@role_required('admin')
def api_payment_config_update():
    user = request.current_user
    data = request.get_json(silent=True) or {}
    vals = [(data.get(k) or '').strip() for k in PAYMENT_CONFIG_FIELDS]
    db = get_db()
    db.execute(
        "UPDATE payment_config SET payee_name=?, bank_name=?, account_no=?, tax_no=?, "
        "contact_phone=?, updated_at=CURRENT_TIMESTAMP WHERE id=1", vals
    )
    db.commit()
    db.close()
    _audit(user, '更新收款信息', 'payment_config', 1, f'收款户名={vals[0]}')
    return jsonify({'ok': True})


# ─── 操作审计日志 API ──────────────────────────

@app.route('/trademark/api/audit-log')
@role_required('admin')
def api_audit_log():
    limit = request.args.get('limit', 100, type=int)
    db = get_db()
    rows = db.execute(
        "SELECT * FROM audit_log ORDER BY created_at DESC LIMIT ?", (limit,)
    ).fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


# ─── 续展/变更/转让 文件生成 API（表单工作流）──────────

def _generate_case_zip(case_id, user):
    """从 cases 表读取数据，调用 docx_generator 生成 ZIP。"""
    from docx_generator import generate_form_files
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return None, "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return None, "无权查看", 403
    regs = db.execute(
        "SELECT registration_no, trademark_name, category FROM case_registrations WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    db.close()
    case_dict = _decrypt_case_creds(dict(case))
    case_dict['registrations'] = [{'registration_no': r['registration_no'], 'trademark_name': r['trademark_name'], 'category': r['category'] or ''} for r in regs]
    # 从每行商标汇总类别（去重排序）
    cats_set = set()
    for r in case_dict['registrations']:
        c = r.get('category', '').strip()
        if c:
            for part in c.replace('，', ',').replace('、', ',').split(','):
                part = part.strip()
                if part:
                    cats_set.add(part)
    case_dict['categories'] = ','.join(sorted(cats_set, key=lambda x: int(x) if x.isdigit() else 999))
    safe_name = case_dict['case_no'] if case_dict['case_no'] else 'export'

    files = generate_form_files(case_dict)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for fname, fdata in files:
            zf.writestr(f'{safe_name}_{fname}', fdata.getvalue())
    buf.seek(0)
    return buf, safe_name, None


@app.route('/trademark/api/renewal/<int:case_id>/generate')
@role_required('admin')
def api_renewal_generate(case_id):
    buf, name_or_err, code = _generate_case_zip(case_id, request.current_user)
    if code:
        return name_or_err, code
    return send_file(buf, mimetype='application/zip',
        as_attachment=True, download_name=f'{name_or_err}_续展文件.zip')


@app.route('/trademark/api/renewal/template')
@role_required('admin')
def api_renewal_template():
    """下载续展导入模板"""
    template_path = os.path.join(os.path.dirname(__file__), '续展导入模板.xlsx')
    if not os.path.exists(template_path):
        return "模板文件不存在", 404
    return send_file(template_path, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name='续展导入模板.xlsx')


@app.route('/trademark/api/renewal/import', methods=['POST'])
@role_required('admin')
def api_renewal_import():
    """续展表单批量导入：解析 xlsx，返回 {registration_no, trademark_name, category} 数组。"""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400
    file = request.files['file']
    if not file.filename:
        return jsonify({'ok': False, 'error': '文件名为空'}), 400
    if not file.filename.lower().endswith('.xlsx'):
        return jsonify({'ok': False, 'error': '仅支持 .xlsx 格式'}), 400

    try:
        wb = openpyxl.load_workbook(file, data_only=True)
        ws = wb.active
        registrations = []
        for row in ws.iter_rows(min_row=2, max_col=3, values_only=True):
            reg_no = str(row[0]).strip() if row[0] else ''
            if not reg_no or reg_no.startswith('说明'):
                continue
            tm_name = str(row[1]).strip() if len(row) > 1 and row[1] else ''
            category = str(row[2]).strip() if len(row) > 2 and row[2] else ''
            registrations.append({
                'registration_no': reg_no,
                'trademark_name': tm_name,
                'category': category
            })
        wb.close()
        if not registrations:
            return jsonify({'ok': False, 'error': '未读取到有效数据，请检查模板格式'}), 400
        return jsonify({'ok': True, 'registrations': registrations, 'count': len(registrations)})
    except Exception as e:
        return jsonify({'ok': False, 'error': f'文件解析失败: {str(e)}'}), 400


@app.route('/trademark/api/change/<int:case_id>/generate')
@role_required('admin')
def api_change_generate(case_id):
    buf, name_or_err, code = _generate_case_zip(case_id, request.current_user)
    if code:
        return name_or_err, code
    return send_file(buf, mimetype='application/zip',
        as_attachment=True, download_name=f'{name_or_err}_变更文件.zip')


@app.route('/trademark/api/transfer/<int:case_id>/generate')
@role_required('admin')
def api_transfer_generate(case_id):
    buf, name_or_err, code = _generate_case_zip(case_id, request.current_user)
    if code:
        return name_or_err, code
    return send_file(buf, mimetype='application/zip',
        as_attachment=True, download_name=f'{name_or_err}_转让文件.zip')


# ─── 续展监控 API ─────────────────────────────────

@app.route('/trademark/api/renewal-monitor', methods=['GET'])
@role_required('admin')
def api_renewal_monitor_list():
    db = get_db()
    rows = db.execute(
        "SELECT * FROM renewal_monitor ORDER BY expiry_date ASC"
    ).fetchall()
    result = []
    for r in rows:
        d = dict(r)
        # 联查分类明细
        cats = db.execute(
            "SELECT category, goods FROM renewal_monitor_categories WHERE monitor_id=? ORDER BY category",
            (d['id'],)
        ).fetchall()
        d['categories'] = [dict(c) for c in cats]
        result.append(d)
    db.close()
    return jsonify(result)


@app.route('/trademark/api/renewal-monitor', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_add():
    data = request.get_json()
    reg_no = data.get('registration_no', '').strip()
    if not reg_no:
        return jsonify({'ok': False, 'error': '商标注册号不能为空'}), 400

    db = get_db()
    cur = db.execute('''
        INSERT INTO renewal_monitor (registration_no, trademark_name, category,
        applicant_name, applicant_address, credit_code, contact_person,
        contact_phone, contact_address, contact_zip, email,
        registration_date, expiry_date, agent_org, notes, status, source)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    ''', (
        reg_no,
        data.get('trademark_name', ''),
        data.get('category', ''),
        data.get('applicant_name', ''),
        data.get('applicant_address', ''),
        data.get('credit_code', ''),
        data.get('contact_person', ''),
        data.get('contact_phone', ''),
        data.get('contact_address', ''),
        data.get('contact_zip', ''),
        data.get('email', ''),
        data.get('registration_date', ''),
        data.get('expiry_date', ''),
        data.get('agent_org', ''),
        data.get('notes', ''),
        data.get('status', 'active'),
        'manual'
    ))
    monitor_id = cur.lastrowid

    # 写入分类明细表
    category_str = data.get('category', '')
    if category_str:
        for cat in category_str.split(','):
            cat = cat.strip()
            if cat.isdigit():
                db.execute(
                    "INSERT OR IGNORE INTO renewal_monitor_categories (monitor_id, category) VALUES (?,?)",
                    (monitor_id, int(cat))
                )

    # 回填客户 + 生成期限事件
    cid = ensure_customer(db, data.get('credit_code', ''), data.get('applicant_name', ''),
                          data.get('contact_person', ''), data.get('contact_phone', ''),
                          data.get('contact_address', ''), data.get('email', ''),
                          data.get('agent_org', ''))
    if cid:
        db.execute("UPDATE renewal_monitor SET customer_id=? WHERE id=?", (cid, monitor_id))
        generate_deadlines(db)

    db.commit()
    db.close()
    return jsonify({'ok': True, 'id': monitor_id})


@app.route('/trademark/api/renewal-monitor/import', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_import():
    """导入权大师17列商标导出Excel。

    权大师2026版17列格式：
      A-序号 B-商标图样 C-商标名称 D-申请号 E-商标类别 F-类别名称
      G-法律状态 H-商标状态 I-申请人名(中文) J-申请人地址(中文)
      K-申请日期 L-初审日期 M-注册日期 N-专用权开始 O-专用权截止
      P-代理机构 Q-(空)
    第1行为元数据，第2行为标题，第3行为表头，数据从第4行开始。
    """
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    file = request.files['file']
    if not file.filename.endswith('.xlsx'):
        return jsonify({'ok': False, 'error': '仅支持 .xlsx 格式'}), 400

    try:
        wb = openpyxl.load_workbook(file, data_only=True)
        ws = wb.active
    except Exception as e:
        return jsonify({'ok': False, 'error': f'Excel 读取失败: {str(e)}'}), 400

    # ── 提取嵌入图片（列B，0-indexed col=1）──
    image_map = {}  # 0-based row_index → filename
    try:
        for img in ws._images:
            try:
                row_idx = img.anchor._from.row
                col_idx = img.anchor._from.col
                if col_idx != 1:
                    continue  # 只提取商标图样列
                img_data = img._data()
                if img_data:
                    img_hash = hashlib.md5(img_data).hexdigest()[:12]
                    ext = img.format.lower() if hasattr(img, 'format') and img.format else 'jpg'
                    if ext in ('jpeg',): ext = 'jpg'
                    filename = f'monitor_{img_hash}.{ext}'
                    save_path = os.path.join(UPLOAD_FOLDER, filename)
                    try:
                        pil = Image.open(io.BytesIO(img_data))
                        pil.thumbnail((200, 200), Image.LANCZOS if hasattr(Image, 'LANCZOS') else Image.Resampling.LANCZOS)
                        pil.save(save_path, quality=60)
                    except Exception:
                        with open(save_path, 'wb') as f:
                            f.write(img_data)
                    image_map[row_idx] = filename
            except Exception:
                pass
    except Exception:
        pass

    # ── 读取数据行（跳过前3行元数据+表头）──
    rows = list(ws.iter_rows(min_row=4, values_only=True))
    wb.close()

    grouped = {}  # registration_no → {合并数据}

    for row_idx, row in enumerate(rows):
        excel_row = row_idx + 4  # 1-based Excel 行号
        if not row or len(row) < 16:
            continue

        reg_no = str(row[3]).strip() if row[3] else ''  # D列-申请号
        if not reg_no:
            continue

        # 状态过滤：法律状态(G列) + 商标状态(H列) 命中无效关键词则跳过该行
        # 一标多类场景下只剔除该类别行，同注册号的有效类别仍保留
        legal_status = str(row[6]).strip() if len(row) > 6 and row[6] else ''
        tm_status = str(row[7]).strip() if len(row) > 7 and row[7] else ''
        status_text = f'{legal_status} {tm_status}'
        if any(kw in status_text for kw in ('初审', '驳回', '无效', '撤销', '撤三')):
            continue

        # E列-商标类别: "30" 或 "30-方便食品" → 30
        raw_cat = str(row[4]).strip() if len(row) > 4 and row[4] else ''
        cat_match = re.match(r'(\d+)', raw_cat)
        cat_num = int(cat_match.group(1)) if cat_match else 0

        # O列-专用权截止（直接使用）
        expiry_date = str(row[14]).strip() if len(row) > 14 and row[14] else ''

        # K列-申请日期 / M列-注册日期（优先注册日期）
        registration_date = str(row[12]).strip() if len(row) > 12 and row[12] else ''
        if not registration_date:
            registration_date = str(row[10]).strip() if len(row) > 10 and row[10] else ''

        # I列-申请人名称
        applicant_name = str(row[8]).strip() if len(row) > 8 and row[8] else ''
        # J列-申请人地址
        applicant_address = str(row[9]).strip() if len(row) > 9 and row[9] else ''
        # P列-代理机构
        agent_org = str(row[15]).strip() if len(row) > 15 and row[15] else ''
        if agent_org == '直接办理':
            agent_org = ''

        # 备注：法律状态 + 商标状态
        notes_parts = []
        if len(row) > 7 and row[7]:
            notes_parts.append(str(row[7]).strip())  # H列-商标状态
        notes = '；'.join(notes_parts)

        if reg_no not in grouped:
            grouped[reg_no] = {
                'trademark_name': str(row[2]).strip() if len(row) > 2 and row[2] else '',
                'categories': [],
                'registration_date': registration_date,
                'expiry_date': expiry_date,
                'applicant_name': applicant_name,
                'applicant_address': applicant_address,
                'agent_org': agent_org,
                'notes': notes,
                'image_filename': image_map.get(excel_row - 1, ''),  # 0-based row index
            }
        else:
            g = grouped[reg_no]
            if expiry_date and (not g['expiry_date'] or expiry_date > g['expiry_date']):
                g['expiry_date'] = expiry_date
            if not g['trademark_name']:
                g['trademark_name'] = str(row[2]).strip() if len(row) > 2 and row[2] else ''
            if not g['applicant_name']:
                g['applicant_name'] = applicant_name
            if not g['applicant_address']:
                g['applicant_address'] = applicant_address
            if not g['agent_org']:
                g['agent_org'] = agent_org
            if not g['image_filename']:
                g['image_filename'] = image_map.get(excel_row - 1, '')

        if cat_num > 0 and cat_num not in grouped[reg_no]['categories']:
            grouped[reg_no]['categories'].append(cat_num)

    # ── 写入数据库 ──
    db = get_db()
    imported = 0
    updated = 0

    for reg_no, g in grouped.items():
        g['categories'].sort()
        category_str = ','.join(str(c) for c in g['categories'])

        existing = db.execute(
            "SELECT id, category FROM renewal_monitor WHERE registration_no=?", (reg_no,)
        ).fetchone()

        if existing:
            # 以最新权大师导出为准覆盖类别，避免已删除/无效的旧类别永久残留
            merged = sorted(set(g['categories']))
            merged_str = ','.join(str(c) for c in merged)

            db.execute('''
                UPDATE renewal_monitor SET trademark_name=?, category=?,
                registration_date=?, expiry_date=?, notes=?,
                applicant_name=?, applicant_address=?, agent_org=?,
                trademark_image=CASE WHEN trademark_image='' OR trademark_image IS NULL
                    THEN ? ELSE trademark_image END,
                updated_at=CURRENT_TIMESTAMP
                WHERE registration_no=?
            ''', (g['trademark_name'], merged_str,
                  g['registration_date'], g['expiry_date'], g['notes'],
                  g['applicant_name'], g['applicant_address'], g['agent_org'],
                  g['image_filename'], reg_no))

            db.execute("DELETE FROM renewal_monitor_categories WHERE monitor_id=?", (existing['id'],))
            for cat in merged:
                db.execute(
                    "INSERT OR IGNORE INTO renewal_monitor_categories (monitor_id, category) VALUES (?,?)",
                    (existing['id'], cat)
                )
            updated += 1
        else:
            cur = db.execute('''
                INSERT INTO renewal_monitor (registration_no, trademark_name, category,
                registration_date, expiry_date, notes, trademark_image,
                applicant_name, applicant_address, agent_org, status, source)
                VALUES (?,?,?,?,?,?,?,?,?,?,'active','import')
            ''', (reg_no, g['trademark_name'], category_str,
                  g['registration_date'], g.get('expiry_date', ''), g['notes'],
                  g['image_filename'], g['applicant_name'], g['applicant_address'],
                  g['agent_org']))
            monitor_id = cur.lastrowid
            for cat in g['categories']:
                db.execute(
                    "INSERT INTO renewal_monitor_categories (monitor_id, category) VALUES (?,?)",
                    (monitor_id, cat)
                )
            imported += 1

    # 回填客户 + 生成期限事件
    backfill_customers(db)
    generate_deadlines(db)

    db.commit()
    db.close()
    return jsonify({'ok': True, 'imported': imported, 'updated': updated})


@app.route('/trademark/api/renewal-monitor/template')
@role_required('admin')
def api_renewal_monitor_template():
    """下载续展监控导入模板（与权大师2026版17列导出格式一致）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "全部商标申请"

    gray_fill = PatternFill('solid', fgColor='C0C0C0')
    gray_font = Font(name='宋体', size=9, color='808080')
    meta_font = Font(name='宋体', size=10, color='333333')
    header_fill = PatternFill(patternType='solid', fgColor=Color(indexed=22), bgColor=Color(rgb='00000000'))
    header_font = Font(name='宋体', bold=True, size=11)
    header_align = Alignment(horizontal='center', vertical='center')

    # 第1行：元数据行（与权大师导出格式一致）
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
    ws.cell(row=1, column=1, value='数据截止时间：2026-01-01  导出时间：2026-01-01').font = meta_font

    # 第2行：标题行
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=17)
    ws.cell(row=2, column=1, value='商标查询报告（申请人名称）').font = Font(name='宋体', bold=True, size=12)

    # 第3行：表头
    headers = [
        '序号', '商标图样', '商标名称', '申请号', '商标类别',
        '类别名称', '法律状态', '商标状态', '申请人名(中文)', '申请人地址(中文)',
        '申请日期', '初审日期', '注册日期', '专用权开始', '专用权截止',
        '代理机构', ''
    ]
    col_widths = [6, 12, 16, 14, 10, 12, 10, 10, 22, 30, 12, 12, 12, 12, 12, 22, 6]
    for i, (h, w) in enumerate(zip(headers, col_widths), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        cell = ws.cell(row=3, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # 第4行：示例数据行
    example = ['', '', '商标示例', '12345678', '30', '方便食品', '已注册', '变更完成',
               'XX有限公司', 'XX省XX市XX区XX路XX号', '2020-01-01', '2020-04-20',
               '2020-07-21', '2020-07-21', '2030-07-20', 'XX代理机构', '']
    data_font = Font(name='宋体', size=10)
    for i, v in enumerate(example, 1):
        ws.cell(row=4, column=i, value=v).font = data_font

    ws.freeze_panes = 'A4'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='商标信息_导入模板.xlsx'
    )


@app.route('/trademark/api/renewal-monitor/<int:monitor_id>', methods=['DELETE'])
@role_required('admin')
def api_renewal_monitor_delete(monitor_id):
    db = get_db()
    ref = db.execute(
        "SELECT COUNT(*) FROM cases WHERE renewal_monitor_id=?", (monitor_id,)
    ).fetchone()[0]
    if ref:
        db.close()
        return jsonify({'ok': False, 'error': f'有 {ref} 个案件引用该监控，请先解绑'}), 400
    db.execute("DELETE FROM renewal_monitor WHERE id=?", (monitor_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/renewal-monitor/batch-delete', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_batch_delete():
    data = request.get_json()
    ids = data.get('ids', []) if data else []
    if not ids:
        return jsonify({'ok': False, 'error': '未选择记录'}), 400
    db = get_db()
    placeholders = ','.join('?' * len(ids))
    cur = db.execute(f"DELETE FROM renewal_monitor WHERE id IN ({placeholders})", ids)
    deleted = cur.rowcount
    db.commit()
    db.close()
    return jsonify({'ok': True, 'deleted': deleted})


@app.route('/trademark/api/renewal-monitor/batch-update', methods=['PUT'])
@role_required('admin')
def api_renewal_monitor_batch_update():
    """批量更新公司信息：{ids: [1,2,3], fields: {credit_code: '...', contact_person: '...', ...}}"""
    data = request.get_json()
    ids = data.get('ids', []) if data else []
    fields = data.get('fields', {}) if data else {}
    if not ids:
        return jsonify({'ok': False, 'error': '未选择记录'}), 400
    if not fields:
        return jsonify({'ok': False, 'error': '未提供要更新的字段'}), 400

    # 白名单：只允许更新这些字段
    allowed = {'credit_code', 'contact_person', 'contact_phone', 'contact_address',
               'contact_zip', 'email', 'agent_org', 'applicant_name', 'applicant_address',
               'applicant_type', 'id_number'}
    update_fields = {k: v for k, v in fields.items() if k in allowed and v}
    if not update_fields:
        return jsonify({'ok': False, 'error': '没有有效的更新字段'}), 400

    db = get_db()
    set_clause = ', '.join(f'{k}=?' for k in update_fields)
    values = list(update_fields.values())
    placeholders = ','.join('?' * len(ids))

    # 1. 更新监控表
    cur = db.execute(
        f"UPDATE renewal_monitor SET {set_clause}, updated_at=CURRENT_TIMESTAMP WHERE id IN ({placeholders})",
        values + ids
    )
    updated = cur.rowcount

    # 2. 同步更新已关联的案件记录（cases 证件字段加密，renewal_monitor 保持明文）
    case_set = ', '.join(f'{k}=?' for k in update_fields)
    case_values_enc = _encrypt_case_creds(update_fields)
    case_values = [case_values_enc[k] for k in update_fields]
    cur2 = db.execute(
        f"UPDATE cases SET {case_set}, updated_at=CURRENT_TIMESTAMP WHERE renewal_monitor_id IN ({placeholders})",
        case_values + ids
    )
    case_updated = cur2.rowcount

    db.commit()
    db.close()
    return jsonify({'ok': True, 'updated': updated, 'cases_synced': case_updated})


@app.route('/trademark/api/renewal-monitor/<int:monitor_id>', methods=['PUT'])
@role_required('admin')
def api_renewal_monitor_update(monitor_id):
    data = request.get_json()
    db = get_db()
    row = db.execute("SELECT id FROM renewal_monitor WHERE id=?", (monitor_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '记录不存在'}), 404

    updatable = [
        'status', 'notes', 'expiry_date', 'registration_date', 'agent_org',
        'applicant_name', 'applicant_address', 'credit_code',
        'contact_person', 'contact_phone', 'contact_address', 'contact_zip',
        'email', 'scenario', 'goods', 'is_shared', 'applicant_type', 'id_number'
    ]

    # 公司与联系人字段（同步到案件用）
    company_fields = {'applicant_name', 'applicant_address', 'credit_code',
                      'contact_person', 'contact_phone', 'contact_address',
                      'contact_zip', 'email', 'agent_org', 'applicant_type', 'id_number'}

    for field in updatable:
        if field in data:
            db.execute(f"UPDATE renewal_monitor SET {field}=?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                       (data[field], monitor_id))

    # 同步到已关联案件（cases 证件字段加密，renewal_monitor 保持明文）
    synced = 0
    for field in data:
        if field in company_fields:
            val = data[field]
            if field in ('credit_code', 'id_number'):
                val = encrypt_field(val)
            db.execute(f"UPDATE cases SET {field}=?, updated_at=CURRENT_TIMESTAMP WHERE renewal_monitor_id=?",
                       (val, monitor_id))
            synced = 1

    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/renewal-monitor/<int:monitor_id>/generate', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_generate(monitor_id):
    """监控条目一键生成续展全套文件 ZIP（与续展表单同一生成路径）。"""
    db = get_db()
    monitor = db.execute(
        "SELECT * FROM renewal_monitor WHERE id=?", (monitor_id,)
    ).fetchone()
    db.close()
    if not monitor:
        return jsonify({'ok': False, 'error': '记录不存在'}), 404

    m = dict(monitor)
    case_dict = {
        'case_type': 'renewal',
        'case_no': m.get('registration_no', '') or f'RM{monitor_id}',
        'applicant_name': m.get('applicant_name', ''),
        'applicant_address': m.get('applicant_address', ''),
        'credit_code': m.get('credit_code', ''),
        'contact_person': m.get('contact_person', ''),
        'contact_phone': m.get('contact_phone', ''),
        'contact_address': m.get('contact_address', ''),
        'contact_zip': m.get('contact_zip', ''),
        'email': m.get('email', ''),
        'agent_org': m.get('agent_org', ''),
        'registration_date': m.get('registration_date', ''),
        'is_shared': m.get('is_shared', 0),
        'applicant_type': m.get('applicant_type', '') or '法人组织',
        'id_number': m.get('id_number', ''),
        'registrations': [{
            'registration_no': m.get('registration_no', ''),
            'trademark_name': m.get('trademark_name', ''),
            'category': m.get('category', ''),
        }],
    }

    from docx_generator import generate_form_files
    try:
        files = generate_form_files(case_dict)
    except FileNotFoundError as e:
        return jsonify({'ok': False, 'error': f'模板缺失: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'ok': False, 'error': f'文件生成失败: {str(e)}'}), 500

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for filename, docx_buf in files:
            zf.writestr(filename, docx_buf.getvalue())
    buf.seek(0)

    safe_reg = m.get('registration_no', 'export')
    safe_tm_z = m.get('trademark_name', '')
    safe_tm_z = re.sub(r'[\/:*?"<>|]', '', safe_tm_z).strip()
    zip_name = f'{safe_reg}_{safe_tm_z}_续展文件.zip' if safe_tm_z else f'{safe_reg}_续展文件.zip'
    return send_file(buf,
        mimetype='application/zip',
        as_attachment=True,
        download_name=zip_name)


@app.route('/trademark/api/renewal-monitor/batch-generate', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_batch_generate():
    """批量生成续展文件 ZIP：接受 {ids: [1,2,3]}，返回一个合并 ZIP。"""
    data = request.get_json()
    ids = data.get('ids', []) if data else []
    if not ids or not isinstance(ids, list):
        return jsonify({'ok': False, 'error': '请提供要生成文件的监控条目ID列表'}), 400

    db = get_db()
    from docx_generator import generate_form_files

    # 先收集所有有效监控记录
    monitors = []
    failed = 0
    errors = []
    for mid in ids:
        try:
            mid_int = int(mid)
        except ValueError:
            failed += 1
            errors.append(f'ID={mid}: 无效')
            continue
        monitor = db.execute("SELECT * FROM renewal_monitor WHERE id=?", (mid_int,)).fetchone()
        if not monitor:
            failed += 1
            errors.append(f'ID={mid_int}: 记录不存在')
            continue
        monitors.append(dict(monitor))

    if not monitors:
        db.close()
        return jsonify({'ok': False, 'error': '没有有效的监控记录', 'errors': errors}), 400

    # 合并所有注册号，去重，只生成一份确认书
    first = monitors[0]
    all_regs = []
    seen_regs = set()
    for m in monitors:
        key = m.get('registration_no', '').strip()
        if key and key not in seen_regs:
            seen_regs.add(key)
            all_regs.append({
                'registration_no': key,
                'trademark_name': m.get('trademark_name', ''),
                'category': m.get('category', ''),
            })
    if not all_regs:
        db.close()
        return jsonify({'ok': False, 'error': '没有有效的注册号'}), 400

    merged_case = {
        'case_type': 'renewal',
        'case_no': first.get('registration_no', '') or f'RM{ids[0]}',
        'applicant_name': first.get('applicant_name', ''),
        'applicant_address': first.get('applicant_address', ''),
        'credit_code': first.get('credit_code', ''),
        'contact_person': first.get('contact_person', ''),
        'contact_phone': first.get('contact_phone', ''),
        'contact_address': first.get('contact_address', ''),
        'contact_zip': first.get('contact_zip', ''),
        'email': first.get('email', ''),
        'agent_org': first.get('agent_org', ''),
        'registration_date': first.get('registration_date', ''),
        'is_shared': first.get('is_shared', 0),
        'applicant_type': first.get('applicant_type', '') or '法人组织',
        'id_number': first.get('id_number', ''),
        'registrations': all_regs,
    }

    try:
        files = generate_form_files(merged_case)
    except Exception as e:
        db.close()
        return jsonify({'ok': False, 'error': f'文件生成失败: {str(e)}'}), 500

    merged_zip = io.BytesIO()
    success = 0
    with zipfile.ZipFile(merged_zip, 'w', zipfile.ZIP_DEFLATED) as mz:
        for filename, docx_buf in files:
            mz.writestr(filename, docx_buf.getvalue())
        success = len(monitors)

    db.close()
    merged_zip.seek(0)

    # 如果全部失败，返回 JSON 错误
    if success == 0:
        return jsonify({'ok': False, 'error': '全部生成失败', 'errors': errors}), 500

    today_str = time.strftime('%Y%m%d')
    return send_file(merged_zip,
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'续展文件_{today_str}_{success}件.zip')

@app.route('/trademark/api/renewal-monitor/<int:monitor_id>/to-case', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_to_case(monitor_id):
    """监控条目一键转为续展案件：带入申请人/注册号/类别，跳转表单补全。"""
    user = request.current_user
    db = get_db()
    monitor = db.execute(
        "SELECT * FROM renewal_monitor WHERE id=?", (monitor_id,)
    ).fetchone()
    if not monitor:
        db.close()
        return jsonify({'ok': False, 'error': '记录不存在'}), 404

    # 幂等：已转过案件则直接返回已有案件
    existing = db.execute(
        "SELECT id FROM cases WHERE renewal_monitor_id=? AND case_type='renewal'",
        (monitor_id,)
    ).fetchone()
    if existing:
        db.execute("UPDATE renewal_monitor SET status='converted', updated_at=CURRENT_TIMESTAMP WHERE id=?", (monitor_id,))
        db.commit()
        db.close()
        return jsonify({'ok': True, 'id': existing['id'], 'existed': True})

    m = dict(monitor)
    case_no = next_case_no(m.get('agent_org', ''), 'renewal')
    cur = db.execute('''
        INSERT INTO cases (case_no, case_type, applicant_name, applicant_address,
        trademark_name, credit_code, contact_person, contact_phone,
        contact_address, contact_zip, email, agent_org,
        registration_no, registration_date, is_shared,
        fill_date, user_id, renewal_monitor_id, applicant_type, id_number, monitor_origin)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    ''', (case_no, 'renewal', m.get('applicant_name', ''), m.get('applicant_address', ''),
          m.get('trademark_name', ''), encrypt_field(m.get('credit_code', '')), m.get('contact_person', ''),
          m.get('contact_phone', ''), m.get('contact_address', ''), m.get('contact_zip', ''),
          m.get('email', ''), m.get('agent_org', ''),
          m.get('registration_no', ''), m.get('registration_date', ''), m.get('is_shared', 0),
          time.strftime('%Y-%m-%d'), user['user_id'], monitor_id,
          m.get('applicant_type', '') or '法人组织', encrypt_field(m.get('id_number', '')), 'monitor'))
    new_id = cur.lastrowid
    db.execute(
        "INSERT INTO case_registrations (case_id, registration_no, trademark_name, category, sort_order) VALUES (?,?,?,?,0)",
        (new_id, m.get('registration_no', ''), m.get('trademark_name', ''), m.get('category', ''))
    )
    db.execute("UPDATE renewal_monitor SET status='converted', updated_at=CURRENT_TIMESTAMP WHERE id=?", (monitor_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True, 'id': new_id, 'existed': False})


@app.route('/trademark/api/renewal-monitor/batch-to-case', methods=['POST'])
@role_required('admin')
def api_renewal_monitor_batch_to_case():
    """批量转案件：接受 {ids: [1,2,3]}，逐一转为续展案件（幂等）。"""
    user = request.current_user
    data = request.get_json()
    ids = data.get('ids', []) if data else []
    if not ids or not isinstance(ids, list):
        return jsonify({'ok': False, 'error': '请提供要转换的监控条目ID列表'}), 400

    db = get_db()
    results = []
    for mid in ids:
        try:
            mid = int(mid)
            monitor = db.execute(
                "SELECT * FROM renewal_monitor WHERE id=?", (mid,)
            ).fetchone()
            if not monitor:
                results.append({'id': mid, 'ok': False, 'error': '记录不存在'})
                continue

            existing = db.execute(
                "SELECT id FROM cases WHERE renewal_monitor_id=? AND case_type='renewal'",
                (mid,)
            ).fetchone()
            if existing:
                db.execute("UPDATE renewal_monitor SET status='converted', updated_at=CURRENT_TIMESTAMP WHERE id=?", (mid,))
                results.append({'id': mid, 'ok': True, 'existed': True, 'case_id': existing['id']})
                continue

            m = dict(monitor)
            case_no = next_case_no(m.get('agent_org', ''), 'renewal')
            cur = db.execute('''
                INSERT INTO cases (case_no, case_type, applicant_name, applicant_address,
                trademark_name, credit_code, contact_person, contact_phone,
                contact_address, contact_zip, email, agent_org,
                registration_no, registration_date, is_shared,
                fill_date, user_id, renewal_monitor_id, applicant_type, id_number, monitor_origin)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ''', (case_no, 'renewal', m.get('applicant_name', ''), m.get('applicant_address', ''),
                  m.get('trademark_name', ''), encrypt_field(m.get('credit_code', '')), m.get('contact_person', ''),
                  m.get('contact_phone', ''), m.get('contact_address', ''), m.get('contact_zip', ''),
                  m.get('email', ''), m.get('agent_org', ''),
                  m.get('registration_no', ''), m.get('registration_date', ''), m.get('is_shared', 0),
                  time.strftime('%Y-%m-%d'), user['user_id'], mid,
                  m.get('applicant_type', '') or '法人组织', encrypt_field(m.get('id_number', '')), 'monitor'))
            new_id = cur.lastrowid
            db.execute(
                "INSERT INTO case_registrations (case_id, registration_no, trademark_name, category, sort_order) VALUES (?,?,?,?,0)",
                (new_id, m.get('registration_no', ''), m.get('trademark_name', ''), m.get('category', ''))
            )
            db.execute("UPDATE renewal_monitor SET status='converted', updated_at=CURRENT_TIMESTAMP WHERE id=?", (mid,))
            db.commit()
            results.append({'id': mid, 'ok': True, 'existed': False, 'case_id': new_id})
        except Exception as e:
            results.append({'id': mid, 'ok': False, 'error': str(e)})

    db.close()
    return jsonify({'ok': True, 'results': results})


@app.route('/trademark/api/renewal-alerts')
@role_required('admin')
def api_renewal_alerts():
    today = time.strftime('%Y-%m-%d')
    one_year_later = time.strftime('%Y-%m-%d', time.localtime(time.time() + 365 * 86400))
    half_year_ago = time.strftime('%Y-%m-%d', time.localtime(time.time() - 180 * 86400))

    db = get_db()
    active = db.execute(
        "SELECT * FROM renewal_monitor WHERE status='active' ORDER BY expiry_date ASC"
    ).fetchall()
    db.close()

    renewal_period = []   # 续展期：今天 <= 到期日 <= 今天+365天
    grace = []            # 宽展期：今天-180天 <= 到期日 < 今天（可续但加宽展费）
    expired = []          # 已失效：到期日 < 今天-180天
    for r in active:
        d = dict(r)
        if d['expiry_date']:
            if d['expiry_date'] < half_year_ago:
                expired.append(d)
            elif d['expiry_date'] < today:
                grace.append(d)
            elif d['expiry_date'] <= one_year_later:
                renewal_period.append(d)

    return jsonify({
        'renewal_period': renewal_period,
        'grace': grace,
        'expired': expired,
        'total_active': len(active)
    })


# ─── 仪表盘 API ───────────────────────────────

@app.route('/trademark/api/dashboard')
@role_required('admin')
def api_dashboard():
    user = request.current_user
    db = get_db()
    today = time.strftime('%Y-%m-%d')
    month_start = today[:7] + '-01'
    next_year = time.strftime('%Y-%m-%d', time.localtime(time.time() + 365 * 86400))
    # 环比/本周基准（54V 新增字段用，不改动现有字段）
    today_d = datetime.date.today()
    month_start_d = today_d.replace(day=1)
    last_month_start = (month_start_d - datetime.timedelta(days=1)).replace(day=1).isoformat()
    week_start = (today_d - datetime.timedelta(days=6)).isoformat()

    # 案件统计
    if user['role'] == 'admin':
        total_cases = db.execute("SELECT COUNT(*) FROM cases").fetchone()[0]
        month_cases = db.execute("SELECT COUNT(*) FROM cases WHERE created_at >= ?", (month_start,)).fetchone()[0]
        draft_cases = db.execute("SELECT COUNT(*) FROM cases WHERE status='draft'").fetchone()[0]
        confirmed_cases = db.execute("SELECT COUNT(*) FROM cases WHERE status='confirmed'").fetchone()[0]
        # 按类型分布
        type_dist = db.execute(
            "SELECT case_type, COUNT(*) as cnt FROM cases GROUP BY case_type ORDER BY cnt DESC"
        ).fetchall()
        last_month_new_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE created_at >= ? AND created_at < ?",
            (last_month_start, month_start)).fetchone()[0]
        week_new_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE created_at >= ?", (week_start,)).fetchone()[0]
        week_new_draft_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE created_at >= ? AND status='draft'",
            (week_start,)).fetchone()[0]
        week_new_confirmed_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE created_at >= ? AND status='confirmed'",
            (week_start,)).fetchone()[0]
        first_created = db.execute("SELECT MIN(created_at) FROM cases").fetchone()[0]
    else:
        total_cases = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=?", (user['user_id'],)).fetchone()[0]
        month_cases = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=? AND created_at >= ?",
                                 (user['user_id'], month_start)).fetchone()[0]
        draft_cases = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=? AND status='draft'",
                                 (user['user_id'],)).fetchone()[0]
        confirmed_cases = db.execute("SELECT COUNT(*) FROM cases WHERE user_id=? AND status='confirmed'",
                                     (user['user_id'],)).fetchone()[0]
        type_dist = db.execute(
            "SELECT case_type, COUNT(*) as cnt FROM cases WHERE user_id=? GROUP BY case_type ORDER BY cnt DESC",
            (user['user_id'],)
        ).fetchall()
        last_month_new_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE user_id=? AND created_at >= ? AND created_at < ?",
            (user['user_id'], last_month_start, month_start)).fetchone()[0]
        week_new_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE user_id=? AND created_at >= ?",
            (user['user_id'], week_start)).fetchone()[0]
        week_new_draft_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE user_id=? AND created_at >= ? AND status='draft'",
            (user['user_id'], week_start)).fetchone()[0]
        week_new_confirmed_cases = db.execute(
            "SELECT COUNT(*) FROM cases WHERE user_id=? AND created_at >= ? AND status='confirmed'",
            (user['user_id'], week_start)).fetchone()[0]
        first_created = db.execute(
            "SELECT MIN(created_at) FROM cases WHERE user_id=?", (user['user_id'],)).fetchone()[0]

    # 续展监控统计
    half_year_ago = time.strftime('%Y-%m-%d', time.localtime(time.time() - 180 * 86400))
    renewal_active = db.execute("SELECT COUNT(*) FROM renewal_monitor WHERE status='active'").fetchone()[0]
    renewal_expiring = db.execute(
        "SELECT COUNT(*) FROM renewal_monitor WHERE status='active' AND expiry_date BETWEEN ? AND ?",
        (today, next_year)
    ).fetchone()[0]
    renewal_grace = db.execute(
        "SELECT COUNT(*) FROM renewal_monitor WHERE status='active' AND expiry_date >= ? AND expiry_date < ?",
        (half_year_ago, today)
    ).fetchone()[0]
    renewal_expired = db.execute(
        "SELECT COUNT(*) FROM renewal_monitor WHERE status='active' AND expiry_date < ?", (half_year_ago,)
    ).fetchone()[0]

    # 环比基准（54V）：无上月数据返回 null，前端显示「—」，不写 0
    month_new_cases = month_cases
    if first_created is None or str(first_created)[:10] >= month_start:
        last_month_new_cases = None
    grace_row = db.execute(
        "SELECT MIN(expiry_date) FROM renewal_monitor "
        "WHERE status='active' AND expiry_date >= ? AND expiry_date < ?",
        (half_year_ago, today)
    ).fetchone()
    grace_oldest_days = None
    if grace_row and grace_row[0]:
        try:
            oldest = datetime.datetime.strptime(str(grace_row[0])[:10], '%Y-%m-%d').date()
            grace_oldest_days = max(0, (today_d - oldest).days)
        except ValueError:
            grace_oldest_days = None

    # 费用汇总（57ZG：应收排除作废；已收取 payments 已确认）
    total_fees = db.execute(
        "SELECT COALESCE(SUM(CASE WHEN caliber='已作废' THEN 0 ELSE amount END),0) FROM fees"
    ).fetchone()[0]
    total_paid = db.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE status='confirmed'").fetchone()[0]

    # 最近案件
    if user['role'] == 'admin':
        recent = db.execute(
            "SELECT id, case_no, applicant_name, trademark_name, case_type, status, updated_at "
            "FROM cases ORDER BY updated_at DESC LIMIT 5"
        ).fetchall()
    else:
        recent = db.execute(
            "SELECT id, case_no, applicant_name, trademark_name, case_type, status, updated_at "
            "FROM cases WHERE user_id=? ORDER BY updated_at DESC LIMIT 5",
            (user['user_id'],)
        ).fetchall()

    db.close()

    type_names = {'new': '新申请', 'renewal': '续展', 'change': '变更', 'transfer': '转让'}
    return jsonify({
        'total_cases': total_cases,
        'month_cases': month_cases,
        'draft_cases': draft_cases,
        'confirmed_cases': confirmed_cases,
        'renewal_active': renewal_active,
        'renewal_expiring': renewal_expiring,
        'renewal_grace': renewal_grace,
        'renewal_expired': renewal_expired,
        'month_new_cases': month_new_cases,
        'last_month_new_cases': last_month_new_cases,
        'week_new_cases': week_new_cases,
        'week_new_draft_cases': week_new_draft_cases,
        'week_new_confirmed_cases': week_new_confirmed_cases,
        'grace_oldest_days': grace_oldest_days,
        'total_fees': round(total_fees, 2),
        'total_paid': round(total_paid, 2),
        'unpaid': round(total_fees - total_paid, 2),
        'type_distribution': [{'type': type_names.get(r['case_type'], r['case_type']), 'count': r['cnt']} for r in type_dist],
        'recent_cases': [dict(r) for r in recent],
    })


# ─── 全局搜索 API ─────────────────────────────

@app.route('/trademark/api/search')
@role_required('admin')
def api_search():
    q = request.args.get('q', '').strip()
    if len(q) < 1:
        return jsonify({'cases': [], 'monitors': []})

    user = request.current_user
    db = get_db()
    like = f'%{q}%'

    if user['role'] == 'admin':
        case_rows = db.execute(
            "SELECT id, case_no, applicant_name, trademark_name, case_type, status FROM cases "
            "WHERE case_no LIKE ? OR applicant_name LIKE ? OR trademark_name LIKE ? OR registration_no LIKE ? "
            "ORDER BY updated_at DESC LIMIT 10",
            (like, like, like, like)
        ).fetchall()
    else:
        case_rows = db.execute(
            "SELECT id, case_no, applicant_name, trademark_name, case_type, status FROM cases "
            "WHERE user_id=? AND (case_no LIKE ? OR applicant_name LIKE ? OR trademark_name LIKE ? OR registration_no LIKE ?) "
            "ORDER BY updated_at DESC LIMIT 10",
            (user['user_id'], like, like, like, like)
        ).fetchall()

    monitor_rows = db.execute(
        "SELECT id, registration_no, trademark_name, applicant_name, category, status FROM renewal_monitor "
        "WHERE registration_no LIKE ? OR trademark_name LIKE ? OR applicant_name LIKE ? "
        "ORDER BY updated_at DESC LIMIT 10",
        (like, like, like)
    ).fetchall()

    db.close()
    return jsonify({
        'cases': [dict(r) for r in case_rows],
        'monitors': [dict(r) for r in monitor_rows],
    })


# ─── 商品 API ───────────────────────────────────

@app.route('/trademark/api/goods')
@api_login_required
def api_goods():
    category = request.args.get('category', type=int)
    group = (request.args.get('group') or '').strip()
    db = get_db()
    sql = "SELECT category, similar_group, code, name FROM goods"
    conds, params = [], []
    if category:
        conds.append("category=?")
        params.append(category)
    if group:
        conds.append("similar_group=?")
        params.append(group)
    if conds:
        sql += " WHERE " + " AND ".join(conds)
    sql += " ORDER BY similar_group, code"
    rows = db.execute(sql, params).fetchall()
    db.close()
    return jsonify([{
        'category': r['category'],
        'similar_group': r['similar_group'],
        'code': r['code'],
        'name': r['name']
    } for r in rows])


@app.route('/trademark/api/goods/groups')
@api_login_required
def api_goods_groups():
    """某类别下的类似群列表（只返回群号 + 商品数，不返回商品明细）"""
    category = request.args.get('category', type=int)
    if not category:
        return jsonify({'ok': False, 'error': '请指定类别'}), 400
    db = get_db()
    rows = db.execute(
        "SELECT similar_group, COUNT(*) AS cnt FROM goods WHERE category=? "
        "GROUP BY similar_group ORDER BY similar_group",
        (category,)
    ).fetchall()
    db.close()
    return jsonify([{'code': r['similar_group'], 'count': r['cnt']} for r in rows])


def _norm_name(s):
    """名称归一：全角括号→半角、去所有空白、去书名号/引号、转小写。"""
    if s is None:
        return ''
    s = str(s).replace('（', '(').replace('）', ')')
    s = re.sub(r'\s+', '', s)  # 含全角空格 U+3000
    for ch in '《》「」“”"':
        s = s.replace(ch, '')
    return s.lower()


def _needs_norm_scan(q):
    """查询串含全角/空白/书名号/引号时，SQL LIKE 无法归一，需回退 Python 全量过滤。"""
    return bool(re.search(r'[　！-～《》「」“”"\s]', q))


@app.route('/trademark/api/goods/search')
@api_login_required
def api_goods_search():
    """跨类商品检索：名称模糊(归一) + 编码前缀；同(类别,编码)多名返回多条并标注 ambiguous"""
    q = (request.args.get('q') or '').strip()
    if not q:
        return jsonify({'total': 0, 'items': [], 'truncated': False})
    category = request.args.get('category', type=int)
    limit = request.args.get('limit', default=200, type=int)
    limit = max(1, min(limit or 200, 500))
    nq = _norm_name(q)
    ql = q.lower()
    db = get_db()
    if _needs_norm_scan(q):
        sql = "SELECT category, similar_group, code, name, is_standard FROM goods"
        params = []
        if category:
            sql += " WHERE category=?"
            params.append(category)
        sql += " ORDER BY category, similar_group, code, name"
        rows = db.execute(sql, params).fetchall()
        rows = [r for r in rows
                if (nq and nq in _norm_name(r['name']))
                or (r['code'] or '').lower().startswith(ql)]
    else:
        conds = ["(name LIKE ? OR code LIKE ?)"]
        params = ['%' + q + '%', q + '%']
        if category:
            conds.append("category=?")
            params.append(category)
        rows = db.execute(
            "SELECT category, similar_group, code, name, is_standard FROM goods WHERE " +
            " AND ".join(conds) + " ORDER BY category, similar_group, code, name",
            params
        ).fetchall()
    db.close()
    groups = {}
    order = []
    for r in rows:
        key = (r['category'], r['code'])
        if key not in groups:
            groups[key] = []
            order.append(key)
        if all(x['name'] != r['name'] for x in groups[key]):
            groups[key].append({
                'category': r['category'],
                'similar_group': r['similar_group'],
                'code': r['code'],
                'name': r['name'],
                'is_standard': r['is_standard'],
                'aliases': []
            })
    all_items = []
    for key in order:
        names = groups[key]
        ambiguous = len(names) > 1
        for x in names:
            x['ambiguous'] = ambiguous
            all_items.append(x)
    total = len(all_items)
    truncated = total > limit
    return jsonify({'total': total, 'items': all_items[:limit], 'truncated': truncated})


@app.route('/trademark/api/goods/category-hits')
@api_login_required
def api_goods_category_hits():
    """按商品/服务名称反查命中的类别（类别搜索、关键词选类共用；名称经 _norm_name 归一）"""
    q = (request.args.get('q') or '').strip()
    if not q:
        return jsonify({'hits': []})
    limit = request.args.get('limit', default=20, type=int)
    limit = max(1, min(limit or 20, 50))
    nq = _norm_name(q)
    db = get_db()
    if _needs_norm_scan(q):
        rows = db.execute("SELECT category, name FROM goods").fetchall()
        cnt = {}
        for r in rows:
            if nq and nq in _norm_name(r['name']):
                cnt[r['category']] = cnt.get(r['category'], 0) + 1
        hits = sorted(({'category': c, 'count': n} for c, n in cnt.items()),
                      key=lambda x: -x['count'])[:limit]
    else:
        rows = db.execute(
            "SELECT category, COUNT(*) AS cnt FROM goods WHERE name LIKE ? "
            "GROUP BY category ORDER BY cnt DESC LIMIT ?",
            ('%' + q + '%', limit)
        ).fetchall()
        hits = [{'category': r['category'], 'count': r['cnt']} for r in rows]
    db.close()
    return jsonify({'hits': hits})


@app.route('/trademark/api/group-names')
@api_login_required
def api_group_names():
    json_paths = [
        os.path.join(os.path.dirname(__file__), '分类数据', 'similar_group_names.json'),
        os.path.join(os.path.dirname(__file__), '..', '分类数据', 'similar_group_names.json'),
    ]
    for p in json_paths:
        if os.path.exists(p):
            with open(p, 'r', encoding='utf-8') as f:
                return jsonify(json.load(f))
    return jsonify({})


@app.route('/trademark/api/case/<int:case_id>/categories', methods=['POST'])
@role_required('admin')
def api_case_categories(case_id):
    """更新案件类别列表"""
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT id, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    if user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权修改'}), 403

    data = request.get_json()
    categories = data.get('categories', [])
    _pmid = _primary_mark_id(db, case_id)
    db.execute("DELETE FROM case_categories WHERE case_id=?", (case_id,))
    for cat in categories:
        if cat:
            db.execute("INSERT OR IGNORE INTO case_categories (case_id, mark_id, category) VALUES (?,?,?)",
                       (case_id, _pmid, int(cat)))
    db.commit()
    db.close()
    return jsonify({'ok': True, 'categories': [int(c) for c in categories if c]})


@app.route('/trademark/api/case/<int:case_id>/items', methods=['GET'])
@role_required('admin')
def api_case_items_get(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if row and user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'error': '无权查看'}), 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    db.close()
    return jsonify([{
        'id': r['id'], 'goods_code': r['goods_code'], 'goods_name': r['goods_name'],
        'category': r['category'], 'similar_group': r['similar_group'],
        'sort_order': r['sort_order']
    } for r in items])


@app.route('/trademark/api/case/<int:case_id>/items', methods=['POST'])
@role_required('admin')
def api_case_items_save(case_id):
    user = request.current_user
    data = request.get_json()
    codes = data.get('codes', [])
    db = get_db()
    row = db.execute("SELECT user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if row and user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权修改'}), 403
    _pmid = data.get('mark_id')
    if _pmid is None:
        _pmid = _primary_mark_id(db, case_id)
    db.execute("DELETE FROM case_items WHERE case_id=?", (case_id,))
    for i, code in enumerate(codes):
        g = db.execute("SELECT category, similar_group, name FROM goods WHERE code=? LIMIT 1", (code,)).fetchone()
        if g:
            db.execute(
                "INSERT INTO case_items (case_id, mark_id, goods_code, goods_name, category, similar_group, sort_order) VALUES (?,?,?,?,?,?,?)",
                (case_id, _pmid, code, g['name'], g['category'], g['similar_group'], i)
            )
    # 同步类别：仅新案件按 items distinct 重建 case_categories（续展/转让类别来自注册号，不动）
    ct = db.execute("SELECT case_type FROM cases WHERE id=?", (case_id,)).fetchone()
    if ct and ct['case_type'] == 'new':
        db.execute("DELETE FROM case_categories WHERE case_id=?", (case_id,))
        db.execute(
            "INSERT INTO case_categories (case_id, mark_id, category) "
            "SELECT DISTINCT ?, ?, category FROM case_items WHERE case_id=? ORDER BY category",
            (case_id, _pmid, case_id)
        )
    db.commit()
    db.close()
    return jsonify({'ok': True, 'count': len(codes)})


@app.route('/trademark/api/goods/smart-recommend', methods=['POST'])
@role_required('admin')
def api_smart_recommend():
    """智能推荐：每个类别选10个类似群，每个类似群选名称最短的商品"""
    data = request.get_json()
    category = data.get('category')
    if not category:
        return jsonify({'ok': False, 'error': '请指定类别'}), 400

    db = get_db()
    # 每个类似群取名称最短（通常含义最广）的商品
    groups = db.execute(
        """SELECT similar_group, MIN(LENGTH(name)) AS min_len
           FROM goods WHERE category=? AND similar_group != ''
           GROUP BY similar_group ORDER BY similar_group LIMIT 10""",
        (category,)
    ).fetchall()
    db.close()

    result = []
    db = get_db()
    for g in groups:
        # 取该类似群中名称最短的第一个商品
        item = db.execute(
            "SELECT category, similar_group, code, name FROM goods WHERE category=? AND similar_group=? AND LENGTH(name)=? LIMIT 1",
            (category, g['similar_group'], g['min_len'])
        ).fetchone()
        if item:
            result.append({
                'category': item['category'],
                'similar_group': item['similar_group'],
                'code': item['code'],
                'name': item['name']
            })
    db.close()
    return jsonify({'ok': True, 'items': result})


@app.route('/trademark/api/case/<int:case_id>/export')
@role_required('admin')
def api_export(case_id):
    user = request.current_user
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    db.close()

    # 基于官方模板填入数据，确保格式100%匹配商标局导入要求
    template_path = os.path.join(os.path.dirname(__file__), 'templates', '导入商品信息模板.xlsx')
    wb = openpyxl.load_workbook(template_path)
    ws = wb['导入商品信息']

    from copy import copy as _copy
    # 从模板读取数据行格式（第2行作为参考），copy() 解除 StyleProxy
    ref_font = _copy(ws.cell(row=2, column=1).font)
    ref_align = Alignment(horizontal='center', vertical='center')

    for row_idx, item in enumerate(items, 2):
        ws.cell(row=row_idx, column=1, value=row_idx - 1).font = ref_font
        ws.cell(row=row_idx, column=1).alignment = ref_align
        ws.cell(row=row_idx, column=2, value=item['category']).font = ref_font
        ws.cell(row=row_idx, column=2).alignment = ref_align
        ws.cell(row=row_idx, column=3, value=item['similar_group']).font = ref_font
        ws.cell(row=row_idx, column=3).alignment = ref_align
        ws.cell(row=row_idx, column=4, value=item['goods_name']).font = ref_font
        ws.cell(row=row_idx, column=4).alignment = Alignment(horizontal='left', vertical='center')

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    safe_name = case['case_no'] if case['case_no'] else 'export'
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f"{safe_name}_商标局导入表.xlsx"
    )


# ─── 案件 JSON API ──────────────────────────────

@app.route('/trademark/api/case/<int:case_id>', methods=['GET'])
@role_required('admin')
def api_case_get(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'error': '案件不存在'}), 404
    case = _decrypt_case_creds(dict(row))
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return jsonify({'error': '无权查看'}), 403
    regs = db.execute(
        "SELECT registration_no, trademark_name, category FROM case_registrations WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    case['registrations'] = [{'registration_no': r['registration_no'], 'trademark_name': r['trademark_name'], 'category': r['category'] or ''} for r in regs]
    # categories / item_count 与列表同源：COALESCE(case_categories, case_registrations) + COUNT(case_items)
    agg = db.execute(
        "SELECT "
        "COALESCE((SELECT GROUP_CONCAT(cc.category) FROM (SELECT category FROM case_categories WHERE case_id=? ORDER BY category) cc), "
        "(SELECT GROUP_CONCAT(DISTINCT cr.category) FROM case_registrations cr WHERE cr.case_id=? AND cr.category != '')) AS categories, "
        "(SELECT COUNT(*) FROM case_items WHERE case_id=?) AS item_count",
        (case_id, case_id, case_id)
    ).fetchone()
    case['categories'] = agg['categories'] or ''
    case['item_count'] = agg['item_count']
    # J1A-2a：每标类别数 / 商品项数（2b 前端用，本批只供数据）
    _mrows = db.execute(
        "SELECT id, trademark_name, mark_type, trademark_image, sort_order FROM case_marks "
        "WHERE case_id=? ORDER BY sort_order, id", (case_id,)).fetchall()
    _marks = []
    for m in _mrows:
        _cc = db.execute("SELECT COUNT(DISTINCT category) FROM case_categories WHERE case_id=? AND mark_id=?",
                         (case_id, m['id'])).fetchone()[0]
        _ic = db.execute("SELECT COUNT(*) FROM case_items WHERE case_id=? AND mark_id=?",
                         (case_id, m['id'])).fetchone()[0]
        _marks.append({
            'id': m['id'], 'trademark_name': m['trademark_name'], 'mark_type': m['mark_type'],
            'trademark_image': m['trademark_image'], 'sort_order': m['sort_order'],
            'category_count': _cc, 'item_count': _ic})
    case['marks'] = _marks
    db.close()
    return jsonify(case)


# ─── 确认书 / 委托书 下载 API ─────────────────────

@app.route('/trademark/api/case/<int:case_id>/download-all')
@role_required('admin')
def api_download_all(case_id):
    """打包下载全部文件（确认书+委托书）"""
    user = request.current_user
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403

    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY category, sort_order", (case_id,)
    ).fetchall()
    db.close()

    case_dict = dict(case)
    all_items = [dict(i) for i in items]
    safe_name = case_dict['case_no'] if case_dict['case_no'] else 'export'

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        # 每个类别一份确认书（DOCX + PDF）
        for cat_row in cats:
            cat = cat_row['category']
            cat_items = [i for i in all_items if i['category'] == cat]
            docx_data = _gen_confirm_docx(case_dict, cat_items, cat)
            if isinstance(docx_data, io.BytesIO):
                docx_data = docx_data.getvalue()
            zf.writestr(f'{safe_name}_第{cat}类_确认书.docx', docx_data)
            pdf_data = _docx_to_pdf(docx_data)
            if pdf_data is not None:
                zf.writestr(f'{safe_name}_第{cat}类_确认书.pdf', pdf_data)

        # 委托书（DOCX + PDF）
        poa_data = _gen_power_attorney_docx(case_dict)
        if isinstance(poa_data, io.BytesIO):
            poa_data = poa_data.getvalue()
        zf.writestr(f'{safe_name}_委托书.docx', poa_data)
        poa_pdf = _docx_to_pdf(poa_data)
        if poa_pdf is not None:
            zf.writestr(f'{safe_name}_委托书.pdf', poa_pdf)

        # 报送材料清单
        from docx_generator import fill_material_checklist
        checklist = fill_material_checklist('new', case_dict)
        zf.writestr(f'{safe_name}_报送材料清单.docx', checklist.getvalue())

    buf.seek(0)
    return send_file(buf,
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'{safe_name}_全部文件.zip')


@app.route('/trademark/api/case/<int:case_id>/confirm-docx')
@role_required('admin')
def api_confirm_docx(case_id):
    user = request.current_user
    category = request.args.get('category', type=int)
    if not category:
        return "请指定类别", 400
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? AND category=? ORDER BY sort_order",
        (case_id, category)
    ).fetchall()
    db.close()
    output = _gen_confirm_docx(dict(case), [dict(i) for i in items], category)
    safe_name = case['case_no'] if case['case_no'] else 'export'
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True, download_name=f'{safe_name}_{category}类_确认书.docx')


@app.route('/trademark/api/case/<int:case_id>/confirm-pdf')
@role_required('admin')
def api_confirm_pdf(case_id):
    user = request.current_user
    category = request.args.get('category', type=int)
    if not category:
        return "请指定类别", 400
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? AND category=? ORDER BY sort_order",
        (case_id, category)
    ).fetchall()
    db.close()
    docx_out = _gen_confirm_docx(dict(case), [dict(i) for i in items], category)
    safe_name = case['case_no'] if case['case_no'] else 'export'
    pdf_bytes = _docx_to_pdf(docx_out.getvalue())
    if pdf_bytes is None:
        return send_file(io.BytesIO(docx_out.getvalue()), mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True, download_name=f'{safe_name}_{category}类_确认书.docx')
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
        as_attachment=True, download_name=f'{safe_name}_{category}类_确认书.pdf')


@app.route('/trademark/api/case/<int:case_id>/power-attorney-docx')
@role_required('admin')
def api_power_attorney_docx(case_id):
    user = request.current_user
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403
    db.close()
    output = _gen_power_attorney_docx(dict(case))
    safe_name = case['case_no'] if case['case_no'] else 'export'
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True, download_name=f'{safe_name}_委托书.docx')


@app.route('/trademark/api/case/<int:case_id>/power-attorney-pdf')
@role_required('admin')
def api_power_attorney_pdf(case_id):
    user = request.current_user
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not case:
        db.close()
        return "案件不存在", 404
    if user['role'] != 'admin' and case['user_id'] != user['user_id']:
        db.close()
        return "无权查看", 403
    db.close()
    docx_out = _gen_power_attorney_docx(dict(case))
    safe_name = case['case_no'] if case['case_no'] else 'export'
    pdf_bytes = _docx_to_pdf(docx_out.getvalue())
    if pdf_bytes is None:
        return send_file(io.BytesIO(docx_out.getvalue()), mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True, download_name=f'{safe_name}_委托书.docx')
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
        as_attachment=True, download_name=f'{safe_name}_委托书.pdf')


# ─── 管理员 API ─────────────────────────────────

@app.route('/trademark/api/admin/users', methods=['GET'])
@role_required('admin')
def api_admin_users():
    db = get_db()
    users = db.execute(
        "SELECT u.id, u.username, u.role, u.phone, u.disabled, u.created_at, "
        "(SELECT COUNT(*) FROM cases WHERE user_id=u.id) AS case_count "
        "FROM users u ORDER BY u.created_at DESC"
    ).fetchall()
    db.close()
    return jsonify([dict(u) for u in users])


@app.route('/trademark/api/admin/users', methods=['POST'])
@role_required('admin')
def api_admin_create_user():
    """管理员创建客户账号"""
    data = request.get_json()
    phone = data.get('phone', '').strip()
    password = data.get('password', '').strip()

    if not phone or not re.match(r'^1\d{10}$', phone):
        return jsonify({'ok': False, 'error': '手机号格式不正确'}), 400
    if len(password) < 6:
        return jsonify({'ok': False, 'error': '密码至少6位'}), 400

    db = get_db()
    existing = db.execute("SELECT id FROM users WHERE username=? OR phone=?", (phone, phone)).fetchone()
    if existing:
        db.close()
        return jsonify({'ok': False, 'error': '该手机号已注册'}), 409

    db.execute(
        "INSERT INTO users (username, password_hash, role, phone) VALUES (?, ?, 'client', ?)",
        (phone, hash_password(password), phone)
    )
    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/admin/users/<int:user_id>/toggle', methods=['POST'])
@role_required('admin')
def api_admin_toggle_user(user_id):
    db = get_db()
    row = db.execute("SELECT id, role FROM users WHERE id=?", (user_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '用户不存在'}), 404
    if row['role'] == 'admin':
        db.close()
        return jsonify({'ok': False, 'error': '不能禁用管理员'}), 403
    # 切换禁用状态
    new_val = 0 if row['disabled'] else 1
    db.execute("UPDATE users SET disabled=? WHERE id=?", (new_val, user_id))
    db.commit()
    db.close()
    return jsonify({'ok': True, 'disabled': new_val})


@app.route('/trademark/api/admin/users/<int:user_id>', methods=['DELETE'])
@role_required('admin')
def api_admin_delete_user(user_id):
    db = get_db()
    row = db.execute("SELECT id, role FROM users WHERE id=?", (user_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '用户不存在'}), 404
    if row['role'] == 'admin':
        db.close()
        return jsonify({'ok': False, 'error': '不能删除管理员'}), 403
    # 将用户案件归属转移到管理员，避免孤儿数据
    admin = db.execute("SELECT id FROM users WHERE role='admin' LIMIT 1").fetchone()
    if admin:
        db.execute("UPDATE cases SET user_id=? WHERE user_id=?", (admin['id'], user_id))
    else:
        db.execute("UPDATE cases SET user_id=NULL WHERE user_id=?", (user_id,))
    db.execute("DELETE FROM users WHERE id=?", (user_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True})


# ─── 初始化（模块导入时执行，兼容 gunicorn） ──────

init_db()
if os.path.exists(GOODS_XLSX):
    db = get_db()
    count = db.execute("SELECT COUNT(*) FROM goods").fetchone()[0]
    db.close()
    if count == 0:
        print("Importing goods database...")
        import_goods_from_xlsx(GOODS_XLSX)

if __name__ == '__main__':
    _debug = os.environ.get('FLASK_DEBUG', '0') == '1'
    app.run(host='127.0.0.1', port=5055, debug=_debug)
