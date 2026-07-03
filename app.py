from flask import Flask, render_template, request, redirect, url_for, make_response, jsonify, send_file
from models import get_db, init_db, import_goods_from_xlsx
from auth import hash_password, verify_password, is_legacy_hash, make_token, verify_token, login_required, admin_required, api_login_required, api_admin_required
from werkzeug.utils import secure_filename
import hashlib
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import io
import os
import zipfile
import re
import time
import random
import json

app = Flask(__name__)
_secret = os.environ.get('TRADEMARK_SECRET', '')
if not _secret:
    _secret = 'tiansheng-trademark-2026-dev-only'
    print('[WARN] TRADEMARK_SECRET 未设置，使用开发默认值，生产环境请务必设置环境变量')
app.secret_key = _secret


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
UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
ALLOWED_EXTENSIONS = {'jpg', 'jpeg', 'png'}
MAX_FILE_SIZE = 200 * 1024  # 200KB

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# SMS: DEV_MODE 下直接返回验证码，正式环境需配 ALIBABA_CLOUD_ACCESS_KEY_ID / ALIBABA_CLOUD_ACCESS_KEY_SECRET
SMS_DEV_MODE = not (os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_ID') and os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_SECRET'))
SMS_SIGN_NAME = os.environ.get('SMS_SIGN_NAME', '天盛知合')
SMS_TEMPLATE_CODE = os.environ.get('SMS_TEMPLATE_CODE', 'SMS_335075303')


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def next_case_no(agent_org='', case_type='new'):
    """智能编号：{机构前缀}-{类型}{YYYYMMDD}{日流水号:02d}"""
    # 机构前缀
    if '智享' in (agent_org or ''):
        prefix = 'ZX'
    else:
        prefix = 'BY'
    # 类型
    type_code = 'XZ' if case_type == 'renewal' else 'IP'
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
        img_path = os.path.join(UPLOAD_FOLDER, case['trademark_image'])
        if os.path.exists(img_path):
            rp = right.add_paragraph()
            rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rp.add_run().add_picture(img_path, width=Inches(2.2))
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
    """LibreOffice headless 转 PDF"""
    import subprocess
    import tempfile

    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
        tmp.write(docx_bytes)
        docx_path = tmp.name

    outdir = tempfile.mkdtemp()
    subprocess.run(
        ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx_path],
        timeout=30, capture_output=True
    )

    pdf_name = os.path.basename(docx_path).replace('.docx', '.pdf')
    pdf_path = os.path.join(outdir, pdf_name)

    with open(pdf_path, 'rb') as f:
        pdf_bytes = f.read()

    os.unlink(docx_path)
    os.unlink(pdf_path)
    os.rmdir(outdir)
    return pdf_bytes


# ─── 页面路由 ───────────────────────────────────

@app.route('/trademark/login')
def login_page():
    return render_template('login.html')


@app.route('/trademark/login', methods=['POST'])
def login_action():
    data = request.get_json()
    username = data.get('username', '')
    password = data.get('password', '')
    db = get_db()
    user = db.execute(
        "SELECT id, username, password_hash, role, disabled FROM users WHERE username=?",
        (username,)
    ).fetchone()
    db.close()

    if not user or not verify_password(password, user['password_hash']):
        return jsonify({'ok': False, 'error': '用户名或密码错误'}), 401
    if user['disabled']:
        return jsonify({'ok': False, 'error': '账号已被禁用，请联系管理员'}), 403

    # 旧格式自动升级
    if is_legacy_hash(user['password_hash']):
        db = get_db()
        db.execute("UPDATE users SET password_hash=? WHERE id=?", (hash_password(password), user['id']))
        db.commit()
        db.close()

    token = make_token(user['id'], user['username'], user['role'])
    resp = make_response(jsonify({'ok': True, 'role': user['role']}))
    resp.set_cookie('trademark_token', token, max_age=86400, httponly=True, samesite='Lax')
    return resp


@app.route('/trademark/register')
def register_page():
    """独立注册页面"""
    return render_template('register.html')


@app.route('/trademark/register', methods=['POST'])
def register_action():
    """手机号+验证码注册"""
    data = request.get_json()
    phone = data.get('phone', '').strip()
    code = data.get('code', '').strip()
    password = data.get('password', '').strip()
    confirm_password = data.get('confirm_password', '').strip()

    if not phone or not code or not password:
        return jsonify({'ok': False, 'error': '手机号、验证码和密码不能为空'}), 400
    if len(password) < 6:
        return jsonify({'ok': False, 'error': '密码至少6位'}), 400
    if password != confirm_password:
        return jsonify({'ok': False, 'error': '两次输入的密码不一致'}), 400

    db = get_db()
    # 校验验证码
    row = db.execute(
        "SELECT id FROM sms_codes WHERE phone=? AND code=? AND expires_at > datetime('now','localtime') AND used=0 ORDER BY id DESC LIMIT 1",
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
    db.commit()
    db.close()

    return jsonify({'ok': True, 'username': phone})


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
        "INSERT INTO sms_codes (phone, code, expires_at) VALUES (?, ?, datetime('now','localtime','+5 minutes'))",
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


@app.route('/trademark/')
@login_required
def index():
    user = request.current_user
    db = get_db()
    if user['role'] == 'admin':
        filter_user = request.args.get('user', '').strip()
        if filter_user and filter_user.isdigit():
            rows = db.execute(
                "SELECT c.*, u.username AS owner_name, "
                "(SELECT GROUP_CONCAT(cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories, "
                "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                "FROM cases c LEFT JOIN users u ON c.user_id=u.id WHERE c.user_id=? ORDER BY c.updated_at DESC",
                (int(filter_user),)
            ).fetchall()
        else:
            rows = db.execute(
                "SELECT c.*, u.username AS owner_name, "
                "(SELECT GROUP_CONCAT(cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories, "
                "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                "FROM cases c LEFT JOIN users u ON c.user_id=u.id ORDER BY c.updated_at DESC"
            ).fetchall()
    else:
        rows = db.execute(
            "SELECT c.*, (SELECT GROUP_CONCAT(cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories, "
            "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
            "FROM cases c WHERE c.user_id=? ORDER BY c.updated_at DESC",
            (user['user_id'],)
        ).fetchall()
    db.close()
    cases = [dict(r) for r in rows]
    return render_template('index.html', cases=cases, user=user)


@app.route('/trademark/case/new')
@login_required
def case_new():
    embed = request.args.get('embed') == '1'
    return render_template('case_form.html', case=None, case_no=next_case_no(), embed=embed)


@app.route('/trademark/classify')
@login_required
def classify_page():
    embed = request.args.get('embed') == '1'
    return render_template('classify.html', embed=embed)


@app.route('/trademark/case/<int:case_id>')
@login_required
def case_edit(case_id):
    user = request.current_user
    embed = request.args.get('embed') == '1'
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return "案件不存在", 404
    case = dict(row)
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    case['categories'] = [c['category'] for c in cats]
    db.close()
    return render_template('case_form.html', case=case, case_no=case['case_no'], embed=embed)


@app.route('/trademark/renewal/new')
@login_required
def renewal_new():
    embed = request.args.get('embed') == '1'
    return render_template('renewal_form.html', case=None,
                         case_no=next_case_no(request.args.get('agent_org', ''), 'renewal'), embed=embed)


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
    case = dict(row)
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    case['categories'] = [c['category'] for c in cats]
    db.close()
    return render_template('renewal_form.html', case=case, case_no=case['case_no'], embed=embed)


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
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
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
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return "无权查看此案件", 403
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    cats = db.execute(
        "SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)
    ).fetchall()
    db.close()
    case_categories = [c['category'] for c in cats]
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
def uploaded_file(filename):
    return send_file(os.path.join(UPLOAD_FOLDER, secure_filename(filename)))


# ─── API 路由 ───────────────────────────────────

@app.route('/trademark/api/case', methods=['POST'])
@api_login_required
def api_case_save():
    data = request.get_json()
    case_id = data.get('id')
    user = request.current_user
    db = get_db()
    fields = [
        'case_no', 'applicant_name', 'applicant_address', 'trademark_name',
        'trademark_type', 'is_sound', 'is_3d', 'is_color',
        'trademark_desc', 'applicant_type', 'credit_code',
        'contact_person', 'contact_phone', 'fill_date',
        'agent_org', 'agent_contact', 'agent_phone', 'zip_code',
        'case_type', 'registration_no', 'registration_date',
        'is_shared', 'contact_address', 'contact_zip', 'email'
    ]
    values = {f: data.get(f, '') for f in fields}
    values['is_sound'] = 1 if str(values['is_sound']) == '1' else 0
    values['is_3d'] = 1 if str(values['is_3d']) == '1' else 0
    values['is_color'] = 1 if str(values['is_color']) == '1' else 0

    # case_no 唯一性检查
    existing = db.execute(
        "SELECT id FROM cases WHERE case_no=? AND id!=?",
        (values['case_no'], case_id or 0)
    ).fetchone()
    if existing:
        db.close()
        return jsonify({'ok': False, 'error': '案件编号已存在，请使用其他编号'}), 409

    # 必填项后端校验
    if not values.get('applicant_address', '').strip():
        db.close()
        return jsonify({'ok': False, 'error': '申请人地址为必填项'}), 400
    if not values.get('fill_date', '').strip():
        db.close()
        return jsonify({'ok': False, 'error': '日期为必填项'}), 400

    if case_id:
        # 权限检查
        row = db.execute("SELECT id, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
        if not row:
            db.close()
            return jsonify({'ok': False, 'error': '案件不存在'}), 404
        if user['role'] != 'admin' and row['user_id'] != user['user_id']:
            db.close()
            return jsonify({'ok': False, 'error': '无权修改此案件'}), 403

        db.execute('''
            UPDATE cases SET case_no=?, applicant_name=?, applicant_address=?,
            trademark_name=?, trademark_type=?, is_sound=?, is_3d=?,
            is_color=?, trademark_desc=?, applicant_type=?, credit_code=?,
            contact_person=?, contact_phone=?, fill_date=?,
            agent_org=?, agent_contact=?, agent_phone=?, zip_code=?,
            case_type=?, registration_no=?, registration_date=?,
            is_shared=?, contact_address=?, contact_zip=?, email=?,
            updated_at=CURRENT_TIMESTAMP WHERE id=?
        ''', (*[values[f] for f in fields], case_id))
        new_id = case_id
    else:
        cur = db.execute('''
            INSERT INTO cases (case_no, applicant_name, applicant_address,
            trademark_name, trademark_type, is_sound, is_3d, is_color,
            trademark_desc, applicant_type, credit_code,
            contact_person, contact_phone, fill_date,
            agent_org, agent_contact, agent_phone, zip_code,
            case_type, registration_no, registration_date,
            is_shared, contact_address, contact_zip, email, user_id)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ''', (*[values[f] for f in fields], user['user_id']))
        new_id = cur.lastrowid

    # 同步多类别
    categories = data.get('categories', [])
    if categories:
        db.execute("DELETE FROM case_categories WHERE case_id=?", (new_id,))
        for cat in categories:
            if cat:
                db.execute("INSERT OR IGNORE INTO case_categories (case_id, category) VALUES (?,?)", (new_id, int(cat)))

    db.commit()
    db.close()
    return jsonify({'ok': True, 'id': new_id})


@app.route('/trademark/api/case/<int:case_id>/upload-image', methods=['POST'])
@api_login_required
def api_upload_image(case_id):
    user = request.current_user
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    if not allowed_file(file.filename):
        return jsonify({'ok': False, 'error': '仅支持 JPG / PNG 格式'}), 400

    file.seek(0, 2)
    size = file.tell()
    file.seek(0)
    if size > MAX_FILE_SIZE:
        return jsonify({'ok': False, 'error': f'文件不能超过 200KB（当前 {size//1024}KB）'}), 400

    db = get_db()
    row = db.execute("SELECT id, status, user_id FROM cases WHERE id=?", (case_id,)).fetchone()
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
    if old and old['trademark_image']:
        old_path = os.path.join(UPLOAD_FOLDER, old['trademark_image'])
        if os.path.exists(old_path):
            os.remove(old_path)

    ext = file.filename.rsplit('.', 1)[1].lower()
    filename = f"case_{case_id}_{int(time.time())}.{ext}"
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    file.save(filepath)

    db.execute("UPDATE cases SET trademark_image=?, updated_at=CURRENT_TIMESTAMP WHERE id=?", (filename, case_id))
    db.commit()
    db.close()

    return jsonify({'ok': True, 'filename': filename})


@app.route('/trademark/api/case/<int:case_id>/lock', methods=['POST'])
@api_login_required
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
    db.commit()
    db.close()
    return jsonify({'ok': True, 'status': 'confirmed'})


@app.route('/trademark/api/case/<int:case_id>', methods=['DELETE'])
@api_login_required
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
        img_path = os.path.join(UPLOAD_FOLDER, row['trademark_image'])
        if os.path.exists(img_path):
            os.remove(img_path)
    db.execute("DELETE FROM cases WHERE id=?", (case_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True})


# ─── 编号预览 + 案件列表 API ──────────────────────

@app.route('/trademark/api/next-case-no')
@api_login_required
def api_next_case_no():
    agent_org = request.args.get('agent_org', '')
    case_type = request.args.get('case_type', 'new')
    return jsonify({'case_no': next_case_no(agent_org, case_type)})


@app.route('/trademark/api/cases')
@api_login_required
def api_cases():
    user = request.current_user
    db = get_db()
    if user['role'] == 'admin':
        rows = db.execute(
            "SELECT c.*, u.username AS owner_name, "
            "(SELECT GROUP_CONCAT(cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories, "
            "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
            "FROM cases c LEFT JOIN users u ON c.user_id=u.id ORDER BY c.updated_at DESC"
        ).fetchall()
    else:
        rows = db.execute(
            "SELECT c.*, (SELECT GROUP_CONCAT(cc.category) FROM case_categories cc WHERE cc.case_id=c.id) AS categories, "
            "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
            "FROM cases c WHERE c.user_id=? ORDER BY c.updated_at DESC",
            (user['user_id'],)
        ).fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


# ─── 续展申请书 DOCX/PDF ──────────────────────────

def _gen_renewal_docx(case):
    """生成续展申请书 DOCX"""
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2)

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('商标续展申请书')
    run.font.name = '黑体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(16)
    run.bold = True

    doc.add_paragraph('')
    doc.add_paragraph(f'商标注册号：{case.get("registration_no", "")}')
    doc.add_paragraph(f'申请人名称：{case.get("applicant_name", "")}')
    doc.add_paragraph(f'申请人地址：{case.get("applicant_address", "")}')
    doc.add_paragraph(f'联系人：{case.get("contact_person", "")}')
    doc.add_paragraph(f'联系电话：{case.get("contact_phone", "")}')
    doc.add_paragraph(f'邮政编码：{case.get("zip_code", "")}')
    if case.get('registration_date'):
        doc.add_paragraph(f'商标注册日期：{case["registration_date"]}')
    doc.add_paragraph(f'代理机构：{case.get("agent_org", "")}')
    doc.add_paragraph('')

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fd = case.get('fill_date', '')
    if fd:
        p.add_run(f'申请日期：{fd[:4]}年{int(fd[5:7])}月{int(fd[8:10])}日')
    else:
        p.add_run('申请日期：________年____月____日')

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


@app.route('/trademark/api/renewal/<int:case_id>/renewal-docx')
@login_required
def api_renewal_docx(case_id):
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
    output = _gen_renewal_docx(dict(case))
    safe_name = case['case_no'] if case['case_no'] else 'renewal'
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True, download_name=f'{safe_name}_续展申请书.docx')


@app.route('/trademark/api/renewal/<int:case_id>/renewal-pdf')
@login_required
def api_renewal_pdf(case_id):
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
    docx_out = _gen_renewal_docx(dict(case))
    pdf_bytes = _docx_to_pdf(docx_out.getvalue())
    safe_name = case['case_no'] if case['case_no'] else 'renewal'
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
        as_attachment=True, download_name=f'{safe_name}_续展申请书.pdf')


# ─── 续展监控 API ─────────────────────────────────

@app.route('/trademark/api/renewal-monitor', methods=['GET'])
@api_login_required
def api_renewal_monitor_list():
    db = get_db()
    rows = db.execute(
        "SELECT * FROM renewal_monitor ORDER BY expiry_date ASC"
    ).fetchall()
    db.close()
    return jsonify([dict(r) for r in rows])


@app.route('/trademark/api/renewal-monitor', methods=['POST'])
@api_login_required
def api_renewal_monitor_add():
    data = request.get_json()
    reg_no = data.get('registration_no', '').strip()
    if not reg_no:
        return jsonify({'ok': False, 'error': '商标注册号不能为空'}), 400

    db = get_db()
    db.execute('''
        INSERT INTO renewal_monitor (registration_no, trademark_name, category,
        applicant_name, registration_date, expiry_date, agent_org, notes, status, source)
        VALUES (?,?,?,?,?,?,?,?,?,?)
    ''', (
        reg_no,
        data.get('trademark_name', ''),
        data.get('category', ''),
        data.get('applicant_name', ''),
        data.get('registration_date', ''),
        data.get('expiry_date', ''),
        data.get('agent_org', ''),
        data.get('notes', ''),
        data.get('status', 'active'),
        'manual'
    ))
    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/renewal-monitor/import', methods=['POST'])
@api_login_required
def api_renewal_monitor_import():
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '未选择文件'}), 400

    file = request.files['file']
    if not file.filename.endswith('.xlsx'):
        return jsonify({'ok': False, 'error': '仅支持 .xlsx 格式'}), 400

    try:
        wb = openpyxl.load_workbook(file, read_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(min_row=4, values_only=True))  # 跳过前3行标题
        wb.close()
    except Exception as e:
        return jsonify({'ok': False, 'error': f'Excel 读取失败: {str(e)}'}), 400

    db = get_db()
    imported = 0
    updated = 0
    for row in rows:
        if not row or not row[3]:  # D列（申请号）为空则跳过
            continue
        reg_no = str(row[3]).strip()
        existing = db.execute(
            "SELECT id FROM renewal_monitor WHERE registration_no=?", (reg_no,)
        ).fetchone()

        values = (
            str(row[2]).strip() if row[2] else '',   # C: 商标名称
            str(row[4]).strip() if row[4] else '',   # E: 类别
            str(row[11]).strip() if row[11] else '', # L: 申请人
            str(row[7]).strip() if row[7] else '',   # H: 注册日期
            str(row[8]).strip() if row[8] else '',   # I: 专用权截止
            str(row[13]).strip() if row[13] else '', # N: 代理机构
            str(row[16]).strip() if row[16] else '', # Q: 备注
        )

        if existing:
            db.execute('''
                UPDATE renewal_monitor SET trademark_name=?, category=?,
                applicant_name=?, registration_date=?, expiry_date=?,
                agent_org=?, notes=?, updated_at=CURRENT_TIMESTAMP
                WHERE registration_no=?
            ''', (*values, reg_no))
            updated += 1
        else:
            db.execute('''
                INSERT INTO renewal_monitor (registration_no, trademark_name, category,
                applicant_name, registration_date, expiry_date, agent_org, notes, source)
                VALUES (?,?,?,?,?,?,?,'import')
            ''', (reg_no, *values))
            imported += 1

    db.commit()
    db.close()
    return jsonify({'ok': True, 'imported': imported, 'updated': updated})


@app.route('/trademark/api/renewal-monitor/<int:monitor_id>', methods=['DELETE'])
@api_login_required
def api_renewal_monitor_delete(monitor_id):
    db = get_db()
    db.execute("DELETE FROM renewal_monitor WHERE id=?", (monitor_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/renewal-monitor/<int:monitor_id>', methods=['PUT'])
@api_login_required
def api_renewal_monitor_update(monitor_id):
    data = request.get_json()
    db = get_db()
    row = db.execute("SELECT id FROM renewal_monitor WHERE id=?", (monitor_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '记录不存在'}), 404

    field_map = {
        'status': 'status',
        'notes': 'notes',
        'expiry_date': 'expiry_date',
        'registration_date': 'registration_date',
        'agent_org': 'agent_org',
        'applicant_name': 'applicant_name',
    }
    for key, col in field_map.items():
        if key in data:
            db.execute(f"UPDATE renewal_monitor SET {col}=?, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                       (data[key], monitor_id))
    db.commit()
    db.close()
    return jsonify({'ok': True})


@app.route('/trademark/api/renewal-alerts')
@api_login_required
def api_renewal_alerts():
    today = time.strftime('%Y-%m-%d')
    one_year_later = time.strftime('%Y-%m-%d', time.localtime(time.time() + 365 * 86400))

    db = get_db()
    active = db.execute(
        "SELECT * FROM renewal_monitor WHERE status='active' ORDER BY expiry_date ASC"
    ).fetchall()
    db.close()

    renewal_period = []   # 续展期：到期日 <= 今天+365天
    expired = []           # 已过期：到期日 < 今天
    for r in active:
        d = dict(r)
        if d['expiry_date'] and d['expiry_date'] < today:
            expired.append(d)
        elif d['expiry_date'] and d['expiry_date'] <= one_year_later:
            renewal_period.append(d)

    return jsonify({
        'renewal_period': renewal_period,
        'expired': expired,
        'total_active': len(active)
    })


# ─── 商品 API ───────────────────────────────────

@app.route('/trademark/api/goods')
@api_login_required
def api_goods():
    category = request.args.get('category', type=int)
    db = get_db()
    if category:
        rows = db.execute(
            "SELECT category, similar_group, code, name FROM goods WHERE category=? ORDER BY similar_group, code",
            (category,)
        ).fetchall()
    else:
        rows = db.execute(
            "SELECT category, similar_group, code, name FROM goods ORDER BY category, similar_group, code"
        ).fetchall()
    db.close()
    return jsonify([{
        'category': r['category'],
        'similar_group': r['similar_group'],
        'code': r['code'],
        'name': r['name']
    } for r in rows])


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
@api_login_required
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
    db.execute("DELETE FROM case_categories WHERE case_id=?", (case_id,))
    for cat in categories:
        if cat:
            db.execute("INSERT OR IGNORE INTO case_categories (case_id, category) VALUES (?,?)",
                       (case_id, int(cat)))
    db.commit()
    db.close()
    return jsonify({'ok': True, 'categories': [int(c) for c in categories if c]})


@app.route('/trademark/api/case/<int:case_id>/items', methods=['GET'])
@api_login_required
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
@api_login_required
def api_case_items_save(case_id):
    user = request.current_user
    data = request.get_json()
    items = data.get('items', [])
    db = get_db()
    row = db.execute("SELECT user_id FROM cases WHERE id=?", (case_id,)).fetchone()
    if row and user['role'] != 'admin' and row['user_id'] != user['user_id']:
        db.close()
        return jsonify({'ok': False, 'error': '无权修改'}), 403
    db.execute("DELETE FROM case_items WHERE case_id=?", (case_id,))
    for i, item in enumerate(items):
        db.execute(
            "INSERT INTO case_items (case_id, goods_code, goods_name, category, similar_group, sort_order) VALUES (?,?,?,?,?,?)",
            (case_id, item['code'], item['name'], item['category'], item['similar_group'], i)
        )
    db.commit()
    db.close()
    return jsonify({'ok': True, 'count': len(items)})


@app.route('/trademark/api/goods/smart-recommend', methods=['POST'])
@api_login_required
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
@api_login_required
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

    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "商标局导入表"

    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    header_font = Font(name='微软雅黑', bold=True, size=10)

    headers = ['序号', '类别', '类似群', '商品编码', '商品名称']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')

    for row_idx, item in enumerate(items, 2):
        ws.cell(row=row_idx, column=1, value=row_idx - 1).border = thin_border
        ws.cell(row=row_idx, column=2, value=item['category']).border = thin_border
        ws.cell(row=row_idx, column=3, value=item['similar_group']).border = thin_border
        ws.cell(row=row_idx, column=4, value=item['goods_code']).border = thin_border
        ws.cell(row=row_idx, column=5, value=item['goods_name']).border = thin_border

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 6
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 60

    output.seek(0)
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
@api_login_required
def api_case_get(case_id):
    user = request.current_user
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'error': '案件不存在'}), 404
    case = dict(row)
    if user['role'] != 'admin' and case.get('user_id') != user['user_id']:
        db.close()
        return jsonify({'error': '无权查看'}), 403
    cats = db.execute("SELECT category FROM case_categories WHERE case_id=? ORDER BY category", (case_id,)).fetchall()
    db.close()
    case['categories'] = [c['category'] for c in cats]
    return jsonify(case)


# ─── 确认书 / 委托书 下载 API ─────────────────────

@app.route('/trademark/api/case/<int:case_id>/download-all')
@login_required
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
            zf.writestr(f'{safe_name}_第{cat}类_确认书.pdf', pdf_data)

        # 委托书（DOCX + PDF）
        poa_data = _gen_power_attorney_docx(case_dict)
        if isinstance(poa_data, io.BytesIO):
            poa_data = poa_data.getvalue()
        zf.writestr(f'{safe_name}_委托书.docx', poa_data)
        poa_pdf = _docx_to_pdf(poa_data)
        zf.writestr(f'{safe_name}_委托书.pdf', poa_pdf)

    buf.seek(0)
    return send_file(buf,
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'{safe_name}_全部文件.zip')


@app.route('/trademark/api/case/<int:case_id>/confirm-docx')
@login_required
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
@login_required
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
    pdf_bytes = _docx_to_pdf(docx_out.getvalue())
    safe_name = case['case_no'] if case['case_no'] else 'export'
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
        as_attachment=True, download_name=f'{safe_name}_{category}类_确认书.pdf')


@app.route('/trademark/api/case/<int:case_id>/power-attorney-docx')
@login_required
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
@login_required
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
    pdf_bytes = _docx_to_pdf(docx_out.getvalue())
    safe_name = case['case_no'] if case['case_no'] else 'export'
    return send_file(io.BytesIO(pdf_bytes), mimetype='application/pdf',
        as_attachment=True, download_name=f'{safe_name}_委托书.pdf')


# ─── 管理员 API ─────────────────────────────────

@app.route('/trademark/api/admin/users', methods=['GET'])
@api_admin_required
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
@api_admin_required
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
@api_admin_required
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
@api_admin_required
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
    app.run(host='127.0.0.1', port=5055, debug=True)
