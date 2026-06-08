from flask import Flask, render_template, request, redirect, url_for, make_response, jsonify, send_file
from models import get_db, init_db, import_goods_from_xlsx
from auth import hash_password, make_token, verify_token, login_required, admin_required, api_login_required, api_admin_required
from werkzeug.utils import secure_filename
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import io
import os
import re
import time
import random
import json

app = Flask(__name__)
app.secret_key = os.environ.get('TRADEMARK_SECRET', 'tiansheng-trademark-2026')

GOODS_XLSX = os.path.join(os.path.dirname(__file__), '..', 'goods_database_new.xlsx')
UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
ALLOWED_EXTENSIONS = {'jpg', 'jpeg', 'png'}
MAX_FILE_SIZE = 200 * 1024  # 200KB

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# SMS: DEV_MODE 下直接返回验证码，正式环境需配 ALIBABA_CLOUD_ACCESS_KEY_ID / ALIBABA_CLOUD_ACCESS_KEY_SECRET
SMS_DEV_MODE = True  # TODO: 切回生产环境时改为 False
SMS_SIGN_NAME = os.environ.get('SMS_SIGN_NAME', '天盛知合')
SMS_TEMPLATE_CODE = os.environ.get('SMS_TEMPLATE_CODE', 'SMS_335075303')


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def next_case_no():
    db = get_db()
    row = db.execute("SELECT case_no FROM cases ORDER BY id DESC LIMIT 1").fetchone()
    db.close()
    if row:
        m = re.search(r'(\d+)$', row['case_no'])
        if m:
            num = int(m.group(1)) + 1
            return f"BY-IP{num:04d}"
    return "BY-IP0001"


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

    if not user or user['password_hash'] != hash_password(password):
        return jsonify({'ok': False, 'error': '用户名或密码错误'}), 401
    if user['disabled']:
        return jsonify({'ok': False, 'error': '账号已被禁用，请联系管理员'}), 403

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
    import hashlib
    pw_hash = hashlib.sha256(password.encode()).hexdigest()
    cur = db.execute(
        "INSERT INTO users (username, password_hash, role, phone) VALUES (?, ?, 'client', ?)",
        (phone, pw_hash, phone)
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
                "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                "FROM cases c LEFT JOIN users u ON c.user_id=u.id WHERE c.user_id=? ORDER BY c.updated_at DESC",
                (int(filter_user),)
            ).fetchall()
        else:
            rows = db.execute(
                "SELECT c.*, u.username AS owner_name, "
                "(SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
                "FROM cases c LEFT JOIN users u ON c.user_id=u.id ORDER BY c.updated_at DESC"
            ).fetchall()
    else:
        rows = db.execute(
            "SELECT c.*, (SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
            "FROM cases c WHERE c.user_id=? ORDER BY c.updated_at DESC",
            (user['user_id'],)
        ).fetchall()
    db.close()
    cases = [dict(r) for r in rows]
    return render_template('index.html', cases=cases, user=user)


@app.route('/trademark/case/new')
@login_required
def case_new():
    return render_template('case_form.html', case=None, case_no=next_case_no())


@app.route('/trademark/case/<int:case_id>')
@login_required
def case_edit(case_id):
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
    db.close()
    return render_template('case_form.html', case=case, case_no=case['case_no'])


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
    selected = db.execute(
        "SELECT goods_code FROM case_items WHERE case_id=?", (case_id,)
    ).fetchall()
    db.close()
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
    db.close()
    return render_template('confirm.html', case=case, items=items)


# ─── 管理员页面 ──────────────────────────────────

@app.route('/trademark/admin/users')
@admin_required
def admin_users():
    db = get_db()
    users = db.execute("SELECT * FROM users ORDER BY created_at DESC").fetchall()
    db.close()
    return render_template('admin_users.html', users=[dict(u) for u in users])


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
        'category', 'trademark_type', 'is_sound', 'is_3d', 'is_color',
        'trademark_desc', 'applicant_type', 'credit_code',
        'contact_person', 'contact_phone', 'fill_date'
    ]
    values = {f: data.get(f, '') for f in fields}
    values['is_sound'] = 1 if values['is_sound'] else 0
    values['is_3d'] = 1 if values['is_3d'] else 0
    values['is_color'] = 1 if values['is_color'] else 0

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
            trademark_name=?, category=?, trademark_type=?, is_sound=?, is_3d=?,
            is_color=?, trademark_desc=?, applicant_type=?, credit_code=?,
            contact_person=?, contact_phone=?, fill_date=?,
            updated_at=CURRENT_TIMESTAMP WHERE id=?
        ''', (*[values[f] for f in fields], case_id))
        new_id = case_id
    else:
        cur = db.execute('''
            INSERT INTO cases (case_no, applicant_name, applicant_address,
            trademark_name, category, trademark_type, is_sound, is_3d, is_color,
            trademark_desc, applicant_type, credit_code,
            contact_person, contact_phone, fill_date, user_id)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ''', (*[values[f] for f in fields], user['user_id']))
        new_id = cur.lastrowid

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


# ─── 商品 API ───────────────────────────────────

@app.route('/trademark/api/goods')
@api_login_required
def api_goods():
    db = get_db()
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


# ─── 近似群查询 API

@app.route("/trademark/api/similar-groups", methods=["POST"])
@api_login_required
def api_similar_groups():
    data = request.get_json(force=True, silent=True) or {}
    groups = data.get("groups", [])
    if not groups:
        return {"similar": []}
    db = get_db()
    placeholders = ",".join(["?" for _ in groups])
    rows = db.execute(
        f"SELECT DISTINCT category, group1, group2, relationship FROM similar_groups WHERE group1 IN ({placeholders}) OR group2 IN ({placeholders})",
        groups + groups
    ).fetchall()
    db.close()
    result = []
    for r in rows:
        result.append({
            "category": r["category"],
            "group1": r["group1"],
            "group2": r["group2"],
            "relationship": r["relationship"]
        })
    return {"similar": result}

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

    import hashlib
    pw_hash = hashlib.sha256(password.encode()).hexdigest()
    db.execute(
        "INSERT INTO users (username, password_hash, role, phone) VALUES (?, ?, 'client', ?)",
        (phone, pw_hash, phone)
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
