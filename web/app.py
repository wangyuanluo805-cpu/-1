from flask import Flask, render_template, request, redirect, url_for, make_response, jsonify, send_file
from models import get_db, init_db, import_goods_from_xlsx
from auth import hash_password, make_token, verify_token, login_required, api_login_required
from werkzeug.utils import secure_filename
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import io
import os
import re
import time

app = Flask(__name__)
app.secret_key = os.environ.get('TRADEMARK_SECRET', 'tiansheng-trademark-2026')

GOODS_XLSX = os.path.join(os.path.dirname(__file__), '..', 'goods_database_new.xlsx')
UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
ALLOWED_EXTENSIONS = {'jpg', 'jpeg', 'png'}
MAX_FILE_SIZE = 200 * 1024  # 200KB
ADMIN_USER = 'beyondream'
ADMIN_PASS = hash_password('beyondream')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)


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
    if username == ADMIN_USER and hash_password(password) == ADMIN_PASS:
        token = make_token(username)
        resp = make_response(jsonify({'ok': True}))
        resp.set_cookie('trademark_token', token, max_age=86400, httponly=True, samesite='Lax')
        return resp
    return jsonify({'ok': False, 'error': '用户名或密码错误'}), 401


@app.route('/trademark/logout')
def logout():
    resp = make_response(redirect(url_for('login_page')))
    resp.delete_cookie('trademark_token')
    return resp


@app.route('/trademark/')
@login_required
def index():
    db = get_db()
    rows = db.execute(
        "SELECT c.*, (SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
        "FROM cases c ORDER BY c.updated_at DESC"
    ).fetchall()
    db.close()
    cases = [dict(r) for r in rows]
    return render_template('index.html', cases=cases)


@app.route('/trademark/case/new')
@login_required
def case_new():
    return render_template('case_form.html', case=None, case_no=next_case_no())


@app.route('/trademark/case/<int:case_id>')
@login_required
def case_edit(case_id):
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    db.close()
    if not row:
        return "案件不存在", 404
    case = dict(row)
    return render_template('case_form.html', case=case, case_no=case['case_no'])


@app.route('/trademark/case/<int:case_id>/goods')
@login_required
def goods_select(case_id):
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    selected = db.execute(
        "SELECT goods_code FROM case_items WHERE case_id=?", (case_id,)
    ).fetchall()
    db.close()
    if not row:
        return "案件不存在", 404
    case = dict(row)
    selected_codes = [r['goods_code'] for r in selected]
    return render_template('goods_select.html', case=case, selected_codes=selected_codes)


@app.route('/trademark/case/<int:case_id>/confirm')
@login_required
def confirm(case_id):
    db = get_db()
    row = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    db.close()
    if not row:
        return "案件不存在", 404
    case = dict(row)
    return render_template('confirm.html', case=case, items=items)


# ─── 静态文件（上传图片） ────────────────────────

@app.route('/trademark/uploads/<filename>')
def uploaded_file(filename):
    return send_file(os.path.join(UPLOAD_FOLDER, secure_filename(filename)))


# ─── API 路由 ───────────────────────────────────

@app.route('/trademark/api/case', methods=['POST'])
@api_login_required
def api_case_save():
    data = request.get_json()
    case_id = data.get('id')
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
            contact_person, contact_phone, fill_date)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ''', [values[f] for f in fields])
        new_id = cur.lastrowid

    db.commit()
    db.close()
    return jsonify({'ok': True, 'id': new_id})


@app.route('/trademark/api/case/<int:case_id>/upload-image', methods=['POST'])
@api_login_required
def api_upload_image(case_id):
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
    row = db.execute("SELECT id, status FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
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
    db = get_db()
    row = db.execute("SELECT id, status FROM cases WHERE id=?", (case_id,)).fetchone()
    if not row:
        db.close()
        return jsonify({'ok': False, 'error': '案件不存在'}), 404
    db.execute("UPDATE cases SET status='confirmed', updated_at=CURRENT_TIMESTAMP WHERE id=?", (case_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True, 'status': 'confirmed'})


@app.route('/trademark/api/case/<int:case_id>', methods=['DELETE'])
@api_login_required
def api_case_delete(case_id):
    db = get_db()
    row = db.execute("SELECT trademark_image FROM cases WHERE id=?", (case_id,)).fetchone()
    if row and row['trademark_image']:
        img_path = os.path.join(UPLOAD_FOLDER, row['trademark_image'])
        if os.path.exists(img_path):
            os.remove(img_path)
    db.execute("DELETE FROM cases WHERE id=?", (case_id,))
    db.commit()
    db.close()
    return jsonify({'ok': True})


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
    db = get_db()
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
    data = request.get_json()
    items = data.get('items', [])
    db = get_db()
    db.execute("DELETE FROM case_items WHERE case_id=?", (case_id,))
    for i, item in enumerate(items):
        db.execute(
            "INSERT INTO case_items (case_id, goods_code, goods_name, category, similar_group, sort_order) VALUES (?,?,?,?,?,?)",
            (case_id, item['code'], item['name'], item['category'], item['similar_group'], i)
        )
    db.commit()
    db.close()
    return jsonify({'ok': True, 'count': len(items)})


@app.route('/trademark/api/case/<int:case_id>/export')
@api_login_required
def api_export(case_id):
    db = get_db()
    case = db.execute("SELECT * FROM cases WHERE id=?", (case_id,)).fetchone()
    items = db.execute(
        "SELECT * FROM case_items WHERE case_id=? ORDER BY sort_order", (case_id,)
    ).fetchall()
    db.close()

    if not case:
        return "案件不存在", 404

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


# ─── 初始化 ───────────────────────────────────

if __name__ == '__main__':
    init_db()
    if os.path.exists(GOODS_XLSX):
        db = get_db()
        count = db.execute("SELECT COUNT(*) FROM goods").fetchone()[0]
        db.close()
        if count == 0:
            print("Importing goods database...")
            import_goods_from_xlsx(GOODS_XLSX)
    app.run(host='127.0.0.1', port=5055, debug=True)
