"""v3.8 合规整改验证"""
import sys, os, json, io, zipfile
sys.path.insert(0, '/opt/trademark-web')
os.chdir('/opt/trademark-web')

from app import app
client = app.test_client()
client.post('/trademark/login', json={'username': 'beyondream', 'password': 'beyondream'})

all_ok = True

# ═══════════════════════════════════════════════════════════
# TEST 1: 续展 — 自然人保存 + 字段持久化
# ═══════════════════════════════════════════════════════════
print('=' * 60)
print('TEST 1: 续展自然人 — id_number + original_address 持久化')
print('=' * 60)

renewal_natural = {
    'case_name': 'TEST-V38-RENEWAL-NATURAL',
    'case_no': 'TEST-V38-RENEWAL-NATURAL',
    'case_type': 'renewal',
    'applicant_name': '张三',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'applicant_type': '自然人',
    'id_number': '220102199001011234',
    'credit_code': '',
    'original_address': '吉林省长春市南关区旧地址200号',
    'contact_person': '张三', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'},
    ],
    'is_shared': 0,
    'registration_no': '11111111', 'trademark_name': '商标A'
}

resp = client.post('/trademark/api/case', json=renewal_natural)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL creating: {result}')
    all_ok = False
else:
    case_id = result['id']
    print(f'Case created: id={case_id}')

    # Verify stored
    resp = client.get(f'/trademark/api/case/{case_id}')
    case = resp.get_json()

    if case.get('applicant_type') == '自然人':
        print('  ✅ applicant_type = 自然人')
    else:
        print(f'  ❌ applicant_type = {case.get("applicant_type")}')
        all_ok = False

    if case.get('id_number') == '220102199001011234':
        print('  ✅ id_number 持久化成功')
    else:
        print(f'  ❌ id_number = {case.get("id_number")}')
        all_ok = False

    if case.get('original_address') == '吉林省长春市南关区旧地址200号':
        print('  ✅ original_address 持久化成功')
    else:
        print(f'  ❌ original_address = {case.get("original_address")}')
        all_ok = False

    # Cleanup
    client.delete(f'/trademark/api/case/{case_id}')

# ═══════════════════════════════════════════════════════════
# TEST 2: 转让 — 转让人自然人 + 受让人法人
# ═══════════════════════════════════════════════════════════
print()
print('=' * 60)
print('TEST 2: 转让自然人 — 转让人自然人 + form_extra 持久化')
print('=' * 60)

transfer_natural = {
    'case_name': 'TEST-V38-TRANSFER-NATURAL',
    'case_no': 'TEST-V38-TRANSFER-NATURAL',
    'case_type': 'transfer',
    'applicant_name': '黑龙江红油坊食品有限公司',
    'applicant_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'applicant_type': '法人组织',
    'credit_code': '91230204MA19G04U50',
    'contact_person': '张静', 'contact_phone': '13803628863',
    'contact_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'contact_zip': '161000', 'zip_code': '161000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'form_extra': json.dumps({
        'transferor_name': '李四',
        'transferor_address': '吉林省长春市宽城区新地址100号',
        'transferor_original_address': '吉林省长春市南关区旧地址200号',
        'transferor_credit_code': '',
        'transferor_id_number': '220102198505056789',
        'transferor_applicant_type': '自然人',
        'transferor_zip': '130000', 'transferee_zip': '161000',
    }),
    'registrations': [
        {'registration_no': '17570121', 'trademark_name': '向阳村', 'category': '29'},
    ],
    'is_shared': 0, 'trademark_name': '向阳村'
}

resp = client.post('/trademark/api/case', json=transfer_natural)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL: {result}')
    all_ok = False
else:
    t_id = result['id']
    print(f'Transfer case created: id={t_id}')

    resp = client.get(f'/trademark/api/case/{t_id}')
    case = resp.get_json()
    fe = json.loads(case.get('form_extra', '{}'))

    if fe.get('transferor_applicant_type') == '自然人':
        print('  ✅ 转让人类型 = 自然人')
    else:
        print(f'  ❌ 转让人类型 = {fe.get("transferor_applicant_type")}')
        all_ok = False

    if fe.get('transferor_id_number') == '220102198505056789':
        print('  ✅ 转让人身份证号持久化')
    else:
        print(f'  ❌ 转让人身份证号 = {fe.get("transferor_id_number")}')
        all_ok = False

    if fe.get('transferor_original_address') == '吉林省长春市南关区旧地址200号':
        print('  ✅ 原备案地址持久化')
    else:
        print(f'  ❌ 原备案地址 = {fe.get("transferor_original_address")}')
        all_ok = False

    client.delete(f'/trademark/api/case/{t_id}')

# ═══════════════════════════════════════════════════════════
# TEST 3: DOCX — 续展自然人委托书
# ═══════════════════════════════════════════════════════════
print()
print('=' * 60)
print('TEST 3: DOCX — 续展自然人委托书 & 申请书')
print('=' * 60)

renewal_docx_data = {
    'case_name': 'TEST-V38-DOCX-RENEWAL',
    'case_no': 'TEST-V38-DOCX-RENEWAL',
    'case_type': 'renewal',
    'applicant_name': '张三',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'applicant_type': '自然人',
    'id_number': '220102199001011234',
    'credit_code': '',
    'contact_person': '张三', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'},
    ],
    'is_shared': 0,
    'registration_no': '11111111', 'trademark_name': '商标A'
}

resp = client.post('/trademark/api/case', json=renewal_docx_data)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL creating: {result}')
    all_ok = False
else:
    r_id = result['id']
    print(f'Case created: id={r_id}')

    # Generate DOCX
    from docx import Document
    resp = client.get(f'/trademark/api/renewal/{r_id}/generate')
    if resp.status_code != 200:
        print(f'  ❌ generate returned {resp.status_code}')
        all_ok = False
    else:
        zip_data = io.BytesIO(resp.data)
        with zipfile.ZipFile(zip_data) as zf:
            # Check POA
            poa_names = [n for n in zf.namelist() if '委托书' in n and n.endswith('.docx')]
            if poa_names:
                with zf.open(poa_names[0]) as f:
                    poa = Document(f)
                poa_text = '\n'.join([p.text for p in poa.paragraphs])
                # Check for table cell text
                for table in poa.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                if '张三' in p.text and '220102' in p.text:
                                    print(f'  ✅ 委托书自然人名称含身份证号')
                                if '签字' in p.text:
                                    print(f'  ✅ 委托书含"签字"（非"盖章"）')
                print(f'  ✅ 委托书生成成功: {poa_names[0]}')
            else:
                print(f'  ❌ 未找到委托书')
                all_ok = False

            # Check renewal application
            app_names = [n for n in zf.namelist() if '续展申请书' in n and n.endswith('.docx')]
            if app_names:
                with zf.open(app_names[0]) as f:
                    ren_app = Document(f)
                app_text = '\n'.join([p.text for p in ren_app.paragraphs])
                if '张三' in app_text and '220102' in app_text:
                    print(f'  ✅ 续展申请书自然人名称含身份证号')
                else:
                    print(f'  ❌ 续展申请书未找到身份证号')
                    all_ok = False

    client.delete(f'/trademark/api/case/{r_id}')

# ═══════════════════════════════════════════════════════════
# SUMMARY
# ═══════════════════════════════════════════════════════════
print()
print('=' * 60)
print('SUMMARY')
print('=' * 60)
if all_ok:
    print('  🎉 v3.8 全部检查通过！')
else:
    print('  ❌ 有失败项')
    sys.exit(1)
