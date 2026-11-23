"""v3.6 四项修复验证：同意转让证明/邮编/确认书/续展多商标"""
import sys, os, json, io, zipfile
sys.path.insert(0, '/opt/trademark-web')
os.chdir('/opt/trademark-web')

from app import app
from docx import Document

client = app.test_client()
client.post('/trademark/login', json={'username': 'beyondream', 'password': 'beyondream'})

# ── Test 1: 转让 — 同意转让证明 + 邮编 + 确认书 ──
print('=' * 60)
print('TEST 1: 转让 — 同意转让证明/邮编/确认书格式')
print('=' * 60)

case_data = {
    'case_name': 'TEST-V36-TRANSFER',
    'case_no': 'TEST-V36-TRANSFER',
    'case_type': 'transfer',
    'applicant_name': '黑龙江红油坊食品有限公司',
    'applicant_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'contact_person': '张静',
    'contact_phone': '13803628863',
    'contact_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'contact_zip': '161000',
    'zip_code': '161000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'applicant_type': '企业',
    'credit_code': '91230204MA19G04U50',
    'fill_date': '2026-07-14',
    'form_extra': json.dumps({
        'transferor_name': '齐齐哈尔市龙翰粮油经贸有限公司',
        'transferor_address': '黑龙江省齐齐哈尔市龙沙区一厂群英小区2号楼00单元01层08号',
        'transferor_credit_code': '91230200684878008J',
        'transferor_applicant_type': '企业',
        'transferor_zip': '161005',
        'transferee_zip': '161000',
    }),
    'registrations': [
        {'registration_no': '17570121', 'trademark_name': '向阳村'},
        {'registration_no': '22222222', 'trademark_name': '商标B'},
        {'registration_no': '33333333', 'trademark_name': '商标C'},
    ],
    'goods': ['2901-肉'],
    'is_shared': 0,
    'trademark_name': '向阳村'
}

resp = client.post('/trademark/api/case', json=case_data)
result = resp.get_json()
case_id = result.get('id')
print(f'Case created: id={case_id}')

resp = client.get(f'/trademark/api/transfer/{case_id}/generate')
if resp.status_code != 200:
    print(f'FAIL: generate returned {resp.status_code}')
    sys.exit(1)

zip_data = io.BytesIO(resp.data)
all_checks = []

with zipfile.ZipFile(zip_data) as zf:
    # ── 检查1: 同意转让证明 — 无序号"1" ──
    consent_names = [n for n in zf.namelist() if '同意转让证明' in n and n.endswith('.docx')]
    if consent_names:
        with zf.open(consent_names[0]) as f:
            consent_doc = Document(f)
        consent_text = '\n'.join([p.text for p in consent_doc.paragraphs])
        has_1_prefix = '转让人：1' in consent_text or '受让人：1' in consent_text
        if has_1_prefix:
            print('  ❌ 修复1 FAIL: 同意转让证明仍有"1"序号前缀')
        else:
            print('  ✅ 修复1 PASS: 同意转让证明无"1"序号')
        all_checks.append(not has_1_prefix)
    else:
        print('  ⚠ 修复1 SKIP: 未找到同意转让证明文件')
        all_checks.append(None)

    # ── 检查2: 转让申请书 — 双方邮编 ──
    app_names = [n for n in zf.namelist() if '转让申请书' in n and n.endswith('.docx')]
    if app_names:
        with zf.open(app_names[0]) as f:
            app_doc = Document(f)
        app_text = '\n'.join([p.text for p in app_doc.paragraphs])

        # 转让人邮编 161005
        zip_transferor_ok = '161005' in app_text
        # 受让人邮编 161000 (should be in P12, not from contact_zip)
        zip_transferee_ok = '161000' in app_text

        if zip_transferor_ok:
            print('  ✅ 修复2 PASS: 转让人邮编 161005 已填入')
        else:
            print('  ❌ 修复2 FAIL: 转让人邮编 161005 未找到')
        if zip_transferee_ok:
            print('  ✅ 修复2 PASS: 受让人邮编 161000 已填入')
        else:
            print('  ❌ 修复2 FAIL: 受让人邮编 161000 未找到')
        all_checks.extend([zip_transferor_ok, zip_transferee_ok])
    else:
        print('  ⚠ 修复2 SKIP: 未找到转让申请书')
        all_checks.extend([None, None])

    # ── 检查3: 确认书 — 商标名称/注册号格式 ──
    confirm_names = [n for n in zf.namelist() if '确认书' in n and n.endswith('.docx') and '转让' in n]
    if confirm_names:
        with zf.open(confirm_names[0]) as f:
            confirm_doc = Document(f)
        confirm_text = '\n'.join([p.text for p in confirm_doc.paragraphs])

        names_ok = '商标名称：向阳村、商标B、商标C' in confirm_text
        regs_ok = '注册号：17570121、22222222、33333333' in confirm_text

        if names_ok:
            print('  ✅ 修复3 PASS: 确认书商标名称格式正确')
        else:
            print('  ❌ 修复3 FAIL: 确认书商标名称格式不对')
            # Debug: show what's there
            for p in confirm_doc.paragraphs:
                if '商标名称' in p.text or '注册号' in p.text or '商标数量' in p.text or '商标1' in p.text:
                    print(f'    DEBUG: [{p.text[:120]}]')
        if regs_ok:
            print('  ✅ 修复3 PASS: 确认书注册号格式正确')
        else:
            print('  ❌ 修复3 FAIL: 确认书注册号格式不对')
        all_checks.extend([names_ok, regs_ok])
    else:
        print('  ⚠ 修复3 SKIP: 未找到转让确认书')
        all_checks.extend([None, None])

# Cleanup
client.delete(f'/trademark/api/case/{case_id}')

# ── Test 2: 续展 — 多商标支持 ──
print()
print('=' * 60)
print('TEST 2: 续展 — 多商标支持')
print('=' * 60)

renewal_data = {
    'case_name': 'TEST-V36-RENEWAL',
    'case_no': 'TEST-V36-RENEWAL',
    'case_type': 'renewal',
    'applicant_name': '测试续展公司',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'contact_person': '测试人',
    'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000',
    'zip_code': '130000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'credit_code': '91220100TEST000001',
    'fill_date': '2026-07-14',
    'categories': ['29'],
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A'},
        {'registration_no': '22222222', 'trademark_name': '商标B'},
        {'registration_no': '33333333', 'trademark_name': '商标C'},
    ],
    'is_shared': 0,
    'registration_no': '11111111',
    'trademark_name': '商标A'
}

resp = client.post('/trademark/api/case', json=renewal_data)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL creating renewal case: {result}')
    sys.exit(1)
renewal_id = result.get('id')
print(f'Renewal case created: id={renewal_id}')

# Check: registrations saved to DB
resp = client.get(f'/trademark/renewal/{renewal_id}')
html = resp.data.decode('utf-8')
# Check that the case data includes registrations
resp_api = client.get(f'/trademark/api/case/{renewal_id}')
case_json = resp_api.get_json()
saved_regs = case_json.get('registrations', [])
if len(saved_regs) == 3:
    print(f'  ✅ 修复4 PASS: 续展保存了 {len(saved_regs)} 个商标')
else:
    print(f'  ❌ 修复4 FAIL: 续展保存了 {len(saved_regs)} 个商标（预期3）')
all_checks.append(len(saved_regs) == 3)

# Generate renewal ZIP
resp = client.get(f'/trademark/api/renewal/{renewal_id}/generate')
if resp.status_code != 200:
    print(f'  ❌ 修复4 FAIL: 续展生成返回 {resp.status_code}')
    all_checks.append(False)
else:
    zip_data = io.BytesIO(resp.data)
    with zipfile.ZipFile(zip_data) as zf:
        # Check renewal application
        app_names = [n for n in zf.namelist() if '续展申请书' in n and n.endswith('.docx')]
        if app_names:
            with zf.open(app_names[0]) as f:
                ren_app = Document(f)
            ren_app_text = '\n'.join([p.text for p in ren_app.paragraphs])
            regs_in_docx = all(r in ren_app_text for r in ['11111111', '22222222', '33333333'])
            if regs_in_docx:
                print('  ✅ 修复4 PASS: 续展申请书包含全部3个注册号')
            else:
                print('  ❌ 修复4 FAIL: 续展申请书缺少注册号')
            all_checks.append(regs_in_docx)

        # Check renewal confirm
        confirm_names = [n for n in zf.namelist() if '续展确认书' in n and n.endswith('.docx')]
        if confirm_names:
            with zf.open(confirm_names[0]) as f:
                ren_confirm = Document(f)
            ren_confirm_text = '\n'.join([p.text for p in ren_confirm.paragraphs])
            names_in_confirm = '商标名称' in ren_confirm_text and '商标A' in ren_confirm_text and '商标C' in ren_confirm_text
            regs_in_confirm = '注册号' in ren_confirm_text and '11111111' in ren_confirm_text and '33333333' in ren_confirm_text
            if names_in_confirm and regs_in_confirm:
                print('  ✅ 修复4 PASS: 续展确认书包含多商标名称和注册号')
            else:
                print('  ❌ 修复4 FAIL: 续展确认书格式不正确')
            all_checks.append(names_in_confirm and regs_in_confirm)
        else:
            print('  ⚠ 修复4 SKIP: 未找到续展确认书')
            all_checks.append(None)

# Cleanup
client.delete(f'/trademark/api/case/{renewal_id}')

# ── Summary ──
print()
print('=' * 60)
print('SUMMARY')
print('=' * 60)
passed = sum(1 for c in all_checks if c is True)
failed = sum(1 for c in all_checks if c is False)
skipped = sum(1 for c in all_checks if c is None)
print(f'  ✅ Passed: {passed}  ❌ Failed: {failed}  ⚠ Skipped: {skipped}')
if failed > 0:
    print('\n  ❌ 有失败项，请排查！')
    sys.exit(1)
else:
    print('\n  🎉 全部检查通过！')
