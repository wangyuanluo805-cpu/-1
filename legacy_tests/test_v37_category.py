"""v3.7 验证：类别从案件下沉到商标级别"""
import sys, os, json
sys.path.insert(0, '/opt/trademark-web')
os.chdir('/opt/trademark-web')

from app import app
client = app.test_client()
client.post('/trademark/login', json={'username': 'beyondream', 'password': 'beyondream'})

print('=' * 60)
print('TEST: 续展多商标 — 每行独立类别')
print('=' * 60)

renewal_data = {
    'case_name': 'TEST-V37-RENEWAL',
    'case_no': 'TEST-V37-RENEWAL',
    'case_type': 'renewal',
    'applicant_name': '测试续展公司',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'contact_person': '测试人', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥',
    'credit_code': '91220100TEST000001',
    'fill_date': '2026-07-14',
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'},
        {'registration_no': '22222222', 'trademark_name': '商标B', 'category': '30,35'},
        {'registration_no': '33333333', 'trademark_name': '商标C', 'category': '29'},
    ],
    'is_shared': 0,
    'registration_no': '11111111', 'trademark_name': '商标A'
}

resp = client.post('/trademark/api/case', json=renewal_data)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL creating: {result}')
    sys.exit(1)
case_id = result['id']
print(f'Case created: id={case_id}')

# Check: registrations have category
resp = client.get(f'/trademark/api/case/{case_id}')
case = resp.get_json()
regs = case.get('registrations', [])
print(f'Registrations:')
for r in regs:
    print(f'  {r["registration_no"]} {r["trademark_name"]} → category=[{r.get("category","")}]')

# Check: category per row
reg1_cat = regs[0].get('category', '')
reg2_cat = regs[1].get('category', '')
reg3_cat = regs[2].get('category', '')

all_ok = True
if reg1_cat != '29':
    print(f'  ❌ row 1 category expected "29", got "{reg1_cat}"')
    all_ok = False
else:
    print(f'  ✅ row 1 category = "29"')

if reg2_cat != '30,35':
    print(f'  ❌ row 2 category expected "30,35", got "{reg2_cat}"')
    all_ok = False
else:
    print(f'  ✅ row 2 category = "30,35"')

if reg3_cat != '29':
    print(f'  ❌ row 3 category expected "29", got "{reg3_cat}"')
    all_ok = False
else:
    print(f'  ✅ row 3 category = "29"')

# Check: aggregated categories
cats = case.get('categories', [])
print(f'Aggregated categories: {cats}')
if set(cats) == {29, 30, 35}:
    print(f'  ✅ categories correctly aggregated: 29,30,35')
else:
    print(f'  ❌ expected [29,30,35], got {cats}')
    all_ok = False

# Check: DOCX generation
print()
print('=' * 60)
print('TEST: 续展 DOCX 生成 — 类别正确')
print('=' * 60)

import io, zipfile
from docx import Document

resp = client.get(f'/trademark/api/renewal/{case_id}/generate')
if resp.status_code != 200:
    print(f'  ❌ generate returned {resp.status_code}')
    all_ok = False
else:
    zip_data = io.BytesIO(resp.data)
    with zipfile.ZipFile(zip_data) as zf:
        # Check renewal application for categories
        app_names = [n for n in zf.namelist() if '续展申请书' in n and n.endswith('.docx')]
        if app_names:
            with zf.open(app_names[0]) as f:
                ren_app = Document(f)
            app_text = '\n'.join([p.text for p in ren_app.paragraphs])
            if '29,30,35' in app_text or '29，30，35' in app_text:
                print(f'  ✅ 续展申请书类别: 29,30,35')
            else:
                # Find what's there
                for p in ren_app.paragraphs:
                    if '类别' in p.text or '29' in p.text or '30' in p.text:
                        print(f'  DEBUG: [{p.text[:100]}]')
                print(f'  ❌ 续展申请书未找到聚合类别')
                all_ok = False

        # Check confirm
        confirm_names = [n for n in zf.namelist() if '续展确认书' in n and n.endswith('.docx')]
        if confirm_names:
            with zf.open(confirm_names[0]) as f:
                ren_confirm = Document(f)
            confirm_text = '\n'.join([p.text for p in ren_confirm.paragraphs])
            if '29' in confirm_text and ('30' in confirm_text):
                print(f'  ✅ 续展确认书包含类别信息')
            else:
                print(f'  ❌ 续展确认书缺少类别')

# Cleanup
client.delete(f'/trademark/api/case/{case_id}')

# Also test transfer
print()
print('=' * 60)
print('TEST: 转让多商标 — 每行独立类别')
print('=' * 60)

transfer_data = {
    'case_name': 'TEST-V37-TRANSFER',
    'case_no': 'TEST-V37-TRANSFER',
    'case_type': 'transfer',
    'applicant_name': '黑龙江红油坊食品有限公司',
    'applicant_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'contact_person': '张静', 'contact_phone': '13803628863',
    'contact_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村村东果园路北',
    'contact_zip': '161000', 'zip_code': '161000',
    'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司',
    'agent_name': '元哥', 'applicant_type': '企业',
    'credit_code': '91230204MA19G04U50',
    'fill_date': '2026-07-14',
    'form_extra': json.dumps({
        'transferor_name': '齐齐哈尔市龙翰粮油经贸有限公司',
        'transferor_address': '黑龙江省齐齐哈尔市龙沙区一厂群英小区2号楼00单元01层08号',
        'transferor_credit_code': '91230200684878008J',
        'transferor_applicant_type': '企业',
        'transferor_zip': '161005', 'transferee_zip': '161000',
    }),
    'registrations': [
        {'registration_no': '17570121', 'trademark_name': '向阳村', 'category': '29'},
        {'registration_no': '22222222', 'trademark_name': '商标B', 'category': '30'},
    ],
    'goods': ['2901-肉'], 'is_shared': 0, 'trademark_name': '向阳村'
}

resp = client.post('/trademark/api/case', json=transfer_data)
result = resp.get_json()
if not result.get('ok'):
    print(f'FAIL: {result}')
    sys.exit(1)
t_id = result['id']
print(f'Transfer case created: id={t_id}')

resp = client.get(f'/trademark/api/case/{t_id}')
case = resp.get_json()
regs = case.get('registrations', [])
for r in regs:
    print(f'  {r["registration_no"]} {r["trademark_name"]} → category=[{r.get("category","")}]')

reg1_cat = regs[0].get('category', '')
reg2_cat = regs[1].get('category', '')
if reg1_cat == '29' and reg2_cat == '30':
    print('  ✅ 转让每行类别正确')
else:
    print(f'  ❌ 转让类别: {reg1_cat}, {reg2_cat}')
    all_ok = False

client.delete(f'/trademark/api/case/{t_id}')

print()
print('=' * 60)
print('SUMMARY')
print('=' * 60)
if all_ok:
    print('  🎉 全部检查通过！')
else:
    print('  ❌ 有失败项')
    sys.exit(1)
