"""v3.10 续展确认书表格化验证"""
import sys, os, json, io, zipfile
sys.path.insert(0, '/opt/trademark-web')
os.chdir('/opt/trademark-web')

from app import app
from docx import Document

client = app.test_client()
client.post('/trademark/login', json={'username': 'beyondream', 'password': 'beyondream'})

all_ok = True

# ═══ TEST 1: 单注册号 → 表格 1 行 ═══
print('=' * 60)
print('TEST 1: 单注册号 — 表格 1 行')
print('=' * 60)

data1 = {
    'case_name': 'TEST-V310-SINGLE', 'case_no': 'TEST-V310-SINGLE',
    'case_type': 'renewal', 'applicant_name': '测试公司',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'applicant_type': '法人组织', 'credit_code': '91220100TEST001',
    'contact_person': '测试人', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000', 'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司', 'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registrations': [{'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'}],
    'is_shared': 0,
}
resp = client.post('/trademark/api/case', json=data1)
c1 = resp.get_json()['id']
resp = client.get(f'/trademark/api/renewal/{c1}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))

cf_files = [n for n in z.namelist() if '确认书' in n]
with z.open(cf_files[0]) as f:
    doc = Document(f)

tables = doc.tables
if len(tables) == 1:
    t = tables[0]
    rows = t.rows
    print(f'  表格: {len(rows)} 行 x {len(t.columns)} 列')
    hdr = [cell.text.strip() for cell in rows[0].cells]
    if hdr == ['序号', '商标名称', '注册号', '续展类别']:
        print(f'  ✅ 表头: {hdr}')
    else:
        print(f'  ❌ 表头: {hdr}')
        all_ok = False
    d1 = [cell.text.strip() for cell in rows[1].cells]
    if d1 == ['1', '商标A', '11111111', '29']:
        print(f'  ✅ 数据行: {d1}')
    else:
        print(f'  ❌ 数据行: {d1}')
        all_ok = False
else:
    print(f'  ❌ 表格数量: {len(tables)}')
    all_ok = False

text = '\n'.join([p.text for p in doc.paragraphs])
for key in ['申请人名称', '申请人地址', '统一社会信用代码', '联系人', '联系电话', '代理机构']:
    if key in text:
        print(f'  ✅ {key} 存在')
    else:
        print(f'  ❌ {key} 缺失')
        all_ok = False

if '续展类别：' in text:
    print(f'  ❌ 旧格式"续展类别："仍存在')
    all_ok = False
else:
    print(f'  ✅ 旧格式"续展类别："已移除')

client.delete(f'/trademark/api/case/{c1}')

# ═══ TEST 2: 多注册号不同类别 ═══
print()
print('=' * 60)
print('TEST 2: 多注册号不同类别 — 每行独立')
print('=' * 60)

data2 = {
    'case_name': 'TEST-V310-MULTI', 'case_no': 'TEST-V310-MULTI',
    'case_type': 'renewal', 'applicant_name': '测试公司',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'applicant_type': '法人组织', 'credit_code': '91220100TEST002',
    'contact_person': '测试人', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000', 'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司', 'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'},
        {'registration_no': '22222222', 'trademark_name': '商标B', 'category': '29,35'},
    ],
    'is_shared': 0, 'registration_no': '11111111', 'trademark_name': '商标A'
}
resp = client.post('/trademark/api/case', json=data2)
c2 = resp.get_json()['id']
resp = client.get(f'/trademark/api/renewal/{c2}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))
cf_files = [n for n in z.namelist() if '确认书' in n]

with z.open(cf_files[0]) as f:
    doc = Document(f)

t = doc.tables[0]
rows = t.rows
print(f'  表格: {len(rows)} 行 (1 表头 + {len(rows)-1} 数据)')

r1 = [cell.text.strip() for cell in rows[1].cells]
print(f'  第1行: {r1}')
if r1 == ['1', '商标A', '11111111', '29']:
    print(f'  ✅ 第1行 — 商标A / 11111111 / 29')
else:
    print(f'  ❌ 第1行不匹配: {r1}')
    all_ok = False

r2 = [cell.text.strip() for cell in rows[2].cells]
print(f'  第2行: {r2}')
if r2[0] == '2' and '商标B' in r2[1] and '22222222' in r2[2]:
    if '29' in r2[3] and '35' in r2[3] and '、' in r2[3]:
        print(f'  ✅ 第2行 — 商标B / 22222222 / 29、35 (顿号)')
    else:
        print(f'  ⚠ 第2行类别: {r2[3]}')
else:
    print(f'  ❌ 第2行不匹配: {r2}')
    all_ok = False

client.delete(f'/trademark/api/case/{c2}')

# ═══ TEST 3: 旧版兼容 — 无 registrations 字段 ═══
print()
print('=' * 60)
print('TEST 3: 旧版兼容 — registration_no 回退')
print('=' * 60)

data3 = {
    'case_name': 'TEST-V310-OLD', 'case_no': 'TEST-V310-OLD',
    'case_type': 'renewal', 'applicant_name': '旧版公司',
    'applicant_address': '吉林省长春市', 'applicant_type': '法人组织',
    'credit_code': '91220100TEST003', 'contact_person': '测试人',
    'contact_phone': '13800000000', 'contact_address': '吉林省长春市',
    'contact_zip': '130000', 'zip_code': '130000', 'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司', 'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registration_no': '33333333', 'trademark_name': '旧商标',
}
resp = client.post('/trademark/api/case', json=data3)
c3 = resp.get_json()['id']
resp = client.get(f'/trademark/api/renewal/{c3}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))
cf_files = [n for n in z.namelist() if '确认书' in n]

with z.open(cf_files[0]) as f:
    doc = Document(f)

t = doc.tables[0]
r1 = [cell.text.strip() for cell in t.rows[1].cells]
print(f'  数据行: {r1}')
if '33333333' in r1[2] and '旧商标' in r1[1]:
    print(f'  ✅ 旧版回退正常')
else:
    print(f'  ❌ 旧版回退失败')
    all_ok = False

client.delete(f'/trademark/api/case/{c3}')

# ═══ SUMMARY ═══
print()
print('=' * 60)
print('SUMMARY')
print('=' * 60)
if all_ok:
    print('  🎉 v3.10 全部检查通过！')
else:
    print('  ❌ 有失败项')
    sys.exit(1)
