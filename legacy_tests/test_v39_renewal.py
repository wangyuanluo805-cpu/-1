"""v3.9 续展一号一书验证"""
import sys, os, json, io, zipfile
sys.path.insert(0, '/opt/trademark-web')
os.chdir('/opt/trademark-web')

from app import app
client = app.test_client()
client.post('/trademark/login', json={'username': 'beyondream', 'password': 'beyondream'})

all_ok = True

# ═══════════════════════════════════════════
# TEST 1: 单一注册号 + 单类别 → 1 份申请书
# ═══════════════════════════════════════════
print('=' * 60)
print('TEST 1: 单一注册号 + 单类别 — 1 份申请书')
print('=' * 60)

data1 = {
    'case_name': 'TEST-V39-SINGLE', 'case_no': 'TEST-V39-SINGLE',
    'case_type': 'renewal', 'applicant_name': '测试公司',
    'applicant_address': '吉林省长春市朝阳区测试路100号',
    'applicant_type': '法人组织', 'credit_code': '91220100TEST001',
    'contact_person': '测试人', 'contact_phone': '13800000000',
    'contact_address': '吉林省长春市朝阳区测试路100号',
    'contact_zip': '130000', 'zip_code': '130000', 'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司', 'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'registrations': [{'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'}],
    'is_shared': 0, 'registration_no': '11111111', 'trademark_name': '商标A'
}
resp = client.post('/trademark/api/case', json=data1)
c1 = resp.get_json()['id']
resp = client.get(f'/trademark/api/renewal/{c1}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))
app_files = [n for n in z.namelist() if '申请书' in n]
if len(app_files) == 1 and app_files[0].endswith('续展申请书.docx'):
    print(f'  ✅ 1 份申请书: {app_files[0]}')
else:
    print(f'  ❌ 期望 1 份申请书，实际: {app_files}')
    all_ok = False
client.delete(f'/trademark/api/case/{c1}')

# ═══════════════════════════════════════════
# TEST 2: 多注册号 → 每号一份申请书
# ═══════════════════════════════════════════
print()
print('=' * 60)
print('TEST 2: 两个不同注册号 — 2 份独立申请书')
print('=' * 60)

data2 = {
    'case_name': 'TEST-V39-MULTI', 'case_no': 'TEST-V39-MULTI',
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
        {'registration_no': '22222222', 'trademark_name': '商标B', 'category': '30,35'},
    ],
    'is_shared': 0, 'registration_no': '11111111', 'trademark_name': '商标A'
}
resp = client.post('/trademark/api/case', json=data2)
c2 = resp.get_json()['id']
resp = client.get(f'/trademark/api/renewal/{c2}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))
app_files = sorted([n for n in z.namelist() if '申请书' in n])
print(f'  申请书文件: {app_files}')
if len(app_files) == 2:
    print(f'  ✅ 2 份申请书')
else:
    print(f'  ❌ 期望 2 份，实际 {len(app_files)}')
    all_ok = False

if any('11111111' in f for f in app_files):
    print(f'  ✅ 注册号 11111111 有独立文件')
else:
    print(f'  ❌ 缺少 11111111')
    all_ok = False

if any('22222222' in f for f in app_files):
    print(f'  ✅ 注册号 22222222 有独立文件')
else:
    print(f'  ❌ 缺少 22222222')
    all_ok = False

# 验证每份申请书内容
from docx import Document
for f in app_files:
    with z.open(f) as ff:
        doc = Document(ff)
    text = '\n'.join([p.text for p in doc.paragraphs])
    if '11111111' in f:
        if '11111111' in text and '22222222' not in text:
            print(f'  ✅ {f} 仅含 11111111')
        else:
            print(f'  ❌ {f} 内容错误')
            all_ok = False
    if '22222222' in f:
        if '22222222' in text and '11111111' not in text:
            print(f'  ✅ {f} 仅含 22222222')
        else:
            print(f'  ❌ {f} 内容错误')
            all_ok = False

# 验证委托书和确认书仍存在
all_files = z.namelist()
if any('委托书' in f for f in all_files):
    print(f'  ✅ 委托书存在')
else:
    print(f'  ❌ 缺少委托书')
    all_ok = False
if any('确认书' in f for f in all_files):
    print(f'  ✅ 确认书存在')
else:
    print(f'  ❌ 缺少确认书')
    all_ok = False

client.delete(f'/trademark/api/case/{c2}')

# ═══════════════════════════════════════════
# TEST 3: 转让不受影响
# ═══════════════════════════════════════════
print()
print('=' * 60)
print('TEST 3: 转让多注册号 — 仍合并为 1 份')
print('=' * 60)

data3 = {
    'case_name': 'TEST-V39-TRANSFER', 'case_no': 'TEST-V39-TRANSFER',
    'case_type': 'transfer', 'applicant_name': '受让公司',
    'applicant_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村',
    'applicant_type': '法人组织', 'credit_code': '91230204MA19G04U50',
    'contact_person': '张静', 'contact_phone': '13803628863',
    'contact_address': '黑龙江省齐齐哈尔市铁锋区扎龙镇向阳村',
    'contact_zip': '161000', 'zip_code': '161000', 'email': 'test@test.com',
    'agent_org': '吉林省智享卓凡知识产权服务有限公司', 'agent_name': '元哥',
    'fill_date': '2026-07-14',
    'form_extra': json.dumps({
        'transferor_name': '出让公司', 'transferor_address': '原地址',
        'transferor_credit_code': '91230200684878008J',
        'transferor_applicant_type': '法人组织',
        'transferor_zip': '161000', 'transferee_zip': '161000',
    }),
    'registrations': [
        {'registration_no': '11111111', 'trademark_name': '商标A', 'category': '29'},
        {'registration_no': '22222222', 'trademark_name': '商标B', 'category': '30'},
    ],
    'goods': ['2901-肉'], 'is_shared': 0, 'trademark_name': '向阳村'
}
resp = client.post('/trademark/api/case', json=data3)
c3 = resp.get_json()['id']
resp = client.get(f'/trademark/api/transfer/{c3}/generate')
z = zipfile.ZipFile(io.BytesIO(resp.data))
app_files = [n for n in z.namelist() if '转让申请书' in n and n.endswith('.docx')]
if len(app_files) == 1:
    with z.open(app_files[0]) as ff:
        doc = Document(ff)
    text = '\n'.join([p.text for p in doc.paragraphs])
    if '11111111' in text and '22222222' in text:
        print(f'  ✅ 转让 1 份申请书含两个注册号')
    else:
        print(f'  ❌ 转让申请书未含两个注册号')
        all_ok = False
else:
    print(f'  ❌ 转让申请书数量: {len(app_files)}')
    all_ok = False
client.delete(f'/trademark/api/case/{c3}')

# ═══════════════════════════════════════════
print()
print('=' * 60)
print('SUMMARY')
print('=' * 60)
if all_ok:
    print('  🎉 v3.9 全部检查通过！')
else:
    print('  ❌ 有失败项')
    sys.exit(1)
