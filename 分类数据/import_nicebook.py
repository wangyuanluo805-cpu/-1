"""
权大师 NCL 分类数据 → goods_database_new.xlsx 转换脚本
数据源: https://qds.quandashi.com/uom/getNiceBookFile
"""
import json
import re
import os
import openpyxl

# ─── 1. 读取数据 ─────────────────────────────────
JSON_PATH = os.path.join(os.environ.get('TEMP', '/tmp'), 'nicebook.json')
with open(JSON_PATH, 'r', encoding='utf-8') as f:
    raw = json.load(f)
data = json.loads(raw['data'])  # data 是嵌套 JSON 字符串

print(f'总类别数: {len(data)}')

# ─── 2. 解析 normGoods HTML ──────────────────────
def parse_norm_goods(html_text):
    """从 HTML 中提取商品编码和名称。格式：名称编码，如 氨010061"""
    if not html_text:
        return []
    # 移除 HTML 标签和注
    text = re.sub(r'<[^>]+>', ' ', html_text)
    text = text.replace('&nbsp;', ' ')
    # 匹配：中文名称+6位数字编码
    pattern = re.compile(r'([一-鿿、，,（）()Ⅰ-ⅫⅫⅪ·\-—/a-zA-Z0-9＋＋\s]+?)(\d{6})')
    results = []
    for m in pattern.finditer(text):
        name = m.group(1).strip().strip('，,').lstrip('，,、 ')
        code = m.group(2)
        if name and len(name) >= 1:
            results.append((name, code))
    return results

# ─── 3. 构建商品列表 ────────────────────────────
all_goods = []
stats = {}

for cat in data:
    cat_num = int(cat['num'])
    groups = cat.get('groups', [])
    cat_count = 0

    for g in groups:
        group_num = g.get('num', '')
        norm_html = g.get('normGoods', '')
        items = parse_norm_goods(norm_html)
        for name, code in items:
            all_goods.append({
                'category': cat_num,
                'similar_group': group_num,
                'code': code,
                'name': name
            })
            cat_count += 1
    stats[cat_num] = cat_count

total = sum(stats.values())
print(f'总商品条目: {total}')
print(f'每类统计:')
for c in sorted(stats.keys()):
    print(f'  第{c:02d}类: {stats[c]}条', end='')
    if c % 5 == 0:
        print()
print()

# ─── 4. 写入 Excel ──────────────────────────────
OUTPUT = r'C:\Users\罗抱抱\Desktop\claude-code\商标上报工具\分类数据\goods_database_new.xlsx'
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '商品数据库'

# 表头
ws.cell(row=1, column=1, value='类别')
ws.cell(row=1, column=2, value='类似群')
ws.cell(row=1, column=3, value='编码')
ws.cell(row=1, column=4, value='名称')

# 设置表头样式
for col in range(1, 5):
    ws.cell(row=1, column=col).font = openpyxl.styles.Font(bold=True)

for i, g in enumerate(all_goods, 2):
    ws.cell(row=i, column=1, value=g['category'])
    ws.cell(row=i, column=2, value=g['similar_group'])
    ws.cell(row=i, column=3, value=g['code'])
    ws.cell(row=i, column=4, value=g['name'])

wb.save(OUTPUT)
print(f'\n已保存: {OUTPUT}')
print(f'共 {len(all_goods)} 条商品')

# 对比旧数据
print(f'\n对比旧数据 (11,073条):')
print(f'  新增: {len(all_goods) - 11073} 条 ({(len(all_goods)/11073 - 1)*100:.1f}%)')
