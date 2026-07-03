# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation

# Load new database
wb_db = openpyxl.load_workbook('/opt/trademark-web/分类数据/goods_database_new.xlsx', data_only=True)
ws_db = wb_db['商品数据库']
db_data = []
for row in ws_db.iter_rows(min_row=2, values_only=True):
    if row[0] is not None:
        db_data.append((int(row[0]), str(row[1]), str(row[2]), str(row[3])))
wb_db.close()

db_data.sort(key=lambda x: (x[0], x[1], x[2]))
print('Database: {} items sorted'.format(len(db_data)))

wb = openpyxl.load_workbook('/root/trademark-tool/商标注册自动化工具.xlsx')

# Styles
header_font = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
normal_font = Font(name='微软雅黑', size=10)
title_font = Font(name='微软雅黑', bold=True, size=14, color='2F5496')
subtitle_font = Font(name='微软雅黑', bold=True, size=11, color='2F5496')
warning_font = Font(name='微软雅黑', bold=True, size=12, color='FF0000')
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
light_fill = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
warn_fill = PatternFill(start_color='FFCCCC', end_color='FFCCCC', fill_type='solid')
center_align = Alignment(horizontal='center', vertical='center')
left_align = Alignment(horizontal='left', vertical='center')
wrap_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

# Print-friendly styles for Sheet 3 (black & white, clean for client stamping)
print_title_font = Font(name='微软雅黑', bold=True, size=16)
print_subtitle_font = Font(name='微软雅黑', bold=True, size=12)
print_bold_font = Font(name='微软雅黑', bold=True, size=11)
print_normal_font = Font(name='微软雅黑', size=11)
print_small_font = Font(name='微软雅黑', size=9, color='666666')
print_header_font = Font(name='微软雅黑', bold=True, size=10)
print_agent_font = Font(name='微软雅黑', bold=True, size=14)
print_header_fill = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
specimen_border = Border(
    left=Side(style='medium'), right=Side(style='medium'),
    top=Side(style='medium'), bottom=Side(style='medium')
)
bottom_border = Border(bottom=Side(style='thin'))

SHEET1 = '1-申请人信息'
SHEET2 = '2-商品选择'
SHEET3 = '3-确认书预览'
SHEET4 = '4-商标局导入表'

# ========== Sheet 1: Update fields ==========
ws1 = wb[SHEET1]
for mr in list(ws1.merged_cells.ranges):
    ws1.unmerge_cells(str(mr))
for row in ws1.iter_rows(min_row=3, max_row=ws1.max_row, max_col=ws1.max_column):
    for cell in row:
        try:
            cell.value = None
        except AttributeError:
            pass

ws1['A1'] = 'Step 1: 填写申请人及商标基本信息'
ws1['A1'].font = title_font
ws1.merge_cells('A1:F1')
ws1['A2'] = '商标注册自动化工具'
ws1['A2'].font = Font(name='微软雅黑', bold=True, size=16, color='2F5496')
ws1['A2'].alignment = center_align
ws1.merge_cells('A2:F2')

fields_s1 = [
    (3, '案件编号', 'BY-IP', '自动生成，可手动修改'),
    (4, '申请人名称', None, '企业营业执照上的全称'),
    (5, '申请人地址', None, '营业执照注册地址'),
    (6, '商标名称', None, '申请注册的商标文字'),
    (7, '注册类别', None, '如：29（仅填数字）'),
    (8, '商标类型', '普通', '普通/集体/证明'),
    (9, '是否声音商标', '否', '是/否'),
    (10, '是否三维商标', '否', '是/否'),
    (11, '是否颜色组合', '否', '是/否'),
    (12, '商标说明', None, '商标由______构成（客户填写）'),
    (13, '申请人类型', '企业', '企业/自然人'),
    (14, '统一社会信用代码', None, '18位信用代码'),
    (15, '联系人', None, None),
    (16, '联系电话', None, None),
    (17, '填写日期', None, '如：2026年05月27日'),
]
for row_num, label, default, hint in fields_s1:
    cell_a = ws1.cell(row=row_num, column=1, value=label)
    cell_a.font = subtitle_font
    cell_a.alignment = left_align
    cell_a.border = thin_border
    cell_a.fill = light_fill
    ws1.merge_cells('B{}:D{}'.format(row_num, row_num))
    cell_b = ws1.cell(row=row_num, column=2)
    cell_b.font = normal_font
    cell_b.alignment = left_align
    cell_b.border = thin_border
    if default:
        cell_b.value = default
    if hint:
        cell_e = ws1.cell(row=row_num, column=5, value=hint)
        cell_e.font = Font(name='微软雅黑', size=9, color='888888')
        cell_e.border = thin_border

# Data validations
dv_type = DataValidation(type='list', formula1='"普通,集体,证明"', allow_blank=True)
ws1.add_data_validation(dv_type)
dv_type.add('B8')
for r in [9, 10, 11]:
    dv_yn = DataValidation(type='list', formula1='"是,否"', allow_blank=True)
    ws1.add_data_validation(dv_yn)
    dv_yn.add('B{}'.format(r))
dv_app = DataValidation(type='list', formula1='"企业,自然人"', allow_blank=True)
ws1.add_data_validation(dv_app)
dv_app.add('B13')

ws1.column_dimensions['A'].width = 20
ws1.column_dimensions['B'].width = 30
ws1.column_dimensions['C'].width = 15
ws1.column_dimensions['D'].width = 13
ws1.column_dimensions['E'].width = 35
ws1.column_dimensions['F'].width = 15
ws1.freeze_panes = 'A3'

# Row heights
ws1.row_dimensions[1].height = 46
ws1.row_dimensions[2].height = 27
for r in range(3, 18):
    ws1.row_dimensions[r].height = 15.4
ws1.row_dimensions[18].height = 16

# Business license image placeholder area (rows 18-31)
ws1['A18'] = '营业执照扫描件：'
ws1['A18'].font = subtitle_font
ws1.merge_cells('A18:F18')
ws1.merge_cells('A19:F31')
ws1['A19'] = '（请在此处粘贴营业执照扫描件）'
ws1['A19'].font = Font(name='微软雅黑', size=11, color='999999')
ws1['A19'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws1['A19'].border = specimen_border
for r in range(19, 32):
    for c in range(1, 7):
        ws1.cell(row=r, column=c).border = specimen_border
for r in range(19, 32):
    ws1.row_dimensions[r].height = 14

print('Sheet 1: updated')

# ========== Sheet 2 ==========
ws2 = wb[SHEET2]
# Unmerge all cells first
for mr in list(ws2.merged_cells.ranges):
    ws2.unmerge_cells(str(mr))
for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row, max_col=ws2.max_column):
    for cell in row:
        try:
            cell.value = None
        except AttributeError:
            pass

ws2['A1'] = 'Step 2: 搜索并勾选要注册的商品/服务项目'
ws2['A1'].font = title_font
ws2.merge_cells('A1:G1')

ws2['A2'] = '已选择商品数量：'
ws2['A2'].font = subtitle_font
ws2['B2'] = '=COUNTA(A5:A20000)'
ws2['B2'].font = Font(name='微软雅黑', bold=True, size=16, color='2F5496')
ws2['C2'] = '(商标注册：前10个商品含在官费内，超出部分每个加收费用)'
ws2['C2'].font = Font(name='微软雅黑', size=9, color='888888')
ws2['D2'] = '=IF(B2>10,"WARNING: 已超过10个商品！超出部分将产生额外费用","")'
ws2['D2'].font = warning_font
ws2.merge_cells('D2:G2')

ws2.conditional_formatting.add('B2', CellIsRule(operator='greaterThan', formula=['10'], font=warning_font, fill=warn_fill))

headers = ['选择', '序号', '类别', '类似群', '商品编码', '商品名称', '选中排序']
for col, h in enumerate(headers, 1):
    cell = ws2.cell(row=4, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center_align
    cell.border = thin_border

data_start = 5
for i, item in enumerate(db_data):
    row = data_start + i
    cls, group, code, name = item

    ws2.cell(row=row, column=2, value=i + 1)
    ws2.cell(row=row, column=3, value=cls)
    ws2.cell(row=row, column=4, value=group)
    ws2.cell(row=row, column=5, value=code)
    ws2.cell(row=row, column=6, value=name)
    ws2.cell(row=row, column=7).value = '=IF(A{0}<>"",COUNTA(A$5:A{0}),"")'.format(row)

    for col in range(1, 8):
        c = ws2.cell(row=row, column=col)
        c.font = normal_font
        c.border = thin_border
        c.alignment = left_align if col in [4, 6] else center_align

for i in range(0, len(db_data), 2):
    row = data_start + i
    for col in range(1, 8):
        ws2.cell(row=row, column=col).fill = light_fill

ws2.column_dimensions['A'].width = 6
ws2.column_dimensions['B'].width = 10
ws2.column_dimensions['C'].width = 8
ws2.column_dimensions['D'].width = 18
ws2.column_dimensions['E'].width = 10
ws2.column_dimensions['F'].width = 55
ws2.column_dimensions['G'].width = 8

ws2.freeze_panes = 'A5'
last_data_row = data_start + len(db_data) - 1
ws2.auto_filter.ref = 'A4:G{}'.format(last_data_row)

dv = DataValidation(type='list', formula1='"√"', allow_blank=True)
ws2.add_data_validation(dv)
dv.add('A{}:A{}'.format(data_start, last_data_row))

print('Sheet 2: {} rows'.format(len(db_data)))

# ========== Sheet 3: Confirmation (compact single-page layout) ==========
ws3 = wb[SHEET3]
for mr in list(ws3.merged_cells.ranges):
    ws3.unmerge_cells(str(mr))
for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row, max_col=ws3.max_column):
    for cell in row:
        try:
            cell.value = None
        except AttributeError:
            pass

ws3.column_dimensions['A'].width = 16.2
ws3.column_dimensions['B'].width = 18
ws3.column_dimensions['C'].width = 13
ws3.column_dimensions['D'].width = 58
ws3.column_dimensions['E'].width = 24
ws3.column_dimensions['F'].width = 13

# Row 1: Title
ws3['A1'] = '商标注册确认书'
ws3['A1'].font = print_title_font
ws3['A1'].alignment = center_align
ws3.merge_cells('A1:F1')

# Row 2: 编号
ws3['A2'] = '编号：'
ws3['A2'].font = print_bold_font
ws3['B2'] = "=IF('{}'!B3=\"\",\"[ ]\",'{}'!B3)".format(SHEET1, SHEET1)
ws3['B2'].font = print_normal_font
ws3.merge_cells('B2:D2')

# Row 3: 申请人名称
ws3['A3'] = '申请人名称：'
ws3['A3'].font = print_bold_font
ws3['B3'] = "=IF('{}'!B4=\"\",\"[ ]\",'{}'!B4)".format(SHEET1, SHEET1)
ws3['B3'].font = print_normal_font
ws3.merge_cells('B3:F3')

# Row 4: 申请人地址
ws3['A4'] = '申请人地址：'
ws3['A4'].font = print_bold_font
ws3['B4'] = "=IF('{}'!B5=\"\",\"[ ]\",'{}'!B5)".format(SHEET1, SHEET1)
ws3['B4'].font = print_normal_font
ws3.merge_cells('B4:F4')

# Row 5: "以下是您需注册的第X类商标（名称）XXX"
ws3['A5'] = '以下是您需注册的第'
ws3['A5'].font = print_normal_font
ws3['A5'].alignment = Alignment(horizontal='right', vertical='center')
ws3['B5'] = "=IF('{}'!B7=\"\",\"[ ]\",'{}'!B7)".format(SHEET1, SHEET1)
ws3['B5'].font = print_bold_font
ws3['B5'].alignment = center_align
ws3['C5'] = '类商标（名称）'
ws3['C5'].font = print_normal_font
ws3['D5'] = "=IF('{}'!B6=\"\",\"[ ]\",'{}'!B6)".format(SHEET1, SHEET1)
ws3['D5'].font = Font(name='微软雅黑', bold=True, size=12, underline='single')
ws3['D5'].alignment = center_align
ws3.merge_cells('D5:F5')

# Row 6: Section header
ws3['A6'] = '所选择使用商品列表及商标图样：'
ws3['A6'].font = print_bold_font
ws3.merge_cells('A6:F6')

# Row 7: Table headers (A-D) + Specimen header (E-F)
goods_headers = ['序号', '类似群', '商品编码', '商品名称']
for col, h in enumerate(goods_headers, 1):
    cell = ws3.cell(row=7, column=col, value=h)
    cell.font = print_header_font
    cell.fill = print_header_fill
    cell.alignment = center_align
    cell.border = thin_border

ws3['E7'] = '商标样稿'
ws3['E7'].font = print_header_font
ws3['E7'].fill = print_header_fill
ws3['E7'].alignment = center_align
ws3.merge_cells('E7:F7')
ws3['E7'].border = thin_border
ws3['F7'].border = thin_border

# Rows 8-19: Goods data (12 rows) + specimen area
goods_table_end = 19
for i in range(goods_table_end - 7):
    row = 8 + i
    ws3.cell(row=row, column=1).value = "=IF(ROW()-7<=MAX('{0}'!G:G),ROW()-7,\"\")".format(SHEET2)
    ws3.cell(row=row, column=2).value = "=IF(A{0}=\"\",\"\",INDEX('{1}'!D:D,MATCH(A{0},'{1}'!G:G,0)))".format(row, SHEET2)
    ws3.cell(row=row, column=3).value = "=IF(A{0}=\"\",\"\",INDEX('{1}'!E:E,MATCH(A{0},'{1}'!G:G,0)))".format(row, SHEET2)
    ws3.cell(row=row, column=4).value = "=IF(A{0}=\"\",\"\",INDEX('{1}'!F:F,MATCH(A{0},'{1}'!G:G,0)))".format(row, SHEET2)
    for col in range(1, 5):
        ws3.cell(row=row, column=col).font = print_normal_font
        ws3.cell(row=row, column=col).border = thin_border
        ws3.cell(row=row, column=col).alignment = left_align if col == 4 else center_align

# Specimen area: merged E8:F19
ws3.merge_cells('E8:F{}'.format(goods_table_end))
ws3['E8'] = '（请在此处粘贴商标图样）'
ws3['E8'].font = Font(name='微软雅黑', size=10, color='999999')
ws3['E8'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws3['E8'].border = specimen_border
for r in range(8, goods_table_end + 1):
    for c in [5, 6]:
        ws3.cell(row=r, column=c).border = specimen_border

# Row 20: 商标说明
r_desc = goods_table_end + 1
ws3['A{}'.format(r_desc)] = '商标说明：'
ws3['A{}'.format(r_desc)].font = print_bold_font
ws3['B{}'.format(r_desc)] = "=IF('{}'!B12=\"\",\"[ ]\",'{}'!B12)".format(SHEET1, SHEET1)
ws3['B{}'.format(r_desc)].font = print_normal_font
ws3.merge_cells('B{}:F{}'.format(r_desc, r_desc))

# Row 21: Signature prompt
r_sig = r_desc + 1
ws3['A{}'.format(r_sig)] = '请商标申请人确认无修改意见后，请签章：'
ws3['A{}'.format(r_sig)].font = print_bold_font
ws3.merge_cells('A{}:F{}'.format(r_sig, r_sig))

# Row 22: Note
ws3['A{}'.format(r_sig + 1)] = '备注：以自然人名义申请的须本人签字；以企业名义申请的须加盖公章。'
ws3['A{}'.format(r_sig + 1)].font = print_small_font
ws3.merge_cells('A{}:F{}'.format(r_sig + 1, r_sig + 1))

# Row 23: Stamp + Date (A-C merged for chop ~4.5cm, D-F merged for date)
r_stamp = r_sig + 2
ws3.merge_cells('A{}:C{}'.format(r_stamp, r_stamp))
ws3['A{}'.format(r_stamp)] = '申请人签章：'
ws3['A{}'.format(r_stamp)].font = print_bold_font
ws3['A{}'.format(r_stamp)].alignment = Alignment(horizontal='left', vertical='top')
ws3.merge_cells('D{}:F{}'.format(r_stamp, r_stamp))
ws3['D{}'.format(r_stamp)] = '="日期："&IF(\'{}\'!B17="","[     ]",\'{}\'!B17)'.format(SHEET1, SHEET1)
ws3['D{}'.format(r_stamp)].font = print_bold_font
ws3['D{}'.format(r_stamp)].alignment = Alignment(horizontal='right', vertical='top')
ws3.row_dimensions[r_stamp].height = 115

# Row 24: Agent
r_agent = r_stamp + 1
ws3['A{}'.format(r_agent)] = '代理机构：吉林省博元天盛知识产权服务有限公司'
ws3['A{}'.format(r_agent)].font = print_agent_font
ws3['A{}'.format(r_agent)].alignment = center_align
ws3.merge_cells('A{}:F34'.format(r_agent, r_agent))

# Row heights — evenly distribute content across the page
ws3.row_dimensions[1].height = 30   # Title
for r in range(2, 7):
    ws3.row_dimensions[r].height = 22   # Info rows
ws3.row_dimensions[7].height = 20   # Table header
for r in range(8, goods_table_end + 1):
    ws3.row_dimensions[r].height = 18   # Goods data rows
ws3.row_dimensions[r_desc].height = 22   # 商标说明
ws3.row_dimensions[r_sig].height = 18    # 签章提示
ws3.row_dimensions[r_sig + 1].height = 16  # 备注
# r_stamp height set above (115pt)
ws3.row_dimensions[r_agent].height = 28  # 代理机构

# Print settings: fit to 1 page
ws3.page_setup.fitToWidth = 1
ws3.page_setup.fitToHeight = 1
ws3.page_setup.orientation = 'landscape'
ws3.page_margins.left = 0.5
ws3.page_margins.right = 0.5
ws3.page_margins.top = 0.5
ws3.page_margins.bottom = 0.5

print('Sheet 3: compact single-page layout')

max_items = 300

# ========== Sheet 4 ==========
ws4 = wb[SHEET4]
for mr in list(ws4.merged_cells.ranges):
    ws4.unmerge_cells(str(mr))
for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row, max_col=ws4.max_column):
    for cell in row:
        try:
            cell.value = None
        except AttributeError:
            pass

ws4['A1'] = '商标局商品导入表'
ws4['A1'].font = title_font
ws4['A2'] = '将此表复制 → 粘贴到新 Excel → 上传至商标局官网'
ws4['A2'].font = Font(name='微软雅黑', size=9, color='888888')
ws4.merge_cells('A2:D2')

table_h4 = ['序号', '商品类别', '类似群', '商品名称']
for col, h in enumerate(table_h4, 1):
    cell = ws4.cell(row=4, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center_align
    cell.border = thin_border

for i in range(max_items):
    row = 5 + i
    ws4.cell(row=row, column=1).value = "=IF(ROW()-4<=MAX('{0}'!G:G),ROW()-4,\"\")".format(SHEET2)
    ws4.cell(row=row, column=1).font = normal_font
    ws4.cell(row=row, column=1).border = thin_border
    ws4.cell(row=row, column=1).alignment = center_align

    for col_idx, (src_col, target_col) in enumerate([('C', 2), ('D', 3), ('F', 4)]):
        ws4.cell(row=row, column=target_col).value = "=IF(A{0}=\"\",\"\",INDEX('{1}'!{2}:{2},MATCH(A{0},'{1}'!G:G,0)))".format(row, SHEET2, src_col)
        ws4.cell(row=row, column=target_col).font = normal_font
        ws4.cell(row=row, column=target_col).border = thin_border
        ws4.cell(row=row, column=target_col).alignment = center_align

ws4.column_dimensions['A'].width = 8
ws4.column_dimensions['B'].width = 10
ws4.column_dimensions['C'].width = 12
ws4.column_dimensions['D'].width = 55

print('Sheet 4: {} dynamic rows'.format(max_items))

output_path = '/root/trademark-tool/trademark_tool_NEW.xlsx'
wb.save(output_path)
print('Saved: ' + output_path)
wb.close()
print('DONE')
