# -*- coding: utf-8 -*-
"""
convert_ncl.py — NCL官方分类文件 → 商品数据库 转换脚本

用法：python3 convert_ncl.py <NCL官方文件.xlsx> [输出文件名]

示例：
  python3 convert_ncl.py NCL12-2025_官方.xlsx
  python3 convert_ncl.py NCL13-2026_官方.xlsx goods_database_NEW.xlsx

输入：WIPO 尼斯分类官方 Excel（12列标准格式）
输出：商品数据库 Excel（类别 / 类似群 / 商品编码 / 商品名称）
过滤：自动排除 CNIPA 标记为 ×（不认可）的商品
"""

import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HEADERS = ['类别', '类似群', '商品编码', '商品名称']
OUTPUT_SHEET = '商品数据库'


def ncl_to_db_code(cls_int, basic_no):
    """NCL BasicNo → DB商品编码：去掉前导0（类1-9的6位→5位）"""
    bs = str(basic_no).strip()
    if '.' in bs:
        bs = bs.split('.')[0]
    if len(bs) == 6 and bs[0] == '0':
        return bs[1:]
    return bs


def convert(input_path, output_path='goods_database_new.xlsx'):
    wb_ncl = openpyxl.load_workbook(input_path, data_only=True)
    ws_ncl = wb_ncl[wb_ncl.sheetnames[0]]

    items = []
    skipped = 0
    no_cnipa = 0

    for r in range(2, ws_ncl.max_row + 1):
        cls_raw = ws_ncl.cell(row=r, column=1).value       # A: Class
        basic_raw = ws_ncl.cell(row=r, column=2).value      # B: BasicNo.
        cnipa_raw = ws_ncl.cell(row=r, column=10).value     # J: CNIPA acceptability
        chinese_raw = ws_ncl.cell(row=r, column=11).value   # K: Chinese Translation
        sim_group_raw = ws_ncl.cell(row=r, column=12).value # L: CNIPA similar group

        if cls_raw is None or basic_raw is None:
            continue

        cnipa_flag = str(cnipa_raw).strip() if cnipa_raw else ''

        if cnipa_flag == '×':
            skipped += 1
            continue

        if cnipa_flag not in ('○', ''):
            continue

        if cnipa_flag == '':
            no_cnipa += 1

        try:
            cls_int = int(str(cls_raw).strip())
        except ValueError:
            continue

        code = ncl_to_db_code(cls_int, basic_raw)
        chinese = str(chinese_raw).strip() if chinese_raw else ''
        sim_group = str(sim_group_raw).strip() if sim_group_raw else ''

        items.append((cls_int, sim_group, code, chinese))

    wb_ncl.close()

    # 手工补充：大类兜底商品（NCL 中无对应 BasicNo，用于代理商选择时覆盖大类）
    supplements = [
        (1, '—', '10176', '工业用化学品'),
        (5, '—', '50453', '药品'),
        (5, '—', '50513', '人用膳食补充剂'),
        (9, '—', '90335', '眼镜制品'),
        (25, '—', '250183', '含有减肥物质的服装'),
        (25, '—', '250200', '由非同质化通证（NFT）认证的服装'),
        (25, '—', '250203', '智能服装'),
        (29, '—', '290267', '肉替代品'),
        (30, '—', '300299', '康普茶'),
        (36, '—', '360123', '不动产服务'),
        (37, '—', '370152', '家政服务（清洁服务）'),
        (42, '—', '420231', '技术咨询'),
    ]
    items.extend(supplements)

    items.sort(key=lambda x: (x[0], x[1], x[2]))

    # Write output
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = OUTPUT_SHEET

    header_font = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
    header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
    header_align = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for col, h in enumerate(HEADERS, 1):
        cell = ws_out.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    normal_font = Font(name='微软雅黑', size=10)

    for i, (cls_int, sim_group, code, chinese) in enumerate(items):
        row = i + 2
        ws_out.cell(row=row, column=1, value=cls_int).font = normal_font
        ws_out.cell(row=row, column=2, value=sim_group).font = normal_font
        ws_out.cell(row=row, column=3, value=code).font = normal_font
        ws_out.cell(row=row, column=4, value=chinese).font = normal_font

    ws_out.column_dimensions['A'].width = 8
    ws_out.column_dimensions['B'].width = 10
    ws_out.column_dimensions['C'].width = 12
    ws_out.column_dimensions['D'].width = 55
    ws_out.auto_filter.ref = 'A1:D{}'.format(len(items) + 1)

    wb_out.save(output_path)
    wb_out.close()

    print('转换完成：{} 条商品，跳过 {} 条（CNIPA=×）'.format(len(items), skipped))
    if no_cnipa:
        print('  其中 {} 条无 CNIPA 标记（已保留）'.format(no_cnipa))
    print('输出文件：{}'.format(output_path))


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('用法：python3 convert_ncl.py <NCL官方文件.xlsx> [输出文件名]')
        print('示例：python3 convert_ncl.py NCL12-2025_官方.xlsx')
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else 'goods_database_new.xlsx'
    convert(input_file, output_file)
