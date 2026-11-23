"""商标续展官方文件 DOCX 生成模块。

基于商标局2022版官方书式模板，用 python-docx 填入数据。
所有模板均为段落式结构（非表格），通过查找标签文本来定位填入位置。
"""

import io
import os
import re
from datetime import date
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn

TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), 'templates')

_TEMPLATES = {
    'renewal': 'renewal_template.docx',
    'change': 'change_template.docx',
    'transfer': 'transfer_template.docx',
    'poa': '商标代理委托书.docx',
    'transfer_consent': '同意转让证明模板.docx',
}


def _load_template(name):
    """加载模板文档，返回 Document 对象。缺失模板时抛出明确错误。"""
    filename = _TEMPLATES.get(name)
    if not filename:
        raise FileNotFoundError(f'未知模板: {name}')
    path = os.path.join(TEMPLATE_DIR, filename)
    if not os.path.exists(path):
        raise FileNotFoundError(f'模板文件不存在: {path}')
    return Document(path)


def _fill_paragraph_label(doc, label, value):
    """在文档段落中查找标签，将下划线空白替换为带下划线格式的实际值。

    模板中下划线字符（_______）提供视觉填空线。填入真实内容后，
    用 Word 字体下划线替代字符下划线，效果：文字下方有横线。
    匹配时忽略全角/半角空格差异。
    支持带短前缀的下划线（如 ①______、②______）。
    填入后自动设置悬挂缩进，确保内容换行时续行对齐。
    """
    if not value:
        return
    import re
    pure_label = re.sub(r'\s+', '', label)
    for p in doc.paragraphs:
        pure_text = re.sub(r'\s+', '', p.text)
        if pure_label in pure_text:
            for run in p.runs:
                text = run.text
                us_count = text.count('_')
                if us_count >= 5:
                    non_us = text.strip('_')
                    if len(non_us) <= 3:
                        run.text = str(value)
                        run.font.name = '宋体'
                        run.font.underline = True
                        run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                        run.font.size = Pt(12)
                        # 模板有制表位或已有首行缩进 → 保留原始对齐
                        if not p.paragraph_format.tab_stops and p.paragraph_format.first_line_indent is None:
                            _apply_hanging_indent(p, label)
                        return
            # 没有下划线占位符 → 在段落末尾追加新 run
            run = p.add_run(str(value))
            run.font.name = '宋体'
            run.font.underline = True
            run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)
            if not p.paragraph_format.tab_stops and p.paragraph_format.first_line_indent is None:
                _apply_hanging_indent(p, label)
            return


def _apply_hanging_indent(paragraph, label):
    """设置段落悬挂缩进，使换行续行与标签后内容首字对齐。"""
    from docx.shared import Cm
    # 粗略估算标签宽度：每个CJK字符约0.42cm(12pt宋体)
    label_chars = sum(1 for c in label if '一' <= c <= '鿿' or '　' <= c <= '〿' or '＀' <= c <= '￯')
    indent_cm = max(label_chars, 6) * 0.42
    paragraph.paragraph_format.left_indent = Cm(indent_cm)
    paragraph.paragraph_format.first_line_indent = Cm(-indent_cm)


def _fill_date(doc, year, month, day):
    """在委托书末尾的 年 月 日前填入当天日期。
    通过定位 P[47] 中 '年'/'月'/'日' run 的位置，在前面插入对应数字 run。
    """
    year_str, month_str, day_str = str(year), str(month).zfill(2), str(day).zfill(2)
    p = doc.paragraphs[47]
    runs = p.runs
    targets = {'年': year_str, '月': month_str, '日': day_str}
    inserted = 0
    for i, run in enumerate(list(runs)):
        char = run.text.strip()
        if char in targets:
            new_run = p._element.makeelement(qn('w:r'), {})
            rPr = p._element.makeelement(qn('w:rPr'), {})
            rFonts = p._element.makeelement(qn('w:rFonts'), {
                qn('w:ascii'): '宋体', qn('w:hAnsi'): '宋体',
                qn('w:eastAsia'): '宋体', qn('w:cs'): '宋体'
            })
            rPr.append(rFonts)
            sz = p._element.makeelement(qn('w:sz'), {qn('w:val'): '24'})
            rPr.append(sz)
            new_run.append(rPr)
            t = p._element.makeelement(qn('w:t'), {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'})
            t.text = targets[char]
            new_run.append(t)
            p._element.insert(p._element.index(run._element), new_run)
            inserted += 1
            if inserted == 3:
                break


def _check_checkbox(doc, label_keyword):
    """在文档中将指定业务标签前的 □ 替换为 ☑。

    用法: _check_checkbox(doc, '商标续展注册申请')
    查找包含 label_keyword 的段落，将其中的 □ 替换为 ☑。
    """
    for p in doc.paragraphs:
        clean = p.text.strip()
        for pfx in ['☑', '□']:
            if clean.startswith(pfx):
                clean = clean[len(pfx):]
        if clean.startswith(label_keyword) and '□' in p.text:
            for run in p.runs:
                if '□' in run.text:
                    run.text = run.text.replace('□', '☑', 1)
                    return


def _check_shared_trademark(doc, is_shared):
    """在续展/变更/转让申请书中标记是否共有商标。"""
    for p in doc.paragraphs:
        if '是否共有商标' in p.text and '□ 是' in p.text and '□ 否' in p.text:
            for run in p.runs:
                if is_shared:
                    if '□ 是' in run.text:
                        run.text = run.text.replace('□ 是', '☑ 是')
                else:
                    if '□ 否' in run.text:
                        run.text = run.text.replace('□ 否', '☑ 否')
            break


# ═══════════════════════════════════════════════════════════
# 续展申请书 (renewal_template.docx)
# ═══════════════════════════════════════════════════════════

def fill_renewal_application(monitor, supplement=None):
    """填充商标续展注册申请书。

    monitor 字段：registration_no, trademark_name, category(逗号分隔),
           applicant_name, applicant_address, credit_code, contact_person,
           contact_phone, contact_zip, email, agent_org, is_shared
    supplement: 续展+变更场景时为 {'new_name': ..., 'new_address': ...}
                 续展+转让场景时为 {'new_name': ..., 'new_address': ...}（受让人）
                 纯续展为 None
    """
    doc = _load_template('renewal')

    # 申请人名称 — 变更/转让后用新名称
    applicant = monitor.get('applicant_name', '')
    if supplement and supplement.get('new_name'):
        applicant = supplement['new_name']
    # 自然人：姓名后附加身份证号
    applicant_type = monitor.get('applicant_type', '')
    if '自然人' in applicant_type and monitor.get('id_number'):
        applicant = f'{applicant}（{monitor["id_number"]}）'
    _fill_paragraph_label(doc, '申请人名称(中文)：', applicant)
    _fill_paragraph_label(doc, '(英文)：', monitor.get('applicant_en_name', '') or (supplement.get('new_en_name', '') if supplement else ''))
    if '自然人' in applicant_type:
        _fill_paragraph_label(doc, '身份证号：', monitor.get('id_number', ''))
    else:
        _fill_paragraph_label(doc, '统一社会信用代码：', monitor.get('credit_code', ''))
    _fill_paragraph_label(doc, '申请人地址(中文)：', supplement.get('new_address', '') if supplement else monitor.get('applicant_address', ''))
    # 邮编紧跟在申请人地址之后，应对应申请人地址的邮编（zip_code），而非联系地址邮编（contact_zip）
    _fill_paragraph_label(doc, '邮政编码：', monitor.get('zip_code', '') or monitor.get('contact_zip', ''))
    _fill_paragraph_label(doc, '国内申请人联系地址：', monitor.get('contact_address', ''))
    _fill_paragraph_label(doc, '国内申请人电子邮箱：', monitor.get('email', ''))
    _fill_paragraph_label(doc, '联系人：', monitor.get('contact_person', ''))
    _fill_paragraph_label(doc, '电话：', monitor.get('contact_phone', ''))
    _fill_paragraph_label(doc, '代理机构名称：', monitor.get('agent_org', ''))
    # 商标注册号（单注册号模式，由 generate_form_files 按注册号分组调用）
    _fill_paragraph_label(doc, '商标注册号：', monitor.get('registration_no', ''))

    # 是否共有商标
    _check_shared_trademark(doc, monitor.get('is_shared', 0))

    # 类别（当前注册号对应的类别，逗号分隔）
    _fill_paragraph_label(doc, '类别：', monitor.get('category', ''))

    # 第4页只残留第15条说明结尾，需第3页底部多容纳约两行：
    # 模板页脚距底1.75cm（空页脚也占位，正文底边被顶到约2.2cm），故下边距和页脚距离须同步调小
    for section in doc.sections:
        section.bottom_margin = Cm(0.8)
        section.footer_distance = Cm(0.3)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════
# 变更申请书 (change_template.docx)
# ═══════════════════════════════════════════════════════════

def fill_change_application(monitor, supplement):
    """填充变更商标申请人/注册人名称/地址申请书。

    supplement 字段：original_name, original_address, new_name, new_address
    """
    doc = _load_template('change')
    applicant_type = monitor.get('applicant_type', '') or '法人组织'

    # 首页：申请人信息填变更后的；自然人姓名后附加身份证号
    new_name = supplement.get('new_name', '')
    if '自然人' in applicant_type and monitor.get('id_number'):
        new_name = f'{new_name}（{monitor["id_number"]}）'
    _fill_paragraph_label(doc, '申请人名称(中文)：', new_name)
    _fill_paragraph_label(doc, '申请人地址(中文)：', supplement.get('new_address', ''))

    _fill_paragraph_label(doc, '商标申请号/注册号：', monitor.get('registration_no', ''))

    # 变更前信息
    _fill_paragraph_label(doc, '变更前名称(中文)：', supplement.get('original_name', ''))
    _fill_paragraph_label(doc, '变更前地址(中文)：', supplement.get('original_address', ''))

    # 统一代码/身份证号、联系人
    if '自然人' in applicant_type:
        _fill_paragraph_label(doc, '身份证号：', monitor.get('id_number', ''))
    else:
        _fill_paragraph_label(doc, '统一社会信用代码：', monitor.get('credit_code', ''))
    _fill_paragraph_label(doc, '联系人：', monitor.get('contact_person', ''))
    _fill_paragraph_label(doc, '电话：', monitor.get('contact_phone', ''))
    _fill_paragraph_label(doc, '代理机构名称：', monitor.get('agent_org', ''))

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════
# 转让申请书 (transfer_template.docx)
# ═══════════════════════════════════════════════════════════

def _append_to_last_run(paragraph, value):
    """将 value 追加到段落最后一个 run 的 text，不改字体/字号/间距。"""
    if not value or not paragraph.runs:
        return
    paragraph.runs[-1].text = paragraph.runs[-1].text + str(value)


def _fill_by_label(doc, label, value):
    """在文档中找到包含 label 的段落，将 value 追加到其最后一个 run。

    与 _fill_paragraph_label 不同：此函数只修改已有 run 的 text 内容，
    不创建新 run、不设置字体、不添加下划线。匹配时忽略全角/半角空格差异。
    """
    if not value:
        return
    import re
    pure_label = re.sub(r'\s+', '', label)
    for p in doc.paragraphs:
        pure_text = re.sub(r'\s+', '', p.text)
        if pure_label in pure_text:
            _append_to_last_run(p, value)
            return


def fill_transfer_application(monitor, supplement):
    """填充转让/移转申请/注册商标申请书。

    使用官方模板 transfer_template.docx，仅通过 str.replace() 和
    末位 run 文本追加的方式填入数据。不新建/删除段落或 run，不改字体/字号/间距。

    supplement 字段：original_name(转让人), original_address(转让人地址),
                    new_name(受让人), new_address(受让人地址), new_credit_code,
                    original_credit_code(转让人信用代码/个体营业执照代码),
                    original_id_number(转让人身份证号,自然人),
                    original_applicant_type(转让人类型)
    """
    doc = _load_template('transfer')

    # 转让人名称：自然人附加身份证号
    transferor_name = supplement.get('original_name', '')
    if supplement.get('original_applicant_type') == '自然人' and supplement.get('original_id_number'):
        transferor_name = f'{transferor_name}（{supplement["original_id_number"]}）'

    # ── 首页：基本信息 ──
    _fill_by_label(doc, '转让人名称(中文)：', transferor_name)
    _fill_by_label(doc, '转让人地址(中文)：', supplement.get('original_address', ''))
    _fill_by_label(doc, '受让人名称(中文)：', supplement.get('new_name', ''))
    _fill_by_label(doc, '受让人地址(中文)：', supplement.get('new_address', ''))

    # 转让人邮编：追加在地址行末尾（模板无转让人独立邮编槽位）
    transferor_zip = supplement.get('transferor_zip', '')
    if transferor_zip:
        for p in doc.paragraphs:
            if '转让人地址(中文)：' in p.text:
                _append_to_last_run(p, f'  邮政编码：{transferor_zip}')
                break

    # 信用代码：模板有两处"统一社会信用代码："，第一处=转让人，第二处=受让人
    if supplement.get('original_credit_code'):
        for p in doc.paragraphs:
            if '统一社会信用代码：' in p.text:
                _append_to_last_run(p, supplement['original_credit_code'])
                break
    if supplement.get('new_credit_code'):
        found_first = False
        for p in doc.paragraphs:
            if '统一社会信用代码：' in p.text:
                if not found_first:
                    found_first = True
                    continue
                _append_to_last_run(p, supplement['new_credit_code'])
                break

    # ── 受让人联系信息 ──
    _fill_by_label(doc, '邮政编码:', supplement.get('transferee_zip', monitor.get('contact_zip', '')))
    _fill_by_label(doc, '国内受让人联系地址：', monitor.get('contact_address', ''))
    _fill_by_label(doc, '邮政编码：', monitor.get('contact_zip', ''))
    _fill_by_label(doc, '国内受让人电子邮箱：', monitor.get('email', ''))
    _fill_by_label(doc, '联系人：', monitor.get('contact_person', ''))
    _fill_by_label(doc, '电话：', monitor.get('contact_phone', ''))

    # ── 代理机构 ──
    _fill_by_label(doc, '代理机构名称：', monitor.get('agent_org', ''))

    # ── 是否共有商标（□→☑） ──
    _check_shared_trademark(doc, monitor.get('is_shared', 0))

    # ── 多注册号填入自动编号槽位（首页②-⑤，附页⑥-⑩） ──
    registrations = monitor.get('registrations', [])
    if not registrations:
        reg_no = monitor.get('registration_no', '')
        if reg_no:
            registrations = [{'registration_no': reg_no}]

    if registrations:
        reg_count = len(registrations)

        # 首页 P24：注册号行，模板为"②           ③           ④           ⑤"
        # 在第一个圈号前插入 reg 1，然后逐个替换圈号为对应注册号
        for i, p in enumerate(doc.paragraphs):
            if '注册号' in p.text and '另填附页' in p.text and i + 1 < len(doc.paragraphs):
                next_p = doc.paragraphs[i + 1]
                if next_p.runs:
                    run = next_p.runs[0]
                    run.text = registrations[0].get('registration_no', '') + '    ' + run.text
                    circle_map = {'②': 1, '③': 2, '④': 3, '⑤': 4}
                    for circle_char, idx in circle_map.items():
                        if idx < reg_count:
                            run.text = run.text.replace(circle_char, registrations[idx].get('registration_no', ''))
                break

        # 附页 P37：⑥⑦⑧⑨⑩ 原位替换
        circle_map_extra = {'⑥': 5, '⑦': 6, '⑧': 7, '⑨': 8, '⑩': 9}
        for circle_char, idx in circle_map_extra.items():
            if idx < reg_count:
                for p in doc.paragraphs:
                    if circle_char in p.text:
                        for run in p.runs:
                            if circle_char in run.text:
                                run.text = run.text.replace(circle_char, registrations[idx].get('registration_no', ''))
                        break

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════
# 委托书 (商标代理委托书.docx) — 表格模板
# ═══════════════════════════════════════════════════════════
#
# 模板结构：29行×12列的表格，已合并单元格
#   行0-2:  标题行（委托人 / 是 / 现委托 / 代理）
#   行4-23: 勾选项（左栏20项 + 右栏20项）
#   行25:   委托人地址 / 委托人章戳（签字）
#   行26:   联  系  人
#   行27:   电      话
#   行28:   邮政 编 码 / 日期


def _table_set_cells(table, row, start_col, end_col, text):
    """设置表格中一行内连续列的文字（处理合并单元格）。"""
    for ci in range(start_col, end_col):
        cell = table.rows[row].cells[ci]
        _table_set_cell_text(cell, text)


def _table_set_cell_text(cell, text):
    """设置单个单元格的文字，保留原有字体格式。

    优先使用已有 runs 的段落（模板中的实际内容段落），
    避免在空白段落中新增文字导致多余换行。
    """
    # 找到最佳填充目标：优先选有 runs 的段落
    target_p = None
    for p in cell.paragraphs:
        if p.runs:
            target_p = p
            break
    if target_p is None:
        for p in cell.paragraphs:
            target_p = p
            break
    if target_p is None:
        return

    # 清除非目标段落
    for p in cell.paragraphs:
        if p is not target_p:
            for r in p.runs:
                r.text = ''

    # 填充目标段落
    if target_p.runs:
        target_p.runs[0].text = text
        for r in target_p.runs[1:]:
            r.text = ''
    elif text:
        run = target_p.add_run(text)
        run.font.name = '宋体'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def _table_fill_poa_header(table, name, agent, trademark, applicant_type='法人组织'):
    """填充委托书表格头部：委托人名称、代理机构、商标名称、类型。"""
    if name:
        _table_set_cells(table, 0, 1, 8, name)
    if applicant_type:
        # 模板写法: "是 中国 自然人/法人/其他组织，现委托..." → "是 [type]，现委托..."
        # 类型填入原"中国"的宽格(col10)，窄格(col11)清空——窄格1.67cm装不下4字会折行
        _table_set_cell_text(table.rows[0].cells[10], applicant_type)
        _table_set_cell_text(table.rows[0].cells[11], '')
        _table_set_cells(table, 1, 0, 3, '，现委托')   # 清除"法人/其他组织"保留"现委托"
    if agent:
        _table_set_cells(table, 1, 3, 6, agent)
    if trademark:
        _table_set_cells(table, 1, 9, 12, trademark)


def _table_checkbox_item(table, row, start_col, end_col, is_checked):
    """给指定位置的勾选项打勾(☑)或留空(□)。"""
    cell = table.rows[row].cells[start_col]
    text = cell.text.strip()
    # 去掉可能已有的前缀
    for prefix in ['☑', '□']:
        if text.startswith(prefix):
            text = text[len(prefix):]
    prefix = '☑' if is_checked else '□'
    for ci in range(start_col, end_col):
        _table_set_cell_text(table.rows[row].cells[ci], prefix + text)


def _table_apply_checkmarks(table, checked_keywords):
    """遍历所有勾选项，匹配 checked_keywords 中的关键词，打勾或留空。"""
    # 行4-23，每行左栏cols0-4 + 右栏cols5-11
    for ri in range(4, 24):
        for sc, ec, label in [(0, 5, 'left'), (5, 12, 'right')]:
            cell = table.rows[ri].cells[sc]
            item_text = cell.text.strip()
            if not item_text:
                continue
            # 去掉已有前缀做匹配
            clean = item_text
            for pfx in ['☑', '□']:
                if clean.startswith(pfx):
                    clean = clean[len(pfx):]
            is_checked = any(clean.startswith(kw) for kw in checked_keywords)
            _table_checkbox_item(table, ri, sc, ec, is_checked)


# 供前端表单使用的勾选项列表（按模板实际项目）
POA_CHECKBOX_ITEMS = [
    '商标注册申请', '商标异议申请', '商标异议答辩',
    '更正商标申请/注册事项申请',
    '变更商标申请人/注册人名义/地址 变更集体商标/证明商标管理规则/集体成员名单申请',
    '变更商标代理人/文件接收人申请', '删减商品/服务项目申请',
    '商标续展注册申请', '转让/转移申请/注册商标申请书',
    '商标使用许可备案', '变更许可人/被许可人名称备案',
    '商标使用许可提前终止备案', '商标专用权质权登记申请',
    '商标专用权质权登记事项变更申请', '商标专用权质权登记期限延期申请',
    '商标专用权质权登记证补发申请', '商标专用权质权登记注销申请',
    '商标注销申请', '撤销连续三年不使用注册商标申请',
    '撤销成为商品/服务通用名称注册商标申请',
    '撤销连续三年不使用注册商标提供证据',
    '撤销成为商品/服务通用名称注册商标答辩',
    '补发变更/转让/续展证明申请', '补发商标注册证申请',
    '出具商标注册证明申请', '出具优先权证明文件申请',
    '撤回商标注册申请', '撤回商标异议申请',
    '撤回变更商标申请人/注册人名义/地址 变更集体商标/证明商标管理规则/集体成员名单申请',
    '撤回变更商标代理人/文件接收人申请', '撤回删减商品/服务项目申请',
    '撤回商标续展注册申请', '撤回转让/移转申请/注册商标申请',
    '撤回商标使用许可备案', '撤回商标注销申请',
    '撤回撤销连续三年不使用注册商标申请',
    '撤回撤销成为商品/服务通用名称注册商标申请',
    '其他',
]


def fill_power_of_attorney(monitor, scenario='renewal', supplement=None):
    """填充商标代理委托书（监控面板用，表格模板）。

    scenario 决定勾选哪些业务：renewal / renewal_change / renewal_transfer
    """
    doc = _load_template('poa')
    table = doc.tables[0]

    principal = monitor.get('applicant_name', '')
    if supplement and supplement.get('new_name'):
        principal = supplement['new_name']
    applicant_type = monitor.get('applicant_type') or '法人组织'
    # 自然人：姓名后附加身份证号
    if '自然人' in applicant_type and monitor.get('id_number'):
        principal = f'{principal}（{monitor["id_number"]}）'
    agent = monitor.get('agent_org', '')
    # 多商标：商标名称用顿号连接
    regs = monitor.get('registrations', [])
    if regs:
        names = [r.get('trademark_name', '') for r in regs if r.get('trademark_name', '').strip()]
        trademark = '、'.join(names) if names else monitor.get('trademark_name', '')
    else:
        trademark = monitor.get('trademark_name', '')

    _table_fill_poa_header(table, principal, agent, trademark, applicant_type)
    _table_set_cells(table, 25, 2, 7, monitor.get('applicant_address', ''))
    if '自然人' in applicant_type:
        _table_set_cells(table, 25, 8, 12, '委托人（签字）')
    _table_set_cells(table, 26, 2, 7, monitor.get('contact_person', ''))
    _table_set_cells(table, 27, 2, 7, monitor.get('contact_phone', ''))
    # 委托书邮编对应委托人（申请人）地址，优先取申请人地址邮编 zip_code
    _table_set_cells(table, 28, 2, 7, monitor.get('zip_code', '') or monitor.get('contact_zip', ''))

    # 日期
    today = date.today()
    date_str = f'{today.year}年{today.month}月{today.day}日'
    _table_set_cells(table, 28, 7, 12, date_str)

    # 勾选
    keywords = []
    parts = scenario.split('_')
    if 'renewal' in parts:
        keywords.append('商标续展注册申请')
    if 'change' in parts:
        keywords.append('变更商标申请人/注册人名义/地址')
    if 'transfer' in parts:
        keywords.append('转让/转移申请/注册商标申请')
    _table_apply_checkmarks(table, keywords)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def fill_power_of_attorney_generic(applicant_name='', applicant_type='法人组织',
                                     agent_org='', trademark_name='',
                                     applicant_address='', contact_person='',
                                     contact_phone='', contact_zip='',
                                     checked_items=None):
    """通用委托书填充——自行选择委托事项（表格模板）。

    checked_items: 要打勾的事项关键词列表，如 ['商标续展注册申请', '商标注册申请']
    未传入或空列表则一个都不打勾。
    """
    doc = _load_template('poa')
    if checked_items is None:
        checked_items = []
    table = doc.tables[0]

    _table_fill_poa_header(table, applicant_name, agent_org, trademark_name, applicant_type)
    _table_set_cells(table, 25, 2, 7, applicant_address)
    _table_set_cells(table, 26, 2, 7, contact_person)
    _table_set_cells(table, 27, 2, 7, contact_phone)
    _table_set_cells(table, 28, 2, 7, contact_zip)

    today = date.today()
    date_str = f'{today.year}年{today.month}月{today.day}日'
    _table_set_cells(table, 28, 7, 12, date_str)

    _table_apply_checkmarks(table, checked_items)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════
# 案件转换（cases 表 → monitor 格式）
# ═══════════════════════════════════════════════════════════


# ═══════════════════════════════════════════════════════════
# 表单工作流（基于 cases 表，独立表单→生成文件）
# ═══════════════════════════════════════════════════════════

def _case_to_monitor(case):
    """将 cases 表字典映射为 docx_generator 期望的 monitor 格式。"""
    # 多注册号列表
    registrations = case.get('registrations', [])
    if not registrations:
        # 向后兼容：旧案件无 registrations 字段时从单字段构造
        reg_no = case.get('registration_no', '')
        tm_name = case.get('trademark_name', '')
        registrations = [{'registration_no': reg_no, 'trademark_name': tm_name}] if reg_no else []

    # 类别：优先从每行商标汇总（v3.7），fallback 到全局字段
    cats_set = set()
    for r in registrations:
        c = r.get('category', '').strip()
        if c:
            for part in c.replace('，', ',').replace('、', ',').split(','):
                part = part.strip()
                if part:
                    cats_set.add(part)
    if cats_set:
        cats = ','.join(sorted(cats_set, key=lambda x: int(x) if x.isdigit() else 999))
    else:
        cats = case.get('categories', '')
        if isinstance(cats, list):
            cats = ','.join(str(c) for c in cats)

    return {
        'registration_no': case.get('registration_no', ''),
        'trademark_name': case.get('trademark_name', ''),
        'registrations': registrations,
        'category': cats,
        'applicant_name': case.get('applicant_name', ''),
        'applicant_address': case.get('applicant_address', ''),
        'credit_code': case.get('credit_code', ''),
        'contact_person': case.get('contact_person', ''),
        'contact_phone': case.get('contact_phone', ''),
        'contact_address': case.get('contact_address', ''),
        'contact_zip': case.get('contact_zip', case.get('zip_code', '')),
        'zip_code': case.get('zip_code', ''),
        'email': case.get('email', ''),
        'agent_org': case.get('agent_org', ''),
        'is_shared': case.get('is_shared', 0),
        'trademark_image': case.get('trademark_image', ''),
        'applicant_type': case.get('applicant_type', ''),
        'id_number': case.get('id_number', ''),
        'original_address': case.get('original_address', ''),
    }


def _parse_form_extra(case):
    """解析 cases.form_extra JSON 字段，返回 dict。"""
    import json
    raw = case.get('form_extra', '')
    if not raw:
        return {}
    try:
        return json.loads(raw)
    except (json.JSONDecodeError, TypeError):
        return {}


def generate_form_files(case):
    """根据表单 case_type 生成全套 DOCX 文件（表单工作流用）。

    case: cases 表行字典，须含 case_type 字段。
    返回: [(文件名, BytesIO), ...]
    """
    case_type = case.get('case_type', 'renewal')
    monitor = _case_to_monitor(case)
    extra = _parse_form_extra(case)
    files = []

    if case_type == 'renewal':
        # 续展强制一号一书：按注册号分组，每个注册号独立生成申请书
        registrations = monitor.get('registrations', [])
        if not registrations:
            registrations = [{'registration_no': monitor.get('registration_no', ''),
                              'trademark_name': monitor.get('trademark_name', ''),
                              'category': monitor.get('category', '')}]

        # 按唯一注册号分组，汇总每个注册号的类别
        reg_groups = {}
        for r in registrations:
            rn = r.get('registration_no', '').strip()
            if not rn:
                continue
            if rn not in reg_groups:
                reg_groups[rn] = {'trademark_name': r.get('trademark_name', ''), 'cats': []}
            cats = r.get('category', '').strip()
            if cats:
                for c in cats.replace('，', ',').replace('、', ',').split(','):
                    c = c.strip()
                    if c and c not in reg_groups[rn]['cats']:
                        reg_groups[rn]['cats'].append(c)

        # 每个类别列表排序
        for rn in reg_groups:
            reg_groups[rn]['cats'].sort(key=lambda x: int(x) if x.isdigit() else 999)
            if not reg_groups[rn]['trademark_name']:
                reg_groups[rn]['trademark_name'] = monitor.get('trademark_name', '')

        for reg_no, info in reg_groups.items():
            reg_monitor = dict(monitor)
            reg_monitor['registration_no'] = reg_no
            reg_monitor['trademark_name'] = info['trademark_name']
            reg_monitor['category'] = ','.join(info['cats'])
            reg_monitor['registrations'] = [{
                'registration_no': reg_no,
                'trademark_name': info['trademark_name'],
                'category': reg_monitor['category']
            }]
            safe_tm_app = re.sub(r'[\/:*?"<>|]', '', info['trademark_name']).strip()
            fname = f'{reg_no}_{safe_tm_app}_续展申请书.docx'
            files.append((fname, fill_renewal_application(reg_monitor)))

            # 一件商标一份委托书（商标局按注册号逐件受理，委托书随每件申请单独提交）
            safe_tm = re.sub(r'[\\/:*?"<>|]', '', info['trademark_name']).strip()
            poa_fname = f'委托书_{safe_tm}_{reg_no}.docx' if safe_tm else f'委托书_{reg_no}.docx'
            files.append((poa_fname, fill_power_of_attorney(reg_monitor, 'renewal')))

        _first_reg = list(reg_groups.keys())[0] if reg_groups else (monitor.get('registration_no', '') or '未知')
        _first_tm = reg_groups[_first_reg]['trademark_name'] if _first_reg in reg_groups else monitor.get('trademark_name', '')
        _safe = re.sub(r'[\/:*?"<>|]', '', _first_tm).strip()
        _confirm_name = f'{_first_reg}_{_safe}_续展确认书.docx' if _safe else f'{_first_reg}_续展确认书.docx'
        files.append((_confirm_name, _gen_renewal_confirm_docx(case)))

    elif case_type == 'change':
        supplement = {
            'original_name': extra.get('original_name', ''),
            'original_address': extra.get('original_address', ''),
            'new_name': case.get('applicant_name', ''),
            'new_address': case.get('applicant_address', ''),
        }
        files.append(('变更申请书.docx', fill_change_application(monitor, supplement)))
        files.append(('委托书.docx', fill_power_of_attorney(monitor, 'renewal_change', supplement)))
        files.append(('变更确认书.docx', _gen_change_confirm_docx(case, extra)))

    elif case_type == 'transfer':
        transferor = {
            'original_name': extra.get('transferor_name', ''),
            'original_address': extra.get('transferor_address', ''),
            'original_credit_code': extra.get('transferor_credit_code', ''),
            'original_id_number': extra.get('transferor_id_number', ''),
            'original_applicant_type': extra.get('transferor_applicant_type', ''),
            'transferor_zip': extra.get('transferor_zip', ''),
            'transferee_zip': extra.get('transferee_zip', case.get('zip_code', '')),
            'new_name': case.get('applicant_name', ''),
            'new_address': case.get('applicant_address', ''),
            'new_credit_code': case.get('credit_code', ''),
        }
        files.append(('转让申请书.docx', fill_transfer_application(monitor, transferor)))
        # 双委托书：转让人 + 受让人
        poa_pair = _fill_transfer_poa_pair(case, extra)
        files.append(('转让人委托书.docx', poa_pair[0]))
        files.append(('受让人委托书.docx', poa_pair[1]))
        files.append(('转让确认书.docx', _gen_transfer_confirm_docx(case, extra)))
        files.append(('同意转让证明.docx', fill_transfer_consent_proof(case, extra)))

    else:
        raise ValueError(f'未知 case_type: {case_type}，支持：renewal / change / transfer')

    _list_reg = (case.get('registrations', [{}])[0].get('registration_no', '') if case.get('registrations') else '') or case.get('registration_no', '') or '未知'
    _list_tm = (case.get('registrations', [{}])[0].get('trademark_name', '') if case.get('registrations') else '') or case.get('trademark_name', '')
    _safe_l = re.sub(r'[\/:*?"<>|]', '', _list_tm).strip()
    _list_name = f'{_list_reg}_{_safe_l}_材料清单.docx' if _safe_l else f'{_list_reg}_材料清单.docx'
    files.append((_list_name, fill_material_checklist(case_type, case)))
    return files


# ═══════════════════════════════════════════════════════════
# 报送材料清单（对照商标局申报程序，每个 ZIP 附一页）
# ═══════════════════════════════════════════════════════════

# 每类业务：(材料名称, 状态, 说明)。状态：'done'=本包已含 / 'todo'=需申请人提供
_CHECKLIST = {
    'renewal': {
        'title': '商标续展 · 报送材料清单',
        'items': [
            ('商标续展注册申请书', 'done', '每个注册号一份，内容机打，不得手写'),
            ('商标代理委托书', 'done', '每个注册号一份，法人组织盖章 / 自然人签字'),
            ('续展确认书', 'done', '内部确认用，请客户签章后留存，无需报送商标局'),
            ('主体资格证明文件复印件', 'todo', '企业：营业执照副本复印件加盖公章；自然人：身份证复印件并签字'),
        ],
        'notes': [
            '正常续展期：商标有效期届满前 12 个月内办理；宽展期：届满后 6 个月内，需加缴延迟费。',
        ],
    },
    'change': {
        'title': '商标变更 · 报送材料清单',
        'items': [
            ('变更申请书', 'done', '内容机打，不得手写'),
            ('商标代理委托书', 'done', '法人组织盖章 / 自然人签字'),
            ('变更确认书', 'done', '内部确认用，请客户签章后留存，无需报送商标局'),
            ('主体资格证明文件复印件', 'todo', '企业：营业执照副本复印件加盖公章；自然人：身份证复印件并签字'),
            ('变更证明文件', 'todo', '变更名义须附登记机关出具的变更证明（市场监管部门核准变更登记文件）；仅变更地址无需提供'),
        ],
        'notes': [
            '注册人名义、地址发生变化的，应及时办理变更，否则可能影响续展、转让等后续业务。',
        ],
    },
    'transfer': {
        'title': '商标转让 · 报送材料清单',
        'items': [
            ('转让/移转申请书', 'done', '转让人、受让人共同签署（盖章/签字）'),
            ('转让人商标代理委托书', 'done', '转让人盖章 / 签字'),
            ('受让人商标代理委托书', 'done', '受让人盖章 / 签字'),
            ('同意转让证明', 'done', '转让人出具'),
            ('转让确认书', 'done', '内部确认用，请客户签章后留存，无需报送商标局'),
            ('转让人主体资格证明文件复印件', 'todo', '营业执照副本复印件盖章 / 身份证复印件签字'),
            ('受让人主体资格证明文件复印件', 'todo', '营业执照副本复印件盖章；受让人为自然人的另附个体工商户营业执照等经营资格证明'),
        ],
        'notes': [
            '一并转让原则：转让人在相同或类似商品上注册的相同或近似商标，应当一并转让，否则商标局将不予核准。',
        ],
    },
    'new': {
        'title': '商标注册申请 · 报送材料清单',
        'items': [
            ('商标注册申请信息（导入表）', 'done', '商标局网上服务系统导入用'),
            ('商标代理委托书', 'done', '法人组织盖章 / 自然人签字'),
            ('商标注册确认书', 'done', '内部确认用，请客户签章后留存，无需报送商标局'),
            ('主体资格证明文件复印件', 'todo', '企业：营业执照副本复印件加盖公章；自然人：身份证复印件+个体工商户营业执照复印件'),
            ('商标图样', 'done', '已按商标局要求处理（JPG、≥400px、≤200KB）'),
        ],
        'notes': [

        ],
    },
}


def fill_material_checklist(case_type, case):
    """生成《报送材料清单》DOCX（A4 单页）。"""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    conf = _CHECKLIST.get(case_type, _CHECKLIST['renewal'])
    items = list(conf['items'])
    if case_type == 'new' and not case.get('trademark_image'):
        items = [(n, 'todo' if n == '商标图样' else s, d if n != '商标图样' else 'JPG/PNG，≥400px，≤200KB，需申请人提供')
                 for n, s, d in items]
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    for attr in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
        setattr(section, attr, Cm(2))

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(conf['title'])
    run.font.name = '黑体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(18)
    run.bold = True

    doc.add_paragraph('')
    info = doc.add_paragraph()
    info.add_run(f'案件编号：{case.get("case_no", "")}    申请人：{case.get("applicant_name", "")}')

    table = doc.add_table(rows=1 + len(items), cols=4, style='Table Grid')
    headers = ['序号', '材料名称', '状态', '说明']
    for ci, h in enumerate(headers):
        cell = table.rows[0].cells[ci]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.name = '宋体'
        r.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 根据申请人类型调整主体资格描述
    applicant_type = case.get('applicant_type', '') or '法人组织'
    adjusted_items = []
    for name, state, desc in items:
        if '主体资格' in name:
            if '自然人' in applicant_type:
                desc = '自然人：身份证复印件并签字；另附个体工商户营业执照复印件'
            else:
                desc = '企业：营业执照副本复印件加盖公章'
        adjusted_items.append((name, state, desc))

    for ri, (name, state, desc) in enumerate(adjusted_items):
        vals = [str(ri + 1), name,
                '☑ 本包已含' if state == 'done' else '□ 需申请人提供', desc]
        for ci, v in enumerate(vals):
            cell = table.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            if ci in (0, 2):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(v)
            r.font.name = '宋体'
            r.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            r.font.size = Pt(10.5)

    doc.add_paragraph('')
    tip_title = doc.add_paragraph()
    tr = tip_title.add_run('温馨提示')
    tr.bold = True
    for note in conf['notes']:
        p = doc.add_paragraph(style='List Bullet')
        r = p.add_run(note)
        r.font.size = Pt(10.5)

    foot = doc.add_paragraph()
    foot.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    foot.add_run(case.get('agent_org', '') or '')

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════
# 确认书生成（A4 单页，格式对标新申请确认书）
# ═══════════════════════════════════════════════════════════

def _make_confirm_base(case, title, category=None):
    """创建确认书基础框架（A4，宋体12pt，标题黑体18pt居中）。"""
    from docx import Document
    from docx.shared import Cm, Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run(title)
    run.font.name = '黑体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(18)
    run.bold = True

    # 编号行
    case_no = case.get('case_no', '')
    cat_suffix = f'-{category}' if category else ''
    num_p = doc.add_paragraph()
    num_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    num_p.add_run(f'编号：{case_no}{cat_suffix}').font.size = Pt(10)

    return doc


def _add_confirm_footer(doc, case):
    """确认书尾部：重要提示 + 签章线 + 代理机构 + 日期。"""
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    # ── 重要提示（填充页面、实用信息）──
    doc.add_paragraph('')
    tips_title = doc.add_paragraph()
    tips_title.paragraph_format.space_before = Pt(12)
    run = tips_title.add_run('重要提示')
    run.font.name = '黑体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    run.font.size = Pt(12)
    run.bold = True

    tips = [
        '1. 请仔细核对商标名称、注册号、类别与商标注册证原件是否一致。',
        '2. 如有信息错误，请在签章前联系代理机构修改，签章后视为确认无误。',
        '3. 续展官费以商标局实际收取为准，宽展期内另需加缴延迟费。',
        '4. 本确认书为内部确认文件，无需报送商标局，请客户自留一份。',
    ]
    for tip in tips:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_after = Pt(2)
        r = tp.add_run(tip)
        r.font.name = '宋体'
        r.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        r.font.size = Pt(10.5)

    # ── 签章区（加间距推到底部）──
    doc.add_paragraph('')
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.add_run('请申请人确认无修改意见后，请签章：')
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.add_run('________________________')

    doc.add_paragraph('')
    note = doc.add_paragraph()
    note.add_run('注：个人请签名，公司请签章。').font.size = Pt(10)

    agent = doc.add_paragraph()
    agent.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    org = case.get('agent_org', '吉林省博元天盛知识产权服务有限公司')
    agent.add_run(org or '吉林省博元天盛知识产权服务有限公司')

    fd = case.get('fill_date', '')
    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if fd:
        try:
            y, m, d = fd[:4], int(fd[5:7]), int(fd[8:10])
            date_p.add_run(f'{y}年{m:02d}月{d:02d}日')
        except (ValueError, IndexError):
            today = date.today()
            date_p.add_run(f'{today.year}年{today.month:02d}月{today.day:02d}日')
    else:
        today = date.today()
        date_p.add_run(f'{today.year}年{today.month:02d}月{today.day:02d}日')

    # 统一字体
    for p in doc.paragraphs:
        for run in p.runs:
            if not run.font.name or run.font.name == 'Calibri':
                run.font.name = '宋体'
                run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def _gen_renewal_confirm_docx(case):
    """续展确认书 — 商标清单表格化，每行一个注册号独立展示。"""
    from docx.shared import Pt, Cm
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = _make_confirm_base(case, '商标续展确认书')
    doc.add_paragraph('')

    registrations = case.get('registrations', [])
    if not registrations:
        reg_no = case.get('registration_no', '')
        tm_name = case.get('trademark_name', '')
        registrations = [{'registration_no': reg_no, 'trademark_name': tm_name, 'category': ''}] if reg_no else []

    # 小标题
    subtitle = doc.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(4)
    run = subtitle.add_run('续展商标清单')
    run.font.name = '宋体'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    run.bold = True

    # 表格：序号 / 商标名称 / 注册号 / 续展类别
    headers = ['序号', '商标名称', '注册号', '续展类别']
    table = doc.add_table(rows=1 + len(registrations), cols=4, style='Table Grid')
    table.autofit = True

    # 表头
    for ci, h in enumerate(headers):
        cell = table.rows[0].cells[ci]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        run.font.name = '宋体'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(12)
        run.bold = True

    # 数据行
    for ri, r in enumerate(registrations):
        cats = (r.get('category', '') or '').strip()
        cats = cats.replace(',', '、').replace('，', '、')
        row_data = [
            str(ri + 1),
            r.get('trademark_name', '') or '',
            r.get('registration_no', '') or '',
            cats,
        ]
        for ci, val in enumerate(row_data):
            cell = table.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(val)
            run.font.name = '宋体'
            run.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)

    doc.add_paragraph('')
    doc.add_paragraph(f'申请人名称：{case.get("applicant_name", "")}')
    doc.add_paragraph(f'申请人地址：{case.get("applicant_address", "")}')
    at = case.get('applicant_type', '') or '法人组织'
    if '自然人' in at:
        doc.add_paragraph(f'身份证号：{case.get("id_number", "")}')
    else:
        doc.add_paragraph(f'统一社会信用代码：{case.get("credit_code", "")}')
    doc.add_paragraph(f'联系人：{case.get("contact_person", "")}')
    doc.add_paragraph(f'联系电话：{case.get("contact_phone", "")}')
    doc.add_paragraph(f'代理机构：{case.get("agent_org", "")}')
    if case.get('registration_date'):
        doc.add_paragraph(f'原注册日期：{case["registration_date"]}')
    return _add_confirm_footer(doc, case)


def _gen_change_confirm_docx(case, extra=None):
    """变更确认书。"""
    if extra is None:
        extra = _parse_form_extra(case)
    doc = _make_confirm_base(case, '商标变更确认书')
    doc.add_paragraph('')
    doc.add_paragraph(f'商标注册号：{case.get("registration_no", "")}')
    doc.add_paragraph('')
    doc.add_paragraph(f'【变更前】')
    doc.add_paragraph(f'  名称：{extra.get("original_name", "")}')
    doc.add_paragraph(f'  地址：{extra.get("original_address", "")}')
    doc.add_paragraph('')
    doc.add_paragraph(f'【变更后】')
    doc.add_paragraph(f'  名称：{case.get("applicant_name", "")}')
    doc.add_paragraph(f'  地址：{case.get("applicant_address", "")}')
    doc.add_paragraph('')
    at = case.get('applicant_type', '') or '法人组织'
    if '自然人' in at:
        doc.add_paragraph(f'身份证号：{case.get("id_number", "")}')
    else:
        doc.add_paragraph(f'统一社会信用代码：{case.get("credit_code", "")}')
    doc.add_paragraph(f'联系人：{case.get("contact_person", "")}')
    doc.add_paragraph(f'联系电话：{case.get("contact_phone", "")}')
    doc.add_paragraph(f'代理机构：{case.get("agent_org", "")}')
    return _add_confirm_footer(doc, case)


def _gen_transfer_confirm_docx(case, extra=None):
    """转让确认书。"""
    if extra is None:
        extra = _parse_form_extra(case)
    doc = _make_confirm_base(case, '商标转让确认书')
    doc.add_paragraph('')
    # 多注册号展示
    registrations = case.get('registrations', [])
    if not registrations:
        reg_no = case.get('registration_no', '')
        tm_name = case.get('trademark_name', '')
        registrations = [{'registration_no': reg_no, 'trademark_name': tm_name}] if reg_no else []
    if registrations:
        names = '、'.join([reg.get('trademark_name', '') for reg in registrations if reg.get('trademark_name', '').strip()])
        regs = '、'.join([reg.get('registration_no', '') for reg in registrations if reg.get('registration_no', '').strip()])
        if names:
            doc.add_paragraph(f'商标名称：{names}')
        if regs:
            doc.add_paragraph(f'注册号：{regs}')
    else:
        doc.add_paragraph(f'商标注册号：{case.get("registration_no", "")}')
        doc.add_paragraph(f'商标名称：{case.get("trademark_name", "")}')
    doc.add_paragraph('')
    doc.add_paragraph(f'【转让人（出让方）】')
    doc.add_paragraph(f'  名称：{extra.get("transferor_name", "")}')
    doc.add_paragraph(f'  地址：{extra.get("transferor_address", "")}')
    doc.add_paragraph(f'  统一社会信用代码：{extra.get("transferor_credit_code", "")}')
    doc.add_paragraph('')
    doc.add_paragraph(f'【受让人（受让方）】')
    doc.add_paragraph(f'  名称：{case.get("applicant_name", "")}')
    doc.add_paragraph(f'  地址：{case.get("applicant_address", "")}')
    doc.add_paragraph(f'  统一社会信用代码：{case.get("credit_code", "")}')
    doc.add_paragraph('')
    doc.add_paragraph(f'联系人：{case.get("contact_person", "")}')
    doc.add_paragraph(f'联系电话：{case.get("contact_phone", "")}')
    doc.add_paragraph(f'代理机构：{case.get("agent_org", "")}')
    return _add_confirm_footer(doc, case)


# ═══════════════════════════════════════════════════════════
# 转让双委托书
# ═══════════════════════════════════════════════════════════

def _fill_transfer_poa_pair(case, extra=None):
    """生成转让场景的双份委托书：转让人委托书 + 受让人委托书。

    返回: [BytesIO(转让人委托书), BytesIO(受让人委托书)]
    """
    if extra is None:
        extra = _parse_form_extra(case)

    monitor_base = _case_to_monitor(case)

    # 多注册号时委托书商标名称简写
    registrations = monitor_base.get('registrations', [])
    if len(registrations) > 1:
        first_name = registrations[0].get('trademark_name', '') if registrations else ''
        monitor_base['trademark_name'] = f'{first_name}等{len(registrations)}件商标' if first_name else f'等{len(registrations)}件商标'

    # 转让人委托书
    transferor_monitor = dict(monitor_base)
    transferor_monitor['applicant_name'] = extra.get('transferor_name', '')
    transferor_monitor['applicant_address'] = extra.get('transferor_address', '')
    transferor_monitor['credit_code'] = extra.get('transferor_credit_code', '')
    transferor_monitor['id_number'] = extra.get('transferor_id_number', '')
    transferor_monitor['contact_person'] = extra.get('transferor_contact', case.get('contact_person', ''))
    transferor_monitor['contact_phone'] = extra.get('transferor_phone', case.get('contact_phone', ''))
    transferor_monitor['applicant_type'] = extra.get('transferor_applicant_type', '法人组织')
    # 转让人委托书邮编应填转让人地址对应邮编，而非受让人邮编
    transferor_monitor['zip_code'] = extra.get('transferor_zip', '')

    # 受让人委托书
    transferee_monitor = dict(monitor_base)
    transferee_monitor['applicant_name'] = case.get('applicant_name', '')
    transferee_monitor['applicant_address'] = case.get('applicant_address', '')
    transferee_monitor['credit_code'] = case.get('credit_code', '')
    transferee_monitor['id_number'] = case.get('id_number', '')
    transferee_monitor['applicant_type'] = case.get('applicant_type', '法人组织')

    poa_transferor = fill_power_of_attorney(transferor_monitor, 'transfer',
        {'new_name': extra.get('transferor_name', '')})
    poa_transferee = fill_power_of_attorney(transferee_monitor, 'transfer',
        {'new_name': case.get('applicant_name', '')})

    return [poa_transferor, poa_transferee]


# ═══════════════════════════════════════════════════════════
# 同意转让证明 (同意转让证明模板.docx)
# ═══════════════════════════════════════════════════════════

def _set_para_text(paragraph, text, font_name=None):
    """设置段落的纯文本内容，清空原有 runs 后写入新 run，保留字体格式。"""
    from docx.oxml.ns import qn
    first_run = paragraph.runs[0] if paragraph.runs else None
    for run in paragraph.runs:
        run.text = ''
    if not text:
        return
    new_run = paragraph.add_run(text)
    if font_name:
        new_run.font.name = font_name
        new_run.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    elif first_run and first_run.font.name:
        new_run.font.name = first_run.font.name
        new_run.element.rPr.rFonts.set(qn('w:eastAsia'), first_run.font.name)
    if first_run and first_run.font.size:
        new_run.font.size = first_run.font.size


def fill_transfer_consent_proof(case, extra=None):
    """填充同意转让证明（官方模板，仅替换内容不修改格式）。

    所有填充均在模板原有 run 上原位修改 text，不动字体/字号/间距。
    """
    if extra is None:
        extra = _parse_form_extra(case)

    doc = _load_template('transfer_consent')

    transferor_name = extra.get('transferor_name', '')
    if extra.get('transferor_applicant_type') == '自然人' and extra.get('transferor_id_number'):
        transferor_name = f'{transferor_name}（{extra["transferor_id_number"]}）'
    transferee_name = case.get('applicant_name', '')

    registrations = case.get('registrations', [])
    if not registrations:
        reg_no = case.get('registration_no', '')
        tm_name = case.get('trademark_name', '')
        registrations = [{'registration_no': reg_no, 'trademark_name': tm_name}] if reg_no else []

    # P[2]: 转让人 — 原位替换名字部分，不动字体（模板"1"为序号占位，替换时删除）
    if transferor_name:
        for run in doc.paragraphs[2].runs:
            if '转让人：1' in run.text:
                run.text = f'转让人：{transferor_name}'
                break

    # P[3-4]: 转让人第2、3位 — 清空
    for pi in [3, 4]:
        for run in doc.paragraphs[pi].runs:
            run.text = ''

    # P[5]: 受让人 — 原位替换名字部分（模板"1"为序号占位，替换时删除）
    if transferee_name:
        for run in doc.paragraphs[5].runs:
            if '受让人：1' in run.text:
                run.text = f'受让人：{transferee_name}'
                break

    # P[6-7]: 受让人第2、3位 — 清空
    for pi in [6, 7]:
        for run in doc.paragraphs[pi].runs:
            run.text = ''

    # P[8]: 主文段 — 模板分多个 run（前缀/注册号/号/商标名/后缀），统一清空后用第一 run 承载全文
    reg_count = len(registrations)
    if reg_count == 0:
        main_text = '兹证明，上列双方经协商，一致同意将转让人的商标转让给受让人。'
    elif reg_count == 1:
        r = registrations[0]
        main_text = f'兹证明，上列双方经协商，一致同意将转让人的第{r["registration_no"]}号{r["trademark_name"]}商标转让给受让人。'
    else:
        parts = []
        for r in registrations:
            parts.append(f'第{r["registration_no"]}号{r["trademark_name"]}')
        main_text = f'兹证明，上列双方经协商，一致同意将转让人的{"、".join(parts)}等{reg_count}件商标转让给受让人。'
    runs_p8 = doc.paragraphs[8].runs
    if runs_p8:
        for run in runs_p8[1:]:
            run.text = ''
        runs_p8[0].text = main_text

    # P[13]: 转让人日期
    today = date.today()
    date_str = f'{today.year}年{today.month:02d}月{today.day:02d}日'
    runs_13 = doc.paragraphs[13].runs
    if runs_13:
        for run in runs_13[1:]:
            run.text = ''
        runs_13[0].text = date_str + '    '

    # P[16]: 受让人日期
    runs_16 = doc.paragraphs[16].runs
    if runs_16:
        for run in runs_16[1:]:
            run.text = ''
        runs_16[0].text = date_str + '  '

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output
