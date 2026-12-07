# -*- coding: utf-8 -*-
# 仿 ZA516 手册版式，生成晶体滤波器章节（可追加进现有产品手册）
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

BASE = '/home/user/Doubao/chats/28806203371445506'
WORK = os.path.join(BASE, '_work', 'filter')
OUT = os.path.join(BASE, '晶体滤波器章节_手册版式_STXFA-STXFB.docx')

FONT = 'Times New Roman'
HEAD_BLUE = RGBColor(0x1F, 0x3B, 0x73)
GREY = 'D9DEE8'

doc = Document()

# 页面设置 A4
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.left_margin = Cm(2.0)
sec.right_margin = Cm(2.0)
sec.top_margin = Cm(2.2)
sec.bottom_margin = Cm(2.0)

# 正文默认字体
style = doc.styles['Normal']
style.font.name = FONT
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)


def set_run(run, size=10.5, bold=False, color=None):
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def add_para(text='', size=10.5, bold=False, align=None, color=None,
             space_before=0, space_after=4, indent=0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.left_indent = Cm(indent)
    if text:
        r = p.add_run(text)
        set_run(r, size, bold, color)
    return p


def add_section_title(text):
    p = add_para(text, size=15, bold=True, color=HEAD_BLUE,
                 space_before=6, space_after=8)
    return p


def add_block_head(text):
    p = add_para('▶ ' + text, size=12, bold=True, color=HEAD_BLUE,
                  space_before=8, space_after=4)
    return p


def shade_cell(cell, color=GREY):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), color)
    tcPr.append(shd)


def fill_cell(cell, text, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
               shade=None, color=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(text)
    set_run(r, size, bold, color)
    if shade is not None:
        shade_cell(cell, shade)


def make_table(rows, cols, widths=None):
    t = doc.add_table(rows=rows, cols=cols)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    return t


# ============ 页眉 ============
header = sec.header
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
hr = hp.add_run('成都中科晶源电子有限公司')
set_run(hr, 12, True, HEAD_BLUE)

# 页脚：仅“第X页”
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run('第 ')
set_run(fr, 9)
fld = OxmlElement('w:fldSimple')
fld.set(qn('w:instr'), 'PAGE')
run_el = OxmlElement('w:r')
rpr = OxmlElement('w:rPr')
rf = OxmlElement('w:rFonts')
rf.set(qn('w:ascii'), FONT); rf.set(qn('w:hAnsi'), FONT)
rpr.append(rf)
sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '18'); rpr.append(sz)
run_el.append(rpr)
t_el = OxmlElement('w:t'); t_el.text = '1'; run_el.append(t_el)
fld.append(run_el)
fp._p.append(fld)
fr2 = fp.add_run(' 页')
set_run(fr2, 9)


# ============ 系列通用绘制函数 ============
def product_page(series_cn, series_code, views_img, features, standards,
                 grades, pin_rows, struct_rows, code_example, code_parts,
                 remark):
    add_section_title('%s(%s)' % (series_cn, series_code))

    # 产品特点及应用
    add_block_head('产品特点及应用')
    for f in features:
        add_para(f, size=10.5, indent=0.6, space_after=3)

    # 技术标准 + 质量等级（左右两列）
    t = make_table(2, 2, widths=[8.5, 8.5])
    c00 = t.cell(0, 0); c01 = t.cell(0, 1)
    fill_cell(c00, '技术标准', 11, True, WD_ALIGN_PARAGRAPH.LEFT, shade=GREY)
    fill_cell(c01, '质量等级', 11, True, WD_ALIGN_PARAGRAPH.LEFT, shade=GREY)
    c10 = t.cell(1, 0); c11 = t.cell(1, 1)
    c10.text = ''
    for i, s in enumerate(standards):
        p = c10.paragraphs[0] if i == 0 else c10.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(s); set_run(r, 10)
    c11.text = ''
    p = c11.paragraphs[0]
    r = p.add_run(grades); set_run(r, 10)

    # 外形尺寸
    add_block_head('外形尺寸(mm)')
    if views_img and os.path.exists(views_img):
        pic_p = doc.add_paragraph()
        pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pic_p.add_run().add_picture(views_img, width=Cm(13.5))
    # 引脚功能表
    pt = make_table(len(pin_rows) + 1, 2, widths=[4.0, 9.0])
    fill_cell(pt.cell(0, 0), '#Pin', 10, True, shade=GREY)
    fill_cell(pt.cell(0, 1), '功能', 10, True, shade=GREY)
    for i, (pin, func) in enumerate(pin_rows, start=1):
        fill_cell(pt.cell(i, 0), pin, 10)
        fill_cell(pt.cell(i, 1), func, 10, align=WD_ALIGN_PARAGRAPH.LEFT)
    # 结构尺寸表
    add_para('可选结构及外形尺寸', size=10, bold=True, space_before=6, space_after=3)
    st = make_table(len(struct_rows) + 1, 4, widths=[3.0, 4.5, 4.5, 4.0])
    for j, h in enumerate(['结构代码', '长×宽(mm)', '高(mm)', '封装形式']):
        fill_cell(st.cell(0, j), h, 10, True, shade=GREY)
    for i, row in enumerate(struct_rows, start=1):
        for j, v in enumerate(row):
            fill_cell(st.cell(i, j), v, 10)

    # 订货说明
    add_block_head('订货说明')
    add_para('型号编码示例：%s' % code_example, size=10.5, bold=True, space_after=4)
    ot = make_table(len(code_parts), 2, widths=[5.0, 10.0])
    for i, (part, desc) in enumerate(code_parts):
        fill_cell(ot.cell(i, 0), part, 10, align=WD_ALIGN_PARAGRAPH.LEFT)
        fill_cell(ot.cell(i, 1), desc, 10, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_para(remark, size=9, space_before=4, space_after=4)

    doc.add_page_break()


def spec_page(title, col_heads, rows, unit_col=True, note_lines=None):
    add_section_title('主要技术指标(%s)' % title)
    ncol = len(col_heads)
    widths = [4.2] + [2.9] * (ncol - 2) + [2.4]
    t = make_table(len(rows) + 1, ncol, widths=widths)
    for j, h in enumerate(col_heads):
        fill_cell(t.cell(0, j), h, 9.5, True, shade=GREY)
    for i, row in enumerate(rows, start=1):
        for j, v in enumerate(row):
            al = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            fill_cell(t.cell(i, j), v, 9.5, align=al)

    # 工作温度范围表（替代振荡器温稳表）
    add_block_head('工作温度范围')
    tt = make_table(2, 2, widths=[5.0, 8.0])
    fill_cell(tt.cell(0, 0), '代号', 10, True, shade=GREY)
    fill_cell(tt.cell(0, 1), '工作温度范围(℃)', 10, True, shade=GREY)
    fill_cell(tt.cell(1, 0), 'E', 10)
    fill_cell(tt.cell(1, 1), '-40 ~ +70（本批次滤波器采用）', 10,
              align=WD_ALIGN_PARAGRAPH.LEFT)

    if note_lines:
        add_block_head('使用说明')
        for n in note_lines:
            add_para(n, size=10, indent=0.6, space_after=3)
    doc.add_page_break()


# ============ STXFA 窄带 ============
fa_features = [
    '1. 针式锡封陶瓷金属封装，矩形系数好，阻带抑制高，适合窄带信道选择。',
    '2. 标称频率覆盖 1MHz~200MHz，3dB 相对带宽 0.05%~0.15%。',
    '3. 适用于有线载波通讯、无线电通讯、广播电视、遥感遥测等窄带滤波场合。',
]
fa_standards = [
    '1. GJB 1508A-2021《晶体滤波器通用规范》',
    '2. Q/TD20133A-2009《机载、地面用石英晶体滤波器产品规范》（企业详细规范号待核定）',
]
fa_pins = [
    ('#1', '输入'),
    ('#2', '接地'),
    ('#3', '输出'),
    ('#4', '接地'),
]
fa_struct = [
    ('01', '38×19', '12.5', '陶瓷金属封装'),
    ('03', '35×16', '8.5', '陶瓷金属封装'),
    ('05', '30×20', '12.5', '陶瓷金属封装'),
    ('06', '25×15', '12.5', '陶瓷金属封装'),
    ('06A', '25×15', '10.0', '陶瓷金属封装'),
]
fa_example = 'STXFA06A-C-E□M21.4-K12'
fa_parts = [
    ('系列与结构代码', 'STXFA06A：窄带系列，06A 结构(25×15×10mm)'),
    ('质量等级', 'C：普军级（B：军级）'),
    ('封装/引出形式', 'E□：封装及引出形式代号，按订货规范核定'),
    ('标称频率', 'M21.4：标称频率 21.4MHz'),
    ('带宽代码', 'K12：3dB 带宽 12kHz'),
]
fa_remark = '注：161.975MHz、162.025MHz 两款相对带宽约 0.015%，低于本系列手册 0.05% 下限，属超窄带，可行性须经工艺评审确认。'

product_page('窄带晶体滤波器', 'STXFA',
             os.path.join(WORK, 'fa_views.png'),
             fa_features, fa_standards, '普军级(C)，军级(B)',
             fa_pins, fa_struct, fa_example, fa_parts, fa_remark)

fa_rows = [
    ['标称频率', '161.975', '162.025', '21.400', 'MHz'],
    ['3dB 带宽(≥)', '25', '25', '12', 'kHz'],
    ['阻带带宽(≤)', '50(70dB)', '50(70dB)', '50(80dB)', 'kHz'],
    ['阻带抑制(≥)', '55', '55', '55', 'dBc@±5.725MHz'],
    ['插入损耗(≤)', '8.0', '8.0', '6.0', 'dB'],
    ['带内波动(≤)', '1.0', '1.0', '1.0', 'dB'],
    ['输入/输出阻抗', '50', '50', '50', 'Ω'],
    ['工作温度', '-40~+70', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸(≤)', '30×20×10', '30×20×10', '25×15×10', 'mm'],
    ['推荐结构', '06A', '06A', '06A', '—'],
]
spec_page('STXFA',
          ['技术参数', '161.975MHz', '162.025MHz', '21.4MHz_1', '单位/备注'],
          fa_rows,
          note_lines=[
              '1. 输入、输出端均为 50Ω 匹配，端口建议串联隔直电容。',
              '2. 器件禁浸泡清洗与回流焊，建议手工焊接；电源地与信号地就近共地。',
              '3. 21.4MHz_1 款矩形系数 K80/3≈4.2，阻带陡度须在样机阶段重点验证。'])

# ============ STXFB 中等带宽 ============
fb_features = [
    '1. 针式锡封陶瓷金属封装，带宽较宽，带内平坦度好，带外衰减稳定。',
    '2. 标称频率覆盖 1MHz~200MHz，3dB 相对带宽 0.15%~2%。',
    '3. 适用于通讯中频、雷达、测控及其他中等带宽信道滤波场合。',
]
fb_standards = [
    '1. GJB 1508A-2021《晶体滤波器通用规范》',
    '2. Q/TD20133A-2009《机载、地面用石英晶体滤波器产品规范》（企业详细规范号待核定）',
]
fb_pins = [
    ('#1', '输入'),
    ('#2', '接地'),
    ('#3', '输出'),
    ('#4', '接地'),
]
fb_struct = [
    ('01', '38×19', '12.5', '陶瓷金属封装'),
    ('02', '36×16', '12.5', '陶瓷金属封装'),
    ('04', '33.6×16.3', '12.6', '陶瓷金属封装'),
    ('06', '25×15', '12.5', '陶瓷金属封装'),
]
fb_example = 'STXFB02-C-E□M21.4-K100'
fb_parts = [
    ('系列与结构代码', 'STXFB02：中等带宽系列，02 结构(36×16×12.5mm)'),
    ('质量等级', 'C：普军级（B：军级）'),
    ('封装/引出形式', 'E□：封装及引出形式代号，按订货规范核定'),
    ('标称频率', 'M21.4：标称频率 21.4MHz'),
    ('带宽代码', 'K100：3dB 带宽 100kHz'),
]
fb_remark = '注：21.4MHz_2、21.7MHz 两款要求高度 ≤10mm，手册现有 FB 结构高度 12.5/12.6mm，须采用定制矮壳封装。'

product_page('中等带宽晶体滤波器', 'STXFB',
             os.path.join(WORK, 'fb_views.png'),
             fb_features, fb_standards, '普军级(C)，军级(B)',
             fb_pins, fb_struct, fb_example, fb_parts, fb_remark)

fb_rows = [
    ['标称频率', '21.400', '21.700', 'MHz'],
    ['3dB 带宽(≥)', '100', '100', 'kHz'],
    ['阻带带宽(≤)', '200(70dB)', '200(70dB)', 'kHz'],
    ['阻带抑制(≥)', '55', '55', 'dBc@±5.725MHz'],
    ['插入损耗(≤)', '6.0', '6.0', 'dB'],
    ['带内波动(≤)', '1.0', '1.0', 'dB'],
    ['输入/输出阻抗', '50', '50', 'Ω'],
    ['工作温度', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸(≤)', '35×15×10', '35×15×10', 'mm'],
    ['推荐结构', '定制矮壳', '定制矮壳', '—'],
]
spec_page('STXFB',
          ['技术参数', '21.4MHz_2', '21.7MHz', '单位/备注'],
          fb_rows,
          note_lines=[
              '1. 输入、输出端均为 50Ω 匹配，端口建议串联隔直电容。',
              '2. 器件禁浸泡清洗与回流焊，建议手工焊接；电源地与信号地就近共地。',
              '3. 两款均为 ≤10mm 矮壳定制封装，结构图纸须在样机阶段与工艺会签确认。'])

# 待确认事项扉注
add_block_head('待采购/标准化确认事项')
for n in [
    '1. 各型号质量等级（普军级 C / 军级 B）、储存温度范围、最大输入功率，需求文档未给定，按占位处理。',
    '2. 滤波器订货编码段位及封装代号 E□ 须与公司标准化编码规则核定后固化。',
    '3. 超窄带(161.975/162.025MHz)与矮壳定制(21.4MHz_2/21.7MHz)可行性以工艺评审结论为准。',
]:
    add_para(n, size=10, indent=0.6, space_after=3)

doc.save(OUT)
print('saved:', OUT)
