# -*- coding: utf-8 -*-
# 对齐《中科晶源-画册》RTC实时时钟页版式，生成晶体滤波器独立 Word 分册
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

BASE = '/home/user/Doubao/chats/28806203371445506'
WORK = os.path.join(BASE, '_work', 'filter')
OUT = os.path.join(BASE, '晶体滤波器分册_画册版式.docx')

FONT = 'Times New Roman'
BLUE = RGBColor(0x1F, 0x3B, 0x73)
HEAD_FILL = 'D9DEE8'
ALT_FILL = 'F2F3F7'

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.left_margin = Cm(2.2)
sec.right_margin = Cm(2.2)
sec.top_margin = Cm(2.4)
sec.bottom_margin = Cm(2.2)

normal = doc.styles['Normal']
normal.font.name = FONT
normal.font.size = Pt(10.5)
normal.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)


def style_run(r, size=10.5, bold=False, color=None):
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
    r.font.size = Pt(size)
    r.font.bold = bold
    if color is not None:
        r.font.color.rgb = color


def para(text='', size=10.5, bold=False, align=None, color=None,
         before=0, after=4, indent=0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.left_indent = Cm(indent)
    if text:
        r = p.add_run(text)
        style_run(r, size, bold, color)
    return p


def shade(cell, fill=HEAD_FILL):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def no_borders(t):
    for row in t.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            borders = OxmlElement('w:tcBorders')
            for edge in ('top', 'left', 'bottom', 'right'):
                e = OxmlElement('w:' + edge)
                e.set(qn('w:val'), 'nil')
                borders.append(e)
            tcPr.append(borders)


def cell_text(cell, text, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
              fill=None, color=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    for i, line in enumerate(str(text).split('\n')):
        if i:
            p = cell.add_paragraph()
            p.alignment = align
        r = p.add_run(line)
        style_run(r, size, bold, color)
    if fill:
        shade(cell, fill)


def grid(rows, cols, widths=None, border=True):
    t = doc.add_table(rows=rows, cols=cols)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    tblPr = t._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for edge, val in (('top', 20), ('bottom', 20), ('left', 80), ('right', 80)):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:w'), str(val)); e.set(qn('w:type'), 'dxa')
        mar.append(e)
    tblPr.append(mar)
    if not border:
        no_borders(t)
    return t


def block_head(text):
    para('▶ ' + text, size=12, bold=True, color=RGBColor(0, 0, 0),
         before=6, after=3)


def main_title(text, break_before=False):
    p = para(before=4, after=8)
    if break_before:
        p.paragraph_format.page_break_before = True
    r1 = p.add_run('▷ ')
    style_run(r1, 16, True, BLUE)
    r2 = p.add_run(text)
    style_run(r2, 16, True, BLUE)


# 页眉
hp = sec.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
hr = hp.add_run('成都中科晶源电子有限公司')
style_run(hr, 13, True, BLUE)
pPr = hp._p.get_or_add_pPr()
pbdr = OxmlElement('w:pBdr')
bottom = OxmlElement('w:bottom')
bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), '6')
bottom.set(qn('w:space'), '4'); bottom.set(qn('w:color'), '1F3B73')
pbdr.append(bottom); pPr.append(pbdr)

# 页脚
fp = sec.footer.paragraphs[0]
fr = fp.add_run('晶益求精')
style_run(fr, 9)
from docx.enum.text import WD_TAB_ALIGNMENT
fp.paragraph_format.tab_stops.add_tab_stop(Cm(16.6), WD_TAB_ALIGNMENT.RIGHT)
fr2 = fp.add_run('\t第 ')
style_run(fr2, 9)
fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), 'PAGE')
re = OxmlElement('w:r'); rp = OxmlElement('w:rPr')
rf = OxmlElement('w:rFonts'); rf.set(qn('w:ascii'), FONT); rf.set(qn('w:hAnsi'), FONT)
rp.append(rf); sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '18'); rp.append(sz)
re.append(rp); te = OxmlElement('w:t'); te.text = '1'; re.append(te)
fld.append(re); fp._p.append(fld)
fr3 = fp.add_run(' 页')
style_run(fr3, 9)


def cell_head(cell, text):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(3)
    style_run(p.add_run('▶ ' + text), 11.5, True)


def nest_table(cell, rows, cols, widths):
    ct = cell.add_table(rows=rows, cols=cols)
    ct.style = 'Table Grid'
    for i, w in enumerate(widths):
        for row in ct.rows:
            row.cells[i].width = Cm(w)
    tblPr = ct._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for edge, val in (('top', 20), ('bottom', 20), ('left', 80), ('right', 80)):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:w'), str(val)); e.set(qn('w:type'), 'dxa')
        mar.append(e)
    tblPr.append(mar)
    return ct


# ---------- 产品页（RTC 版式） ----------
def product_page(cn, code, features, standards, grades, views,
                 pin_rows, struct_rows, example, parts, remark,
                 break_before=False, front_img=None, back_img=None):
    main_title('%s(%s)' % (cn, code), break_before=break_before)

    # 第一行：左 产品特点及应用，右 实物正反面
    t1 = grid(1, 2, widths=[9.6, 5.9], border=False)
    lc = t1.cell(0, 0)
    cell_head(lc, '产品特点及应用')
    for f in features:
        p = lc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        style_run(p.add_run(f), 10)
    rc = t1.cell(0, 1)
    rc.text = ''
    for img, cap in [(front_img, '正面(顶面)'), (back_img, '反面(底面)')]:
        if img and os.path.exists(img):
            p = rc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(1)
            p.add_run().add_picture(img, width=Cm(3.4))
            cp = rc.add_paragraph()
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_after = Pt(4)
            style_run(cp.add_run(cap), 9)

    # 第二行：技术标准 ｜ 质量等级
    t2 = grid(1, 2, widths=[9.6, 5.9], border=False)
    sc = t2.cell(0, 0)
    cell_head(sc, '技术标准')
    for s in standards:
        p = sc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        style_run(p.add_run(s), 10)
    gc = t2.cell(0, 1)
    cell_head(gc, '质量等级')
    style_run(gc.add_paragraph().add_run(grades), 10)

    # 第三行：左 外形尺寸，右 引脚说明
    t3 = grid(1, 2, widths=[9.6, 5.9], border=False)
    vc = t3.cell(0, 0)
    cell_head(vc, '外形尺寸(mm)')
    if views and os.path.exists(views):
        p = vc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(views, width=Cm(8.6))
    # 可选结构小表（嵌入左栏）
    st = nest_table(vc, len(struct_rows) + 1, 3, [2.4, 3.2, 2.2])
    for j, h in enumerate(['结构', '长×宽(mm)', '高(mm)']):
        cell_text(st.cell(0, j), h, 9, True, fill=HEAD_FILL)
    for i, row in enumerate(struct_rows, 1):
        for j, v in enumerate(row):
            cell_text(st.cell(i, j), v, 9)
    pc = t3.cell(0, 1)
    cell_head(pc, '引脚说明')
    pt = nest_table(pc, len(pin_rows) + 1, 2, [2.2, 3.3])
    cell_text(pt.cell(0, 0), '引脚号', 9.5, True, fill=HEAD_FILL)
    cell_text(pt.cell(0, 1), '引脚功能', 9.5, True, fill=HEAD_FILL)
    for i, (pin, func) in enumerate(pin_rows, 1):
        cell_text(pt.cell(i, 0), pin, 9.5)
        cell_text(pt.cell(i, 1), func, 9.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    # 订货说明
    block_head('订货说明')
    para('型号编码示例：' + example, size=10.5, bold=True, after=4)
    ot = grid(len(parts), 2, widths=[4.2, 11.3])
    for i, (k, v) in enumerate(parts):
        cell_text(ot.cell(i, 0), k, 10, align=WD_ALIGN_PARAGRAPH.LEFT)
        cell_text(ot.cell(i, 1), v, 10, align=WD_ALIGN_PARAGRAPH.LEFT)
    para(remark, size=9, before=4, after=4)


# ---------- 指标页（RTC 右页版式） ----------
def spec_page(title, heads, rows, notes, break_before=True):
    main_title('主要技术指标(%s)' % title, break_before=break_before)
    ncol = len(heads)
    widths = [3.8] + [2.7] * (ncol - 2) + [2.8]
    t = grid(len(rows) + 1, ncol, widths=widths)
    for j, h in enumerate(heads):
        cell_text(t.cell(0, j), h, 9.5, True, fill=HEAD_FILL)
    for i, row in enumerate(rows, 1):
        fill = ALT_FILL if i % 2 == 0 else None
        for j, v in enumerate(row):
            al = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            cell_text(t.cell(i, j), v, 9.5, align=al, fill=fill)

    block_head('使用说明')
    for n in notes:
        para(n, size=10, indent=0.6, after=3)


# ================= STXFA =================
fa_features = [
    '1. 针式锡封陶瓷金属封装，矩形系数好，阻带抑制高，适合窄带信道选择。',
    '2. 标称频率覆盖 1MHz~200MHz，3dB 相对带宽 0.05%~0.15%。',
    '3. 适用于有线载波通讯、无线电通讯、广播电视、遥感遥测等窄带滤波场合。',
]
fa_standards = [
    '1. GJB 1508A-2021《晶体滤波器通用规范》',
    '2. Q/TD20133A-2009《机载、地面用石英晶体滤波器产品规范》（企业详细规范号待核定）',
]
fa_pins = [('#1', '输入'), ('#2', '接地'), ('#3', '输出'), ('#4', '接地')]
fa_struct = [
    ('01', '38×19', '12.5'),
    ('03', '35×16', '8.5'),
    ('05', '30×20', '12.5'),
    ('06', '25×15', '12.5'),
    ('06A', '25×15', '10.0'),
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

product_page('窄带晶体滤波器', 'STXFA', fa_features, fa_standards,
             '普军级(C)，军级(B)', os.path.join(WORK, 'fa_clean.png'),
             fa_pins, fa_struct, fa_example, fa_parts, fa_remark,
             front_img=os.path.join(WORK, 'front_top.png'),
             back_img=os.path.join(WORK, 'back_bottom.png'))

fa_rows = [
    ['标称频率 f0', '161.975', '162.025', '21.400', 'MHz'],
    ['3dB 带宽 BW3(≥)', '25', '25', '12', 'kHz'],
    ['相对带宽 BW3/f0', '0.0154', '0.0154', '0.0561', '%'],
    ['阻带带宽(≤)', '50(70dB)', '50(70dB)', '50(80dB)', 'kHz'],
    ['阻带抑制(≥)', '55', '55', '55', 'dBc@±5.725MHz'],
    ['插入损耗 IL(≤)', '8.0', '8.0', '6.0', 'dB'],
    ['带内波动(≤)', '1.0', '1.0', '1.0', 'dB'],
    ['输入/输出阻抗 Z', '50', '50', '50', 'Ω'],
    ['工作温度 TA', '-40~+70', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸 L×W×H(≤)', '30×20×10', '30×20×10', '25×15×10', 'mm'],
    ['推荐结构', '06A', '06A', '06A', '—'],
    ['建议订货型号', 'STXFA06A-C-E□\nM161.975-K25', 'STXFA06A-C-E□\nM162.025-K25',
     'STXFA06A-C-E□\nM21.4-K12', '—'],
]
spec_page('STXFA',
          ['技术参数', '161.975MHz', '162.025MHz', '21.4MHz_1', '单位/备注'],
          fa_rows,
          ['1. 输入、输出端均为 50Ω 匹配，端口建议串联隔直电容。',
           '2. 器件禁浸泡清洗与回流焊，建议手工焊接；电源地与信号地就近共地。',
           '3. 21.4MHz_1 款矩形系数 K80/3≈4.2，阻带陡度须在样机阶段重点验证。'])

# ================= STXFB =================
fb_features = [
    '1. 针式锡封陶瓷金属封装，带宽较宽，带内平坦度好，带外衰减稳定。',
    '2. 标称频率覆盖 1MHz~200MHz，3dB 相对带宽 0.15%~2%。',
    '3. 适用于通讯中频、雷达、测控及其他中等带宽信道滤波场合。',
]
fb_standards = [
    '1. GJB 1508A-2021《晶体滤波器通用规范》',
    '2. Q/TD20133A-2009《机载、地面用石英晶体滤波器产品规范》（企业详细规范号待核定）',
]
fb_pins = [('#1', '输入'), ('#2', '接地'), ('#3', '输出'), ('#4', '接地')]
fb_struct = [
    ('01', '38×19', '12.5'),
    ('02', '36×16', '12.5'),
    ('04', '33.6×16.3', '12.6'),
    ('06', '25×15', '12.5'),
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

product_page('中等带宽晶体滤波器', 'STXFB', fb_features, fb_standards,
             '普军级(C)，军级(B)', os.path.join(WORK, 'fb_clean.png'),
             fb_pins, fb_struct, fb_example, fb_parts, fb_remark,
             break_before=True,
             front_img=os.path.join(WORK, 'front_top.png'),
             back_img=os.path.join(WORK, 'back_bottom.png'))

fb_rows = [
    ['标称频率 f0', '21.400', '21.700', 'MHz'],
    ['3dB 带宽 BW3(≥)', '100', '100', 'kHz'],
    ['相对带宽 BW3/f0', '0.467', '0.461', '%'],
    ['阻带带宽(≤)', '200(70dB)', '200(70dB)', 'kHz'],
    ['阻带抑制(≥)', '55', '55', 'dBc@±5.725MHz'],
    ['插入损耗 IL(≤)', '6.0', '6.0', 'dB'],
    ['带内波动(≤)', '1.0', '1.0', 'dB'],
    ['输入/输出阻抗 Z', '50', '50', 'Ω'],
    ['工作温度 TA', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸 L×W×H(≤)', '35×15×10', '35×15×10', 'mm'],
    ['推荐结构', '定制矮壳', '定制矮壳', '—'],
    ['建议订货型号', 'STXFB02-C-E□M21.4-K100', 'STXFB02-C-E□M21.7-K100', '—'],
]
spec_page('STXFB',
          ['技术参数', '21.4MHz_2', '21.7MHz', '单位/备注'],
          fb_rows,
          ['1. 输入、输出端均为 50Ω 匹配，端口建议串联隔直电容。',
           '2. 器件禁浸泡清洗与回流焊，建议手工焊接；电源地与信号地就近共地。',
           '3. 两款均为 ≤10mm 矮壳定制封装，结构图纸须在样机阶段与工艺会签确认。'])

block_head('待采购/标准化确认事项')
for n in [
    '1. 各型号质量等级（普军级 C / 军级 B）、储存温度范围、最大输入功率，需求文档未给定，按占位处理。',
    '2. 滤波器订货编码段位及封装代号 E□，须与公司标准化编码规则核定后固化。',
    '3. 超窄带(161.975/162.025MHz)与矮壳定制(21.4MHz_2/21.7MHz)可行性，以工艺评审结论为准。',
]:
    para(n, size=10, indent=0.6, after=3)

doc.save(OUT)
print('saved:', OUT)
