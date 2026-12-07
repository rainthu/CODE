# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = 'Times New Roman'
IMG = '/home/user/Doubao/chats/28806203371445506/_work/filter'

def set_run(run, size=10.5, bold=False, color=None):
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_para(doc, text, size=10.5, bold=False, align=None, indent=False, space_after=4, color=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(0); pf.space_after = Pt(space_after); pf.line_spacing = 1.25
    if indent: pf.first_line_indent = Pt(21)
    r = p.add_run(text); set_run(r, size=size, bold=bold, color=color)
    return p

def add_heading(doc, text, size=15):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text); set_run(r, size=size, bold=True, color=(0,0,0))
    return p

def shade(cell, fill='D9D9D9'):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd'); shd.set(qn('w:val'),'clear'); shd.set(qn('w:fill'),fill)
    tcPr.append(shd)

def set_cell(cell, text, size=9.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, fill=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if fill: shade(cell, fill)
    p = cell.paragraphs[0]; p.alignment = align
    p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(1); p.paragraph_format.line_spacing = 1.1
    r = p.add_run(str(text)); set_run(r, size=size, bold=bold)

def no_split(table):
    for row in table.rows:
        row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)
style = doc.styles['Normal']
style.font.name = FONT; style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT); style.font.size = Pt(10.5)

def spec_table(doc, cols, rows, widths):
    t = doc.add_table(rows=1+len(rows), cols=len(cols))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.style = 'Table Grid'
    for j,h in enumerate(cols):
        set_cell(t.rows[0].cells[j], h, size=9.5, bold=True, fill='D9D9D9')
    for i,row in enumerate(rows, start=1):
        for j,val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.LEFT if j==0 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell(t.rows[i].cells[j], val, size=9.5, align=align)
    for j,w in enumerate(widths):
        for r in t.rows: r.cells[j].width = Cm(w)
    no_split(t)
    return t

# ============ 第1页 STXFA 窄带 ============
add_heading(doc, '窄带晶体滤波器 STXFA 系列')
add_para(doc, '产品名称：窄带晶体滤波器（SPXO 类无源晶体滤波器）    系列代号：STXFA', size=10, bold=True, space_after=3)

add_para(doc, '产品特点及应用', size=10.5, bold=True, space_after=2)
add_para(doc, '选择性好（K(60/3)≤2.0~2.5），阻带抑制高（90dB）；广泛适用于有线载波通讯、无线电通讯、广播电视、遥感遥测等领域。输入输出端匹配 50Ω 阻抗。', size=9.5, indent=True)

add_para(doc, '技术标准与质量等级', size=10.5, bold=True, space_after=2)
add_para(doc, '通用规范：GJB 1508A-2021《晶体滤波器通用规范》；企业规范：Q/TD20133A-2009、Q/TD20131A-2009。质量等级：C 级（普军级）/ B 级（军品级）/ M 级 / 企军标，按采购规范确定。', size=9.5, indent=True)

add_para(doc, '外形尺寸及结构代码（底视图 / 侧视图，单位 mm）', size=10.5, bold=True, space_after=2)
doc.add_picture(f'{IMG}/fa_views.png', width=Cm(16.0))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

fa_cols = ['技术指标', '161.975 MHz', '162.025 MHz', '21.4 MHz（_1）', '单位']
fa_rows = [
    ['标称频率 f0', '161.975', '162.025', '21.4', 'MHz'],
    ['3dB 带宽 BW3', '≥25', '≥25', '≥12', 'kHz'],
    ['相对带宽 BW3/f0', '0.0154', '0.0154', '0.0561', '%'],
    ['阻带带宽', '70dB ≤50', '70dB ≤50', '80dB ≤50', 'kHz'],
    ['矩形系数 K', '2.0', '2.0', '4.2', '/'],
    ['阻带抑制 bA', '≥55', '≥55', '≥55', 'dBc @±5.725MHz'],
    ['插入损耗 IL', '≤8.0', '≤8.0', '≤6.0', 'dB'],
    ['带内波动 br', '≤1.0', '≤1.0', '≤1.0', 'dB'],
    ['输入/输出阻抗 Z', '50', '50', '50', 'Ω'],
    ['工作温度 TA', '-40~+70', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸 L×W×H', '≤30×20×10', '≤30×20×10', '≤25×15×10', 'mm'],
    ['推荐结构代码', '06A（25×15×10）', '06A（25×15×10）', '06A（25×15×10）', '/'],
    ['建议订货型号', 'STXFA06A-C-E□M161.975-K25', 'STXFA06A-C-E□M162.025-K25', 'STXFA06A-C-E□M21.4-K12', '/'],
]
spec_table(doc, fa_cols, fa_rows, [3.4, 3.3, 3.3, 3.3, 2.7])

add_para(doc, '备注：161.975/162.025 MHz 两款相对带宽 0.0154%，低于 STXFA 手册 0.05% 下限，属超窄带方案，晶片节数、矩形系数与损耗需工艺评审确认；21.4 MHz（_1）落在手册 0.05%~0.15% 区间内。', size=9, indent=False, space_after=2)

doc.add_page_break()

# ============ 第2页 STXFB 中等带宽 ============
add_heading(doc, '中等带宽晶体滤波器 STXFB 系列')
add_para(doc, '产品名称：中等带宽晶体滤波器    系列代号：STXFB', size=10, bold=True, space_after=3)

add_para(doc, '产品特点及应用', size=10.5, bold=True, space_after=2)
add_para(doc, '宽通带（相对带宽最宽可达 2%），插入损耗小（典型 3.2dB）；广泛适用于有线载波通讯、无线电通讯、广播电视、遥感遥测等领域。输入输出端匹配 50Ω 阻抗。', size=9.5, indent=True)

add_para(doc, '技术标准与质量等级', size=10.5, bold=True, space_after=2)
add_para(doc, '通用规范：GJB 1508A-2021《晶体滤波器通用规范》；企业规范：Q/TD20133A-2009、Q/TD20131A-2009。质量等级：C 级（普军级）/ B 级（军品级）/ M 级 / 企军标，按采购规范确定。', size=9.5, indent=True)

add_para(doc, '外形尺寸及结构代码（底视图 / 侧视图，单位 mm）', size=10.5, bold=True, space_after=2)
doc.add_picture(f'{IMG}/fb_views.png', width=Cm(16.0))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

fb_cols = ['技术指标', '21.4 MHz（_2）', '21.7 MHz', '单位']
fb_rows = [
    ['标称频率 f0', '21.4', '21.7', 'MHz'],
    ['3dB 带宽 BW3', '≥100', '≥100', 'kHz'],
    ['相对带宽 BW3/f0', '0.467', '0.461', '%'],
    ['阻带带宽', '70dB ≤200', '70dB ≤200', 'kHz'],
    ['矩形系数 K', '2.0', '2.0', '/'],
    ['阻带抑制 bA', '≥55', '≥55', 'dBc @±5.725MHz'],
    ['插入损耗 IL', '≤6.0', '≤6.0', 'dB'],
    ['带内波动 br', '≤1.0', '≤1.0', '≤1.0', 'dB'],
    ['输入/输出阻抗 Z', '50', '50', 'Ω'],
    ['工作温度 TA', '-40~+70', '-40~+70', '℃'],
    ['外形尺寸 L×W×H', '≤35×15×10', '≤35×15×10', 'mm'],
    ['推荐结构代码', '02 基础结构，高度定制 10mm', '02 基础结构，高度定制 10mm', '/'],
    ['建议订货型号', 'STXFB02-C-E□M21.4-K100', 'STXFB02-C-E□M21.7-K100', '/'],
]
spec_table(doc, fb_cols, fb_rows, [3.6, 4.2, 4.2, 4.0])

add_para(doc, '备注：两款相对带宽约 0.46%，落在 STXFB 手册 0.15%~2% 区间内；手册现有 FB 结构高度为 12.5/12.6mm，不满足 H≤10mm，需定制矮壳封装，外形与管脚定义待结构确认。', size=9, indent=False, space_after=2)

add_para(doc, '通用说明：滤波器输入/输出端应设置隔直电容，防止直流信号烧毁器件；使用时两端匹配 50Ω；器件为针式锡封结构，禁止浸泡式清洗与回流焊，建议手工焊接。订货型号编码中段质量等级、封装代码以最终标准化定义为准。', size=9, indent=False, space_after=2)

out = '/home/user/Doubao/chats/28806203371445506/晶体滤波器选型设计规格书_两页版.docx'
doc.save(out)
print('saved:', out)
