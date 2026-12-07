# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = 'Times New Roman'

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
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.3
    if indent:
        pf.first_line_indent = Pt(21)
    r = p.add_run(text)
    set_run(r, size=size, bold=bold, color=color)
    return p

def add_heading(doc, text, size=14, level=1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level == 1 else 8)
    pf.space_after = Pt(6)
    r = p.add_run(text)
    set_run(r, size=size, bold=True, color=(0, 0, 0))
    return p

def shade_cell(cell, fill='F2F2F2'):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def set_cell(cell, text, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, fill=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if fill:
        shade_cell(cell, fill)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(str(text))
    set_run(r, size=size, bold=bold)

def no_split(table):
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))

def make_table(doc, headers, rows, widths=None, header_fill='D9D9D9'):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for j, h in enumerate(headers):
        set_cell(t.rows[0].cells[j], h, size=10, bold=True, fill=header_fill)
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.LEFT if (j == len(headers) - 1 and len(str(val)) > 14) else WD_ALIGN_PARAGRAPH.CENTER
            set_cell(t.rows[i].cells[j], val, size=10, align=align)
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    no_split(t)
    return t

# ============ 数据 ============
# 五款需求指标
products = [
    {
        'no': '1', 'f0': '161.975 MHz', 'bw3': '≥25 kHz', 'rel': '0.0154%',
        'stop': '70dB 带宽 ≤50 kHz', 'shape': 'K(70/3)=2.0',
        'reject': '≥55 dBc @ ±5.725 MHz', 'il': '≤8.0 dB', 'ripple': '≤1.0 dB',
        'z': '50 Ω', 'temp': '-40℃ ~ +70℃', 'size': '≤30×20×10 mm',
        'series': 'STXFA（窄带类，超窄带，需可行性评审）', 'struct': '06A（25×15×10 mm）',
        'model': 'STXFA06A-C-E□M161.975-K25',
        'concl': '相对带宽 0.0154% 低于 STXFA 手册 0.05% 下限，属超窄带方案；频率 161.975 MHz 在 10~200 MHz 范围内；建议按 06A 矮壳结构立项，晶片节数与矩形系数需工艺评审确认。'
    },
    {
        'no': '2', 'f0': '162.025 MHz', 'bw3': '≥25 kHz', 'rel': '0.0154%',
        'stop': '70dB 带宽 ≤50 kHz', 'shape': 'K(70/3)=2.0',
        'reject': '≥55 dBc @ ±5.725 MHz', 'il': '≤8.0 dB', 'ripple': '≤1.0 dB',
        'z': '50 Ω', 'temp': '-40℃ ~ +70℃', 'size': '≤30×20×10 mm',
        'series': 'STXFA（窄带类，超窄带，需可行性评审）', 'struct': '06A（25×15×10 mm）',
        'model': 'STXFA06A-C-E□M162.025-K25',
        'concl': '与 161.975 MHz 为同组双频滤波器，相对带宽 0.0154% 属超窄带；建议共用 06A 结构与工艺方案，具体可行性同第 1 款评审。'
    },
    {
        'no': '3', 'f0': '21.4 MHz（_1 窄带）', 'bw3': '≥12 kHz', 'rel': '0.0561%',
        'stop': '80dB 带宽 ≤50 kHz', 'shape': 'K(80/3)=4.2',
        'reject': '≥55 dBc @ ±5.725 MHz', 'il': '≤6.0 dB', 'ripple': '≤1.0 dB',
        'z': '50 Ω', 'temp': '-40℃ ~ +70℃', 'size': '≤25×15×10 mm',
        'series': 'STXFA（窄带）', 'struct': '06A（25×15×10 mm）',
        'model': 'STXFA06A-C-E□M21.4-K12',
        'concl': '相对带宽 0.0561%，落在 STXFA 手册 0.05%~0.15% 区间内；06A 结构 25×15×10 mm 满足外形要求；矩形系数按 80dB 带宽考核，需关注阻带陡度。'
    },
    {
        'no': '4', 'f0': '21.4 MHz（_2 宽带）', 'bw3': '≥100 kHz', 'rel': '0.467%',
        'stop': '70dB 带宽 ≤200 kHz', 'shape': 'K(70/3)=2.0',
        'reject': '≥55 dBc @ ±5.725 MHz', 'il': '≤6.0 dB', 'ripple': '≤1.0 dB',
        'z': '50 Ω', 'temp': '-40℃ ~ +70℃', 'size': '≤35×15×10 mm',
        'series': 'STXFB（中等带宽）', 'struct': '02 基础结构，高度定制 10 mm',
        'model': 'STXFB02-C-E□M21.4-K100',
        'concl': '相对带宽 0.467%，落在 STXFB 手册 0.15%~2% 区间内；手册现有 FB 结构高度均为 12.5/12.6 mm，不满足 H≤10 mm，需定制矮壳封装，外形与管脚待结构确认。'
    },
    {
        'no': '5', 'f0': '21.7 MHz', 'bw3': '≥100 kHz', 'rel': '0.461%',
        'stop': '70dB 带宽 ≤200 kHz', 'shape': 'K(70/3)=2.0',
        'reject': '≥55 dBc @ ±5.725 MHz', 'il': '≤6.0 dB', 'ripple': '≤1.0 dB',
        'z': '50 Ω', 'temp': '-40℃ ~ +70℃', 'size': '≤35×15×10 mm',
        'series': 'STXFB（中等带宽）', 'struct': '02 基础结构，高度定制 10 mm',
        'model': 'STXFB02-C-E□M21.7-K100',
        'concl': '与 21.4 MHz 宽带款为同组方案，相对带宽 0.461%；同样需定制 10 mm 矮壳结构，可与第 4 款共用结构图纸。'
    },
]

doc = Document()

# 页面设置 A4，边距 2.5cm
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2.5)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.5)

# 正文默认样式
style = doc.styles['Normal']
style.font.name = FONT
style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
style.font.size = Pt(10.5)

# 标题
add_para(doc, '晶体滤波器选型设计规格书', size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
add_para(doc, '（依据《晶体滤波器要求 20261203》编制，参考天奥电子晶体器件产品手册）', size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)

# 一、设计依据
add_heading(doc, '一、设计依据与产品概述')
add_para(doc, '本规格书针对需求文件所列 5 款晶体滤波器进行系列归类、结构选型与技术指标落表，供立项、工艺评审及采购对接使用。', indent=True)
add_para(doc, '参考产品手册系列定位如下：', indent=True)
make_table(
    doc,
    ['系列', '类别', '频率范围', '3dB 相对带宽', '矩形系数 K', '端接阻抗'],
    [
        ['STXFA', '窄带晶体滤波器', '10~200 MHz', '0.05%~0.15%', 'K(60/3)≤2.0 ~ 2.5', '50 Ω 或定制'],
        ['STXFB', '中等带宽晶体滤波器', '10~200 MHz', '0.15%~2%', 'K(60/3)≤2.5 ~ 3.0', '50 Ω 或定制'],
    ],
    widths=[2.2, 3.2, 2.6, 3.0, 3.2, 2.6]
)
add_para(doc, '说明：需求文件中“宽带 STXFA”的表述与手册分类存在口径差异。按手册定义，STXFA 为窄带系列，带宽较宽的 21.4 MHz_2、21.7 MHz 两款归入 STXFB 中等带宽系列；本规格书按手册实际分类执行。', size=10, indent=True, space_after=4)

# 二、选型匹配总表
add_heading(doc, '二、选型匹配总表')
headers = ['序号', '标称频率 f0', '3dB 带宽', '相对带宽', '阻带带宽', '矩形系数', '插入损耗', '推荐系列/结构', '建议订货型号']
rows = []
for p in products:
    rows.append([p['no'], p['f0'], p['bw3'], p['rel'], p['stop'], p['shape'], p['il'],
                 p['series'].split('（')[0] + ' ' + p['struct'], p['model']])
make_table(doc, headers, rows,
           widths=[1.0, 2.3, 1.7, 1.6, 2.2, 1.7, 1.6, 3.2, 3.6])

# 三、分产品规格
add_heading(doc, '三、分产品技术规格')

for p in products:
    add_heading(doc, f"3.{p['no']}  产品 {p['no']}：{p['f0']}", size=12, level=2)
    add_para(doc, f"建议型号：{p['model']}", size=10.5, bold=True, space_after=4)

    add_para(doc, '产品特点及应用', size=10.5, bold=True, space_after=2)
    add_para(doc, '石英晶体滤波器，选择性好、阻带抑制高，适用于有线载波通讯、无线电通讯、广播电视、遥感遥测等领域；输入输出端匹配 50 Ω 阻抗。', size=10, indent=True)

    add_para(doc, '技术标准与质量等级', size=10.5, bold=True, space_after=2)
    add_para(doc, '通用规范：GJB 1508A-2021《晶体滤波器通用规范》；企业规范：Q/TD20133A-2009《机载、地面用石英晶体滤波器产品规范》、Q/TD20131A-2009《弹、箭载用石英晶体滤波器产品规范》。质量等级暂按 C 级（普军级）占位，最终等级以采购规范确认为准。', size=10, indent=True)

    # 技术指标表
    spec_rows = [
        ['标称频率', 'f0', p['f0'], 'MHz', ''],
        ['3dB 带宽', 'BW3', p['bw3'], 'kHz', ''],
        ['相对带宽', 'BW3/f0', p['rel'], '%', '计算值，供系列归类'],
        ['阻带带宽', 'BW', p['stop'], 'kHz', ''],
        ['矩形系数', 'K', p['shape'], '/', '阻带带宽与 3dB 带宽之比'],
        ['阻带抑制', 'bA', p['reject'], 'dBc', '网络分析仪 Span 按要求设置'],
        ['插入损耗', 'IL', p['il'], 'dB', '通带内'],
        ['带内波动', 'br', p['ripple'], 'dB', '实测带内纹波'],
        ['输入/输出阻抗', 'Z', p['z'], 'Ω', ''],
        ['工作温度', 'TA', p['temp'], '℃', ''],
        ['外形尺寸', 'L×W×H', p['size'], 'mm', ''],
    ]
    make_table(doc, ['项目', '符号', '规格要求', '单位', '条件/备注'], spec_rows,
               widths=[3.0, 1.8, 4.0, 1.6, 5.0])

    add_para(doc, '选型结论与备注', size=10.5, bold=True, space_after=2)
    add_para(doc, p['concl'], size=10, indent=True, space_after=6)

# 四、订货型号编码说明
add_heading(doc, '四、订货型号编码说明')
add_para(doc, '参考手册样例（STXFA03A-E□M70-60、STXFB01-E□M200-70），建议编码结构如下：', indent=True)
make_table(
    doc,
    ['段位', '含义', '示例取值'],
    [
        ['第 1 段', '系列代号', 'STXFA（窄带）/ STXFB（中等带宽）'],
        ['第 2 段', '结构代码', '01 / 02 / 03 / 04 / 05 / 06 / 06A'],
        ['第 3 段', '质量等级', 'C（普军级）/ B（军品级）/ M / 企军标，待确认'],
        ['第 4 段', '封装/输出代码', 'E□，按封装与引出形式确认'],
        ['第 5 段', '标称频率', 'M+频率数值，如 M21.4、M161.975'],
        ['第 6 段', '带宽/规格代码', 'K+3dB 带宽数值，如 K12、K25、K100'],
    ],
    widths=[2.4, 3.6, 8.0]
)
add_para(doc, '注：完整编码规则手册未单独列出，上述段位为依据手册样例反推，正式定型前需与工艺、标准化部门核对编码定义。', size=10, indent=True)

# 五、待确认事项
add_heading(doc, '五、待确认事项与风险提示')
notes = [
    '1. 第 1、2 款（161.975/162.025 MHz）相对带宽 0.0154%，低于 STXFA 手册 0.05% 下限，属超窄带方案，需评审晶片节数、插入损耗与矩形系数的可行性。',
    '2. 第 4、5 款（21.4 MHz_2、21.7 MHz）手册现有 STXFB 结构高度为 12.5/12.6 mm，不满足 H≤10 mm，需定制矮壳封装，外形尺寸与管脚定义待结构确认。',
    '3. 工作温度 -40℃~+70℃ 与手册典型 -55℃~+85℃ 档位不一致，温度稳定度指标需求文件未单独给出，需在采购规范中明确。',
    '4. 质量等级、执行企业规范、输入功率范围及储存温度需求文件未规定，本规格书按手册典型值占位，以双方确认的正式规范为准。',
    '5. 滤波器输入/输出端应设置隔直电容，防止直流信号烧毁滤波器；使用时两端匹配 50 Ω 阻抗；器件为针式锡封结构，禁止浸泡式清洗与回流焊，建议手工焊接。',
]
for n in notes:
    add_para(doc, n, size=10, indent=False, space_after=3)

out = '/home/user/Doubao/chats/28806203371445506/晶体滤波器选型设计规格书_STXFA-STXFB.docx'
doc.save(out)
print('saved:', out)
