# -*- coding: utf-8 -*-
"""立芯科技 Pre-IPO 融资路演 PPT 生成器
风格参考：蓝色科技风信息图（卡片化、图标化、图文并茂、专业图表）
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
import copy

# ----------------------------------------------------------------------------
# 设计系统：颜色 / 字体
# ----------------------------------------------------------------------------
PRIMARY   = RGBColor(0x1D, 0x4E, 0xD8)   # 主蓝
NAVY      = RGBColor(0x10, 0x29, 0x5C)   # 深海军蓝
BLUE2     = RGBColor(0x2B, 0x6C, 0xF0)   # 亮蓝
LIGHTBLUE = RGBColor(0xE8, 0xF0, 0xFE)   # 浅蓝底
RED       = RGBColor(0xDC, 0x26, 0x26)   # 红
RED_BG    = RGBColor(0xFD, 0xEC, 0xEC)
GREEN     = RGBColor(0x05, 0x96, 0x69)   # 绿
GREEN_BG  = RGBColor(0xE7, 0xF6, 0xF0)
PURPLE    = RGBColor(0x7C, 0x3A, 0xED)   # 紫
PURPLE_BG = RGBColor(0xF2, 0xEC, 0xFD)
ORANGE    = RGBColor(0xEA, 0x8A, 0x0A)
TEAL      = RGBColor(0x0E, 0x9F, 0x9F)
INK       = RGBColor(0x1F, 0x29, 0x37)   # 正文深灰
GRAY      = RGBColor(0x6B, 0x72, 0x80)   # 次要灰
LIGHTGRAY = RGBColor(0xF4, 0xF6, 0xFA)   # 页面浅底
CARDLINE  = RGBColor(0xE2, 0xE8, 0xF0)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
GOLD      = RGBColor(0xD4, 0xA0, 0x17)

CN = "微软雅黑"          # 中文字体（PowerPoint 端）
EN = "Arial"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def slide():
    return prs.slides.add_slide(BLANK)

def _set_font(run, size, color, bold=False, name=CN, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {})
            rPr.append(e)
        e.set('typeface', name)

def no_line(shape):
    shape.line.fill.background()

def solid(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color

def no_fill(shape):
    shape.fill.background()

def shadow_off(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass

def rect(s, x, y, w, h, fill=None, line=None, line_w=0.75, rounded=False, radius=0.08):
    shp = s.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
        x, y, w, h)
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        no_fill(shp)
    else:
        solid(shp, fill)
    if line is None:
        no_line(shp)
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shadow_off(shp)
    return shp

def oval(s, x, y, w, h, fill, line=None):
    shp = s.shapes.add_shape(MSO_SHAPE.OVAL, x, y, w, h)
    solid(shp, fill)
    if line is None:
        no_line(shp)
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(1.0)
    shadow_off(shp)
    return shp

def textbox(s, x, y, w, h, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, wrap=True):
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    return tb, tf

def add_text(tf, runs, align=PP_ALIGN.LEFT, space_after=2, space_before=0, line=None, first=False, level=0):
    """runs: list of (text, size, color, bold[, name]) tuples"""
    p = tf.paragraphs[0] if first and not tf.paragraphs[0].runs else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    p.space_before = Pt(space_before)
    p.level = level
    if line is not None:
        try:
            p.line_spacing = line
        except Exception:
            pass
    for r in runs:
        txt, size, color, bold = r[0], r[1], r[2], r[3]
        name = r[4] if len(r) > 4 else CN
        run = p.add_run()
        run.text = txt
        _set_font(run, size, color, bold, name)
    return p

def one_line(s, x, y, w, h, text, size, color, bold=True, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.MIDDLE, name=CN, line=None):
    tb, tf = textbox(s, x, y, w, h, anchor=anchor, align=align)
    add_text(tf, [(text, size, color, bold, name)], align=align, first=True, line=line)
    return tb

def line_seg(s, x, y, w, h, color, weight=1.5, dash=None):
    ln = s.shapes.add_connector(2, x, y, x + w, y + h)
    ln.line.color.rgb = color
    ln.line.width = Pt(weight)
    if dash:
        d = ln.line._get_or_add_ln()
        pd = d.makeelement(qn('a:prstDash'), {'val': dash})
        d.append(pd)
    shadow_off(ln)
    return ln

def chevron(s, x, y, w, h, color):
    shp = s.shapes.add_shape(MSO_SHAPE.CHEVRON, x, y, w, h)
    solid(shp, color); no_line(shp); shadow_off(shp)
    return shp

def right_arrow(s, x, y, w, h, color):
    shp = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x, y, w, h)
    solid(shp, color); no_line(shp); shadow_off(shp)
    return shp

# 页面背景
def bg(s, color=LIGHTGRAY):
    rect(s, 0, 0, SW, SH, fill=color)

# 标题栏（参考图：圆点图标 + 粗体标题 + 竖线 + 副标题 + 红色下划线）
def header(s, no, title, sub=""):
    top = Inches(0.42)
    # 圆点图标
    oval(s, Inches(0.55), top + Inches(0.05), Inches(0.30), Inches(0.30), WHITE, line=PRIMARY)
    oval(s, Inches(0.63), top + Inches(0.13), Inches(0.14), Inches(0.14), PRIMARY)
    # 序号小标签
    if no:
        rect(s, Inches(0.55), top + Inches(0.50), Inches(0.74), Inches(0.0), fill=None)
    tb, tf = textbox(s, Inches(0.98), top - Inches(0.04), Inches(11.8), Inches(0.5),
                     anchor=MSO_ANCHOR.MIDDLE)
    parts = []
    if no:
        parts.append((f"{no}  ", 23, GRAY, True))
    parts.append((title, 23, NAVY, True))
    if sub:
        parts.append(("    |  ", 20, RGBColor(0xC8,0xCE,0xD8), False))
        parts.append((sub, 16, BLUE2, True))
    add_text(tf, parts, first=True)
    # 红色下划线 + 蓝色长线
    rect(s, Inches(0.98), top + Inches(0.46), Inches(0.95), Inches(0.055), fill=RED)
    rect(s, Inches(1.95), top + Inches(0.475), Inches(10.85), Inches(0.018), fill=CARDLINE)
    # 右上 logo 文字
    one_line(s, Inches(10.6), Inches(0.12), Inches(2.4), Inches(0.3), "立芯科技 LIXIN",
             10, GRAY, bold=True, align=PP_ALIGN.RIGHT)

def footer(s, page):
    one_line(s, Inches(0.55), Inches(7.08), Inches(6), Inches(0.3),
             "立芯科技 · Pre-IPO 路演材料 · CONFIDENTIAL", 8, RGBColor(0xAA,0xB0,0xBC),
             bold=False, align=PP_ALIGN.LEFT)
    one_line(s, Inches(11.3), Inches(7.08), Inches(1.5), Inches(0.3),
             f"{page} / 20", 8, RGBColor(0xAA,0xB0,0xBC), bold=False, align=PP_ALIGN.RIGHT)

# 卡片头部小药丸标签
def pill(s, x, y, w, text, color=PRIMARY, fs=12, h=Inches(0.34)):
    p = rect(s, x, y, w, h, fill=color, rounded=True, radius=0.5)
    tf = p.text_frame; tf.word_wrap = True
    tf.margin_left=0; tf.margin_right=0; tf.margin_top=0; tf.margin_bottom=0
    add_text(tf, [(text, fs, WHITE, True)], align=PP_ALIGN.CENTER, first=True)
    p.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    return p

# KPI 数字块
def kpi(s, x, y, w, number, unit, label, color=PRIMARY):
    tb, tf = textbox(s, x, y, w, Inches(0.7), anchor=MSO_ANCHOR.BOTTOM, align=PP_ALIGN.CENTER)
    add_text(tf, [(number, 33, color, True, EN), ("  "+unit, 13, color, True)],
             align=PP_ALIGN.CENTER, first=True)
    one_line(s, x, y+Inches(0.72), w, Inches(0.32), label, 11.5, GRAY, bold=True,
             align=PP_ALIGN.CENTER)

# 简易图标（用 emoji/unicode 充当矢量图标）
def icon(s, x, y, d, glyph, color, bg_color=None):
    if bg_color is not None:
        oval(s, x, y, d, d, bg_color)
    tb, tf = textbox(s, x, y, d, d, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(glyph, int(d/Emu(1)/914400*30), color, True)], align=PP_ALIGN.CENTER, first=True)

def icon_box(s, x, y, d, glyph, color, bg_color, fs=18):
    rect(s, x, y, d, d, fill=bg_color, rounded=True, radius=0.25)
    tb, tf = textbox(s, x, y, d, d, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(glyph, fs, color, True)], align=PP_ALIGN.CENTER, first=True)

# 通用图表样式
def style_chart(chart, font_sz=10, legend=True, legend_pos=XL_LEGEND_POSITION.BOTTOM):
    chart.has_title = False
    if legend:
        chart.has_legend = True
        chart.legend.position = legend_pos
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(font_sz)
        chart.legend.font.name = CN
        chart.legend.font.color.rgb = INK
    else:
        chart.has_legend = False
    for ax in [getattr(chart, 'category_axis', None), getattr(chart, 'value_axis', None)]:
        if ax is None:
            continue
        try:
            ax.tick_labels.font.size = Pt(font_sz)
            ax.tick_labels.font.name = CN
            ax.tick_labels.font.color.rgb = GRAY
        except Exception:
            pass

def set_series_colors(plot, colors):
    for i, ser in enumerate(plot.series):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = colors[i % len(colors)]
        ser.format.line.fill.background()

# ============================================================================
# SLIDE 1 — 封面
# ============================================================================
s = slide()
rect(s, 0, 0, SW, SH, fill=NAVY)
# 渐变感装饰：右侧大色块
rect(s, Inches(8.4), 0, Inches(4.93), SH, fill=RGBColor(0x14, 0x32, 0x6E))
oval(s, Inches(9.7), Inches(-1.2), Inches(5.0), Inches(5.0), RGBColor(0x1B,0x3F,0x86))
oval(s, Inches(11.0), Inches(3.6), Inches(4.2), Inches(4.2), RGBColor(0x17,0x39,0x7B))
# 顶部细红线
rect(s, Inches(0.9), Inches(1.05), Inches(0.9), Inches(0.07), fill=RED)
one_line(s, Inches(0.9), Inches(1.12), Inches(8), Inches(0.4),
         "立芯科技股份有限公司  ·  LIXIN TECHNOLOGY CO., LTD.", 13, RGBColor(0x9D,0xB6,0xE8),
         bold=True, align=PP_ALIGN.LEFT)
# 主标题
tb, tf = textbox(s, Inches(0.9), Inches(2.0), Inches(8.0), Inches(2.1))
add_text(tf, [("万物皆可感知", 46, WHITE, True)], first=True, space_after=4)
add_text(tf, [("数据皆可", 46, WHITE, True), ("确权", 46, RGBColor(0x5B,0x9A,0xFF), True)], space_after=4)
# 副标题
one_line(s, Inches(0.92), Inches(3.95), Inches(9), Inches(0.45),
         "无源射频物理AI领军企业 · 港股射频感知AI第一股", 17, RGBColor(0xC6,0xD6,0xF2),
         bold=True, align=PP_ALIGN.LEFT)
# 关键信息药丸
yb = Inches(4.85)
for i,(t,c) in enumerate([("Pre-IPO 轮融资路演", PRIMARY), ("融资 1 亿元", RED), ("投前估值 20 亿元", GREEN), ("2027 港股18C", PURPLE)]):
    pill(s, Inches(0.92)+Inches(2.45)*i, yb, Inches(2.25), t, color=c, fs=12.5, h=Inches(0.42))
# 底部信息
rect(s, Inches(0.92), Inches(6.25), Inches(0.5), Inches(0.04), fill=RED)
one_line(s, Inches(0.92), Inches(6.4), Inches(11), Inches(0.4),
         "Investor Presentation · Confidential   |   2026年6月  ·  机密文件，仅供受邀投资人内部评估使用",
         11, RGBColor(0x8E,0xA6,0xD6), bold=False, align=PP_ALIGN.LEFT)

# ============================================================================
# SLIDE 2 — 目录
# ============================================================================
s = slide(); bg(s)
header(s, "", "目  录", "Contents · Pre-IPO Investor Presentation")
toc = [
    ("01", "核心投资亮点", "六大理由 解锁赛道第一机会"),
    ("02", "公司概览与基础积累", "定位 · 数据 · 历程 · 资质"),
    ("03", "核心团队", "全链路执行力"),
    ("04", "行业背景与趋势", "三大力量共振 黄金窗口期"),
    ("05", "电力行业深度聚焦", "第一主战场"),
    ("06", "具身智能机器人", "第二增长曲线"),
    ("07", "市场空间 TAM/SAM/SOM", "交集处的蓝海"),
    ("08", "行业痛点与解决方案", "一体化物理AI"),
    ("09", "核心技术「射感芯算」", "四层全栈自研"),
    ("10", "产品矩阵与路线图", "三层增长曲线"),
    ("11", "标杆客户与案例", "世界500强背书"),
    ("12", "商业模式", "硬件→方案→AI服务"),
    ("13", "竞争格局", "差异化蓝海"),
    ("14", "财务数据与预测", "2027盈亏平衡"),
    ("15", "可比公司估值", "稀缺性溢价"),
    ("16", "本轮融资与资金用途", "1亿元专项"),
    ("17", "风险因素与应对", "六维风控"),
    ("18", "里程碑与联系方式", "十年路径"),
]
cols = 3
cw = Inches(3.95); ch = Inches(0.82)
x0 = Inches(0.6); y0 = Inches(1.58)
gx = Inches(0.12); gy = Inches(0.10)
for i,(no,t,sub) in enumerate(toc):
    r = i // cols; c = i % cols
    x = x0 + (cw+gx)*c; y = y0 + (ch+gy)*r
    card = rect(s, x, y, cw, ch, fill=WHITE, line=CARDLINE, rounded=True, radius=0.14)
    rect(s, x, y, Inches(0.09), ch, fill=PRIMARY)
    one_line(s, x+Inches(0.22), y, Inches(0.82), ch, no, 22, RGBColor(0xC3,0xD0,0xEE),
             bold=True, align=PP_ALIGN.LEFT, name=EN)
    tb, tf = textbox(s, x+Inches(0.96), y+Inches(0.08), cw-Inches(1.1), ch-Inches(0.14),
                     anchor=MSO_ANCHOR.MIDDLE)
    add_text(tf, [(t, 12.5, NAVY, True)], first=True, space_after=1, line=1.0)
    add_text(tf, [(sub, 9, GRAY, False)], line=1.0)
footer(s, 2)

# ============================================================================
# SLIDE 3 — 核心投资亮点（六大理由）
# ============================================================================
s = slide(); bg(s)
header(s, "01", "核心投资亮点", "为什么是立芯？为什么是现在？")
# 中央口号
band = rect(s, Inches(0.6), Inches(1.42), Inches(12.13), Inches(0.62), fill=NAVY, rounded=True, radius=0.3)
one_line(s, Inches(0.6), Inches(1.42), Inches(12.13), Inches(0.62),
         "六大核心理由，解锁「无源射频物理AI」赛道第一机会", 16, WHITE, bold=True,
         align=PP_ALIGN.CENTER)
highs = [
    ("①", "赛道稀缺", "✦", PRIMARY, LIGHTBLUE, "细分赛道几乎无直接对标；卡位港股「射频感知AI第一股」，稀缺溢价显著"),
    ("②", "技术壁垒高", "⚙", BLUE2, LIGHTBLUE, "十年打磨「射感芯算」一体化链条；120+ 项核心专利构筑护城河"),
    ("③", "商业化扎实", "✓", GREEN, GREEN_BG, "1,500+ 客户覆盖50余国；国网/华为/宝马背书；30亿件/年产能"),
    ("④", "数据飞轮已启动", "↻", PURPLE, PURPLE_BG, "百亿级工业私有数据，形成「规模—数据—模型」正向飞轮"),
    ("⑤", "18C 路径清晰", "↗", ORANGE, RGBColor(0xFD,0xF3,0xE5), "满足港交所18C；2027年内申报；Pre-IPO 折价约50%，安全边际足"),
    ("⑥", "资金用途精准", "◎", RED, RED_BG, "1亿元专项用于量产攀升、客户深化与18C冲刺；18个月达成关键里程碑"),
]
cw = Inches(3.92); ch = Inches(1.95)
x0 = Inches(0.6); y0 = Inches(2.30); gx = Inches(0.18); gy = Inches(0.20)
for i,(no,t,gl,col,bgc,desc) in enumerate(highs):
    r=i//3; c=i%3
    x=x0+(cw+gx)*c; y=y0+(ch+gy)*r
    rect(s, x, y, cw, ch, fill=WHITE, line=CARDLINE, rounded=True, radius=0.07)
    rect(s, x, y, cw, Inches(0.07), fill=col)
    icon_box(s, x+Inches(0.28), y+Inches(0.30), Inches(0.78), gl, col, bgc, fs=26)
    one_line(s, x+Inches(1.2), y+Inches(0.26), Inches(1.0), Inches(0.5), no, 26, RGBColor(0xD6,0xDD,0xEA), bold=True, align=PP_ALIGN.LEFT)
    one_line(s, x+Inches(1.18), y+Inches(0.30), cw-Inches(1.3), Inches(0.5), t, 16, NAVY, bold=True, align=PP_ALIGN.RIGHT)
    tb, tf = textbox(s, x+Inches(0.28), y+Inches(1.18), cw-Inches(0.5), ch-Inches(1.25))
    add_text(tf, [(desc, 11, GRAY, False)], first=True, line=1.1)
footer(s, 3)

# ============================================================================
# SLIDE 4 — 公司概览与基础积累
# ============================================================================
s = slide(); bg(s)
header(s, "02", "公司概览与基础积累", "定位 · 数据 · 历程 · 资质")
# 一句话定位条
rect(s, Inches(0.6), Inches(1.40), Inches(12.13), Inches(1.02), fill=NAVY, rounded=True, radius=0.08)
rect(s, Inches(0.6), Inches(1.40), Inches(0.10), Inches(1.02), fill=RED)
tb, tf = textbox(s, Inches(0.95), Inches(1.50), Inches(11.5), Inches(0.85), anchor=MSO_ANCHOR.MIDDLE)
add_text(tf, [("一句话定位　", 13, RGBColor(0x6F,0x98,0xE6), True),
              ("无源射频物理AI领军企业", 13, WHITE, True)], first=True, space_after=2)
add_text(tf, [("以自研射频传感芯片为底座，融合边缘AI算力与工业资产大模型，构建「芯片—模组—终端—算法—云端服务」全栈自主可控体系，为人货物场提供「可信·低功耗·近实时」的结构化感知数据。", 11, RGBColor(0xCE,0xDB,0xF5), False)], line=1.15)
# 核心数据 4 KPI
kpis = [("30亿件","/年","芯片封装年产能",PRIMARY),("1,500+","家","全球企业客户",GREEN),
        ("50+","国家/地区","业务覆盖范围",PURPLE),("120+","项","核心技术专利",ORANGE)]
kw = Inches(2.93); kx=Inches(0.6); ky=Inches(2.66)
for i,(n,u,l,c) in enumerate(kpis):
    x=kx+(kw+Inches(0.13))*i
    rect(s, x, ky, kw, Inches(1.30), fill=WHITE, line=CARDLINE, rounded=True, radius=0.10)
    rect(s, x, ky, kw, Inches(0.06), fill=c)
    tb, tf = textbox(s, x, ky+Inches(0.20), kw, Inches(0.62), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(n, 30, c, True, EN), ("  "+u, 11, c, True)], align=PP_ALIGN.CENTER, first=True)
    one_line(s, x, ky+Inches(0.85), kw, Inches(0.32), l, 11, GRAY, bold=True, align=PP_ALIGN.CENTER)
# 发展历程时间轴
one_line(s, Inches(0.6), Inches(4.16), Inches(6), Inches(0.35), "发展历程  Milestones", 14, NAVY, bold=True)
ty = Inches(5.05)
line_seg(s, Inches(0.95), ty+Inches(0.42), Inches(11.4), 0, RGBColor(0xCB,0xD5,0xE6), weight=2.5)
stages = [("2014–2018","创业积累期","RFID封装规模化；电力/零售/医疗头部客户签约",PRIMARY),
          ("2019–2022","技术升级期","「问芯」系列预研；边缘AI团队成型；首批POC通过",BLUE2),
          ("2023–2025","规模验证期","国家级「小巨人」；1,500+客户；30亿件产能建成",GREEN),
          ("2026–2027","IPO冲刺期","Pre-IPO融资（本轮）；量产攀升；港股18C申报",RED)]
tw = Inches(2.78)
for i,(yr,t,d,c) in enumerate(stages):
    x = Inches(0.62)+(tw+Inches(0.13))*i
    oval(s, x+tw/2-Inches(0.09), ty+Inches(0.33), Inches(0.18), Inches(0.18), c)
    pill(s, x+Inches(0.35), ty-Inches(0.02), tw-Inches(0.7), yr, color=c, fs=11, h=Inches(0.32))
    tb, tf = textbox(s, x+Inches(0.08), ty+Inches(0.62), tw-Inches(0.16), Inches(1.0))
    add_text(tf, [(t, 12.5, NAVY, True)], first=True, align=PP_ALIGN.CENTER, space_after=2)
    add_text(tf, [(d, 9.5, GRAY, False)], align=PP_ALIGN.CENTER, line=1.05)
# 资质条
rect(s, Inches(0.6), Inches(6.62), Inches(12.13), Inches(0.42), fill=LIGHTBLUE, rounded=True, radius=0.3)
one_line(s, Inches(0.8), Inches(6.62), Inches(11.8), Inches(0.42),
         "🏅 国家级专精特新重点「小巨人」 ·  省级工程技术研究中心 ·  ISO 9001 / ISO 27001 ·  中国RFID产业联盟核心成员",
         10.5, NAVY, bold=True, align=PP_ALIGN.CENTER)
footer(s, 4)

# ============================================================================
# SLIDE 5 — 核心团队
# ============================================================================
s = slide(); bg(s)
header(s, "03", "核心团队", "三大板块资深人员 · 全链路执行力")
one_line(s, Inches(0.6), Inches(1.40), Inches(12), Inches(0.4),
         "核心团队由 RFID芯片封装 · AI算法 · 行业商业化 三大板块资深人员构成，各领域深耕10年以上",
         12.5, GRAY, bold=False)
team = [
    ("CEO","创始人 / CEO","战略 · 核心客户 · 融资","深耕RFID与物联网10年+；主导0→规模化全程；能源/医疗/制造头部客户网络",PRIMARY),
    ("CTO","CTO 芯片架构","芯片架构 · 技术路线","RFID射频前端与数模混合芯片背景；多款RFID+AI融合芯片流片量产",BLUE2),
    ("AI","AI算法负责人","边缘AI · 工业大模型","端侧AI量产落地经验；低功耗轻量化模型；主导百亿级感知数据集构建",PURPLE),
    ("BD","销售/BD负责人","客户拓展 · 标杆案例","能源/IDC/高端制造渠道深厚；主导多个国家级示范项目落地",GREEN),
    ("OPS","供应链/运营负责人","封装产线 · 量产交付","封装产线运营与成本控制资深；保障30亿件/年产能稳定交付",ORANGE),
]
cw = Inches(2.34); ch=Inches(2.85); x0=Inches(0.6); y0=Inches(2.05); gx=Inches(0.105)
for i,(ab,t,role,d,c) in enumerate(team):
    x=x0+(cw+gx)*i
    rect(s, x, y0, cw, ch, fill=WHITE, line=CARDLINE, rounded=True, radius=0.06)
    rect(s, x, y0, cw, Inches(0.78), fill=c)
    oval(s, x+cw/2-Inches(0.42), y0+Inches(0.40), Inches(0.84), Inches(0.84), WHITE, line=c)
    one_line(s, x+cw/2-Inches(0.42), y0+Inches(0.40), Inches(0.84), Inches(0.84), ab, 17, c, bold=True, align=PP_ALIGN.CENTER, name=EN)
    one_line(s, x+Inches(0.1), y0+Inches(1.30), cw-Inches(0.2), Inches(0.32), t, 13, NAVY, bold=True, align=PP_ALIGN.CENTER)
    one_line(s, x+Inches(0.1), y0+Inches(1.62), cw-Inches(0.2), Inches(0.28), role, 9.5, c, bold=True, align=PP_ALIGN.CENTER)
    line_seg(s, x+Inches(0.35), y0+Inches(1.98), cw-Inches(0.7), 0, CARDLINE, weight=1.0)
    tb, tf = textbox(s, x+Inches(0.18), y0+Inches(2.06), cw-Inches(0.36), Inches(0.75))
    add_text(tf, [(d, 9, GRAY, False)], first=True, line=1.1)
# 顾问团队
rect(s, Inches(0.6), Inches(5.10), Inches(12.13), Inches(1.78), fill=LIGHTBLUE, rounded=True, radius=0.05)
pill(s, Inches(0.85), Inches(5.28), Inches(3.0), "顾问团队（规划引入）", color=NAVY, fs=12)
adv = [("半导体资深顾问","芯片流片 · 封装测试 · 产能排期风险把控"),
       ("工业AI学术顾问","工业资产大模型前沿研究对接，提升技术可信度"),
       ("上市法律顾问 / 保荐行","18C申报合规辅导，资本运作规划"),
       ("战略投资方代表","产业链上下游资源协同，赋能生态拓展")]
aw=Inches(2.86)
for i,(t,d) in enumerate(adv):
    x=Inches(0.85)+(aw+Inches(0.11))*i
    rect(s, x, Inches(5.78), aw, Inches(0.95), fill=WHITE, line=CARDLINE, rounded=True, radius=0.10)
    one_line(s, x+Inches(0.15), Inches(5.86), aw-Inches(0.3), Inches(0.32), "▸ "+t, 11, PRIMARY, bold=True)
    tb, tf = textbox(s, x+Inches(0.15), Inches(6.18), aw-Inches(0.3), Inches(0.5))
    add_text(tf, [(d, 9, GRAY, False)], first=True, line=1.05)
footer(s, 5)

# ============================================================================
# SLIDE 6 — 行业背景与发展趋势
# ============================================================================
s = slide(); bg(s)
header(s, "04", "行业背景与发展趋势", "三大力量共振 · 黄金窗口期 2025–2027")
forces = [
    ("①","政策红利加速释放",PRIMARY,LIGHTBLUE,
     ["工信部多次发文推动RFID与物联网规模化，国产化率快速提升",
      "「新型工业化」将工业物联感知列为数字基础设施核心",
      "数据安全法推动「从源头确权」需求激增，背书硬件级确权"]),
    ("②","三条技术曲线同步交汇",GREEN,GREEN_BG,
     ["RFID侧：国产超高频芯片灵敏度破-24dBm，标签成本<0.3元",
      "边缘AI侧：存算一体 / 低功耗NPU成熟，微瓦级端侧推理可行",
      "大模型侧：垂类大模型规模落地，「可信确权」数据成稀缺瓶颈"]),
    ("③","需求从「识别」升级「认知」",PURPLE,PURPLE_BG,
     ["传统RFID只解决「有没有/在哪里」，客户需数据直入AI决策",
      "单纯识别已无法满足能源/IDC/高端制造智能化转型",
      "供给侧格局重塑期，融合AI成为新差异化维度"]),
]
cw=Inches(3.92); ch=Inches(2.62); x0=Inches(0.6); y0=Inches(1.45); gx=Inches(0.18)
for i,(no,t,c,bgc,items) in enumerate(forces):
    x=x0+(cw+gx)*i
    rect(s, x, y0, cw, ch, fill=WHITE, line=CARDLINE, rounded=True, radius=0.05)
    rect(s, x, y0, cw, Inches(0.62), fill=c)
    one_line(s, x+Inches(0.22), y0, Inches(0.6), Inches(0.62), no, 22, WHITE, bold=True, align=PP_ALIGN.LEFT)
    one_line(s, x+Inches(0.78), y0, cw-Inches(0.9), Inches(0.62), t, 14, WHITE, bold=True, align=PP_ALIGN.LEFT)
    tb, tf = textbox(s, x+Inches(0.25), y0+Inches(0.78), cw-Inches(0.45), ch-Inches(0.9))
    for j,it in enumerate(items):
        add_text(tf, [("●  ", 10, c, True),(it, 10.5, INK, False)], first=(j==0), line=1.12, space_after=8)
# 趋势演变表
one_line(s, Inches(0.6), Inches(4.28), Inches(8), Inches(0.32), "RFID 行业趋势演变  2022 → 2025-2027", 14, NAVY, bold=True)
rows = [("趋势维度","2022年现状","2025–2027年趋势"),
        ("标签单价","0.5–1.0 元/枚","0.3元以下，千亿级部署经济可行"),
        ("芯片功能","单一身份识别","多传感融合 + 边缘AI推理一体化"),
        ("数据价值","原始识别，需二次加工","结构化感知，直接驱动AI决策"),
        ("应用场景","零售、物流为主","能源、IDC、高端制造提速"),
        ("竞争格局","标准RFID厂商为主","融合AI成新差异化，格局重塑")]
ty=Inches(4.70); rh=Inches(0.375); cols_w=[Inches(2.6),Inches(4.0),Inches(5.53)]
cx=Inches(0.6)
for ri,row in enumerate(rows):
    y=ty+rh*ri
    for ci,cell in enumerate(row):
        xx=cx+sum(cols_w[:ci],Emu(0))
        if ri==0:
            rect(s, xx, y, cols_w[ci], rh, fill=NAVY)
            one_line(s, xx+Inches(0.12), y, cols_w[ci]-Inches(0.2), rh, cell, 10.5, WHITE, bold=True)
        else:
            fillc = WHITE if ri%2 else RGBColor(0xF0,0xF4,0xFB)
            rect(s, xx, y, cols_w[ci], rh, fill=fillc, line=CARDLINE, line_w=0.5)
            bold = ci==0
            col = NAVY if ci==0 else (GREEN if ci==2 else GRAY)
            one_line(s, xx+Inches(0.12), y, cols_w[ci]-Inches(0.2), rh, cell, 10, col, bold=bold)
footer(s, 6)

# ============================================================================
# SLIDE 7 — 电力行业深度聚焦
# ============================================================================
s = slide(); bg(s)
header(s, "05", "电力行业深度聚焦", "立芯的「第一主战场」")
rect(s, Inches(0.6), Inches(1.40), Inches(12.13), Inches(0.66), fill=NAVY, rounded=True, radius=0.2)
one_line(s, Inches(0.85), Inches(1.40), Inches(11.6), Inches(0.66),
         "需求确定 × 壁垒可建 × 立芯先发  —— 从2014年电力巡检起家，十年客户与工艺沉淀，冷启动成本极低",
         12.5, WHITE, bold=True, align=PP_ALIGN.CENTER)
colx = [Inches(0.6), Inches(4.62), Inches(8.64)]
colw = Inches(3.78)
heads = [("行业调研","存量资产「全面感知」时代",PRIMARY),
         ("真实需求","电力对射频感知AI的刚需",GREEN),
         ("切入机会","需求确定 · 壁垒可建 · 先发",ORANGE)]
panels = [
 [("🏭 资产规模庞大","输变配资产以万亿计，设备数以亿计，数字化率低"),
  ("📜 政策强力驱动","新型电力系统/数字电网/设备主人制，状态全感知刚需"),
  ("⚠ 运维痛点突出","环境恶劣、人工巡检漏检率高、数据离散难入AI"),
  ("🔒 安全合规严格","关键基础设施，数据可信防篡改、国产自主可控诉求强")],
 [("唯一身份 · 全程溯源","设备唯一标识、自动盘点，告别人工台账"),
  ("无源测温 · 免维护","开关柜/电缆接头测温，免供电，寿命10年+"),
  ("断网边缘AI","地下电缆沟无电无网，独立运行全域无盲区"),
  ("批量快速盘点","仓储备件RFID快速盘点 + 智能管理"),
  ("异常实时预警","工器具/作业身份识别 + 状态监测预警")],
 [("切入点确定","电力巡检为2014起家场景，已签头部客户"),
  ("技术正面匹配","无源·极端环境·确权·AI预警 四大需求高度吻合"),
  ("国产替代窗口","关键基础设施自主可控，打开政策与采购窗口"),
  ("标杆可复制","国网/南网标杆打样，自上而下规模化复制"),
  ("数据飞轮启动点","高价值私有感知数据最密集，大模型最佳起跑赛道")],
]
for ci in range(3):
    x=colx[ci]; t,sub,c=heads[ci]
    pill(s, x, Inches(2.22), colw, t, color=c, fs=13, h=Inches(0.42))
    one_line(s, x, Inches(2.68), colw, Inches(0.3), sub, 9.5, GRAY, bold=True, align=PP_ALIGN.CENTER)
    items=panels[ci]; n=len(items)
    ystart=Inches(3.06); avail=Inches(3.75); ih=Emu(int(avail/n)) 
    for j,(t2,d2) in enumerate(items):
        yy=ystart+Emu(int(avail/n))*j
        hh=Emu(int(avail/n))-Inches(0.08)
        rect(s, x, yy, colw, hh, fill=WHITE, line=CARDLINE, rounded=True, radius=0.12)
        rect(s, x, yy, Inches(0.07), hh, fill=c)
        tb, tf = textbox(s, x+Inches(0.2), yy+Inches(0.06), colw-Inches(0.35), hh-Inches(0.1), anchor=MSO_ANCHOR.MIDDLE)
        add_text(tf, [(("✓ " if ci==2 else "")+t2, 11, NAVY, True)], first=True, space_after=1, line=1.0)
        add_text(tf, [(d2, 9, GRAY, False)], line=1.0)
footer(s, 7)

# ============================================================================
# SLIDE 8 — 具身智能机器人（新项目）
# ============================================================================
s = slide(); bg(s)
header(s, "06", "立芯具身智能机器人", "面向电力行业的新项目 · 第二增长曲线")
tb, tf = textbox(s, Inches(0.6), Inches(1.42), Inches(12.13), Inches(0.72), anchor=MSO_ANCHOR.MIDDLE)
add_text(tf, [("在「射感芯算」全栈能力之上，让机器人", 12, INK, False),
              ("「带着射频感知 + 边缘AI」", 12, PRIMARY, True),
              ("走进变电站、开关柜与电缆隧道，实现从『感知数据』到『自主行动』的闭环延伸。", 12, INK, False)], first=True, line=1.2)
# 左：为什么是立芯 4 reasons
pill(s, Inches(0.6), Inches(2.30), Inches(4.2), "为什么是立芯来做？", color=NAVY, fs=13)
why=[("感知底座现成","无源多传感融合芯片+边缘AI，身份/温度/震动/位移感知，无需外购",PRIMARY),
     ("行业Know-how沉淀","十年电力数据与头部客户，机器人「懂电力」非通用本体",GREEN),
     ("数据飞轮协同","现场数据反哺大模型，模型赋能决策，「芯—模—机」三位一体",PURPLE),
     ("估值想象空间","从卖芯片/数据延伸到卖具身智能服务，抬升成长天花板",ORANGE)]
yy=Inches(2.84)
for i,(t,d,c) in enumerate(why):
    h=Inches(0.94); y=yy+(h+Inches(0.11))*i
    rect(s, Inches(0.6), y, Inches(5.9), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.08)
    icon_box(s, Inches(0.78), y+Inches(0.20), Inches(0.54), str(i+1), c, LIGHTBLUE if c==PRIMARY else (GREEN_BG if c==GREEN else (PURPLE_BG if c==PURPLE else RGBColor(0xFD,0xF3,0xE5))), fs=20)
    one_line(s, Inches(1.5), y+Inches(0.12), Inches(4.8), Inches(0.34), t, 13, NAVY, bold=True)
    tb, tf = textbox(s, Inches(1.5), y+Inches(0.46), Inches(4.85), Inches(0.42))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.05)
# 右：应用方向
pill(s, Inches(6.9), Inches(2.30), Inches(4.2), "应用方向（规划中）", color=GREEN, fs=13)
apps=[("🤖 变电站智能巡检","自动识别设备身份、读取无源传感、AI预警温升缺陷"),
      ("⚡ 开关柜带电检测","进入密闭高压区，接点测温/局放检测，保障人员安全"),
      ("🛤 电缆隧道巡检","无网自主导航+边缘AI判别隐患，覆盖极端环境"),
      ("🛠 应急操作辅助","倒闸操作辅助、缺陷处置，提升运维效率与响应")]
yy=Inches(2.84)
for i,(t,d) in enumerate(apps):
    h=Inches(0.94); y=yy+(h+Inches(0.11))*i
    rect(s, Inches(6.9), y, Inches(5.83), h, fill=GREEN_BG, line=RGBColor(0xCB,0xE7,0xDB), rounded=True, radius=0.08)
    one_line(s, Inches(7.12), y+Inches(0.12), Inches(5.5), Inches(0.34), t, 13, NAVY, bold=True)
    tb, tf = textbox(s, Inches(7.12), y+Inches(0.46), Inches(5.5), Inches(0.42))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.05)
# 底部敬请期待
rect(s, Inches(0.6), Inches(6.62), Inches(12.13), Inches(0.42), fill=NAVY, rounded=True, radius=0.3)
one_line(s, Inches(0.6), Inches(6.62), Inches(12.13), Inches(0.42),
         "⏳ 当前处于立项与早期预研阶段，作为本轮融资后中长期战略储备，与「问芯」硬件、工业大模型形成「芯—模—机」协同生态 —— 敬请期待",
         10.5, WHITE, bold=True, align=PP_ALIGN.CENTER)
footer(s, 8)

# ============================================================================
# SLIDE 9 — 市场空间 TAM / SAM / SOM
# ============================================================================
s = slide(); bg(s)
header(s, "07", "市场空间 TAM / SAM / SOM", "两大市场交集处的蓝海")
# 左：漏斗（三层梯形）
cx = Inches(3.55); top=Inches(1.75)
funnel = [("TAM","全球边缘AI芯片 ≈ 122亿美元\n中国RFID市场 ≈ 800亿元",PRIMARY,Inches(5.4)),
          ("SAM","工业「无源感知+AI升级」细分\n约 200–300 亿元",BLUE2,Inches(4.0)),
          ("SOM","立芯5年可转化份额\n约 20–30 亿元",GREEN,Inches(2.5))]
fy=top
for i,(lab,desc,c,w) in enumerate(funnel):
    h=Inches(1.30)
    x=cx - w/2
    shp = s.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, fy, w, h)
    shp.adjustments[0]=0.28
    shp.rotation=180
    solid(shp,c); no_line(shp); shadow_off(shp)
    tb, tf = textbox(s, x, fy+Inches(0.18), w, h-Inches(0.3), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(lab, 17, WHITE, True, EN)], first=True, align=PP_ALIGN.CENTER, space_after=2)
    for ln in desc.split("\n"):
        add_text(tf, [(ln, 9.5, WHITE, False)], align=PP_ALIGN.CENTER, line=1.0)
    fy = fy + h + Inches(0.12)
one_line(s, Inches(0.6), Inches(5.95), Inches(6), Inches(0.3), "数据来源：ABI Research / IDC / 赛迪顾问（2025）", 9, GRAY, bold=False)
# 右：细分赛道说明 + 三步走
rect(s, Inches(6.95), Inches(1.70), Inches(5.78), Inches(1.95), fill=NAVY, rounded=True, radius=0.05)
one_line(s, Inches(7.2), Inches(1.85), Inches(5.3), Inches(0.34), "聚焦「交集地带」蓝海", 14, WHITE, bold=True)
tb, tf = textbox(s, Inches(7.2), Inches(2.28), Inches(5.35), Inches(1.3))
add_text(tf, [("不在百亿RFID红海或千亿AI芯片红海正面竞争，而填补：", 10.5, RGBColor(0xC9,0xD7,0xF2), False)], first=True, line=1.2, space_after=4)
add_text(tf, [("✗ ", 11, RED, True),("现有RFID「有身份无智能」", 10.5, WHITE, True)], line=1.2, space_after=3)
add_text(tf, [("✗ ", 11, RED, True),("现有边缘AI「有智能无身份、无源难部署」", 10.5, WHITE, True)], line=1.2, space_after=3)
add_text(tf, [("✓ ", 11, GREEN, True),("竞争白热化程度低，先发优势显著", 10.5, RGBColor(0x9D,0xE8,0xC8), True)], line=1.2)
# 三步走路径
one_line(s, Inches(6.95), Inches(3.95), Inches(6), Inches(0.32), "市场扩张三步走（SOM 目标）", 13, NAVY, bold=True)
steps=[("2026–2027","能源电力 · 数据中心\n「问芯」打开示范场景","SOM 3亿元",PRIMARY),
       ("2027–2028","横向复制智能制造 · 城市基建\n大模型SaaS规模商业化","SOM 10亿元",GREEN),
       ("2029+（上市后）","港股品牌背书\n海外50+国覆盖深化","国际 20亿元+",PURPLE)]
sy=Inches(4.38)
for i,(yr,d,tgt,c) in enumerate(steps):
    h=Inches(0.78); y=sy+(h+Inches(0.10))*i
    rect(s, Inches(6.95), y, Inches(5.78), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.08)
    rect(s, Inches(6.95), y, Inches(1.5), h, fill=c, rounded=True, radius=0.10)
    rect(s, Inches(7.35), y, Inches(0.15), h, fill=c)
    one_line(s, Inches(6.95), y, Inches(1.5), h, yr, 10.5, WHITE, bold=True, align=PP_ALIGN.CENTER)
    tb, tf = textbox(s, Inches(8.6), y+Inches(0.08), Inches(2.5), h-Inches(0.16), anchor=MSO_ANCHOR.MIDDLE)
    for j,ln in enumerate(d.split("\n")):
        add_text(tf, [(ln, 9.5, INK, False)], first=(j==0), line=1.05)
    one_line(s, Inches(11.2), y, Inches(1.45), h, tgt, 12, c, bold=True, align=PP_ALIGN.CENTER)
footer(s, 9)

# ============================================================================
# SLIDE 10 — 行业痛点与解决方案（红 vs 绿）
# ============================================================================
s = slide(); bg(s)
header(s, "08", "行业痛点与解决方案", "从「分离感知」到「一体化物理AI」")
# 痛点区
pill(s, Inches(0.6), Inches(1.45), Inches(4.6), "工业物联感知 · 四大核心痛点", color=RED, fs=13)
pains=[("极端场景无法覆盖","地下/密闭/高速移动无供电无网络，传统方案部署难"),
       ("数据孤岛分离","射频身份与设备状态分属两套系统，无法融合"),
       ("数据难以确权","视觉/传感数据难硬件确权，无法满足大模型合规"),
       ("无法支撑AI决策","原始识别数据需二次加工，运维成本高，决策无依据")]
pw=Inches(2.93)
for i,(t,d) in enumerate(pains):
    x=Inches(0.6)+(pw+Inches(0.12))*i
    rect(s, x, Inches(1.95), pw, Inches(1.55), fill=RED_BG, line=RGBColor(0xF1,0xC9,0xC9), rounded=True, radius=0.07)
    one_line(s, x, Inches(2.05), pw, Inches(0.5), "✗", 22, RED, bold=True, align=PP_ALIGN.CENTER)
    one_line(s, x+Inches(0.12), Inches(2.50), pw-Inches(0.24), Inches(0.34), t, 12, RED, bold=True, align=PP_ALIGN.CENTER)
    tb, tf = textbox(s, x+Inches(0.18), Inches(2.86), pw-Inches(0.36), Inches(0.58))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, align=PP_ALIGN.CENTER, line=1.1)
# VS 中线
oval(s, Inches(6.3), Inches(3.62), Inches(0.74), Inches(0.74), NAVY)
one_line(s, Inches(6.3), Inches(3.62), Inches(0.74), Inches(0.74), "VS", 16, WHITE, bold=True, align=PP_ALIGN.CENTER, name=EN)
# 解决方案区
pill(s, Inches(0.6), Inches(4.55), Inches(5.4), "立芯方案：一体化物理AI · 四维升级", color=GREEN, fs=13)
sols=[("物理感知维度扩展","无源多传感一标签多态；覆盖极端场景；寿命10年+"),
      ("边缘AI实时推理","端侧信号处理；百毫秒响应；云端成本降90%"),
      ("硬件级数据确权","数据绑定RFID唯一编码，防篡改可溯源，满足合规"),
      ("工业大模型决策","百亿级私有数据训练，输出可执行决策建议")]
for i,(t,d) in enumerate(sols):
    x=Inches(0.6)+(pw+Inches(0.12))*i
    rect(s, x, Inches(5.05), pw, Inches(1.55), fill=GREEN_BG, line=RGBColor(0xC2,0xE6,0xD4), rounded=True, radius=0.07)
    one_line(s, x, Inches(5.15), pw, Inches(0.5), "✓", 22, GREEN, bold=True, align=PP_ALIGN.CENTER)
    one_line(s, x+Inches(0.12), Inches(5.60), pw-Inches(0.24), Inches(0.34), t, 12, GREEN, bold=True, align=PP_ALIGN.CENTER)
    tb, tf = textbox(s, x+Inches(0.18), Inches(5.96), pw-Inches(0.36), Inches(0.58))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, align=PP_ALIGN.CENTER, line=1.1)
# 核心逻辑条
rect(s, Inches(0.6), Inches(6.64), Inches(12.13), Inches(0.40), fill=NAVY, rounded=True, radius=0.3)
one_line(s, Inches(0.6), Inches(6.64), Inches(12.13), Inches(0.40),
         "核心逻辑：在「物理接触点」直接产生可信、结构化、带场景标签的数据，打通「感知 → 确权 → 推理 → 决策」四个割裂环节",
         10.5, WHITE, bold=True, align=PP_ALIGN.CENTER)
footer(s, 10)

# ============================================================================
# SLIDE 11 — 核心技术「射感芯算」全栈自研
# ============================================================================
s = slide(); bg(s)
header(s, "09", "核心技术「射感芯算」", "四层全栈自研 · 从底层芯片到上层大模型")
# 左：四层链路（自底向上堆叠）
layers=[("Layer 4","工业资产大模型","百亿级私有数据训练；资产链路推演/故障根因/库存调度；数据飞轮壁垒持续加深",PURPLE),
        ("Layer 3","全栈AI算法体系","降噪/防碰撞/状态识别/异常预测四类算法；场景深度适配；误报↓50%，预警提前数小时",ORANGE),
        ("Layer 2","端边融合AI算力","自研RFID+AI融合芯片；端侧处理超90%；百毫秒响应；断网独立；云端成本大降",BLUE2),
        ("Layer 1","无源多传感融合芯片","免供电集成温湿/震动/应力/位移；寿命10年+；极端场景识别率↑60%，漏读↓80%",PRIMARY)]
lx=Inches(0.6); lw=Inches(6.7); ly=Inches(1.55); lh=Inches(1.18); gap=Inches(0.13)
for i,(lab,t,d,c) in enumerate(layers):
    y=ly+(lh+gap)*i
    indent=Inches(0.0)+Inches(0.28)*i
    rect(s, lx+indent, y, lw-indent, lh, fill=WHITE, line=CARDLINE, rounded=True, radius=0.06)
    rect(s, lx+indent, y, Inches(1.55), lh, fill=c, rounded=True, radius=0.06)
    rect(s, lx+indent+Inches(0.7), y, Inches(0.85), lh, fill=c)
    tb, tf = textbox(s, lx+indent, y+Inches(0.18), Inches(1.55), lh-Inches(0.3), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(lab, 12, WHITE, True, EN)], first=True, align=PP_ALIGN.CENTER, space_after=2)
    one_line(s, lx+indent+Inches(1.7), y+Inches(0.10), lw-indent-Inches(1.9), Inches(0.38), t, 13.5, NAVY, bold=True)
    tb, tf = textbox(s, lx+indent+Inches(1.72), y+Inches(0.46), lw-indent-Inches(1.95), lh-Inches(0.55), anchor=MSO_ANCHOR.TOP)
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.08)
# 上行箭头标识
one_line(s, Inches(0.6), Inches(6.78), Inches(6.7), Inches(0.32), "▲ 软硬件深度协同 · 全栈自主可控 · 120+ 项核心专利", 11, PRIMARY, bold=True, align=PP_ALIGN.CENTER)
# 右：四维对比
pill(s, Inches(7.55), Inches(1.55), Inches(5.18), "技术路线四维对比", color=NAVY, fs=13)
comp=[("对比维度","传统RFID","有源边缘AI","立芯射感AI"),
      ("感知能力","单一身份","图像视频","身份+状态+预判"),
      ("供电需求","无源单一","持续有源","无源 · 零运维"),
      ("极端场景","无AI","有盲区","全域覆盖"),
      ("AI能力","无/极弱","通用弱适配","端+云双层"),
      ("数据可信","基础确权","难确权","硬件级确权"),
      ("综合成本","低/价值低","高","低70%全覆盖")]
ty=Inches(2.05); rh=Inches(0.605); cw0=Inches(1.18); cw1=Inches(1.18); cw2=Inches(1.30); cw3=Inches(1.52)
cws=[cw0,cw1,cw2,cw3]; cx=Inches(7.55)
for ri,row in enumerate(comp):
    y=ty+rh*ri
    for ci,cell in enumerate(row):
        xx=cx+sum(cws[:ci],Emu(0))
        if ri==0:
            fillc = NAVY if ci<3 else GREEN
            rect(s, xx, y, cws[ci], rh, fill=fillc)
            one_line(s, xx+Inches(0.04), y, cws[ci]-Inches(0.06), rh, cell, 9, WHITE, bold=True, align=PP_ALIGN.CENTER, line=1.0)
        else:
            last = ci==3
            fillc = RGBColor(0xEC,0xF6,0xF1) if last else (WHITE if ri%2 else RGBColor(0xF0,0xF4,0xFB))
            rect(s, xx, y, cws[ci], rh, fill=fillc, line=CARDLINE, line_w=0.5)
            col = GREEN if last else (NAVY if ci==0 else GRAY)
            one_line(s, xx+Inches(0.04), y, cws[ci]-Inches(0.06), rh, cell, 8.5, col, bold=(ci==0 or last), align=PP_ALIGN.CENTER, line=1.0)
footer(s, 11)

# ============================================================================
# SLIDE 12 — 产品矩阵与路线图
# ============================================================================
s = slide(); bg(s)
header(s, "10", "产品矩阵与路线图", "三层增长曲线 · 金字塔产品体系")
# 左：金字塔（三层倒梯形堆叠）
pill(s, Inches(0.6), Inches(1.50), Inches(5.6), "三层增长曲线（金字塔型）", color=NAVY, fs=13)
pyr=[("增值层 · AI服务",PURPLE,Inches(3.6),"工业资产大模型SaaS · 数据接口协议授权 · 联合交付分成","订阅制·高毛利·估值升维关键"),
     ("方案层 · 系统方案",BLUE2,Inches(4.8),"智能读写终端 · 无人机巡检系统 · 资产管理平台(问芯-E)","项目制+标准化·高毛利·粘性强"),
     ("基础层 · 硬件底座",PRIMARY,Inches(6.0),"无源智能传感标签(问芯-S/P) · AI射频读写模组 · 高增益天线","按颗/批量·30亿件产能·成本极强")]
py=Inches(2.05); cx=Inches(3.5)
for i,(t,c,w,prod,model) in enumerate(pyr):
    h=Inches(1.30); x=cx-w/2; y=py+(h+Inches(0.12))*i
    shp=s.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w, h)
    shp.adjustments[0]=0.22; shp.rotation=180
    solid(shp,c); no_line(shp); shadow_off(shp)
    tb, tf = textbox(s, x, y+Inches(0.16), w, h-Inches(0.28), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(t, 14, WHITE, True)], first=True, align=PP_ALIGN.CENTER, space_after=2)
    add_text(tf, [(prod, 9, WHITE, False)], align=PP_ALIGN.CENTER, line=1.0, space_after=1)
    add_text(tf, [(model, 8.5, RGBColor(0xE6,0xEE,0xFB), False)], align=PP_ALIGN.CENTER, line=1.0)
# 右：三年路线图
pill(s, Inches(7.0), Inches(1.50), Inches(5.7), "三年产品路线图", color=GREEN, fs=13)
road=[("验证期","2026 H2（融资后）","「问芯」量产；3-5标杆POC","问芯-S量产版 · POC报告 · 平台Beta",PRIMARY),
      ("攀升期","2027年","量产良率稳定；批量复购；18C申报","问芯-P/E上市 · 10+案例 · 申报材料",BLUE2),
      ("生态期","2028年+（上市后）","数据底座网络效应；国际复制","大模型联合方案 · 协议标准化 · 50+国",PURPLE)]
ry=Inches(2.05)
line_seg(s, Inches(7.35), ry+Inches(0.1), 0, Inches(4.0), RGBColor(0xCB,0xD5,0xE6), weight=2.5)
for i,(t,yr,goal,deliver,c) in enumerate(road):
    h=Inches(1.36); y=ry+(h+Inches(0.13))*i
    oval(s, Inches(7.22), y+Inches(0.20), Inches(0.26), Inches(0.26), c, line=WHITE)
    rect(s, Inches(7.75), y, Inches(4.97), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.07)
    rect(s, Inches(7.75), y, Inches(0.07), h, fill=c)
    one_line(s, Inches(7.95), y+Inches(0.12), Inches(2.0), Inches(0.34), t, 13, c, bold=True)
    one_line(s, Inches(9.9), y+Inches(0.12), Inches(2.75), Inches(0.34), yr, 10.5, GRAY, bold=True, align=PP_ALIGN.RIGHT)
    tb, tf = textbox(s, Inches(7.95), y+Inches(0.52), Inches(4.7), h-Inches(0.6))
    add_text(tf, [("目标　", 9.5, NAVY, True),(goal, 9.5, INK, False)], first=True, line=1.1, space_after=3)
    add_text(tf, [("交付　", 9.5, GREEN, True),(deliver, 9.5, GRAY, False)], line=1.1)
footer(s, 12)

# ============================================================================
# SLIDE 13 — 标杆客户与落地案例
# ============================================================================
s = slide(); bg(s)
header(s, "11", "标杆客户与落地案例", "世界500强深度合作 · 量化成果")
kpis=[("1,500+","家","全球企业客户",PRIMARY),("300+","个","大型工业项目落地",GREEN),
      ("40%+","","平均降低运维成本",PURPLE),("60%+","","平均提升管理效率",ORANGE)]
kw=Inches(2.93)
for i,(n,u,l,c) in enumerate(kpis):
    x=Inches(0.6)+(kw+Inches(0.13))*i
    rect(s, x, Inches(1.45), kw, Inches(1.16), fill=WHITE, line=CARDLINE, rounded=True, radius=0.1)
    rect(s, x, Inches(1.45), kw, Inches(0.06), fill=c)
    tb, tf = textbox(s, x, Inches(1.60), kw, Inches(0.6), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(n, 28, c, True, EN),("  "+u, 11, c, True)], first=True, align=PP_ALIGN.CENTER)
    one_line(s, x, Inches(2.20), kw, Inches(0.32), l, 11, GRAY, bold=True, align=PP_ALIGN.CENTER)
# 四大场景案例
cases=[("能源电力","🔌","国家电网 · 南方电网","开关柜/储能/光伏实时监测；AI预警温升、非法操作、结构损耗",[("巡检效率","↑80%"),("故障响应","↓70%")],PRIMARY),
       ("数据中心","🖥","华为 · 腾讯 等IDC","服务器/光模块/线缆全资产标签；实时定位、链路监测、主动预警",[("盘点效率","↑90%"),("准确率","→100%")],GREEN),
       ("智能制造","🏭","宝马汽车 · 头部装备","原材料/在制品/工装夹具追踪；震动温度监测；大模型优化调度",[("夹具丢失","↓85%"),("实时性","↑90%")],PURPLE),
       ("城市基建","🏙","市政基建 · 管网单位","地下管网/井盖/隧道无源感知；位移渗漏前置预警，全覆盖",[("部署成本","↓70%"),("运维成本","↓90%")],ORANGE)]
cw=Inches(2.93); cy=Inches(2.85)
for i,(t,ic,cust,d,metrics,c) in enumerate(cases):
    x=Inches(0.6)+(cw+Inches(0.13))*i
    rect(s, x, cy, cw, Inches(3.35), fill=WHITE, line=CARDLINE, rounded=True, radius=0.05)
    rect(s, x, cy, cw, Inches(0.62), fill=c)
    one_line(s, x+Inches(0.18), cy, Inches(0.6), Inches(0.62), ic, 20, WHITE, bold=True)
    one_line(s, x+Inches(0.7), cy, cw-Inches(0.8), Inches(0.62), t, 14, WHITE, bold=True)
    one_line(s, x+Inches(0.18), cy+Inches(0.72), cw-Inches(0.3), Inches(0.3), cust, 10, NAVY, bold=True)
    tb, tf = textbox(s, x+Inches(0.18), cy+Inches(1.08), cw-Inches(0.36), Inches(1.1))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.15)
    for j,(ml,mv) in enumerate(metrics):
        yy=cy+Inches(2.28)+Inches(0.50)*j
        rect(s, x+Inches(0.18), yy, cw-Inches(0.36), Inches(0.42), fill=LIGHTBLUE if c==PRIMARY else (GREEN_BG if c==GREEN else (PURPLE_BG if c==PURPLE else RGBColor(0xFD,0xF3,0xE5))), rounded=True, radius=0.2)
        one_line(s, x+Inches(0.32), yy, Inches(1.4), Inches(0.42), ml, 10, INK, bold=False)
        one_line(s, x+Inches(1.3), yy, cw-Inches(1.5), Inches(0.42), mv, 13, c, bold=True, align=PP_ALIGN.RIGHT)
# 合作伙伴条
rect(s, Inches(0.6), Inches(6.42), Inches(12.13), Inches(0.42), fill=NAVY, rounded=True, radius=0.2)
one_line(s, Inches(0.6), Inches(6.42), Inches(12.13), Inches(0.42),
         "生态伙伴：国家电网 · 华为 · 宝马汽车 · 菜鸟网络 · 京东物流 等世界500强  |  覆盖工业物联网/智慧能源/智慧工厂主流SI渠道",
         10, WHITE, bold=True, align=PP_ALIGN.CENTER)
footer(s, 13)

# ============================================================================
# SLIDE 14 — 商业模式
# ============================================================================
s = slide(); bg(s)
header(s, "12", "商业模式", "卖硬件 → 卖方案 → 卖AI服务")
# 左：四步付费路径
pill(s, Inches(0.6), Inches(1.50), Inches(5.0), "典型客户付费路径 · LTV提升", color=NAVY, fs=13)
path=[("1","硬件首单","采购芯片/标签/网关完成部署，获硬件收入+场景验证",PRIMARY),
      ("2","数据订阅续费","接入工业大模型SaaS，按节点/数据量年度订阅，高毛利经常性收入",GREEN),
      ("3","解决方案深化","标准化方案后联合交付/复制，按项目/使用量分成",BLUE2),
      ("4","生态锁定","开放确权数据接口协议，轻资产平台收入+生态深度绑定",PURPLE)]
yy=Inches(2.05)
for i,(no,t,d,c) in enumerate(path):
    h=Inches(1.0); y=yy+(h+Inches(0.12))*i
    rect(s, Inches(0.6), y, Inches(6.0), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.07)
    oval(s, Inches(0.78), y+Inches(0.26), Inches(0.5), Inches(0.5), c)
    one_line(s, Inches(0.78), y+Inches(0.26), Inches(0.5), Inches(0.5), no, 18, WHITE, bold=True, align=PP_ALIGN.CENTER, name=EN)
    one_line(s, Inches(1.45), y+Inches(0.13), Inches(5.0), Inches(0.34), "第"+no+"步　"+t, 13, NAVY, bold=True)
    tb, tf = textbox(s, Inches(1.45), y+Inches(0.48), Inches(4.95), Inches(0.46))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.05)
    if i<3:
        ar=s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(1.0), y+h-Inches(0.02), Inches(0.18), Inches(0.16))
        solid(ar, RGBColor(0xC8,0xD2,0xE2)); no_line(ar); shadow_off(ar)
# 右：收入结构演变（饼图 第1年 vs 第5年）
pill(s, Inches(7.0), Inches(1.50), Inches(5.7), "收入结构演变 · 向软件化升维", color=GREEN, fs=13)
# 第1年饼图
cd1=CategoryChartData(); cd1.categories=["硬件销售","SaaS/方案"]
cd1.add_series("第1年",(90,10))
gf=s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(7.0), Inches(2.05), Inches(2.85), Inches(2.55), cd1).chart
gf.has_legend=False; gf.has_title=True; gf.chart_title.text_frame.text="第1年"
gf.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(11)
gf.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=NAVY
plot=gf.plots[0]; plot.has_data_labels=True
plot.data_labels.show_percentage=True; plot.data_labels.show_value=False
plot.data_labels.number_format='0%'; plot.data_labels.number_format_is_linked=False
plot.data_labels.font.size=Pt(10); plot.data_labels.font.color.rgb=WHITE; plot.data_labels.font.bold=True
pts=plot.series[0].points
pts[0].format.fill.solid(); pts[0].format.fill.fore_color.rgb=RGBColor(0xC0,0xCB,0xDE)
pts[1].format.fill.solid(); pts[1].format.fill.fore_color.rgb=GREEN
# 第5年饼图
cd2=CategoryChartData(); cd2.categories=["硬件40%","SaaS订阅30%","方案20%","授权10%"]
cd2.add_series("第5年",(40,30,20,10))
gf2=s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(9.9), Inches(2.05), Inches(2.85), Inches(2.55), cd2).chart
gf2.has_legend=False; gf2.has_title=True; gf2.chart_title.text_frame.text="第5年"
gf2.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(11)
gf2.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb=NAVY
p2=gf2.plots[0]; p2.has_data_labels=True; p2.data_labels.show_percentage=True
p2.data_labels.number_format='0%'; p2.data_labels.number_format_is_linked=False
p2.data_labels.font.size=Pt(9); p2.data_labels.font.color.rgb=WHITE; p2.data_labels.font.bold=True
cols5=[PRIMARY,GREEN,BLUE2,ORANGE]
for i,pt in enumerate(p2.series[0].points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb=cols5[i]
# 图例
leg=[("硬件",RGBColor(0xC0,0xCB,0xDE)),("SaaS订阅",GREEN),("方案",BLUE2),("授权",ORANGE)]
lx=Inches(7.0)
for i,(t,c) in enumerate(leg):
    x=lx+Inches(1.45)*i
    rect(s, x, Inches(4.7), Inches(0.18), Inches(0.18), fill=c)
    one_line(s, x+Inches(0.24), Inches(4.62), Inches(1.2), Inches(0.3), t, 9.5, INK, bold=False)
# 说明卡
rect(s, Inches(7.0), Inches(5.15), Inches(5.73), Inches(1.55), fill=NAVY, rounded=True, radius=0.05)
tb, tf = textbox(s, Inches(7.25), Inches(5.32), Inches(5.25), Inches(1.3), anchor=MSO_ANCHOR.MIDDLE)
add_text(tf, [("收入升维逻辑", 13, RGBColor(0x7E,0xA6,0xF0), True)], first=True, space_after=4)
add_text(tf, [("硬件销售为主（90%）→ 第5年硬件40% / SaaS30% / 方案20% / 授权10%。", 10.5, WHITE, False)], line=1.25, space_after=3)
add_text(tf, [("SaaS订阅占比持续提升，契合资本市场对AI公司「软件化、经常性收入」估值逻辑，是 P/S 倍数提升核心驱动。", 10.5, RGBColor(0xC9,0xD7,0xF2), False)], line=1.25)
footer(s, 14)

# ============================================================================
# SLIDE 15 — 竞争格局分析
# ============================================================================
s = slide(); bg(s)
header(s, "13", "竞争格局分析", "差异化蓝海，而非红海")
rect(s, Inches(0.6), Inches(1.42), Inches(12.13), Inches(0.58), fill=NAVY, rounded=True, radius=0.2)
one_line(s, Inches(0.85), Inches(1.42), Inches(11.6), Inches(0.58),
         "当前市场尚无完全对标「无源射频感知AI全栈」定位的成熟竞品 —— 立芯卡位结构性空白", 12, WHITE, bold=True, align=PP_ALIGN.CENTER)
# 对比矩阵
matrix=[("维度","立芯科技「问芯」","传统RFID厂商","边缘AI芯片厂商","工业IoT平台"),
        ("核心能力","RFID确权+边缘AI+大模型一体化","RFID识别为主，缺端侧智能","边缘智能强，缺无源确权","平台集成，依赖第三方硬件"),
        ("供电方式","无源/微功耗，免电池","无源，部署成本低","普遍有源，运维成本高","依赖前端硬件"),
        ("数据可信","硬件级确权，防篡改溯源","基础确权，无AI预处理","依赖外部传感器","软件层确权，硬件背书弱"),
        ("AI能力","端侧+云端双层+工业大模型","无或极弱","通用算法强，行业适配弱","通用平台，定制成本高"),
        ("极端场景","地下/密闭/高速全覆盖","覆盖好，但无AI","受供电限制有盲区","前端硬件决定边界"),
        ("全栈壁垒","芯片+算法+大模型全自研","硬件为主，算法弱","算法强，射频工艺弱","软件强，硬件外购")]
ty=Inches(2.18); rh=Inches(0.46)
cws=[Inches(1.35),Inches(3.18),Inches(2.55),Inches(2.55),Inches(2.50)]
cx=Inches(0.6)
for ri,row in enumerate(matrix):
    y=ty+rh*ri
    for ci,cell in enumerate(row):
        xx=cx+sum(cws[:ci],Emu(0))
        if ri==0:
            fillc = PRIMARY if ci==1 else NAVY
            rect(s, xx, y, cws[ci], rh, fill=fillc)
            one_line(s, xx+Inches(0.06), y, cws[ci]-Inches(0.1), rh, cell, 9.5, WHITE, bold=True, align=PP_ALIGN.CENTER, line=1.0)
        else:
            hl = ci==1
            fillc = LIGHTBLUE if hl else (WHITE if ri%2 else RGBColor(0xF1,0xF4,0xFA))
            rect(s, xx, y, cws[ci], rh, fill=fillc, line=CARDLINE, line_w=0.5)
            col = PRIMARY if hl else (NAVY if ci==0 else GRAY)
            mark = ("✓ " if hl else "")
            one_line(s, xx+Inches(0.08), y, cws[ci]-Inches(0.14), rh, mark+cell, 8.7, col, bold=(ci==0 or hl), align=(PP_ALIGN.LEFT if ci>0 else PP_ALIGN.CENTER), line=1.0)
# 四重护城河
moats=[("技术与专利","全链路自研+120+专利，复制成本极高",PRIMARY),
       ("封装工艺","10年积累，晶圆级良率，30亿件产能",GREEN),
       ("数据飞轮","百亿级私有数据，部署越多模型越准",PURPLE),
       ("客户生态","1,500+客户+500强背书，冷启动成本低",ORANGE)]
mw=Inches(2.93); my=Inches(5.62)
one_line(s, Inches(0.6), Inches(5.28), Inches(6), Inches(0.3), "四重竞争护城河", 13, NAVY, bold=True)
for i,(t,d,c) in enumerate(moats):
    x=Inches(0.6)+(mw+Inches(0.13))*i
    rect(s, x, my, mw, Inches(1.18), fill=WHITE, line=CARDLINE, rounded=True, radius=0.08)
    rect(s, x, my, mw, Inches(0.06), fill=c)
    one_line(s, x+Inches(0.15), my+Inches(0.14), mw-Inches(0.3), Inches(0.32), "🛡 "+t, 12, c, bold=True)
    tb, tf = textbox(s, x+Inches(0.18), my+Inches(0.50), mw-Inches(0.36), Inches(0.6))
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.1)
footer(s, 15)

# ============================================================================
# SLIDE 16 — 财务数据与预测
# ============================================================================
s = slide(); bg(s)
header(s, "14", "财务数据与预测", "2027 盈亏平衡 · 软件化升维")
# KPI strip
fin=[("1.15亿","2025年营收",GRAY),("7.3亿","2028F营收",PRIMARY),("45%","2028F毛利率",GREEN),("1亿+","2028F净利润",ORANGE)]
kw=Inches(2.93)
for i,(n,l,c) in enumerate(fin):
    x=Inches(0.6)+(kw+Inches(0.13))*i
    rect(s, x, Inches(1.42), kw, Inches(0.92), fill=WHITE, line=CARDLINE, rounded=True, radius=0.1)
    tb, tf = textbox(s, x, Inches(1.50), kw, Inches(0.58), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(n, 23, c, True, EN)], first=True, align=PP_ALIGN.CENTER)
    one_line(s, x, Inches(2.04), kw, Inches(0.26), l, 10.5, GRAY, bold=True, align=PP_ALIGN.CENTER)
# 左图：营收构成 stacked column 2026-2028F
pill(s, Inches(0.6), Inches(2.55), Inches(5.6), "营收构成预测（万元）", color=NAVY, fs=12)
cd=CategoryChartData(); cd.categories=["2026F","2027F","2028F"]
cd.add_series("硬件/标签",(24000,35000,52000))
cd.add_series("SaaS订阅",(1000,5000,15000))
cd.add_series("感知终端",(500,2000,6000))
gframe=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.55), Inches(3.0), Inches(5.7), Inches(3.55), cd)
ch=gframe.chart
set_series_colors(ch.plots[0], [PRIMARY, GREEN, ORANGE])
style_chart(ch, font_sz=9, legend=True)
ch.value_axis.has_major_gridlines=True
ch.value_axis.major_gridlines.format.line.color.rgb=RGBColor(0xEC,0xEF,0xF4)
ch.value_axis.major_gridlines.format.line.width=Pt(0.5)
# 右图：毛利率与净利润
pill(s, Inches(6.95), Inches(2.55), Inches(5.7), "毛利率提升 · 盈亏平衡路径", color=GREEN, fs=12)
cd2=CategoryChartData(); cd2.categories=["2023","2024","2025","2026F","2027F","2028F"]
cd2.add_series("毛利率(%)",(20,21,22,30,38,45))
gframe2=s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(6.9), Inches(3.0), Inches(5.85), Inches(2.55), cd2)
ch2=gframe2.chart
ser=ch2.plots[0].series[0]
ser.format.line.color.rgb=GREEN; ser.format.line.width=Pt(2.5)
ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb=GREEN
ch2.plots[0].has_data_labels=True
ch2.plots[0].data_labels.number_format='0"%"'; ch2.plots[0].data_labels.number_format_is_linked=False
ch2.plots[0].data_labels.font.size=Pt(9); ch2.plots[0].data_labels.font.color.rgb=GREEN; ch2.plots[0].data_labels.font.bold=True
ch2.plots[0].data_labels.position=XL_LABEL_POSITION.ABOVE
style_chart(ch2, font_sz=9, legend=False)
# 盈亏平衡说明
rect(s, Inches(6.9), Inches(5.62), Inches(5.85), Inches(1.18), fill=NAVY, rounded=True, radius=0.06)
tb, tf = textbox(s, Inches(7.12), Inches(5.74), Inches(5.45), Inches(0.95), anchor=MSO_ANCHOR.MIDDLE)
add_text(tf, [("● ", 10, GREEN, True),("2027年盈亏平衡", 11, WHITE, True),("：规模效应+SaaS占比提升驱动", 10, RGBColor(0xC9,0xD7,0xF2), False)], first=True, line=1.2, space_after=3)
add_text(tf, [("● ", 10, GREEN, True),("2028净利破1亿元", 11, WHITE, True),("，对应20亿投前 P/E≈20x", 10, RGBColor(0xC9,0xD7,0xF2), False)], line=1.2, space_after=3)
add_text(tf, [("● ", 10, GREEN, True),("SaaS占比 5%→20%", 11, WHITE, True),("，估值升维核心支撑", 10, RGBColor(0xC9,0xD7,0xF2), False)], line=1.2)
footer(s, 16)

# ============================================================================
# SLIDE 17 — 可比上市公司估值分析
# ============================================================================
s = slide(); bg(s)
header(s, "15", "可比上市公司估值分析", "稀缺性溢价 · Pre-IPO 折价空间")
# 左：P/S 柱状图
pill(s, Inches(0.6), Inches(1.50), Inches(5.6), "可比公司 P/S(TTM) 对比", color=NAVY, fs=12)
cd=CategoryChartData()
cd.categories=["中软国际","远望谷","汉威科技","海尔智家","慧智微","立芯27F","立芯26F","思必驰"]
cd.add_series("P/S",(2,3,4,5,8,4.8,9.3,15))
gf=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.55), Inches(1.98), Inches(5.75), Inches(4.4), cd)
ch=gf.chart
plot=ch.plots[0]
plot.has_data_labels=True
plot.data_labels.number_format='0.0"x"'; plot.data_labels.number_format_is_linked=False
plot.data_labels.font.size=Pt(9); plot.data_labels.font.bold=True; plot.data_labels.font.color.rgb=INK
plot.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END
style_chart(ch, font_sz=8.5, legend=False)
ser=plot.series[0]
colors=[RGBColor(0xB9,0xC3,0xD4)]*8
colors[5]=RED; colors[6]=PRIMARY
for i,pt in enumerate(ser.points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb=colors[i]
    pt.format.line.fill.background()
one_line(s, Inches(0.6), Inches(6.45), Inches(6), Inches(0.3), "数据仅供参考；红/蓝为立芯当前定价", 9, GRAY, bold=False)
# 右：估值定位
pill(s, Inches(6.95), Inches(1.50), Inches(5.7), "立芯估值定位（20亿元投前）", color=PRIMARY, fs=12)
val=[("P/S 2026F","≈ 9.3x","稀缺性溢价；较传统RFID 3-4x合理溢价，较AI芯片15x折价",PRIMARY),
     ("P/S 2027F","≈ 4.8x","收入快速成长，P/S显著下降，估值升维空间明确",GREEN),
     ("18C 定价逻辑","10–20x P/S","参照港股科技成长股；上市后目标估值 40–50亿元",PURPLE),
     ("Pre-IPO 折价","≈ 50%","相对IPO目标40-50亿，预留充足安全边际",ORANGE)]
yy=Inches(2.0)
for i,(t,v,d,c) in enumerate(val):
    h=Inches(1.04); y=yy+(h+Inches(0.12))*i
    rect(s, Inches(6.95), y, Inches(5.78), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.07)
    rect(s, Inches(6.95), y, Inches(0.08), h, fill=c)
    one_line(s, Inches(7.2), y+Inches(0.12), Inches(2.6), Inches(0.34), t, 12, NAVY, bold=True)
    one_line(s, Inches(7.2), y+Inches(0.46), Inches(2.6), Inches(0.5), v, 22, c, bold=True, name=EN)
    tb, tf = textbox(s, Inches(9.85), y+Inches(0.12), Inches(2.78), h-Inches(0.2), anchor=MSO_ANCHOR.MIDDLE)
    add_text(tf, [(d, 9.5, GRAY, False)], first=True, line=1.12)
footer(s, 17)

# ============================================================================
# SLIDE 18 — 本轮融资计划与资金用途
# ============================================================================
s = slide(); bg(s)
header(s, "16", "本轮融资计划与资金用途", "1亿元专项 · 18个月里程碑")
# KPI strip
terms=[("1亿元","本轮融资规模（人民币）",RED),("20亿元","本轮投前估值（人民币）",PRIMARY),
       ("~5%","本轮股权稀释比例",PURPLE),("2027年","港股18C申报上市目标",GREEN)]
kw=Inches(2.93)
for i,(n,l,c) in enumerate(terms):
    x=Inches(0.6)+(kw+Inches(0.13))*i
    rect(s, x, Inches(1.42), kw, Inches(1.0), fill=NAVY, rounded=True, radius=0.08)
    rect(s, x, Inches(1.42), kw, Inches(0.06), fill=c)
    tb, tf = textbox(s, x, Inches(1.54), kw, Inches(0.55), anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(tf, [(n, 25, WHITE, True, EN)], first=True, align=PP_ALIGN.CENTER)
    one_line(s, x, Inches(2.10), kw, Inches(0.28), l, 10, RGBColor(0xB9,0xC9,0xEC), bold=False, align=PP_ALIGN.CENTER)
# 左：资金用途 doughnut
pill(s, Inches(0.6), Inches(2.62), Inches(4.4), "资金用途明细（占比）", color=NAVY, fs=12)
cd=CategoryChartData(); cd.categories=["研发投入","量产与供应链","市场与客户","上市费用","运营及其他"]
cd.add_series("占比",(45,25,20,5,5))
gf=s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(0.55), Inches(3.05), Inches(3.4), Inches(3.4), cd).chart
gf.has_legend=False
plot=gf.plots[0]; plot.has_data_labels=True
plot.data_labels.number_format='0"%"'; plot.data_labels.number_format_is_linked=False
plot.data_labels.show_percentage=False; plot.data_labels.show_value=True
plot.data_labels.font.size=Pt(10); plot.data_labels.font.bold=True; plot.data_labels.font.color.rgb=WHITE
dcols=[PRIMARY,BLUE2,GREEN,ORANGE,PURPLE]
for i,pt in enumerate(plot.series[0].points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb=dcols[i]
useinfo=[("研发投入","45%","4,500万：芯片迭代量产、AI算法、大模型、SaaS平台",PRIMARY),
         ("量产供应链","25%","2,500万：产线扩容、产能锁定、良率优化、备货",BLUE2),
         ("市场客户","20%","2,000万：核心客户拓展、标杆案例、生态合作",GREEN),
         ("上市费用","5%","500万：18C法律/审计/保荐行费用预留",ORANGE),
         ("运营及其他","5%","500万：团队扩充、日常运营、风险备用",PURPLE)]
ly=Inches(3.05)
for i,(t,p,d,c) in enumerate(useinfo):
    y=ly+Inches(0.71)*i
    rect(s, Inches(4.15), y, Inches(0.14), Inches(0.6), fill=c, rounded=True, radius=0.4)
    one_line(s, Inches(4.4), y+Inches(0.0), Inches(2.4), Inches(0.3), t, 11, NAVY, bold=True)
    one_line(s, Inches(4.4), y+Inches(0.0), Inches(2.45), Inches(0.3), p, 12, c, bold=True, align=PP_ALIGN.RIGHT)
    tb, tf = textbox(s, Inches(4.4), y+Inches(0.30), Inches(2.5), Inches(0.4))
    add_text(tf, [(d, 8.5, GRAY, False)], first=True, line=1.0)
# 右：里程碑 + 退出路径
pill(s, Inches(7.2), Inches(2.62), Inches(5.5), "关键里程碑（融资后18个月内）", color=GREEN, fs=12)
miles=[("M1 · 量产攀升","6个月","问芯-S良率稳定；3个能源/IDC标杆POC验收",PRIMARY),
       ("M2 · 规模复制","12个月","问芯-P/E上市；10+客户复购；SaaS正式上线",BLUE2),
       ("M3 · 上市冲刺","12-18个月","完成18C申报准备；保荐辅导；营收破4亿",GREEN),
       ("M4 · 生态成型","18-24个月","大模型生态合作；国际复制；营收7亿+",PURPLE)]
my=Inches(3.08)
for i,(t,tm,d,c) in enumerate(miles):
    h=Inches(0.62); y=my+(h+Inches(0.08))*i
    rect(s, Inches(7.2), y, Inches(5.5), h, fill=WHITE, line=CARDLINE, rounded=True, radius=0.1)
    rect(s, Inches(7.2), y, Inches(0.07), h, fill=c)
    one_line(s, Inches(7.4), y, Inches(2.0), h, t, 11, c, bold=True)
    one_line(s, Inches(9.3), y, Inches(1.0), h, tm, 9.5, GRAY, bold=True)
    one_line(s, Inches(7.4), y, Inches(5.2), h, "", 9, GRAY)
    tb, tf=textbox(s, Inches(10.25), y, Inches(2.4), h, anchor=MSO_ANCHOR.MIDDLE)
    add_text(tf, [(d, 8.3, GRAY, False)], first=True, line=1.0)
# 退出路径
rect(s, Inches(7.2), Inches(5.95), Inches(5.5), Inches(0.92), fill=NAVY, rounded=True, radius=0.06)
tb, tf=textbox(s, Inches(7.42), Inches(6.05), Inches(5.1), Inches(0.75), anchor=MSO_ANCHOR.MIDDLE)
add_text(tf, [("投资人退出路径", 11, RGBColor(0x7E,0xA6,0xF0), True)], first=True, space_after=2)
add_text(tf, [("主：2027港股18C上市  ·  备①：A股科创板/北交所  ·  备②：战略并购", 9.5, WHITE, False)], line=1.15)
footer(s, 18)

# ============================================================================
# SLIDE 19 — 风险因素与应对措施
# ============================================================================
s = slide(); bg(s)
header(s, "17", "风险因素与应对措施", "六维风险识别 · 主动管控")
risks=[("技术研发风险","⚙","芯片流片失败/延期；AI算法效果未达预期","与中芯/台积电长期工艺合作；多轮流片预算冗余；算法模块化分阶段迭代",PRIMARY),
       ("市场拓展风险","📈","工业客户决策周期长(6-18月)；标杆落地不确定","依托1,500+存量客户降冷启动；提前锁定2-3行业标杆攻坚",GREEN),
       ("竞争加剧风险","⚔","传统RFID或AI芯片厂商向融合赛道渗透","全栈壁垒+数据飞轮+先发规模多重阻隔；持续PCT专利布局",PURPLE),
       ("供应链风险","🔗","晶圆产能紧张；封装物料供应波动","30亿件成熟产线+多代工厂框架；3-6月备货；供应商多元化",ORANGE),
       ("上市节奏风险","📋","港股18C审核周期延长；市场窗口收窄","提前12月启动辅导；同步论证A股备选；上市费用预留充足",TEAL),
       ("汇率宏观风险","💱","人民币汇率波动；宏观下行压制资本开支","国内业务占比70%+；海外美元结算对冲；聚焦工业刚需场景",RED)]
cw=Inches(3.92); ch=Inches(2.32); x0=Inches(0.6); y0=Inches(1.50); gx=Inches(0.18); gy=Inches(0.20)
for i,(t,ic,desc,resp,c) in enumerate(risks):
    r=i//3; col=i%3
    x=x0+(cw+gx)*col; y=y0+(ch+gy)*r
    rect(s, x, y, cw, ch, fill=WHITE, line=CARDLINE, rounded=True, radius=0.05)
    rect(s, x, y, cw, Inches(0.56), fill=c)
    one_line(s, x+Inches(0.2), y, Inches(0.5), Inches(0.56), ic, 16, WHITE, bold=True)
    one_line(s, x+Inches(0.72), y, cw-Inches(0.85), Inches(0.56), t, 13, WHITE, bold=True)
    tb, tf=textbox(s, x+Inches(0.22), y+Inches(0.70), cw-Inches(0.44), Inches(0.78))
    add_text(tf, [("风险　", 9.5, RED, True),(desc, 9.5, INK, False)], first=True, line=1.12)
    line_seg(s, x+Inches(0.22), y+Inches(1.50), cw-Inches(0.44), 0, CARDLINE, weight=1.0)
    tb, tf=textbox(s, x+Inches(0.22), y+Inches(1.58), cw-Inches(0.44), Inches(0.68))
    add_text(tf, [("应对　", 9.5, GREEN, True),(resp, 9.5, GRAY, False)], first=True, line=1.12)
footer(s, 19)

# ============================================================================
# SLIDE 20 — 里程碑总览 & 联系方式（封底）
# ============================================================================
s = slide()
rect(s, 0, 0, SW, SH, fill=NAVY)
rect(s, 0, 0, SW, Inches(0.12), fill=RED)
oval(s, Inches(10.2), Inches(-1.0), Inches(4.5), Inches(4.5), RGBColor(0x16,0x36,0x77))
header_top=Inches(0.5)
oval(s, Inches(0.55), header_top, Inches(0.30), Inches(0.30), RED)
one_line(s, Inches(0.98), header_top-Inches(0.08), Inches(11), Inches(0.45), "核心里程碑总览  Milestone Overview", 22, WHITE, bold=True)
rect(s, Inches(0.98), header_top+Inches(0.40), Inches(1.0), Inches(0.05), fill=RED)
# 时间轴
ms=[("2014-18","RFID封装规模化；头部客户签约",PRIMARY),
    ("2019-21","「问芯」预研；边缘AI团队；POC通过",BLUE2),
    ("2022","问芯-S架构完成；申报「小巨人」",TEAL),
    ("2023","获评「小巨人」；大模型测试版；首轮融资",GREEN),
    ("2024","30亿件产能建成；客户破1,200；SaaS内测",GOLD),
    ("2025","客户1,500+；覆盖50国；SaaS商业化",ORANGE),
    ("2026","Pre-IPO融资(本轮)；量产攀升；18C辅导",RED),
    ("2027","18C申报；营收4亿+；大模型生态发布",RGBColor(0xE0,0x4F,0x9A))]
ty=Inches(2.0)
line_seg(s, Inches(1.0), ty+Inches(0.5), Inches(11.4), 0, RGBColor(0x3A,0x5A,0x9C), weight=2.5)
cw=Inches(1.46)
for i,(yr,d,c) in enumerate(ms):
    x=Inches(0.85)+cw*i
    up = i%2==0
    oval(s, x+cw/2-Inches(0.10), ty+Inches(0.41), Inches(0.20), Inches(0.20), c, line=WHITE)
    yr_y = ty+Inches(0.02) if up else ty+Inches(0.78)
    one_line(s, x, yr_y, cw, Inches(0.3), yr, 12, c, bold=True, align=PP_ALIGN.CENTER, name=EN)
    box_y = ty-Inches(0.85) if up else ty+Inches(1.08)
    rect(s, x+Inches(0.06), box_y, cw-Inches(0.12), Inches(0.82), fill=RGBColor(0x16,0x33,0x6E), line=RGBColor(0x2C,0x4C,0x8E), rounded=True, radius=0.1)
    tb, tf=textbox(s, x+Inches(0.14), box_y+Inches(0.08), cw-Inches(0.28), Inches(0.68), anchor=MSO_ANCHOR.MIDDLE)
    add_text(tf, [(d, 8.3, RGBColor(0xD3,0xDE,0xF3), False)], first=True, align=PP_ALIGN.CENTER, line=1.05)
# 底部：口号 + 联系 + 免责
rect(s, Inches(0.85), Inches(4.55), Inches(11.6), Inches(0.02), fill=RGBColor(0x3A,0x5A,0x9C))
one_line(s, Inches(0.85), Inches(4.75), Inches(11.6), Inches(0.6), "万物皆可感知 · 数据皆可确权", 26, WHITE, bold=True, align=PP_ALIGN.CENTER)
one_line(s, Inches(0.85), Inches(5.40), Inches(11.6), Inches(0.35), "携手立芯科技，把握「无源射频物理AI」赛道第一机会", 14, RGBColor(0x9D,0xB6,0xE8), bold=True, align=PP_ALIGN.CENTER)
# 联系药丸
for i,(t) in enumerate(["立芯科技股份有限公司","Pre-IPO 轮 · 融资1亿元","投前估值20亿元","IR 联系：投资人关系部"]):
    pill(s, Inches(1.55)+Inches(2.7)*i, Inches(5.95), Inches(2.5), t, color=RGBColor(0x1E,0x44,0x8E), fs=10.5, h=Inches(0.4))
# 免责
one_line(s, Inches(0.85), Inches(6.65), Inches(11.6), Inches(0.5),
         "本材料系机密文件，仅供受邀投资人内部评估，前瞻性预测不构成投资承诺或担保。© 2026 立芯科技 · CONFIDENTIAL",
         8.5, RGBColor(0x7E,0x93,0xC0), bold=False, align=PP_ALIGN.CENTER)

# ----------------------------------------------------------------------------
# 保存
# ----------------------------------------------------------------------------
OUT = "/home/user/Terrence/立芯科技_PreIPO_融资路演.pptx"
prs.save(OUT)
print("TOTAL SLIDES:", len(prs.slides._sldIdLst))
print("SAVED:", OUT)
