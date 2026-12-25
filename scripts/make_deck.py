# -*- coding: utf-8 -*-
"""水墨国风商务述职报告 · PPTX 生成脚本（10 页完整示例）

用法：
    python scripts/make_deck.py
    PPT_OUT=/path/to/out.pptx python scripts/make_deck.py

字体模式（默认商务字体：全部微软雅黑 + Georgia 数字）：
    商务字体  默认（不传 PPT_DISPLAY_FONT / PPT_TITLE_FONT）
    启体      PPT_DISPLAY_FONT="FZQiTi-S14S" PPT_TITLE_FONT="FZQiTi-S14S"
    中石行书  PPT_DISPLAY_FONT="FZOuYangZhongShiXingShu-Regular" PPT_TITLE_FONT="FZOuYangZhongShiXingShu-Regular"
自定义字体：
    PPT_FONT="微软雅黑"  PPT_DISPLAY_FONT="..."  PPT_TITLE_FONT="..."
背景素材目录：
    PPT_ASSETS_DIR=/path/to/assets（默认脚本上一级的 assets/）
"""
import os
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- 配色 ----------
NAVY_D  = RGBColor(0x0A, 0x14, 0x1E)
NAVY    = RGBColor(0x14, 0x2A, 0x3A)
NAVY2   = RGBColor(0x24, 0x44, 0x58)
ROYAL   = RGBColor(0x24, 0x4F, 0x66)
BLUE    = RGBColor(0x2F, 0x60, 0x76)
SKY     = RGBColor(0xD3, 0xDD, 0xE0)
GOLD    = RGBColor(0xB0, 0x8A, 0x4A)
GOLD_L  = RGBColor(0xD8, 0xBA, 0x80)
GOLD_D  = RGBColor(0x85, 0x64, 0x30)
CHAMP   = RGBColor(0xEE, 0xE1, 0xC6)
IVORY   = RGBColor(0xF7, 0xF3, 0xEA)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
INK     = RGBColor(0x1B, 0x1F, 0x24)
TXT     = RGBColor(0x2B, 0x2A, 0x28)
MUTED   = RGBColor(0x6C, 0x66, 0x5C)
LINE    = RGBColor(0xDC, 0xD2, 0xBE)
TINT    = RGBColor(0xF1, 0xEC, 0xE1)
GHOST   = RGBColor(0xEC, 0xE4, 0xD4)
CARD    = RGBColor(0xFD, 0xFB, 0xF6)
VERM    = RGBColor(0xA6, 0x3A, 0x2B)
PAPER_L = RGBColor(0xF5, 0xF0, 0xE5)

FONT = os.environ.get("PPT_FONT", "微软雅黑")
# 默认商务字体模式：标题和展示字全部使用正文字体（微软雅黑加粗）
DISPLAY_FONT = os.environ.get("PPT_DISPLAY_FONT", "") or FONT
TITLE_FONT   = os.environ.get("PPT_TITLE_FONT", "") or FONT
HAS_TITLE    = TITLE_FONT != FONT
NUMFONT = "Georgia"
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.environ.get("PPT_OUT") or os.path.join(HERE, "..", "out", "述职报告_水墨商务版.pptx")
OUT = os.path.abspath(OUT)
os.makedirs(os.path.dirname(OUT), exist_ok=True)
HAS_DISPLAY = DISPLAY_FONT != FONT
BUSINESS = not HAS_DISPLAY  # 商务字体模式（全部微软雅黑加粗标题）

V3 = os.path.abspath(os.environ.get("PPT_ASSETS_DIR") or os.path.join(HERE, "..", "assets"))

def _img(prefix):
    for ext in ("png", "jpg", "jpeg", "webp"):
        p = os.path.join(V3, prefix + "." + ext)
        if os.path.exists(p):
            return p
    return None

COVER_BG = _img("ink_cover")
CONTENT_BG = _img("ink_content")
SEAL_ZS = _img("seal_shuzhi")
SEAL_JC = _img("seal_jingcheng")
SEAL_ZG = _img("seal_ziguan")

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def new_slide():
    return prs.slides.add_slide(BLANK)


def setfont(run, size=16, bold=False, color=TXT, font=FONT, spc=None, italic=False):
    f = run.font
    f.name = font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    if spc is not None:
        rPr.set('spc', str(int(spc)))
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = rPr.makeelement(qn('a:ea'), {})
        rPr.append(ea)
    ea.set('typeface', font)


def _spPr_fill_alpha(sp, alpha):
    """给纯色填充加透明度 alpha=0..100000 (100000=不透明)"""
    solid = sp._element.spPr.find(qn('a:solidFill'))
    if solid is None:
        return
    clr = solid.find(qn('a:srgbClr'))
    if clr is None:
        return
    for a in clr.findall(qn('a:alpha')):
        clr.remove(a)
    al = etree.SubElement(clr, qn('a:alpha'))
    al.set('val', str(int(alpha)))


def rect(s, x, y, w, h, fill=None, line=None, lw=1.0, shape=MSO_SHAPE.RECTANGLE,
         radius=None, alpha=None, grad=None, angle=45):
    sp = s.shapes.add_shape(shape, x, y, w, h)
    if grad is not None:
        sp.fill.gradient()
        try:
            sp.fill.gradient_angle = angle
        except Exception:
            pass
        stops = sp.fill.gradient_stops
        c1, c2 = grad
        n = len(stops)
        for k in range(n):
            st = stops[k]
            st.position = k / (n - 1) if n > 1 else 0.0
            st.color.rgb = c1 if k < n / 2 else c2
    elif fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
        if alpha is not None:
            _spPr_fill_alpha(sp, alpha)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.fill.solid()
        sp.line.fill.fore_color.rgb = line
        sp.line.width = Pt(lw)
    sp.shadow.inherit = False
    if radius is not None:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp


def shadow(sp, blur=16, dist=4, direction=5400000, color='2A2118', alpha=15000):
    """outer shadow: blur/dist 单位 pt, direction 60000=1度 (5400000=向下)"""
    spPr = sp._element.spPr
    eff = spPr.find(qn('a:effectLst'))
    if eff is None:
        eff = etree.SubElement(spPr, qn('a:effectLst'))
    for c in list(eff):
        eff.remove(c)
    sh = etree.SubElement(eff, qn('a:outerShdw'))
    sh.set('blurRad', str(int(blur * 12700)))
    sh.set('dist', str(int(dist * 12700)))
    sh.set('dir', str(int(direction * 60000)))
    sh.set('algn', 'ctr')
    sh.set('rotWithShape', '0')
    clr = etree.SubElement(sh, qn('a:srgbClr'))
    clr.set('val', color)
    al = etree.SubElement(clr, qn('a:alpha'))
    al.set('val', str(int(alpha)))
    return sp


def txt(s, x, y, w, h, text, size=16, bold=False, color=TXT,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.0, font=FONT,
        spc=None, italic=False):
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        r = p.add_run()
        r.text = ln
        setfont(r, size, bold, color, font, spc, italic)
    return tb


def txt_rich(s, x, y, w, h, runs_per_line, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, spacing=1.0):
    """runs_per_line: list of lines, each line = list of (text,size,bold,color[,font][,spc])"""
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, line in enumerate(runs_per_line):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        for item in line:
            t, sz, bd, cl = item[0], item[1], item[2], item[3]
            ft = item[4] if len(item) > 4 else FONT
            sp = item[5] if len(item) > 5 else None
            r = p.add_run()
            r.text = t
            setfont(r, sz, bd, cl, ft, sp)
    return tb


def bg_image(s, path, flipH=False):
    pic = s.shapes.add_picture(path, 0, 0, SW, SH)
    if flipH:
        pic._element.spPr.xfrm.set('flipH', '1')
    return pic


def pic_cover_crop(s, path, x, y, w, h, crop_right=0.0, crop_left=0.0):
    pic = s.shapes.add_picture(path, x, y, w, h)
    if crop_right:
        pic.crop_right = crop_right
    if crop_left:
        pic.crop_left = crop_left
    return pic


def corner_brackets(s, color=GOLD, alpha=60000, x0=0.42, y0=0.36, x1=12.92, y1=7.14, L=0.42, lw=1.0):
    """四个角的细金线折角装饰"""
    for (cx, cy, dx, dy) in [(x0, y0, 1, 1), (x1, y0, -1, 1), (x0, y1, 1, -1), (x1, y1, -1, -1)]:
        hx = cx if dx > 0 else cx - L
        vy = cy if dy > 0 else cy - L
        h = rect(s, Inches(hx), Inches(cy - lw / 144), Inches(L), Pt(lw), color, alpha=alpha)
        v = rect(s, Inches(cx - lw / 144), Inches(vy), Pt(lw), Inches(L), color, alpha=alpha)


def diamond(s, cx, cy, d, fill=GOLD, alpha=None):
    """以中心 (cx,cy) 画菱形，cx/cy/d 为 Inches 值"""
    return rect(s, cx - d / 2, cy - d / 2, d, d, fill, shape=MSO_SHAPE.DIAMOND, alpha=alpha)


def header(s, tag, title):
    rect(s, Inches(0.62), Inches(0.46), Inches(0.085), Inches(0.72), GOLD, grad=(GOLD_L, GOLD), angle=90)
    txt(s, Inches(0.88), Inches(0.44), Inches(8.0), Inches(0.28), tag, 11, True, GOLD_D, spc=120)
    if HAS_TITLE:
        txt(s, Inches(0.88), Inches(0.57), Inches(10.8), Inches(0.78), title, 34, False, INK, font=TITLE_FONT, spc=20)
    elif BUSINESS:
        txt(s, Inches(0.88), Inches(0.67), Inches(10.8), Inches(0.58), title, 28, True, INK, spc=20)
    else:
        txt(s, Inches(0.88), Inches(0.71), Inches(10.5), Inches(0.5), title, 26, True, INK)
    # 右上：岁次小字 + 朱砂印
    txt(s, Inches(7.4), Inches(0.53), Inches(4.8), Inches(0.26),
        "二〇二六  ·  年度述职", 9.5, False, RGBColor(0x8B, 0x7B, 0x62),
        align=PP_ALIGN.RIGHT, spc=140)
    if SEAL_ZG:
        s.shapes.add_picture(SEAL_ZG, Inches(12.38), Inches(0.43), Inches(0.37), Inches(0.37))
    rect(s, Inches(0.62), Inches(1.56), Inches(12.13), Pt(0.75), LINE)
    rect(s, Inches(0.62), Inches(1.55), Inches(1.35), Pt(2.2), GOLD)


def footer(s, idx, x=0.62, w=12.13):
    rect(s, Inches(x), Inches(7.08), Inches(w), Pt(0.75), LINE)
    txt(s, Inches(x), Inches(7.16), Inches(7), Inches(0.26),
        "综合管理处 · 二〇二六年度述职报告", 9, False, MUTED, spc=40)
    txt_rich(s, Inches(x + w - 2.75), Inches(7.13), Inches(2.75), Inches(0.28),
             [[("%02d" % idx, 11.5, True, NAVY, NUMFONT), ("  /  10", 9, False, MUTED, NUMFONT)]],
             align=PP_ALIGN.RIGHT)


def set_cell_borders(cell, spec):
    """spec: dict like {'B': ('D9E2EF', 0.75)} edges L,R,T,B"""
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ('L', 'R', 'T', 'B'):
        tag = qn('a:ln' + edge)
        for e in tcPr.findall(tag):
            tcPr.remove(e)
    for i, edge in enumerate(('L', 'R', 'T', 'B')):
        ln = etree.Element(qn('a:ln' + edge))
        if edge in spec:
            col, w = spec[edge]
            ln.set('w', str(int(w * 12700)))
            ln.set('cap', 'flat')
            ln.set('cmpd', 'sng')
            ln.set('algn', 'ctr')
            sf = etree.SubElement(ln, qn('a:solidFill'))
            c = etree.SubElement(sf, qn('a:srgbClr'))
            c.set('val', '%02X%02X%02X' % (col[0], col[1], col[2]) if isinstance(col, tuple) else col)
            prst = etree.SubElement(ln, qn('a:prstDash'))
            prst.set('val', 'solid')
        else:
            etree.SubElement(ln, qn('a:noFill'))
        tcPr.insert(i, ln)


def make_table(s, x, y, w, data, col_w, row_h=0.58, fs=13.5, aligns=None):
    rows, cols = len(data), len(data[0])
    gt = s.shapes.add_table(rows, cols, x, y, w, Inches(row_h * rows))
    t = gt.table
    t.first_row = False
    t.horz_banding = False
    for i, cw in enumerate(col_w):
        t.columns[i].width = Inches(cw)
    for ri in range(rows):
        t.rows[ri].height = Inches(row_h)
        for ci in range(cols):
            cell = t.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.18)
            cell.margin_right = Inches(0.12)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            if ri == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY
                set_cell_borders(cell, {'B': ('B08A4A', 1.75)})
                col, bold, ft = WHITE, True, FONT
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = CARD if ri % 2 else PAPER_L
                set_cell_borders(cell, {'B': ('E3D9C6', 0.75)})
                col, bold, ft = (NAVY if ci == 0 else TXT), (ci == 0), FONT
                if ci == 0 and data[ri][0].startswith("其中"):
                    col, bold = MUTED, False
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            if aligns:
                p.alignment = aligns[ci]
            else:
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            tval = data[ri][ci]
            if ri > 0 and ci == 0 and tval.startswith("其中"):
                tval = "　" + tval
            r.text = tval
            setfont(r, fs, bold, col, ft)
    return t


def card(s, x, y, w, h, fill=CARD, line=LINE, lw=0.75, radius=0.05, sh=True, shadow_alpha=14000):
    sp = rect(s, x, y, w, h, fill, line=line, lw=lw,
              shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=radius)
    if sh:
        shadow(sp, blur=16, dist=4, color='3A2E1C', alpha=shadow_alpha)
    return sp


def medallion(s, cx, cy, d, num, ring=GOLD, fill=NAVY):
    """金色双环编号徽章，cx/cy 为左上角 Inches 值，d 为 Inches"""
    rect(s, cx, cy, d, d, None, line=ring, lw=1.4, shape=MSO_SHAPE.OVAL)
    rect(s, cx + Inches(0.055), cy + Inches(0.055), d - Inches(0.11), d - Inches(0.11), fill, shape=MSO_SHAPE.OVAL)
    txt(s, cx, cy + Inches(0.01), d, d, str(num), 15, True, GOLD_L,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font=NUMFONT)


# ============================================================
# S1 封面
# ============================================================
s = new_slide()
if COVER_BG:
    bg_image(s, COVER_BG)
else:
    rect(s, 0, 0, SW, SH, NAVY, grad=(NAVY_D, NAVY2), angle=45)
# 整幅轻柔压暗，保证文字清晰
rect(s, 0, 0, SW, SH, NAVY_D, alpha=14000)
corner_brackets(s, GOLD, 55000)
txt_rich(s, Inches(1.27), Inches(1.36), Inches(7.5), Inches(0.3),
         [[("二〇二六", 14, True, GOLD_L, FONT, 160), ("  ·  年度述职", 13, True, CHAMP, FONT, 260)]])
diamond(s, Inches(1.08), Inches(1.5), Inches(0.11), GOLD_L)
rect(s, Inches(2.72), Inches(2.70), Inches(0.075), Inches(1.55), GOLD, grad=(GOLD_L, GOLD), angle=90)
tb = txt(s, Inches(3.06), Inches(2.50), Inches(9.5), Inches(1.55), "述职报告", 82 if BUSINESS else 86, False, WHITE)
for p in tb.text_frame.paragraphs:
    for r in p.runs:
        setfont(r, 82 if BUSINESS else 86, BUSINESS, WHITE, DISPLAY_FONT, spc=150 if not BUSINESS else 120)
if SEAL_ZS:
    s.shapes.add_picture(SEAL_ZS, Inches(8.52), Inches(3.00), Inches(0.74), Inches(0.74))
rect(s, Inches(3.1), Inches(4.36), Inches(1.05), Pt(1.6), GOLD_L)
txt(s, Inches(4.32), Inches(4.18), Inches(8.4), Inches(0.45),
    "综合管理处工作总结 暨 2027年工作计划", 20, False, CHAMP, spc=40)
# 底部信息（偏右）
rect(s, Inches(8.75), Inches(5.72), Inches(2.5), Pt(1.2), GOLD, alpha=70000)
txt_rich(s, Inches(8.75), Inches(5.95), Inches(4.0), Inches(0.35), [[
    ("汇报部门  ", 11.5, True, GOLD_L, FONT, 120),
    ("综合管理处", 14, False, WHITE, FONT, 40),
    ("    ·    ", 12, False, GOLD, FONT),
    ("二〇二六年十一月", 14, False, CHAMP, FONT, 60),
]])

# ============================================================
# S2 目录
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
# 左侧深蓝纹理面板
if COVER_BG:
    p = pic_cover_crop(s, COVER_BG, 0, 0, Inches(4.62), SH, crop_right=0.6535)
else:
    rect(s, 0, 0, Inches(4.62), SH, NAVY, grad=(NAVY_D, NAVY2), angle=60)
rect(s, 0, 0, Inches(4.62), SH, NAVY_D, alpha=30000)
rect(s, Inches(4.62), 0, Pt(2.2), SH, GOLD)
# 左面板内容
txt(s, Inches(0.74), Inches(1.62), Inches(3.3), Inches(0.26), "二〇二六  ·  年度述职", 10.5, True, GOLD_L, spc=220)
tb = txt(s, Inches(0.7), Inches(1.95), Inches(3.4), Inches(1.2), "目录", 60 if BUSINESS else 68, False, WHITE)
for p in tb.text_frame.paragraphs:
    for r in p.runs:
        setfont(r, 60 if BUSINESS else 68, BUSINESS, WHITE, DISPLAY_FONT, spc=200 if not BUSINESS else 160)
rect(s, Inches(0.74), Inches(3.32), Inches(1.25), Pt(1.6), GOLD_L)
txt(s, Inches(0.74), Inches(3.56), Inches(3.4), Inches(0.3), "综合管理处  ·  二〇二六年", 11.5, False, CHAMP, spc=100)
if SEAL_ZS:
    s.shapes.add_picture(SEAL_ZS, Inches(0.76), Inches(4.22), Inches(0.58), Inches(0.58))
corner_brackets(s, GOLD_L, 55000, x0=0.34, y0=0.32, x1=4.28, y1=7.18, L=0.32, lw=0.9)
toc = [
    ("01", "部门职责与工作概述", "部门职责总览 · 年度工作成效速览"),
    ("02", "2026年重点工作成效", "清查盘点 · 资产验收 · 日常管理 · 资产处置 · 出租出借"),
    ("03", "2027年工作计划", "六大重点工作方向"),
]
y = 1.18
for i, (num, title, sub) in enumerate(toc):
    yy = Inches(y)
    rect(s, Inches(5.15), yy - Inches(0.05), Inches(7.35), Pt(0.75), LINE)
    txt(s, Inches(5.2), yy + Inches(0.16), Inches(1.35), Inches(0.85), num, 46, True, GOLD, font=NUMFONT)
    rect(s, Inches(6.62), yy + Inches(0.3), Pt(1.4), Inches(0.72), GOLD, alpha=55000)
    txt(s, Inches(6.92), yy + Inches(0.2), Inches(5.4), Inches(0.5), title, 25, True, INK, spc=20)
    txt(s, Inches(6.92), yy + Inches(0.78), Inches(5.4), Inches(0.34), sub, 12.5, False, MUTED, spc=10)
    diamond(s, Inches(12.35), yy + Inches(0.62), Inches(0.13), GOLD_L)
    y += 1.74
rect(s, Inches(5.15), Inches(y - 0.05), Inches(7.35), Pt(0.75), LINE)
rect(s, Inches(5.2), Inches(y - 0.05), Inches(0.55), Pt(2.2), GOLD)
footer(s, 2, x=5.15, w=7.58)

# ============================================================
# S3 部门职责总览
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "01  ·  部门职责与工作概述", "部门职责总览")
txt_rich(s, Inches(0.64), Inches(1.84), Inches(12.0), Inches(0.38),
         [[("综合管理处全面负责全院固定资产全流程管理工作，涵盖以下 ", 15, False, TXT),
           ("八项", 15, True, ROYAL), (" 核心职责：", 15, False, TXT)]])
duties = ["建账立卡贴标签", "清查盘点", "院内调拨", "出售、转让",
          "报废、报损、处置", "统计报告", "日常监督检查", "信息系统建设维护"]
cw, ch, gap = 2.9, 1.34, 0.18
x0 = (13.333 - (cw * 4 + gap * 3)) / 2
y0 = 2.46
for i, d in enumerate(duties):
    cx = x0 + (i % 4) * (cw + gap)
    cy = y0 + (i // 4) * (ch + 0.28)
    card(s, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
    rect(s, Inches(cx + 0.28), Inches(cy + 0.24), Inches(0.34), Pt(2.0), GOLD)
    txt(s, Inches(cx + 0.28), Inches(cy + 0.36), Inches(0.9), Inches(0.28), "%02d" % (i + 1),
        11, True, GOLD_D, font=NUMFONT)
    txt(s, Inches(cx + 0.28), Inches(cy + 0.7), Inches(cw - 0.45), Inches(0.42), d, 15.5, True, NAVY)
    txt(s, Inches(cx + cw - 0.95), Inches(cy + 0.22), Inches(0.7), Inches(0.6), "%02d" % (i + 1),
        26, True, GHOST, align=PP_ALIGN.RIGHT, font=NUMFONT)

banner = rect(s, Inches(0.62), Inches(5.68), Inches(12.1), Inches(0.98), NAVY,
              shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, grad=(NAVY_D, NAVY2), angle=0)
shadow(banner, blur=14, dist=4, color='16212B', alpha=24000)
rect(s, Inches(0.62), Inches(5.88), Inches(0.09), Inches(0.58), GOLD, grad=(GOLD_L, GOLD), angle=90)
txt(s, Inches(1.02), Inches(5.68), Inches(11.3), Inches(0.98),
    "覆盖资产“入口—在用—处置”全生命周期管理，保障单位资产安全完整、账实相符、高效运行。",
    15.5, True, WHITE, anchor=MSO_ANCHOR.MIDDLE, spc=20)
txt(s, Inches(10.9), Inches(5.68), Inches(1.55), Inches(0.98), "全生命周期", 10.5, True, GOLD_L,
    align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, spc=80)
footer(s, 3)

# ============================================================
# S4 年度工作成效速览
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "01  ·  部门职责与工作概述", "2026年度工作成效速览")
cards = [
    ("8.62", "亿元", "全院资产全面盘点", "2026年3月完成上年度清查盘点，账实相符"),
    ("420", "件", "新增资产验收入库", "另完成新增图书30册、无形资产2项入账"),
    ("3,150.0", "万元", "资产处置规范完成", "按程序处置，报主管部门财务处备案"),
    ("1,500", "余份", "资产标签印制张贴", "日常入账10次，调拨、结算、统计准确无误"),
]
cw, ch = 5.95, 2.16
x0, y0, gx, gy = 0.62, 1.84, 0.25, 0.3
for i, (numv, unit, label, sub) in enumerate(cards):
    cx = x0 + (i % 2) * (cw + gx)
    cy = y0 + (i // 2) * (ch + gy)
    card(s, Inches(cx), Inches(cy), Inches(cw), Inches(ch), radius=0.06)
    rect(s, Inches(cx), Inches(cy + 0.34), Inches(0.08), Inches(ch - 0.68), GOLD, grad=(GOLD_L, GOLD), angle=90)
    txt(s, Inches(cx + cw - 1.35), Inches(cy + 0.16), Inches(1.05), Inches(0.75), "%02d" % (i + 1),
        44, True, GHOST, align=PP_ALIGN.RIGHT, font=NUMFONT)
    txt_rich(s, Inches(cx + 0.42), Inches(cy + 0.26), Inches(cw - 1.6), Inches(0.66),
             [[(numv, 36, True, ROYAL, NUMFONT), ("  " + unit, 16, True, GOLD_D, FONT, 40)]])
    txt(s, Inches(cx + 0.42), Inches(cy + 1.02), Inches(cw - 0.9), Inches(0.38), label, 17, True, NAVY, spc=20)
    txt(s, Inches(cx + 0.42), Inches(cy + 1.48), Inches(cw - 0.9), Inches(0.36), sub, 12, False, MUTED)
footer(s, 4)

# ============================================================
# S5 资产清查盘点
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "02  ·  2026年重点工作成效", "01  资产清查盘点")
# 左侧深蓝信息面板
panel = rect(s, Inches(0.62), Inches(1.84), Inches(4.32), Inches(4.92), NAVY,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, grad=(NAVY_D, NAVY2), angle=60)
shadow(panel, blur=18, dist=6, color='101B24', alpha=28000)
rect(s, Inches(0.95), Inches(2.08), Inches(0.62), Pt(2.0), GOLD)
txt(s, Inches(0.95), Inches(2.18), Inches(3.6), Inches(0.3), "盘点组织", 12.5, True, GOLD_L, spc=200)
info = [
    ("牵头部门", "综合管理处"),
    ("配合部门", "财务处、审计处、办公室、信息中心"),
    ("完成时间", "2026年3月完成上年度全院资产盘点"),
]
yy = 2.6
for lab, val in info:
    txt(s, Inches(0.95), Inches(yy), Inches(1.0), Inches(0.26), lab, 10.5, True, GOLD_L, spc=60)
    txt(s, Inches(1.98), Inches(yy - 0.02), Inches(2.75), Inches(0.72), val, 12.5, False, WHITE, spacing=1.22)
    yy += 0.42 if len(val) <= 8 else 0.78
rect(s, Inches(0.95), Inches(4.62), Inches(3.65), Pt(0.75), GOLD, alpha=38000)
txt(s, Inches(0.95), Inches(4.8), Inches(3.6), Inches(0.3), "全院资产总值", 12.5, True, GOLD_L, spc=120)
txt_rich(s, Inches(0.95), Inches(5.12), Inches(3.8), Inches(0.62),
         [[("86,160.50", 29, True, WHITE, NUMFONT), ("  万元", 13, True, CHAMP, FONT)]])
txt(s, Inches(0.95), Inches(5.8), Inches(3.6), Inches(0.3), "约 8.62 亿元  ·  账实相符", 12, False, SKY, spc=30)
txt(s, Inches(0.95), Inches(6.32), Inches(3.6), Inches(0.26), "数据来源：上年度资产清查盘点", 9.5, False, RGBColor(0x93, 0xA6, 0xB0), spc=10)
# 右侧明细
rect(s, Inches(5.28), Inches(1.92), Inches(0.07), Inches(0.32), GOLD)
txt(s, Inches(5.48), Inches(1.88), Inches(6.8), Inches(0.36), "盘点资产分类明细", 16.5, True, NAVY, spc=20)
txt(s, Inches(5.48), Inches(2.2), Inches(6.8), Inches(0.26), "上年度全院固定资产清查盘点结果", 11, False, MUTED, spc=20)
data = [
    ["资产类别", "金额（万元）", "数量"],
    ["房屋", "41,520.80", "28 条"],
    ["通用设备", "9,860.40", "6,420 条"],
    ["专用设备", "34,769.30", "5,100 条"],
    ["其中：车辆", "269.05", "9 辆"],
    ["图书", "10.00", "520 条"],
]
make_table(s, Inches(5.28), Inches(2.6), Inches(7.47), data,
           [2.95, 2.47, 2.05], row_h=0.56, fs=13.5,
           aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER])
rect(s, Inches(5.28), Inches(6.16), Inches(0.06), Inches(0.42), GOLD)
txt(s, Inches(5.46), Inches(6.12), Inches(7.3), Inches(0.5),
    "多部门协同、全员参与，盘点结果完整准确，为后续管理奠定数据基础。", 12, False, MUTED, spacing=1.2)
footer(s, 5)

# ============================================================
# S6 资产验收工作
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "02  ·  2026年重点工作成效", "02  资产验收工作")
band = rect(s, Inches(0.62), Inches(1.8), Inches(12.1), Inches(0.98), NAVY,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, grad=(NAVY_D, NAVY2), angle=0)
shadow(band, blur=14, dist=4, color='16212B', alpha=24000)
rect(s, Inches(0.62), Inches(2.0), Inches(0.09), Inches(0.58), GOLD, grad=(GOLD_L, GOLD), angle=90)
txt_rich(s, Inches(1.02), Inches(1.8), Inches(10.6), Inches(0.98),
         [[("参与验收新购置固定资产  ", 15, False, WHITE, FONT, 30),
           ("420", 34, True, GOLD_L, NUMFONT),
           ("  件", 15, True, GOLD_L),
           ("，确保各项资产准确无误投入使用", 15, False, WHITE, FONT, 30)]],
         anchor=MSO_ANCHOR.MIDDLE)
txt(s, Inches(10.4), Inches(1.8), Inches(2.05), Inches(0.98), "二〇二六 · 资产验收", 9, True, CHAMP,
    align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, spc=120, font=FONT)
data = [
    ["验收部门", "数量", "金额（万元）", "资金来源"],
    ["部门甲", "180 件", "3,200.40", "财政 2,000.00 ／ 自筹 1,200.40"],
    ["信息中心", "60 件", "180.00", "—"],
    ["后勤处", "180 件", "50.00", "—"],
]
make_table(s, Inches(0.62), Inches(3.06), Inches(12.1), data,
           [2.2, 2.0, 2.6, 5.3], row_h=0.58, fs=13.5)
# 底部两张卡片
for i, (lab, numv, unit, sub) in enumerate([
        ("新增图书", "30", "册  ·  3,120 元", "已登记入账"),
        ("新增无形资产", "2", "项  ·  156.0 万元", "已登记入账")]):
    cx = 0.62 + i * 6.15
    card(s, Inches(cx), Inches(5.72), Inches(5.95), Inches(1.08), radius=0.08)
    rect(s, Inches(cx), Inches(5.94), Inches(0.075), Inches(0.64), GOLD, grad=(GOLD_L, GOLD), angle=90)
    txt(s, Inches(cx + 0.32), Inches(5.87), Inches(2.2), Inches(0.28), lab, 11, True, GOLD_D, spc=120)
    txt_rich(s, Inches(cx + 0.32), Inches(6.14), Inches(5.3), Inches(0.5),
             [[(numv, 24, True, NAVY, NUMFONT), ("  " + unit, 14, True, ROYAL),
               ("      " + sub, 11.5, False, MUTED)]])
footer(s, 6)

# ============================================================
# S7 日常管理与资产处置
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "02  ·  2026年重点工作成效", "03  日常管理与资产处置")
rows = [
    ("10", "次", "日常资产入账", "资产入账、月度结算、统计报表等日常工作准确无误完成"),
    ("1,500+", "份", "资产标签管理", "新购资产标签统一印制，保障各科室固定资产标签及时张贴"),
    ("260", "件", "待处置资产归集", "各部门申报设备及家具共260件转入待处置库房"),
    ("3,150.0", "万元", "资产处置备案", "按程序完成资产处置，并报主管部门财务处备案"),
]
cw, ch, gap = 2.86, 4.3, 0.225
y0 = 1.95
for i, (numv, unit, label, sub) in enumerate(rows):
    cx = 0.62 + i * (cw + gap)
    card(s, Inches(cx), Inches(y0), Inches(cw), Inches(ch), radius=0.05)
    txt(s, Inches(cx + 0.28), Inches(y0 + 0.2), Inches(1.2), Inches(0.66), "%02d" % (i + 1),
        36, True, RGBColor(0xD9, 0xBE, 0x86), font=NUMFONT)
    rect(s, Inches(cx + 0.28), Inches(y0 + 0.95), Inches(0.62), Pt(1.8), GOLD)
    numsize = 26 if len(numv) <= 4 else (23 if len(numv) <= 6 else 20)
    txt_rich(s, Inches(cx + 0.28), Inches(y0 + 1.14), Inches(cw - 0.4), Inches(0.62),
             [[(numv, numsize, True, ROYAL, NUMFONT), ("  " + unit, 13.5, True, GOLD_D, FONT)]])
    txt(s, Inches(cx + 0.28), Inches(y0 + 2.04), Inches(cw - 0.4), Inches(0.36), label, 17, True, NAVY, spc=10)
    txt(s, Inches(cx + 0.28), Inches(y0 + 2.62), Inches(cw - 0.5), Inches(1.3), sub, 12, False, MUTED, spacing=1.45)
    rect(s, Inches(cx + 0.28), Inches(y0 + ch - 0.3), Inches(0.62), Pt(1.4), GOLD, alpha=60000)
    if i < 3:
        arr = rect(s, Inches(cx + cw + 0.035), Inches(y0 + 2.02), Inches(0.155), Inches(0.24),
                   GOLD, shape=MSO_SHAPE.CHEVRON)
footer(s, 7)

# ============================================================
# S8 报表报送与资产出租出借
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "02  ·  2026年重点工作成效", "04  报表报送与资产出租出借")
panels = [(0.62, "报表报送与数据治理", "01"), (6.78, "资产出租出借（规范三步）", "02")]
for px, ptitle, pnum in panels:
    card(s, Inches(px), Inches(1.84), Inches(5.95), Inches(4.9), radius=0.05)
    hd = rect(s, Inches(px + 0.02), Inches(1.86), Inches(5.91), Inches(0.68), NAVY,
              shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07, grad=(NAVY_D, NAVY2), angle=0)
    rect(s, Inches(px + 0.3), Inches(2.06), Inches(0.07), Inches(0.3), GOLD, grad=(GOLD_L, GOLD), angle=90)
    txt(s, Inches(px + 0.52), Inches(1.86), Inches(4.4), Inches(0.68), ptitle, 15.5, True, WHITE,
        anchor=MSO_ANCHOR.MIDDLE, spc=20)
    txt(s, Inches(px + 4.9), Inches(1.88), Inches(0.8), Inches(0.6), pnum, 22, True, GOLD_L,
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, font=NUMFONT)

# 左：报表报送
items = [
    "按主管部门要求，完成上年度国有资产处置台账上报",
    "完成上年度国有资产处置集体决策相关材料上报",
    "完成上年度资产年报编制与报送",
    "完成主管部门交办的资产数据治理等各项工作",
]
yy = 2.82
for i, it in enumerate(items):
    diamond(s, Inches(0.98), Inches(yy + 0.15), Inches(0.1), GOLD)
    txt(s, Inches(1.22), Inches(yy - 0.02), Inches(5.0), Inches(0.72), it, 13.5, False, TXT, spacing=1.3)
    if i < 3:
        rect(s, Inches(1.22), Inches(yy + 0.82), Inches(4.9), Pt(0.75), LINE)
    yy += 0.95
# 右：出租出借
steps = [
    ("建台账、报方案", "建立出租资产台账，完成两处院内闲置房产出租上报"),
    ("获主管部门批复", "出租事项获主管部门正式批复"),
    ("公开拍卖", "在公共资源交易平台完成出租权拍卖，实现规范处置"),
]
yy = 2.8
for i, (t1, t2) in enumerate(steps):
    medallion(s, Inches(7.12), Inches(yy), Inches(0.52), i + 1)
    txt(s, Inches(7.86), Inches(yy - 0.04), Inches(4.6), Inches(0.34), t1, 15, True, NAVY, spc=20)
    txt(s, Inches(7.86), Inches(yy + 0.34), Inches(4.55), Inches(0.62), t2, 12, False, MUTED, spacing=1.25)
    if i < 2:
        rect(s, Inches(7.365), Inches(yy + 0.58), Inches(0.03), Inches(0.66), GOLD, alpha=55000)
    yy += 1.25
footer(s, 8)

# ============================================================
# S9 2027年工作计划
# ============================================================
s = new_slide()
if CONTENT_BG:
    bg_image(s, CONTENT_BG)
else:
    rect(s, 0, 0, SW, SH, IVORY)
header(s, "03  ·  2027年工作计划", "2027年工作打算：六个着力点")
plans = [
    ("加强国有资产全生命周期管理", "持续优化系统功能，推动全院资产管理水平不断提升"),
    ("更新资产标签", "对全院固定资产标签进行全面更新，夯实账实管理基础"),
    ("年度资产报废", "按程序完成年度资产报废工作"),
    ("日常资产管理", "高效完成日常资产账务管理、资产验收、调拨等工作"),
    ("年中资产清查", "按计划完成年中资产清查，动态摸清资产家底"),
    ("其他交办工作", "高质量完成领导安排的其他各项工作"),
]
cw, ch = 3.9, 2.2
x0, y0, gx, gy = 0.62, 1.84, 0.215, 0.27
for i, (t1, t2) in enumerate(plans):
    cx = x0 + (i % 3) * (cw + gx)
    cy = y0 + (i // 3) * (ch + gy)
    card(s, Inches(cx), Inches(cy), Inches(cw), Inches(ch), radius=0.06)
    txt(s, Inches(cx + cw - 1.1), Inches(cy + 0.14), Inches(0.86), Inches(0.7), "%02d" % (i + 1),
        38, True, GHOST, align=PP_ALIGN.RIGHT, font=NUMFONT)
    rect(s, Inches(cx + 0.32), Inches(cy + 0.32), Inches(0.12), Inches(0.12), GOLD, shape=MSO_SHAPE.DIAMOND)
    txt(s, Inches(cx + 0.54), Inches(cy + 0.24), Inches(1.4), Inches(0.26), "举措 %02d" % (i + 1),
        10, True, GOLD_D, font=FONT, spc=140)
    tsize = 18 if len(t1) <= 12 else 16.5
    txt(s, Inches(cx + 0.32), Inches(cy + 0.62), Inches(cw - 0.48), Inches(0.42), t1, tsize, True, NAVY, spc=10 if len(t1) > 12 else 20)
    txt(s, Inches(cx + 0.32), Inches(cy + 1.14), Inches(cw - 0.46), Inches(0.7), t2, 12, False, MUTED, spacing=1.3)
    rect(s, Inches(cx + 0.32), Inches(cy + ch - 0.28), Inches(0.56), Pt(1.6), GOLD)
footer(s, 9)

# ============================================================
# S10 结束页
# ============================================================
s = new_slide()
if COVER_BG:
    bg_image(s, COVER_BG, flipH=True)
else:
    rect(s, 0, 0, SW, SH, NAVY, grad=(NAVY_D, NAVY2), angle=45)
rect(s, 0, 0, SW, SH, NAVY_D, alpha=26000)
corner_brackets(s, GOLD, 55000)
txt(s, 0, Inches(1.42), SW, Inches(0.3), "二〇二六  ·  年度述职报告", 11.5, True, GOLD_L,
    align=PP_ALIGN.CENTER, spc=380, font=FONT)
rect(s, Inches(6.07), Inches(2.06), Inches(1.2), Pt(1.6), GOLD_L)
tb = txt(s, 0, Inches(2.2), SW, Inches(1.5), "汇报完毕", 72 if BUSINESS else 82, False, WHITE, align=PP_ALIGN.CENTER)
for p in tb.text_frame.paragraphs:
    for r in p.runs:
        setfont(r, 72 if BUSINESS else 82, BUSINESS, WHITE, DISPLAY_FONT, spc=300 if not BUSINESS else 200)
txt(s, 0, Inches(4.02), SW, Inches(0.45), "恳请各位领导、同事们批评指正", 18, False, CHAMP,
    align=PP_ALIGN.CENTER, spc=80)
# 分隔装饰
rect(s, Inches(5.45), Inches(4.92), Inches(0.95), Pt(0.9), GOLD, alpha=70000)
rect(s, Inches(6.93), Inches(4.92), Inches(0.95), Pt(0.9), GOLD, alpha=70000)
diamond(s, Inches(6.665), Inches(4.925), Inches(0.11), GOLD_L)
txt(s, 0, Inches(5.3), SW, Inches(0.36), "综合管理处 · 二〇二六年十一月", 13, False, CHAMP,
    align=PP_ALIGN.CENTER, spc=140)
if SEAL_JC:
    s.shapes.add_picture(SEAL_JC, Inches(6.39), Inches(5.96), Inches(0.55), Inches(0.55))

prs.save(OUT)
print("saved:", OUT)
