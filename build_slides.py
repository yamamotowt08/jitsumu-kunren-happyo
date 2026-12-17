# -*- coding: utf-8 -*-
"""大学の実務訓練 成果発表スライド（11枚・約10分）を作る。

使い方:  python3 build_slides.py
出力  :  実務訓練_成果発表.pptx（このファイルと同じフォルダ）

会社の情報（社名・業務名・場所・数値・図面）は載せない。
画面の画像（img/）は、見本のデータ（○○川）で撮ったものと、公開しているツールの画面だけ。
【 】の所は、本人が書きかえる所。話す内容は各スライドの「ノート」に入れている。
"""
import io
import math
import os

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.lang import MSO_LANGUAGE_ID
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu, Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "実務訓練_成果発表.pptx")
IMG = os.path.join(HERE, "img")

FONT = "Meiryo"  # Windows に必ずあるメイリオ
THEME_COLORS = {
    "dk1": "1F2A33",      # 本文
    "lt1": "FFFFFF",
    "dk2": "0B3C5D",      # 深い川の色（主役）
    "lt2": "EAF2F6",      # うすい水色（カード）
    "accent1": "1C7CA8",  # 水の青
    "accent2": "2E9C8F",  # 河川敷の緑青
    "accent3": "F0A23B",  # 目立たせる琥珀色
    "accent4": "5B8C3A",
    "accent5": "7A8B99",  # 注記の灰色
    "accent6": "C0504D",
    "hlink": "1C7CA8",
    "folHlink": "6B5B95",
}

DK2 = MSO_THEME_COLOR.TEXT_2
TX1 = MSO_THEME_COLOR.TEXT_1
WHITE = MSO_THEME_COLOR.BACKGROUND_1
LT2 = MSO_THEME_COLOR.BACKGROUND_2
ACC1 = MSO_THEME_COLOR.ACCENT_1
ACC3 = MSO_THEME_COLOR.ACCENT_3
ACC4 = MSO_THEME_COLOR.ACCENT_4
ACC5 = MSO_THEME_COLOR.ACCENT_5
ACC6 = MSO_THEME_COLOR.ACCENT_6

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
TOTAL = 11


# ---------------------------------------------------------------- テーマ
def apply_theme(prs):
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    ns = {"a": A}
    root.set("name", "実務訓練 成果発表")
    clr = root.find(".//a:clrScheme", ns)
    clr.set("name", "実務訓練 成果発表")
    for key, hexv in THEME_COLORS.items():
        el = clr.find(f"a:{key}", ns)
        for c in list(el):
            el.remove(c)
        etree.SubElement(el, f"{{{A}}}srgbClr", val=hexv)
    fs = root.find(".//a:fontScheme", ns)
    fs.set("name", "実務訓練 成果発表")
    for tag in ("majorFont", "minorFont"):
        f = fs.find(f"a:{tag}", ns)
        f.find("a:latin", ns).set("typeface", FONT)
        f.find("a:ea", ns).set("typeface", FONT)
        for sf in f.findall("a:font", ns):
            if sf.get("script") == "Jpan":
                sf.set("typeface", "メイリオ")
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def widen_master(prs, factor):
    """4:3 の元テンプレートを 16:9 にしたので、マスターとレイアウトの枠を横にのばす。"""
    targets = [prs.slide_master] + list(prs.slide_layouts)
    for t in targets:
        for sh in t.shapes:
            if sh.left is not None and sh.width is not None:
                sh.left = Emu(int(sh.left * factor))
                sh.width = Emu(int(sh.width * factor))


# ---------------------------------------------------------------- アイコン（白抜き PNG）
S = 1024
W = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)
LW = int(S * 0.075)


def _p(*xy):
    return [(x * S, y * S) for x, y in zip(xy[::2], xy[1::2])]


def _line(d, pts, width=LW):
    d.line(pts, fill=W, width=width, joint="curve")
    r = width / 2
    for x, y in (pts[0], pts[-1]):
        d.ellipse([x - r, y - r, x + r, y + r], fill=W)


def _circle(d, cx, cy, r, fill=W):
    d.ellipse([(cx - r) * S, (cy - r) * S, (cx + r) * S, (cy + r) * S], fill=fill)


def _ring(d, cx, cy, r, width=LW):
    d.ellipse([(cx - r) * S, (cy - r) * S, (cx + r) * S, (cy + r) * S], outline=W, width=width)


def _rect(d, x0, y0, x1, y1, fill=W, radius=0.0):
    if radius:
        d.rounded_rectangle([x0 * S, y0 * S, x1 * S, y1 * S], radius=radius * S, fill=fill)
    else:
        d.rectangle([x0 * S, y0 * S, x1 * S, y1 * S], fill=fill)


def icon_png(kind, alpha=255):
    im = Image.new("RGBA", (S, S), CLEAR)
    d = ImageDraw.Draw(im)
    if kind == "bubble":
        d.rounded_rectangle([0.12 * S, 0.18 * S, 0.88 * S, 0.70 * S], radius=0.13 * S, fill=W)
        d.polygon(_p(0.26, 0.64, 0.20, 0.86, 0.48, 0.68), fill=W)
        for x in (0.33, 0.50, 0.67):
            _circle(d, x, 0.44, 0.055, CLEAR)
    elif kind == "code":
        _line(d, _p(0.33, 0.28, 0.12, 0.50, 0.33, 0.72))
        _line(d, _p(0.67, 0.28, 0.88, 0.50, 0.67, 0.72))
        _line(d, _p(0.57, 0.22, 0.43, 0.78))
    elif kind == "browser":
        d.rounded_rectangle([0.10 * S, 0.16 * S, 0.90 * S, 0.84 * S], radius=0.08 * S, outline=W, width=LW)
        d.rounded_rectangle([0.10 * S, 0.16 * S, 0.90 * S, 0.36 * S], radius=0.08 * S, fill=W)
        _line(d, _p(0.32, 0.60, 0.45, 0.72, 0.68, 0.48), int(LW * 1.1))
    elif kind == "rain":
        _circle(d, 0.36, 0.40, 0.16)
        _circle(d, 0.57, 0.33, 0.20)
        _circle(d, 0.73, 0.45, 0.13)
        d.rounded_rectangle([0.14 * S, 0.38 * S, 0.86 * S, 0.58 * S], radius=0.10 * S, fill=W)
        for x in (0.32, 0.50, 0.68):
            _line(d, _p(x, 0.70, x - 0.05, 0.86), int(LW * 0.85))
    elif kind == "waves":
        for k in range(3):
            y0 = 0.30 + 0.20 * k
            pts = []
            for i in range(61):
                x = 0.12 + 0.76 * i / 60
                pts.append((x * S, (y0 + 0.055 * math.sin(2 * math.pi * (x - 0.12) / 0.38)) * S))
            _line(d, pts)
    elif kind == "pin":
        _circle(d, 0.50, 0.38, 0.26)
        d.polygon(_p(0.28, 0.52, 0.72, 0.52, 0.50, 0.90), fill=W)
        _circle(d, 0.50, 0.38, 0.10, CLEAR)
    elif kind == "camera":
        d.rounded_rectangle([0.34 * S, 0.18 * S, 0.62 * S, 0.34 * S], radius=0.04 * S, fill=W)
        d.rounded_rectangle([0.10 * S, 0.28 * S, 0.90 * S, 0.80 * S], radius=0.09 * S, fill=W)
        _circle(d, 0.50, 0.54, 0.19, CLEAR)
        _circle(d, 0.50, 0.54, 0.11)
    elif kind == "table":
        d.rounded_rectangle([0.14 * S, 0.16 * S, 0.86 * S, 0.84 * S], radius=0.06 * S, outline=W, width=LW)
        d.rectangle([0.14 * S, 0.16 * S, 0.86 * S, 0.38 * S], fill=W)
        d.rounded_rectangle([0.14 * S, 0.16 * S, 0.86 * S, 0.40 * S], radius=0.06 * S, fill=W)
        d.line(_p(0.14, 0.62, 0.86, 0.62), fill=W, width=int(LW * 0.7))
        d.line(_p(0.42, 0.38, 0.42, 0.84), fill=W, width=int(LW * 0.7))
    elif kind == "flow":
        d.rounded_rectangle([0.28 * S, 0.06 * S, 0.72 * S, 0.25 * S], radius=0.04 * S, fill=W)
        d.polygon(_p(0.50, 0.37, 0.75, 0.50, 0.50, 0.63, 0.25, 0.50), fill=W)
        d.rounded_rectangle([0.28 * S, 0.75 * S, 0.72 * S, 0.94 * S], radius=0.04 * S, fill=W)
        for y0, y1 in ((0.24, 0.38), (0.62, 0.76)):
            d.line(_p(0.50, y0, 0.50, y1), fill=W, width=int(LW * 0.7))
    elif kind == "doc":
        outline = _p(0.22, 0.10, 0.60, 0.10, 0.80, 0.30, 0.80, 0.90, 0.22, 0.90, 0.22, 0.10)
        d.line(outline, fill=W, width=LW, joint="curve")
        d.polygon(_p(0.60, 0.10, 0.80, 0.30, 0.60, 0.30), fill=W)
        for y in (0.48, 0.62, 0.76):
            _line(d, _p(0.36, y, 0.66, y), int(LW * 0.75))
    elif kind == "building":
        _rect(d, 0.20, 0.10, 0.80, 0.90, radius=0.04)
        for x0 in (0.30, 0.57):
            for y0 in (0.20, 0.38, 0.56):
                _rect(d, x0, y0, x0 + 0.13, y0 + 0.11, CLEAR)
        _rect(d, 0.43, 0.74, 0.57, 0.91, CLEAR)
    elif kind == "calendar":
        d.rounded_rectangle([0.12 * S, 0.20 * S, 0.88 * S, 0.88 * S], radius=0.07 * S, outline=W, width=LW)
        _rect(d, 0.12, 0.20, 0.88, 0.40, radius=0.07)
        for x in (0.32, 0.68):
            _line(d, _p(x, 0.10, x, 0.26))
        for x0 in (0.25, 0.44, 0.63):
            for y0 in (0.50, 0.68):
                _rect(d, x0, y0, x0 + 0.12, y0 + 0.10, radius=0.02)
    elif kind == "target":
        _ring(d, 0.50, 0.50, 0.38)
        _ring(d, 0.50, 0.50, 0.22)
        _circle(d, 0.50, 0.50, 0.08)
    elif kind == "lock":
        d.arc([0.29 * S, 0.12 * S, 0.71 * S, 0.56 * S], 180, 360, fill=W, width=LW)
        for x in (0.3275, 0.6725):
            _rect(d, x - 0.0375, 0.33, x + 0.0375, 0.50)
        _rect(d, 0.18, 0.46, 0.82, 0.90, radius=0.07)
        _circle(d, 0.50, 0.63, 0.07, CLEAR)
        _rect(d, 0.47, 0.64, 0.53, 0.78, CLEAR)
    elif kind == "check":
        _ring(d, 0.50, 0.50, 0.38)
        _line(d, _p(0.33, 0.52, 0.45, 0.64, 0.68, 0.39), int(LW * 1.1))
    elif kind == "bulb":
        _circle(d, 0.50, 0.40, 0.27)
        _rect(d, 0.38, 0.56, 0.62, 0.74, radius=0.03)
        _rect(d, 0.40, 0.78, 0.60, 0.88, radius=0.04)
    elif kind == "person":
        _circle(d, 0.50, 0.30, 0.17)
        d.ellipse([0.18 * S, 0.54 * S, 0.82 * S, 1.14 * S], fill=W)
        _rect(d, 0.0, 0.88, 1.0, 1.0, CLEAR)
    elif kind == "calc":
        _rect(d, 0.20, 0.08, 0.80, 0.92, radius=0.07)
        _rect(d, 0.30, 0.17, 0.70, 0.33, CLEAR, radius=0.02)
        for x0 in (0.30, 0.445, 0.59):
            for y0 in (0.43, 0.585, 0.74):
                _rect(d, x0, y0, x0 + 0.11, y0 + 0.10, CLEAR, radius=0.02)
    else:
        raise ValueError(kind)
    if alpha != 255:
        im.putalpha(im.getchannel("A").point(lambda v: v * alpha // 255))
    im = im.resize((256, 256), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    return buf


# ---------------------------------------------------------------- 部品
def set_run(run, text, size, bold=False, color=TX1):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.theme_color = color
    f.language_id = MSO_LANGUAGE_ID.JAPANESE


def add_text(slide, name, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT, ls=1.4,
             bullet=False, after=0):
    """paras = [[(text, size, bold, color), ...], ...]  1 要素が 1 段落。

    行の高さは文字の大きさ × ls の固定値にする（メイリオは行がとても高いので、
    フォントまかせにすると PowerPoint で枠からはみ出しやすい）。
    bullet=True なら各段落の頭に「•」（PowerPoint の箇条書き）をつける。"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        size = max(r[1] for r in runs)
        p.line_spacing = Pt(size * ls)
        if after and i < len(paras) - 1:
            p.space_after = Pt(after)
        if bullet:
            ppr = p._p.get_or_add_pPr()
            ppr.set("marL", str(int(Pt(size * 1.1))))
            ppr.set("indent", str(-int(Pt(size * 1.1))))
            bc = etree.SubElement(ppr, f"{{{A}}}buClr")
            etree.SubElement(bc, f"{{{A}}}schemeClr", val="accent1")
            etree.SubElement(ppr, f"{{{A}}}buFont", typeface="Arial")
            etree.SubElement(ppr, f"{{{A}}}buChar", char="•")
        for text, sz, bold, color in runs:
            set_run(p.add_run(), text, sz, bold, color)
    return tb


def _no_style(sh):
    st = sh._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if st is not None:
        sh._element.remove(st)


def lines(texts, size, bold=False, color=TX1):
    """1 行ずつ段落にする（日本語の折り返し位置をこちらで決める）。"""
    return [[(t, size, bold, color)] for t in texts]


def add_box(slide, name, x, y, w, h, color, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08):
    sh = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.name = name
    sh.fill.solid()
    sh.fill.fore_color.theme_color = color
    sh.line.fill.background()
    _no_style(sh)
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = radius
    return sh


def add_icon(slide, name, kind, x, y, d, color):
    add_box(slide, name + "_円", x, y, d, d, color, shape=MSO_SHAPE.OVAL)
    s = d * 0.58
    pic = slide.shapes.add_picture(icon_png(kind), Inches(x + (d - s) / 2), Inches(y + (d - s) / 2), Inches(s), Inches(s))
    pic.name = name
    return pic


def add_pill(slide, name, text, x, y, color=DK2, size=12, h=0.32):
    """小さな札（濃い色・白い字）。幅は文字数から決める。"""
    em = sum(0.55 if ord(c) < 128 else 1.0 for c in text)
    w = em * size / 72 + 0.36
    add_box(slide, name + "_札", x, y, w, h, color, radius=0.5)
    add_text(slide, name, x, y, w, h, [[(text, size, True, WHITE)]], anchor=MSO_ANCHOR.MIDDLE,
             align=PP_ALIGN.CENTER, ls=1.2)
    return w


def add_arrow(slide, name, x, y, w, h, color=ACC1, shape=MSO_SHAPE.CHEVRON):
    ar = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    ar.name = name
    ar.fill.solid()
    ar.fill.fore_color.theme_color = color
    ar.line.fill.background()
    _no_style(ar)
    return ar


def add_shot(slide, name, file, x, y, w=None, h=None, shadow=False):
    """画面の画像を置く。w か h の片方だけなら、もう片方は画像の縦横比で決める。"""
    iw, ih = Image.open(os.path.join(IMG, file)).size
    if h is None:
        h = w * ih / iw
    if w is None:
        w = h * iw / ih
    pic = slide.shapes.add_picture(os.path.join(IMG, file), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    pic.line.color.theme_color = ACC5
    pic.line.width = Pt(0.75)
    if shadow:
        eff = etree.SubElement(pic._element.spPr, f"{{{A}}}effectLst")
        sh = etree.SubElement(eff, f"{{{A}}}outerShdw", blurRad="88900", dist="25400", dir="5400000",
                              algn="t", rotWithShape="0")
        clr = etree.SubElement(sh, f"{{{A}}}srgbClr", val="000000")
        etree.SubElement(clr, f"{{{A}}}alpha", val="35000")
    return x, y, w, h


def set_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.theme_color = color


def new_slide(prs, no, kicker, title, dark=False):
    """見出しつきのスライド。上に小見出し、その下に見出し、右下にページ番号。"""
    s = prs.slides.add_slide(prs.slide_layouts[5])
    if dark:
        set_background(s, DK2)
    add_text(s, "小見出し", 0.6, 0.45, 12.13, 0.4, [[(kicker, 16, True, ACC3 if dark else ACC1)]])
    t = s.shapes.title
    t.left, t.top, t.width, t.height = Inches(0.6), Inches(0.85), Inches(12.13), Inches(0.8)
    tf = t.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    p.line_spacing = Pt(36 * 1.25)
    set_run(p.add_run(), title, 36, True, WHITE if dark else DK2)
    add_text(s, "ページ番号", 11.73, 6.98, 1.0, 0.3, [[(f"{no} / {TOTAL}", 11, False, LT2 if dark else ACC5)]],
             align=PP_ALIGN.RIGHT, ls=1.2)
    return s


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ---------------------------------------------------------------- 1. 表紙
def slide_cover(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(s, DK2)
    pic = s.shapes.add_picture(icon_png("waves", alpha=45), Inches(8.4), Inches(1.0), Inches(4.4), Inches(4.4))
    pic.name = "かざりの波"
    add_text(s, "発表の種類", 0.8, 1.5, 8.0, 0.45, [[("実務訓練 成果発表", 20, True, ACC3)]])
    add_text(s, "題名", 0.8, 2.15, 10.5, 1.9,
             [[("河川の業務を学び、", 44, True, WHITE)], [("くり返し作業をAIで減らす", 44, True, WHITE)]], ls=1.3)
    add_text(s, "訓練先と期間", 0.8, 4.4, 9.0, 0.9,
             [[("訓練先　", 18, True, ACC3), ("建設コンサルタント（河川部門）", 18, False, WHITE)],
              [("期　間　", 18, True, ACC3), ("約4ヶ月", 18, False, WHITE)]], ls=1.5)
    add_text(s, "名前", 0.8, 5.75, 9.0, 0.5, [[("【学科・学年】　【氏名】", 22, True, WHITE)]], ls=1.3)
    notes(s,
          "【学科・学年】の【氏名】です。\n"
          "これから、4ヶ月間の実務訓練の成果を発表します。"
          "訓練先は、川の計画や設計を行う建設コンサルタントで、河川部門に配属されました。\n"
          "題名のとおり、河川の業務を学びながら、現場で見つけたくり返しの手作業を、"
          "AI を使って減らす取り組みをしました。")


# ---------------------------------------------------------------- 2. 概要
def slide_outline(prs):
    s = new_slide(prs, 2, "1. 実務訓練の概要", "4ヶ月で、河川の業務の流れを学んだ")
    rows = [
        ("building", "訓練先", "建設コンサルタント（河川部門）", ["川や道路などの計画・設計を、", "国や自治体から受けて行う会社"]),
        ("calendar", "期間", "約4ヶ月（【○月】〜【○月】）", ["社員の方について、", "実際の業務に加わった"]),
        ("target", "目標", "業務の流れを知り、役に立つ", ["大学で学んだことが、", "現場でどう使われるかを知る"]),
    ]
    for i, (icon, label, value, desc) in enumerate(rows):
        y = 1.95 + i * 1.6
        n = f"概要{i + 1}"
        add_icon(s, n + "_アイコン", icon, 0.6, y + 0.08, 0.8, DK2)
        add_text(s, n + "_項目", 1.65, y, 4.7, 0.35, [[(label, 13, True, ACC1)]], ls=1.2)
        add_text(s, n + "_中身", 1.65, y + 0.33, 4.7, 0.45, [[(value, 20, True, DK2)]], ls=1.2)
        add_text(s, n + "_説明", 1.65, y + 0.82, 4.7, 0.62, lines(desc, 14))

    cx, cy, cw, ch = 6.75, 1.95, 5.98, 4.75
    add_box(s, "流れ_台", cx, cy, cw, ch, LT2, radius=0.04)
    add_text(s, "流れ_見出し", cx + 0.3, cy + 0.22, 5.0, 0.4, [[("4ヶ月の流れ", 18, True, DK2)]], ls=1.2)
    phases = [
        ("前半", "業務を知る・補助する", ["業務の進め方や、資料のつくり方を教わる", "現地踏査・測量の補助、資料整理など"]),
        ("後半", "困りごとを、ツールで解決", ["くり返しの手作業を見つける", "生成AIでツールにし、職場で使ってもらう"]),
    ]
    for i, (pill, title, items) in enumerate(phases):
        y = cy + 0.8 + i * 2.0
        n = f"流れ{i + 1}"
        add_box(s, n + "_枠", cx + 0.3, y, cw - 0.6, 1.72, WHITE, radius=0.06)
        add_pill(s, n + "_時期", pill, cx + 0.55, y + 0.22, DK2, 13, 0.36)
        add_text(s, n + "_名前", cx + 1.5, y + 0.2, 4.0, 0.4, [[(title, 18, True, DK2)]],
                 anchor=MSO_ANCHOR.MIDDLE, ls=1.2)
        add_text(s, n + "_中身", cx + 0.6, y + 0.78, cw - 1.2, 0.8, lines(items, 14), bullet=True)
        if i == 0:
            add_arrow(s, "流れ_矢印", cx + cw / 2 - 0.25, y + 1.76, 0.5, 0.22, ACC1, MSO_SHAPE.DOWN_ARROW)
    notes(s,
          "まず、実務訓練の概要です。\n"
          "訓練先は建設コンサルタントです。国や自治体から仕事を受けて、川や道路などの計画や設計を行う会社です。"
          "私は河川部門に入り、約4ヶ月、社員の方について実際の業務に加わりました。\n"
          "目標は、業務の流れを知ること、そして大学で学んだことが現場でどう使われているかを知ることです。\n"
          "前半は、業務の進め方を教わりながら、現地踏査や測量の補助、資料の整理、報告書づくりの補助をしました。"
          "後半は、その中で見つけたくり返しの手作業を、生成AIでツールにして、職場の方に使ってもらいました。")


# ---------------------------------------------------------------- 3. 担当した業務
def slide_work(prs):
    s = new_slide(prs, 3, "2. 担当した業務", "河川の計画・設計の流れの中で、補助を担当した")
    steps = [
        ("flow", "計画準備", ["業務の流れ図", "工程表の作成"]),
        ("waves", "現地踏査", ["現地踏査・", "測量の補助"]),
        ("table", "資料の整理", ["貸与資料の", "一覧づくり", "雨量データ整理"]),
        ("pin", "検討・設計", ["設計変更の", "影響の確認"]),
        ("calc", "数量計算", ["図面と数量", "計算書の照合"]),
        ("doc", "報告書作成", ["図表づくり", "製本の準備"]),
    ]
    bw, gap = 1.8, (12.13 - 6 * 1.8) / 5
    for i, (icon, name, did) in enumerate(steps):
        x = 0.6 + i * (bw + gap)
        n = f"工程{i + 1}"
        add_box(s, n + "_名前の枠", x, 1.98, bw, 0.6, DK2, radius=0.12)
        add_text(s, n + "_名前", x, 1.98, bw, 0.6, [[(name, 16, True, WHITE)]], anchor=MSO_ANCHOR.MIDDLE,
                 align=PP_ALIGN.CENTER, ls=1.2)
        if i < 5:
            add_arrow(s, f"矢印{i + 1}", x + bw + gap / 2 - 0.07, 2.13, 0.14, 0.3)
        add_box(s, n + "_台", x, 2.78, bw, 2.62, LT2, radius=0.06)
        add_icon(s, n + "_アイコン", icon, x + (bw - 0.7) / 2, 2.98, 0.7, ACC1)
        add_text(s, n + "_札", x, 3.82, bw, 0.3, [[("担当したこと", 12, True, ACC1)]], align=PP_ALIGN.CENTER, ls=1.2)
        add_text(s, n + "_中身", x + 0.12, 4.18, bw - 0.24, 1.1, lines(did, 14), align=PP_ALIGN.CENTER)

    add_icon(s, "注意_アイコン", "lock", 0.6, 5.82, 0.62, DK2)
    add_text(s, "注意", 1.42, 5.75, 11.3, 0.8,
             [[("業務名・場所・数値などの会社の情報は、この発表には載せていません", 16, True, DK2)],
              [("流れ図は、河川の業務に共通する一般的なものです", 14, False, TX1)]], anchor=MSO_ANCHOR.MIDDLE)
    notes(s,
          "次に、担当した業務です。\n"
          "河川の計画や設計の業務は、おおまかに、計画準備、現地踏査、資料の整理、検討・設計、数量計算、報告書作成、という流れで進みます。"
          "私は、この流れのそれぞれで補助を担当しました。\n"
          "たとえば、計画準備では業務の流れ図や工程表の作成、現地踏査では踏査と測量の補助、"
          "資料の整理では、お客さんから借りた資料の一覧づくりや雨量データの整理、"
          "報告書作成では図表づくりや製本の準備をしました。\n"
          "なお、業務名や場所、数値などの会社の情報は、この発表には載せていません。"
          "流れ図は、河川の業務に共通する一般的なものです。")


# ---------------------------------------------------------------- 4. 現場調査
def add_poly(slide, name, pts, color):
    """点（インチ）を順につないだ、ぬりつぶしの多角形。"""
    fb = slide.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]))
    fb.add_line_segments([(Inches(x), Inches(y)) for x, y in pts[1:]], close=True)
    sh = fb.convert_to_shape()
    sh.name = name
    sh.fill.solid()
    sh.fill.fore_color.theme_color = color
    sh.line.fill.background()
    _no_style(sh)
    return sh


def slide_field(prs):
    s = new_slide(prs, 4, "3. 現場調査", "現場に出て、川を自分の目で確かめた")

    # 左：川の断面のイメージ図（写真は使わない）に、やったことを書きこむ
    cx, cy, cw, ch = 0.6, 1.95, 6.3, 4.8
    add_box(s, "断面図_台", cx, cy, cw, ch, LT2, radius=0.04)
    add_text(s, "断面図_見出し", cx + 0.3, cy + 0.2, cw - 0.6, 0.4,
             [[("川の現地踏査・測量の補助", 18, True, DK2)]], ls=1.2)
    add_text(s, "断面図_説明", cx + 0.3, cy + 0.6, cw - 0.6, 0.32,
             [[("川沿いを歩き、先輩の説明を聞きながら確かめた", 14, False, TX1)]], ls=1.2)
    ground = [(0.85, 4.75), (1.2, 4.75), (1.65, 3.95), (1.95, 3.95), (2.5, 4.9), (2.85, 4.9), (3.05, 5.75),
              (4.45, 5.75), (4.65, 4.9), (5.0, 4.9), (5.55, 3.95), (5.85, 3.95), (6.3, 4.75), (6.65, 4.75),
              (6.65, 6.3), (0.85, 6.3)]
    add_poly(s, "断面図_地面", ground, ACC4)
    add_poly(s, "断面図_水", [(2.92, 5.2), (4.58, 5.2), (4.45, 5.75), (3.05, 5.75)], ACC1)
    for i, x in enumerate((1.45, 5.35)):
        add_text(s, f"断面図_堤防{i + 1}", x, 4.35, 0.7, 0.3, [[("堤防", 12, True, WHITE)]], align=PP_ALIGN.CENTER, ls=1.2)
    add_text(s, "断面図_川", 3.35, 5.33, 0.8, 0.3, [[("川", 12, True, WHITE)]], align=PP_ALIGN.CENTER, ls=1.2)
    add_text(s, "断面図_注記", cx + 0.3, 6.35, cw - 0.6, 0.3, [[("※ イメージ図", 12, False, ACC5)]], ls=1.2)

    # ① 写真：左の堤防の上
    add_icon(s, "やったこと1_アイコン", "camera", 1.55, 3.3, 0.5, DK2)
    add_pill(s, "やったこと1", "① 写真を撮る", 2.12, 3.39, DK2, 12)
    # ② 測る：高水敷に立てた標尺（白と赤）
    for k in range(4):
        add_box(s, f"標尺{k + 1}", 4.79, 4.1 + k * 0.2, 0.09, 0.2, ACC6 if k % 2 == 0 else WHITE,
                shape=MSO_SHAPE.RECTANGLE)
    add_pill(s, "やったこと2", "② 高さ・水位を測る", 2.74, 4.21, DK2, 12)
    # ③ 記録：右の堤防の上
    add_icon(s, "やったこと3_アイコン", "doc", 5.45, 3.3, 0.5, DK2)
    add_pill(s, "やったこと3", "③ 記録する", 4.07, 3.39, DK2, 12)

    # 右：現場で学んだこと
    rx, rw = 7.2, 5.53
    add_text(s, "学んだこと_見出し", rx, 1.95, rw, 0.4, [[("現場で学んだこと", 20, True, DK2)]], ls=1.2)
    learned = [
        ("pin", "図面と現地はちがう", ["図面や地図だけではわからないことが、", "現地で見て初めてわかった"]),
        ("check", "事前の準備が大切", ["確認する所・撮る写真・持ち物を、", "行く前に決めておく"]),
        ("camera", "記録と写真が大切", ["報告書で使うので、撮った場所と", "向きがわかるように残す"]),
    ]
    for i, (icon, title, desc) in enumerate(learned):
        y = 2.45 + i * 1.33
        n = f"現場で学んだこと{i + 1}"
        add_box(s, n + "_台", rx, y, rw, 1.18, LT2, radius=0.08)
        add_icon(s, n + "_アイコン", icon, rx + 0.25, y + 0.26, 0.66, ACC1)
        add_text(s, n + "_名前", rx + 1.12, y + 0.13, rw - 1.3, 0.38, [[(title, 18, True, DK2)]], ls=1.2)
        add_text(s, n + "_中身", rx + 1.12, y + 0.53, rw - 1.3, 0.6, lines(desc, 14), ls=1.35)
    add_text(s, "次へのつながり", rx, 6.45, rw, 0.32,
             [[("→ 帰ってからは、記録をもとに資料・報告書づくりへ", 14, True, ACC1)]], ls=1.2)
    notes(s,
          "実際に、現場調査にも行きました。\n"
          "行ったのは、川の現地踏査と、測量の補助です。川沿いを歩きながら、先輩の説明を聞いて、川や周りの様子を確かめました。"
          "その中で、決まった場所と向きで写真を撮ること、標尺などを使って高さや水位を測ること、"
          "見たことや測った値を野帳に記録することを担当しました。\n"
          "現場で学んだことは3つあります。\n"
          "1つ目は、図面と現地はちがうということです。図面や地図だけではわからないことが、現地で見て初めてわかりました。\n"
          "2つ目は、事前の準備の大切さです。現場では時間が限られるので、確認する所、撮る写真、持ち物を行く前に決めておくことが大切です。\n"
          "3つ目は、記録と写真の大切さです。あとで報告書に使うので、撮った場所と向きがわかるように残す必要があります。\n"
          "現場から帰ったあとは、集めた記録をもとに資料や報告書をつくります。その作業の中で気づいたのが、次にお話しする課題です。")


# ---------------------------------------------------------------- 5. 課題
def slide_issue(prs):
    s = new_slide(prs, 5, "4. 気づいた課題", "くり返しの手作業に、多くの時間がかかっていた")
    cards = [
        ("flow", "流れ図・工程表", ["PowerPoint で図形を", "1つずつ並べ、Excel で", "線を引いて工程表をつくる"]),
        ("doc", "報告書の仕上げ", ["A3の図面が縮小された", "ページを、1枚ずつ", "手で差しかえる"]),
        ("rain", "観測データ", ["形式がばらばらの", "雨量・水位のデータを、", "年ごとに手でまとめ直す"]),
    ]
    cw = 3.75
    gap = (12.13 - 3 * cw) / 2
    for i, (icon, title, desc) in enumerate(cards):
        x = 0.6 + i * (cw + gap)
        n = f"課題{i + 1}"
        add_box(s, n + "_台", x, 1.95, cw, 3.3, LT2, radius=0.05)
        add_icon(s, n + "_アイコン", icon, x + 0.3, 2.25, 0.8, DK2)
        add_text(s, n + "_名前", x + 1.3, 2.25, cw - 1.5, 0.8, [[(title, 20, True, DK2)]],
                 anchor=MSO_ANCHOR.MIDDLE, ls=1.2)
        add_pill(s, n + "_これまで", "これまで", x + 0.3, 3.32, ACC5, 12)
        add_text(s, n + "_中身", x + 0.3, 3.8, cw - 0.6, 1.3, lines(desc, 16), ls=1.45)

    add_box(s, "伝えたいこと_枠", 0.6, 5.55, 12.13, 1.1, DK2, radius=0.1)
    add_icon(s, "伝えたいこと_アイコン", "bulb", 0.95, 5.77, 0.66, ACC3)
    add_text(s, "伝えたいこと", 1.9, 5.55, 10.6, 1.1,
             [[("くり返しの手作業を減らせば、「考える仕事」に時間を使える", 22, True, WHITE)]],
             anchor=MSO_ANCHOR.MIDDLE, ls=1.3)
    notes(s,
          "補助をする中で気づいたのは、くり返しの手作業に多くの時間がかかっていることです。\n"
          "たとえば、PowerPoint で四角や矢印を1つずつ並べて業務の流れ図を描き、Excel で線を引いて工程表をつくる作業。"
          "報告書を A3 の見開きにまとめるとき、A3 の図面が縮小されてしまうページを1枚ずつ手で差しかえる作業。"
          "形式がばらばらの雨量や水位のデータを、年ごとに手でまとめ直す作業です。\n"
          "どれも大事な作業ですが、技術者が本当に時間を使いたいのは、検討や判断といった「考える仕事」です。"
          "そこで、くり返しの手作業を道具で減らせないかと考えました。")


# ---------------------------------------------------------------- 6. 取り組み
def slide_approach(prs):
    s = new_slide(prs, 6, "5. 取り組み ― Claude Code（AI）を使う", "生成AIで、業務ツールを自分でつくる")
    steps = [
        ("bubble", "STEP 1", "言葉で頼む",
         ["困りごとを、", "ふだんの言葉で伝える"],
         lines(["例）「雨量を年ごとの Excel に", "まとめるツールを作って」"], 14, False, DK2)),
        ("code", "STEP 2", "AIが作って直す",
         ["プログラムを書いて動かし、", "まちがいも自分で直す"],
         [[("書く → 試す → 直す", 16, True, DK2)], [("を、AI が自動でくり返す", 14, False, TX1)]]),
        ("person", "STEP 3", "使ってもらう",
         ["職場の人に使ってもらい、", "意見をもとに直す"],
         [[("ブラウザで開くだけ", 16, True, DK2)], [("インストール不要", 14, False, TX1)]]),
    ]
    cw, gap, top, ch = 3.65, 0.59, 1.95, 2.95
    for i, (icon, step, label, desc, inner) in enumerate(steps):
        x = 0.6 + i * (cw + gap)
        n = f"手順{i + 1}"
        add_box(s, n + "_カード", x, top, cw, ch, LT2, radius=0.06)
        add_icon(s, n + "_アイコン", icon, x + 0.3, top + 0.3, 0.8, DK2)
        add_text(s, n + "_名前", x + 1.28, top + 0.3, cw - 1.58, 0.8,
                 [[(step, 12, True, ACC1)], [(label, 20, True, DK2)]], anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, n + "_説明", x + 0.3, top + 1.28, cw - 0.5, 0.66, lines(desc, 14))
        add_box(s, n + "_例の枠", x + 0.22, top + 2.0, cw - 0.44, 0.75, WHITE, radius=0.12)
        add_text(s, n + "_例", x + 0.38, top + 2.0, cw - 0.76, 0.75, inner, anchor=MSO_ANCHOR.MIDDLE, ls=1.3)
        if i < 2:
            add_arrow(s, f"矢印{i + 1}", x + cw + 0.17, top + ch / 2 - 0.25, 0.26, 0.5)

    stats = [
        ([("約", 20, True, ACC1), ("15", 48, True, ACC1), ("本", 20, True, ACC1)],
         ["つくった業務ツール", "（【数を確認】）"]),
        ([("0", 48, True, ACC1), ("行", 20, True, ACC1)],
         ["自分で書いたプログラム", "（専門の知識がなくても作れる）"]),
        ([("数時間", 48, True, ACC1)],
         ["最初のツールが", "形になるまでの時間"]),
    ]
    for i, (runs, label) in enumerate(stats):
        x = 0.6 + i * (cw + gap) + 0.3
        add_text(s, f"実績{i + 1}_数字", x, 5.05, cw - 0.3, 0.95, [runs], anchor=MSO_ANCHOR.BOTTOM, ls=1.2)
        add_text(s, f"実績{i + 1}_説明", x, 6.08, cw - 0.3, 0.7, lines(label, 14))
    notes(s,
          "そこで取り組んだのが、生成AIを使って、業務ツールを自分でつくることです。"
          "使ったのは Claude Code という AI です。\n"
          "やり方は3つの手順です。1つ目、困りごとを、ふだんの言葉で AI に伝えます。"
          "2つ目、AI がプログラムを書いて動かし、まちがいがあれば自分で直します。"
          "3つ目、できたツールを職場の方に使ってもらい、意見をもとに直していきます。"
          "ツールはブラウザで開くだけで使えるので、インストールは要りません。\n"
          "この方法で、約15本の業務ツールをつくりました。私が自分で書いたプログラムは0行で、"
          "最初のツールは数時間で形になりました。")


# ---------------------------------------------------------------- 7. 作ったツール
def slide_tools(prs):
    s = new_slide(prs, 7, "6. 作ったツール", "業務の流れに沿って、約15本のツールをつくった")
    cards = [
        ("flow", "計画準備", "流れ図・工程表", ["フロー図と工程表の作成", "はい・いいえのフローチャート"]),
        ("table", "資料の整理", "資料・データ", ["貸与資料の一覧表づくり", "雨量・観測値を年ごとにまとめる"]),
        ("pin", "検討・設計", "検討の補助", ["遊水地の候補地の検討", "河川計画の条件の整理"]),
        ("calc", "数量計算", "照合・チェック", ["図面・数量計算書のチェック", "設計変更の影響範囲チェック"]),
        ("doc", "報告書作成", "報告書の仕上げ", ["A3見開きの作成", "報告書の厚さの計算"]),
        ("bubble", "ほかの人へ", "広める", ["AIの使い方 手順書（初心者向け）", "社内の発表会で紹介"]),
    ]
    cw, gap = 3.85, (12.13 - 3 * 3.85) / 2
    chh, vgap = 2.3, 0.2
    for i, (icon, step, title, tools) in enumerate(cards):
        x = 0.6 + (i % 3) * (cw + gap)
        y = 1.95 + (i // 3) * (chh + vgap)
        n = f"ツール{i + 1}"
        add_box(s, n + "_台", x, y, cw, chh, LT2, radius=0.05)
        add_icon(s, n + "_アイコン", icon, x + 0.25, y + 0.25, 0.68, DK2 if i < 5 else ACC1)
        add_text(s, n + "_名前", x + 1.1, y + 0.22, cw - 1.3, 0.74,
                 [[(step, 12, True, ACC1)], [(title, 20, True, DK2)]], anchor=MSO_ANCHOR.MIDDLE, ls=1.3)
        add_text(s, n + "_中身", x + 0.3, y + 1.15, cw - 0.5, 1.0, lines(tools, 14), bullet=True, after=4)
    notes(s,
          "つくったツールを、先ほどの業務の流れに沿って並べました。\n"
          "計画準備では、業務の手順からフロー図と工程表をつくるツール。"
          "資料の整理では、借りた資料の一覧表づくりや、雨量・観測値を年ごとにまとめるツール。"
          "検討・設計では、遊水地の候補地の検討や、河川計画の条件の整理。"
          "数量計算では、図面と数量計算書のチェックや、設計変更の影響範囲のチェック。"
          "報告書では、A3見開きの作成や、報告書の厚さの計算です。\n"
          "さらに、ほかの人も同じようにツールを作れるように、初心者向けの手順書をつくり、社内の発表会でも紹介しました。\n"
          "この中から、2つの例を紹介します。")


# ---------------------------------------------------------------- 8. 例① フロー図と工程表
def slide_example_flow(prs):
    s = new_slide(prs, 8, "7. 例① フロー図と工程表", "手順を書くだけで、フロー図と工程表ができる")
    x, y, w, h = add_shot(s, "フロー図の画面", "flow_tool.png", 0.6, 1.98, w=6.55)
    add_pill(s, "フロー図の画面_札", "ツールの画面（左に手順、右にフロー図）", x + 0.15, y + h - 0.47)
    add_text(s, "見本の注記", 0.6, y + h + 0.1, 6.55, 0.3,
             [[("※ 画面は見本のデータ（○○川）で作ったもの", 12, False, ACC5)]], ls=1.2)

    rx, rw = 7.55, 5.18
    rows = [
        ("これまで", ACC5, ["PowerPoint で図形を1つずつ並べ、", "Excel で線を引いて工程表をつくる"]),
        ("ツールでは", ACC1, ["手順を1行ずつ書くだけで、", "フロー図と工程表が同時にできる"]),
    ]
    for i, (label, color, desc) in enumerate(rows):
        yy = 1.98 + i * 1.12
        add_box(s, f"比べる{i + 1}_台", rx, yy, rw, 0.98, LT2, radius=0.1)
        add_pill(s, f"比べる{i + 1}_札", label, rx + 0.2, yy + 0.33, color, 12)
        add_text(s, f"比べる{i + 1}", rx + 1.45, yy, rw - 1.6, 0.98, lines(desc, 14, i == 1, DK2 if i else TX1),
                 anchor=MSO_ANCHOR.MIDDLE, ls=1.35)
    _, iy, _, ih = add_shot(s, "工程表", "koutei_excel.png", rx, 4.38, w=rw, shadow=True)
    add_pill(s, "工程表_札", "できた工程表（Excel）", rx + 0.12, iy - 0.18)
    notes(s,
          "1つ目の例は、フロー図と工程表をつくるツールです。\n"
          "これまでは、PowerPoint で四角や矢印を1つずつ並べてフロー図を描き、"
          "工程表は Excel で線を引いてつくっていました。\n"
          "このツールでは、左側に業務の手順を1行ずつ書くだけで、右側にフロー図ができます。"
          "打合せや照査も記号で書けます。同じ手順から、工程表も Excel でできます。"
          "フロー図は PowerPoint の図形のまま保存できるので、あとから手で直すこともできます。\n"
          "画面は、見本のデータで作ったものです。")


# ---------------------------------------------------------------- 9. 例② 報告書の仕上げ
def slide_example_report(prs):
    s = new_slide(prs, 9, "7. 例② 報告書の仕上げ", "ファイルを入れるだけで、報告書の仕上げが終わる")
    cols = [
        ("doc", "A3見開きの作成", "PDF を入れると、A3 の見開きの形にまとめる", "a3-mihiraki-tool.jpg",
         "縮小されたページを、1枚ずつ手で差しかえ", "A3 のページは自動で、原寸のまま"),
        ("calc", "報告書の厚さ計算", "ファイルを入れると、とじたときの厚さがわかる", "atsusa-keisan-tool.jpg",
         "ページを数えて、厚さを手で計算", "入れるだけで、印刷の前にすぐわかる"),
    ]
    cw = 5.9
    for i, (icon, name, desc, img, before, after) in enumerate(cols):
        x = 0.6 + i * (cw + 0.33)
        n = f"例{i + 1}"
        add_icon(s, n + "_アイコン", icon, x, 1.95, 0.6, ACC1)
        add_text(s, n + "_名前", x + 0.78, 1.89, cw - 0.78, 0.42, [[(name, 20, True, DK2)]],
                 anchor=MSO_ANCHOR.MIDDLE, ls=1.2)
        add_text(s, n + "_説明", x + 0.78, 2.32, cw - 0.78, 0.32, [[(desc, 14, False, TX1)]])
        add_box(s, n + "_台", x, 2.8, cw, 3.92, LT2, radius=0.04)
        add_shot(s, n + "_画面", img, x + 0.45, 2.98, w=cw - 0.9)
        add_text(s, n + "_効果", x + 0.45, 5.92, cw - 0.9, 0.62,
                 [[("これまで　", 14, True, ACC5), (before, 14, False, TX1)],
                  [("ツールで　", 14, True, ACC1), (after, 14, True, DK2)]], ls=1.4)
    notes(s,
          "2つ目の例は、報告書の仕上げです。\n"
          "左は、A3見開きをつくるツールです。報告書を A3 の見開きにまとめると、A3 の図面のページまで縮小されてしまい、"
          "これまでは1枚ずつ手で差しかえていました。このツールでは、PDF を入れるだけで、A3 のページは原寸のまま、"
          "見開きの形にまとめ、ページ番号も入れます。\n"
          "右は、報告書の厚さを計算するツールです。ファイルを入れると、ページ数を数えて、とじたときの厚さがわかります。"
          "印刷の前に、ファイルを何冊に分けるかを決められます。")


# ---------------------------------------------------------------- 10. 工夫したこと
def slide_care(prs):
    s = new_slide(prs, 10, "8. 工夫したこと", "だれでも・安心して使えることを大事にした")
    cells = [
        ("browser", "止められない形にする",
         ["EXE やマクロは、会社のセキュリティで", "止められた。ブラウザで開くだけの形に", "切りかえた"]),
        ("person", "かんたんな画面にする",
         ["画面は「手順」と「結果」だけ。", "専門用語をさけ、ふつうの言葉で書く。", "上に「たとえば」の例をのせる"]),
        ("lock", "情報を守る",
         ["データはパソコンの中だけで処理し、", "外に送らない。公開するときは", "見本のデータを使う"]),
        ("check", "人が確かめる",
         ["AI の結果はそのまま使わず、", "最後は技術者が確認する。", "作り方の手順書も残した"]),
    ]
    cw, chh = 5.9, 2.2
    gx, gy = 12.13 - 2 * cw, 0.3
    for i, (icon, title, desc) in enumerate(cells):
        x = 0.6 + (i % 2) * (cw + gx)
        y = 1.95 + (i // 2) * (chh + gy)
        n = f"工夫{i + 1}"
        add_box(s, n + "_台", x, y, cw, chh, LT2, radius=0.05)
        add_icon(s, n + "_アイコン", icon, x + 0.3, y + 0.3, 0.8, DK2)
        add_text(s, n + "_名前", x + 1.35, y + 0.3, cw - 1.6, 0.5, [[(title, 20, True, DK2)]], ls=1.2)
        add_text(s, n + "_中身", x + 1.35, y + 0.85, cw - 1.6, 1.2, lines(desc, 14))
    notes(s,
          "ツールをつくるときに工夫したことは、4つあります。\n"
          "1つ目は、止められない形にすることです。はじめは EXE やマクロでつくりましたが、会社のセキュリティで止められてしまいました。"
          "そこで、ブラウザで開くだけの形に切りかえました。\n"
          "2つ目は、かんたんな画面にすることです。画面には手順と結果だけをのせ、ふつうの言葉で書きました。\n"
          "3つ目は、情報を守ることです。データはパソコンの中だけで処理して、外には送りません。\n"
          "4つ目は、人が確かめることです。AI の結果はそのまま使わず、最後は技術者が確認します。"
          "また、ほかの人も作れるように、作り方の手順書を残しました。")


# ---------------------------------------------------------------- 11. まとめ
def slide_summary(prs):
    s = new_slide(prs, 11, "9. まとめ", "学んだこと と これから", dark=True)
    add_text(s, "学んだこと_見出し", 0.6, 1.92, 7.0, 0.4, [[("学んだこと", 20, True, ACC3)]], ls=1.2)
    learned = [
        ("現場を見ないと、わからないことがある", "図面や地図だけでなく、自分の目で確かめることが大切"),
        ("流れを知ると、困りごとが見える", "業務の全体を知ったから、時間のかかる所に気づけた"),
        ("AIは道具、たしかめるのは人", "正しいかを判断するには、河川の専門知識が欠かせない"),
    ]
    for i, (title, desc) in enumerate(learned):
        y = 2.45 + i * 1.3
        n = f"学んだこと{i + 1}"
        add_box(s, n + "_台", 0.6, y, 7.0, 1.12, LT2, radius=0.08)
        add_box(s, n + "_番号の円", 0.85, y + 0.26, 0.6, 0.6, ACC1, shape=MSO_SHAPE.OVAL)
        add_text(s, n + "_番号", 0.85, y + 0.26, 0.6, 0.6, [[(str(i + 1), 20, True, WHITE)]],
                 anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER, ls=1.2)
        add_text(s, n, 1.7, y, 5.7, 1.12, [[(title, 18, True, DK2)], [(desc, 14, False, TX1)]],
                 anchor=MSO_ANCHOR.MIDDLE, ls=1.4)

    add_text(s, "これから_見出し", 8.0, 1.92, 4.73, 0.4, [[("これから", 20, True, ACC3)]], ls=1.2)
    future = [
        ("bulb", ["大学の授業・研究で、", "河川の専門知識を", "もっと深める"]),
        ("target", ["AIを使いこなし、", "「考える仕事」に時間を", "使える技術者になる"]),
    ]
    for i, (icon, desc) in enumerate(future):
        y = 2.45 + i * 1.95
        n = f"これから{i + 1}"
        add_box(s, n + "_台", 8.0, y, 4.73, 1.77, LT2, radius=0.08)
        add_icon(s, n + "_アイコン", icon, 8.3, y + 0.3, 0.7, ACC1)
        add_text(s, n, 9.25, y, 3.3, 1.77, lines(desc, 16, True, DK2), anchor=MSO_ANCHOR.MIDDLE, ls=1.45)

    add_text(s, "おわりのあいさつ", 0.6, 6.42, 12.13, 0.45, [[("ご清聴ありがとうございました", 20, True, WHITE)]],
             align=PP_ALIGN.CENTER, ls=1.2)
    notes(s,
          "最後に、学んだことと、これからについてです。\n"
          "学んだことは3つあります。1つ目は、現場を見ないとわからないことがある、ということです。"
          "図面や地図だけでなく、自分の目で確かめることが大切だと感じました。"
          "2つ目は、業務の全体の流れを知ったからこそ、どこに時間がかかっているかに気づけたことです。"
          "3つ目は、AI はあくまで道具で、結果が正しいかを判断するには、河川の専門知識が欠かせないということです。\n"
          "これからは、大学の授業や研究で河川の専門知識をもっと深めたいと考えています。"
          "そして、AI を使いこなして、「考える仕事」に時間を使える技術者になりたいです。\n"
          "最後に、受け入れてくださった訓練先の皆さまに感謝いたします。ご清聴ありがとうございました。")


def main():
    prs = Presentation()
    old_w = prs.slide_width
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    widen_master(prs, prs.slide_width / old_w)
    apply_theme(prs)
    prs.core_properties.title = "実務訓練 成果発表"
    prs.core_properties.subject = "河川の業務を学び、くり返し作業をAIで減らす"
    slide_cover(prs)
    slide_outline(prs)
    slide_work(prs)
    slide_field(prs)
    slide_issue(prs)
    slide_approach(prs)
    slide_tools(prs)
    slide_example_flow(prs)
    slide_example_report(prs)
    slide_care(prs)
    slide_summary(prs)
    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
