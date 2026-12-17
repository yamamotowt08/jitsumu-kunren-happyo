# -*- coding: utf-8 -*-
"""大学の実務訓練 成果発表スライド（13枚・約10分）を作る。

使い方:  python3 build_slides.py
出力  :  実務訓練_成果発表.pptx（このファイルと同じフォルダ）

会社の情報（社名・業務名・場所・数値・図面）は載せない。
画面の画像（img/）は、見本のデータ（○○川）で撮ったものと、公開しているツールの画面だけ。
【 】の所は、本人が書きかえる所。話す内容は各スライドの「ノート」に入れている。

人が PowerPoint で作ったような、ふつうの見た目にしている。
  ・見出しは「1. 実務訓練の概要」のような名前＋下に線 1 本、右下にページ番号（ヘッダーとフッター）
  ・文字は少なく、図と画面の画像を中心に（くわしい説明は「ノート」の原稿に）
  ・中身は ■・ の箇条書き、表、四角と矢印。画面の画像には赤枠と吹き出し
  ・図形はすべて PowerPoint の図形のまま（あとから手で直せる）。図形の名前も PowerPoint と同じ付け方
"""
import os
from copy import deepcopy

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE, MSO_THEME_COLOR
from pptx.enum.lang import MSO_LANGUAGE_ID
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu, Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "実務訓練_成果発表.pptx")
IMG = os.path.join(HERE, "img")

FONT = "Meiryo"  # Windows に必ずあるメイリオ
THEME_COLORS = {      # Office の標準に近い色
    "dk1": "000000",
    "lt1": "FFFFFF",
    "dk2": "1F3864",      # 見出しの紺
    "lt2": "E7E6E6",
    "accent1": "2F5597",  # 青（表・図形）
    "accent2": "C00000",  # 赤（強調・赤枠）
    "accent3": "A5A5A5",
    "accent4": "FFC000",
    "accent5": "5B9BD5",  # 水
    "accent6": "70AD47",  # 地面
    "hlink": "0563C1",
    "folHlink": "954F72",
}

TX1 = MSO_THEME_COLOR.TEXT_1
NAVY = MSO_THEME_COLOR.TEXT_2
WHITE = MSO_THEME_COLOR.BACKGROUND_1
BLUE = MSO_THEME_COLOR.ACCENT_1
RED = MSO_THEME_COLOR.ACCENT_2
WATER = MSO_THEME_COLOR.ACCENT_5
GROUND = MSO_THEME_COLOR.ACCENT_6
GRAY = RGBColor(0x59, 0x59, 0x59)
LINE_GRAY = RGBColor(0xA6, 0xA6, 0xA6)
LIGHT = RGBColor(0xDE, 0xE6, 0xF2)  # うすい青（図形の中）
NOTE_BG = RGBColor(0xF2, 0xF2, 0xF2)

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
FOOTER = "実務訓練 成果発表"


# ---------------------------------------------------------------- テーマ
def apply_theme(prs):
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    ns = {"a": A}
    clr = root.find(".//a:clrScheme", ns)
    for key, hexv in THEME_COLORS.items():
        el = clr.find(f"a:{key}", ns)
        for c in list(el):
            el.remove(c)
        etree.SubElement(el, f"{{{A}}}srgbClr", val=hexv)
    fs = root.find(".//a:fontScheme", ns)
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
    for t in [prs.slide_master] + list(prs.slide_layouts):
        for sh in t.shapes:
            if sh.left is not None and sh.width is not None:
                sh.left = Emu(int(sh.left * factor))
                sh.width = Emu(int(sh.width * factor))


# ---------------------------------------------------------------- 部品
def hname(sh, kind):
    """PowerPoint と同じ付け方の名前（例：テキスト ボックス 5）。"""
    sh.name = f"{kind} {sh.shape_id - 1}"
    return sh


def set_run(run, text, size, bold=False, color=TX1):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    if isinstance(color, RGBColor):
        f.color.rgb = color
    elif color is not None:
        f.color.theme_color = color
    f.language_id = MSO_LANGUAGE_ID.JAPANESE


def _bullet(p, char, size, color, indent):
    ppr = p._p.get_or_add_pPr()
    ppr.set("marL", str(int(Inches(indent))))
    ppr.set("indent", str(-int(Pt(size))))
    bc = etree.SubElement(ppr, f"{{{A}}}buClr")
    etree.SubElement(bc, f"{{{A}}}schemeClr", val=color)
    etree.SubElement(ppr, f"{{{A}}}buFont", typeface="メイリオ")
    etree.SubElement(ppr, f"{{{A}}}buChar", char=char)


# 段落の書き方： H＝「■ 見出し」、B＝「・ 箇条書き」、P＝ふつうの文。runs は文字列か [(文字, 大きさ, 太字, 色), ...]
def H(text, size=18):
    return {"runs": [(text, size, True, NAVY)], "bullet": ("■", "tx2", 0.0), "before": 10}


def B(runs, size=16, level=1):
    if isinstance(runs, str):
        runs = [(runs, size, False, TX1)]
    return {"runs": runs, "bullet": ("・", "tx1", 0.32 * level), "before": 3}


def P(runs, size=16, before=0):
    if isinstance(runs, str):
        runs = [(runs, size, False, TX1)]
    return {"runs": runs, "bullet": None, "before": before}


def fill_text(tf, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if i and para["before"]:
            p.space_before = Pt(para["before"])
        if para["bullet"]:
            char, color, indent = para["bullet"]
            size = max(r[1] for r in para["runs"])
            _bullet(p, char, size, color, indent + size / 72)
        for text, size, bold, color in para["runs"]:
            set_run(p.add_run(), text, size, bold, color)


def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    hname(tb, "テキスト ボックス")
    fill_text(tb.text_frame, paras, anchor, align)
    return tb


def _no_style(sh):
    st = sh._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if st is not None:
        sh._element.remove(st)


SHAPE_NAMES = {
    MSO_SHAPE.RECTANGLE: "正方形/長方形",
    MSO_SHAPE.ROUNDED_RECTANGLE: "四角形: 角を丸くする",
    MSO_SHAPE.RIGHT_ARROW: "矢印: 右",
    MSO_SHAPE.DOWN_ARROW: "矢印: 下",
    MSO_SHAPE.PENTAGON: "矢印: 五方向",
    MSO_SHAPE.CHEVRON: "矢印: 山形",
    MSO_SHAPE.RECTANGULAR_CALLOUT: "吹き出し: 四角形",
}


def add_shape(slide, kind, x, y, w, h, fill=None, line=None, line_w=1.25, paras=None,
              anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER):
    """図形。fill・line は色（None なら なし）。paras を入れると中に文字。"""
    sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    hname(sh, SHAPE_NAMES[kind])
    _no_style(sh)
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        if isinstance(fill, RGBColor):
            sh.fill.fore_color.rgb = fill
        else:
            sh.fill.fore_color.theme_color = fill
    if line is None:
        sh.line.fill.background()
    else:
        if isinstance(line, RGBColor):
            sh.line.color.rgb = line
        else:
            sh.line.color.theme_color = line
        sh.line.width = Pt(line_w)
    if paras:
        fill_text(sh.text_frame, paras, anchor, align)
    return sh


def add_line(slide, x1, y1, x2, y2, color=NAVY, width=2.0):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    hname(ln, "直線コネクタ")
    if isinstance(color, RGBColor):
        ln.line.color.rgb = color
    else:
        ln.line.color.theme_color = color
    ln.line.width = Pt(width)
    return ln


def add_pic(slide, file, x, y, w=None, h=None):
    iw, ih = Image.open(os.path.join(IMG, file)).size
    if h is None:
        h = w * ih / iw
    if w is None:
        w = h * iw / ih
    pic = slide.shapes.add_picture(os.path.join(IMG, file), Inches(x), Inches(y), Inches(w), Inches(h))
    hname(pic, "図")
    pic.line.color.rgb = LINE_GRAY
    pic.line.width = Pt(0.75)
    return x, y, w, h


def red_frame(slide, x, y, w, h):
    return add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, line=RED, line_w=2.25)


def callout(slide, text, x, y, w, h, tip_x, tip_y, size=13):
    """赤い吹き出し。tip_x, tip_y が とがった先の位置。"""
    sh = add_shape(slide, MSO_SHAPE.RECTANGULAR_CALLOUT, x, y, w, h, fill=WHITE, line=RED, line_w=1.5,
                   paras=[P([(line, size, True, RED)]) for line in text.split("\n")])
    sh.adjustments[0] = (tip_x - (x + w / 2)) / w
    sh.adjustments[1] = (tip_y - (y + h / 2)) / h
    return sh


def add_table(slide, x, y, widths, heights, rows, size=14, first_row=True, first_col=False):
    """表（PowerPoint の標準の「中間スタイル 2 - アクセント 1」）。rows は文字列の 2 次元リスト。"""
    shp = slide.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)),
                                 Inches(sum(heights)))
    hname(shp, "表")
    tbl = shp.table
    tbl.first_row = first_row
    tbl.first_col = first_col
    for i, w in enumerate(widths):
        tbl.columns[i].width = Inches(w)
    for i, h in enumerate(heights):
        tbl.rows[i].height = Inches(h)
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            if text is None:
                continue
            cell = tbl.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            head = (first_row and r == 0) or (first_col and c == 0)
            tf = cell.text_frame
            tf.word_wrap = True
            for k, line in enumerate(text.split("\n")):
                p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                set_run(p.add_run(), line, size, head, None if head else TX1)
    return tbl


def add_footer(slide):
    """「ヘッダーとフッター」と同じ：左下の文字と右下のページ番号を、レイアウトから写す。"""
    layout_phs = {ph.placeholder_format.type: ph for ph in slide.slide_layout.placeholders}
    for t in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
        el = deepcopy(layout_phs[t]._element)
        el.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr").set(
            "id", str(slide.shapes._next_shape_id))
        slide.shapes._spTree.append(el)
    for ph in slide.placeholders:
        t = ph.placeholder_format.type
        if t == PP_PLACEHOLDER.FOOTER:
            hname(ph, "フッター プレースホルダー")
            ph.left, ph.top, ph.width, ph.height = Inches(0.5), Inches(7.0), Inches(5.0), Inches(0.35)
            p = ph.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            set_run(p.add_run(), FOOTER, 10, False, GRAY)
        elif t == PP_PLACEHOLDER.SLIDE_NUMBER:
            hname(ph, "スライド番号プレースホルダー")
            ph.left, ph.top, ph.width, ph.height = Inches(11.83), Inches(7.0), Inches(1.0), Inches(0.35)
            for r in ph._element.iter(f"{{{A}}}rPr"):
                r.set("sz", "1200")


def new_slide(prs, title):
    """見出し（左上）＋下に線 1 本＋フッター のスライド。"""
    s = prs.slides.add_slide(prs.slide_layouts[5])
    t = s.shapes.title
    t.name = "タイトル 1"
    t.left, t.top, t.width, t.height = Inches(0.5), Inches(0.3), Inches(12.33), Inches(0.72)
    tf = t.text_frame
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    set_run(p.add_run(), title, 28, True, NAVY)
    add_line(s, 0.5, 1.08, 12.83, 1.08)
    add_footer(s)
    return s


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ---------------------------------------------------------------- 1. 表紙
def slide_cover(prs):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    t = s.shapes.title
    t.name = "タイトル 1"
    t.left, t.top, t.width, t.height = Inches(1.0), Inches(1.7), Inches(11.33), Inches(1.8)
    fill_text(t.text_frame, [P([("河川の業務の補助と", 32, True, NAVY)]),
                             P([("生成AIを使った業務効率化ツールの作成", 32, True, NAVY)])],
              MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER)
    add_text(s, 1.0, 1.05, 11.33, 0.5, [P([("令和8年度　実務訓練 成果発表", 20, False, GRAY)])],
             align=PP_ALIGN.CENTER)
    add_line(s, 2.2, 3.7, 11.13, 3.7, NAVY, 1.5)
    sub = s.placeholders[1]
    sub.name = "サブタイトル 2"
    sub.left, sub.top, sub.width, sub.height = Inches(1.0), Inches(4.05), Inches(11.33), Inches(2.6)
    fill_text(sub.text_frame, [
        P("訓練先：建設コンサルタント（河川部門）", 18),
        P("訓練期間：2026年【○】月～【○】月（約4ヶ月）", 18),
        P([("【大学名】　【学科】　【学年】", 20, False, TX1)], before=18),
        P([("【氏名】", 22, True, TX1)], before=4),
    ], MSO_ANCHOR.TOP, PP_ALIGN.CENTER)
    notes(s,
          "【学科・学年】の【氏名】です。\n"
          "これから、約4ヶ月間の実務訓練の成果を発表します。"
          "訓練先は建設コンサルタントで、河川部門に配属されました。"
          "河川の業務の補助と、生成AIを使った業務効率化ツールの作成について発表します。")


# ---------------------------------------------------------------- 2. 目次
def slide_toc(prs):
    s = new_slide(prs, "目次")
    items = ["実務訓練の概要", "担当した業務", "現地調査", "業務の中で感じた課題", "取り組み内容",
             "作成したツール", "作成例", "工夫した点", "まとめ"]
    add_text(s, 1.5, 1.5, 9.0, 5.2, [P([(f"{i + 1}．{t}", 20, False, TX1)], before=8) for i, t in enumerate(items)])
    notes(s, "本日の発表の流れです。")


# ---------------------------------------------------------------- 図を描く部品
ORANGE = RGBColor(0xED, 0x7D, 0x31)


def add_arrow_line(slide, x1, y1, x2, y2, color=RED, width=1.75):
    """先が三角の線（直線矢印コネクタ）。"""
    ln = add_line(slide, x1, y1, x2, y2, color, width)
    ln.name = f"直線矢印コネクタ {ln.shape_id - 1}"
    etree.SubElement(ln.line._get_or_add_ln(), f"{{{A}}}tailEnd", type="triangle", w="med", len="med")
    return ln


def small(slide, x, y, w, text, color=GRAY, size=11, bold=False):
    """図の中の小さな文字（中央ぞろえ）。"""
    return add_text(slide, x, y, w, 0.3, [P([(text, size, bold, color)])], align=PP_ALIGN.CENTER)


def mini_table(slide, x, y, w, h, head):
    """小さな表の絵（見出しの色つき）。"""
    add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=WHITE, line=LINE_GRAY, line_w=1.0)
    add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h * 0.28, fill=head)
    for k in (1, 2):
        yy = y + h * 0.28 + h * 0.72 * k / 3
        add_line(slide, x, yy, x + w, yy, LINE_GRAY, 0.75)


# ---------------------------------------------------------------- 3. 概要
def slide_outline(prs):
    s = new_slide(prs, "1. 実務訓練の概要")
    add_table(s, 0.8, 1.45, [2.4, 9.33], [0.58, 0.58, 0.58], [
        ["訓練先", "建設コンサルタント（河川部門）"],
        ["期間", "2026年【○】月～【○】月（約4ヶ月）"],
        ["目標", "業務の流れを知る・大学の学びとつなげる"],
    ], size=16, first_row=False, first_col=True)
    add_text(s, 0.8, 3.75, 6.0, 0.45, [H("訓練の流れ")])
    add_shape(s, MSO_SHAPE.PENTAGON, 0.8, 4.4, 6.0, 1.0, fill=BLUE, paras=[P([("前半：業務の補助", 22, True, WHITE)])])
    add_shape(s, MSO_SHAPE.CHEVRON, 6.55, 4.4, 6.0, 1.0, fill=NAVY, paras=[P([("後半：ツールの作成", 22, True, WHITE)])])
    add_text(s, 0.8, 5.6, 5.8, 0.5, [P("現地調査・資料整理・報告書作成", 17)], align=PP_ALIGN.CENTER)
    add_text(s, 6.9, 5.6, 5.6, 0.5, [P("くり返しの作業を、生成AIでツールに", 17)], align=PP_ALIGN.CENTER)
    notes(s,
          "まず、実務訓練の概要です。\n"
          "訓練先は建設コンサルタントです。国や自治体から仕事を受けて、川や道路などの計画や設計を行う会社で、"
          "私は河川部門に配属されました。期間は約4ヶ月です。\n"
          "目標は、実際の業務の流れを理解することと、大学で学んだことが実務でどう使われているかを知ることです。\n"
          "前半は、業務の進め方を教わりながら、現地調査や資料の整理、報告書作成の補助をしました。"
          "後半は、その中で見つけたくり返しの作業を、生成AIを使ってツールにしました。")


# ---------------------------------------------------------------- 4. 担当した業務
def slide_work(prs):
    s = new_slide(prs, "2. 担当した業務")
    steps = [
        ("計画準備", ["フロー図作成", "工程表作成"]),
        ("現地踏査", ["踏査の同行", "測量の補助"]),
        ("資料の整理", ["一覧表作成", "雨量の整理"]),
        ("検討・設計", ["変更点の確認"]),
        ("数量計算", ["計算書の照合"]),
        ("報告書作成", ["図表の作成", "製本の準備"]),
    ]
    w, step = 2.1, 1.95
    for i, (name, tasks) in enumerate(steps):
        x = 0.8 + i * step
        add_shape(s, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON, x, 1.65, w, 0.75, fill=BLUE,
                  paras=[P([(name, 15, True, WHITE)])])
        add_shape(s, MSO_SHAPE.RECTANGLE, x + 0.03, 2.75, 1.9, 1.5, line=LINE_GRAY, line_w=1.0,
                  paras=[{**B(t, 16, level=0), "before": 6} for t in tasks], anchor=MSO_ANCHOR.TOP,
                  align=PP_ALIGN.LEFT)
    add_text(s, 0.8, 4.6, 11.7, 0.5, [P([("→ 業務の全体の流れと、それぞれの作業を学んだ", 18, True, NAVY)])])
    add_shape(s, MSO_SHAPE.RECTANGLE, 0.8, 5.45, 11.7, 0.55, fill=NOTE_BG, paras=[
        P([("※ 会社の情報（業務名・場所・数値など）は記載していません", 14, False, GRAY)])], align=PP_ALIGN.LEFT)
    notes(s,
          "次に、担当した業務です。\n"
          "河川の計画や設計の業務は、おおまかに、計画準備、現地踏査、資料の整理、検討・設計、数量計算、報告書作成、という流れで進みます。"
          "私は、この流れのそれぞれの段階で補助を担当しました。\n"
          "たとえば、計画準備では業務フロー図や工程表の作成、現地踏査では踏査の同行と測量の補助、"
          "資料の整理では、お客さんから借りた資料の一覧表づくりや雨量データの整理、"
          "報告書作成では図表の作成や製本の準備をしました。"
          "補助を通して、業務の全体の流れと、それぞれの段階でどんな作業をするかを学びました。\n"
          "なお、業務名や場所、数値などの会社の情報は、この発表には載せていません。")


# ---------------------------------------------------------------- 5. 現地調査
def add_poly(slide, pts, color, line):
    fb = slide.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]))
    fb.add_line_segments([(Inches(x), Inches(y)) for x, y in pts[1:]], close=True)
    sh = fb.convert_to_shape()
    hname(sh, "フリーフォーム: 図形")
    _no_style(sh)
    sh.fill.solid()
    sh.fill.fore_color.theme_color = color
    sh.line.color.rgb = line
    sh.line.width = Pt(1.0)
    return sh


def slide_field(prs):
    s = new_slide(prs, "3. 現地調査")
    add_text(s, 0.8, 1.3, 11.7, 0.45, [P("川の現地踏査と、測量の補助に同行しました", 16)])

    # 左：川の断面のイメージ図（写真は使わない）
    def tr(x, y):
        return 0.9 + (x - 0.85) * 1.2, 3.0 + (y - 3.95) * 1.2

    ground = [(0.85, 4.75), (1.2, 4.75), (1.65, 3.95), (1.95, 3.95), (2.5, 4.9), (2.85, 4.9), (3.05, 5.75),
              (4.45, 5.75), (4.65, 4.9), (5.0, 4.9), (5.55, 3.95), (5.85, 3.95), (6.3, 4.75), (6.65, 4.75),
              (6.65, 6.15), (0.85, 6.15)]
    add_poly(s, [tr(*p) for p in ground], GROUND, RGBColor(0x38, 0x6B, 0x26))
    add_poly(s, [tr(*p) for p in [(2.92, 5.2), (4.58, 5.2), (4.45, 5.75), (3.05, 5.75)]], WATER,
             RGBColor(0x2E, 0x75, 0xB6))
    for x in (1.8, 5.7):
        lx, ly = tr(x, 4.3)
        small(s, lx - 0.4, ly, 0.8, "堤防", WHITE, 13, True)
    lx, ly = tr(3.75, 5.25)
    small(s, lx - 0.4, ly, 0.8, "川", WHITE, 13, True)
    sx, sy = tr(4.79, 4.1)  # 標尺（白と赤）
    for k in range(4):
        add_shape(s, MSO_SHAPE.RECTANGLE, sx, sy + k * 0.24, 0.09, 0.24,
                  fill=RED if k % 2 == 0 else WHITE, line=RED, line_w=0.5)
    cx, cy = tr(1.8, 3.95)
    callout(s, "写真撮影", 0.9, 1.95, 1.45, 0.48, cx, cy - 0.05, 14)
    cx, cy = tr(5.7, 3.95)
    callout(s, "野帳に記録", 6.35, 1.95, 1.6, 0.48, cx, cy - 0.05, 14)
    callout(s, "高さ・水位の計測", 3.2, 2.5, 2.05, 0.48, sx + 0.045, sy - 0.04, 14)
    add_text(s, 0.9, 5.8, 4.0, 0.35, [P([("※イメージ図", 11, False, GRAY)])])

    # 右：学んだこと
    add_shape(s, MSO_SHAPE.RECTANGLE, 8.6, 1.95, 3.9, 3.75, fill=LIGHT, line=BLUE, paras=[
        H("学んだこと", 20),
        P("① 図面と現地はちがう", 19, before=22),
        P("② 事前の準備が大切", 19, before=22),
        P("③ 記録・写真は正確に", 19, before=22),
    ], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)
    notes(s,
          "次に、現地調査です。\n"
          "川の現地踏査と、測量の補助に同行しました。川沿いを歩きながら、先輩社員の説明を聞いて、川や周りの様子を確認しました。"
          "その中で、決められた位置と向きで写真を撮ること、野帳への記録、高さや水位の計測を担当しました。\n"
          "学んだことは3つあります。1つ目は、図面や地図だけでは分からないことが、現地で見て初めて分かったことです。"
          "2つ目は、事前の準備の大切さです。現地では時間が限られるので、確認する場所や撮る写真、持ち物を、行く前に決めておくことが大切だと感じました。"
          "3つ目は、記録と写真の大切さです。あとで報告書に使うので、正確に残す必要があります。")


# ---------------------------------------------------------------- 6. 課題
def slide_issue(prs):
    s = new_slide(prs, "4. 業務の中で感じた課題")
    add_text(s, 0.8, 1.3, 11.7, 0.5, [P([("補助業務の中で、", 16, False, TX1), ("くり返しの手作業", 16, True, RED),
                                         ("に時間がかかっていた", 16, False, TX1)])])
    cols = [0.8, 4.95, 9.1]

    # ① フロー図：図形を 1 つずつ手で並べる
    x0 = cols[0]
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 0.3, 2.0, 3.0, 1.85, fill=WHITE, line=LINE_GRAY, line_w=1.0)
    bx = x0 + 0.95
    for k, yy in enumerate((2.15, 2.65)):
        add_shape(s, MSO_SHAPE.RECTANGLE, bx, yy, 1.0, 0.3, fill=LIGHT, line=BLUE, line_w=1.0)
        add_arrow_line(s, bx + 0.5, yy + 0.3, bx + 0.5, yy + 0.48, BLUE, 1.0)
    slot = add_shape(s, MSO_SHAPE.RECTANGLE, bx, 3.15, 1.0, 0.3, line=BLUE, line_w=1.0)
    slot.line.dash_style = MSO_LINE.DASH
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 2.25, 3.4, 0.85, 0.3, fill=LIGHT, line=BLUE, line_w=1.0)
    add_arrow_line(s, x0 + 2.25, 3.5, bx + 1.05, 3.33)
    small(s, x0 + 2.05, 2.75, 1.3, "1つずつ配置", RED, 11, True)

    # ② A3見開き：図面が縮小される → 手で差し替え
    x0 = cols[1]
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 0.1, 2.2, 1.5, 1.06, fill=WHITE, line=LINE_GRAY, line_w=1.0)
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 0.48, 2.47, 0.74, 0.52, fill=LIGHT, line=BLUE, line_w=1.0,
              paras=[P([("図面", 10, False, NAVY)])])
    small(s, x0 + 0.1, 3.35, 1.5, "縮小される", RED, 12, True)
    add_arrow_line(s, x0 + 1.68, 2.73, x0 + 2.02, 2.73)
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 2.1, 2.2, 1.5, 1.06, fill=WHITE, line=LINE_GRAY, line_w=1.0)
    add_shape(s, MSO_SHAPE.RECTANGLE, x0 + 2.16, 2.26, 1.38, 0.94, fill=LIGHT, line=BLUE, line_w=1.0,
              paras=[P([("図面", 12, False, NAVY)])])
    small(s, x0 + 2.1, 3.35, 1.5, "手で差し替え", RED, 12, True)

    # ③ 雨量データ：ばらばらの形式 → 年ごとにまとめ直す
    x0 = cols[2]
    for k, head in enumerate((BLUE, GROUND, ORANGE)):
        mini_table(s, x0 + 0.1 + k * 0.25, 2.05 + k * 0.42, 1.0, 0.62, head)
    small(s, x0, 3.55, 1.85, "形式がばらばら", GRAY, 11, True)
    add_arrow_line(s, x0 + 1.75, 2.8, x0 + 2.15, 2.8)
    mini_table(s, x0 + 2.25, 2.25, 1.3, 1.1, NAVY)
    small(s, x0 + 2.05, 3.45, 1.7, "年ごとに手で", RED, 12, True)

    for x0, head in zip(cols, ["フロー図・工程表", "報告書のA3見開き", "雨量データの整理"]):
        add_text(s, x0, 4.05, 3.6, 0.5, [P([(head, 17, True, NAVY)])], align=PP_ALIGN.CENTER)
    add_shape(s, MSO_SHAPE.DOWN_ARROW, 6.35, 4.92, 0.65, 0.45, fill=LINE_GRAY)
    add_shape(s, MSO_SHAPE.RECTANGLE, 2.0, 5.52, 9.33, 0.78, line=RED, line_w=2.0, paras=[
        P([("手作業を減らして、「考える仕事」に時間を使いたい", 18, True, NAVY)])])
    notes(s,
          "補助業務をする中で気づいたのは、くり返しの手作業に多くの時間がかかっていることです。\n"
          "たとえば左は、PowerPointで四角や矢印を1つずつ並べて業務フロー図を描き、Excelで線を引いて工程表をつくる作業です。"
          "真ん中は、報告書をA3の見開きにまとめるとき、A3の図面が縮小されてしまうページを、1枚ずつ手で差し替える作業です。"
          "右は、形式がばらばらの雨量や水位のデータを、年ごとに手でまとめ直す作業です。\n"
          "どれも大事な作業ですが、技術者が本当に時間を使いたいのは、検討や判断といった考える仕事です。"
          "そこで、手作業を減らせないかと考えました。")


# ---------------------------------------------------------------- 7. 取り組み内容
def slide_approach(prs):
    s = new_slide(prs, "5. 取り組み内容 ～生成AIを使ったツール作成～")
    add_text(s, 0.8, 1.3, 11.7, 0.5, [P([("生成AI「Claude Code」に日本語で頼んで、ツールを作成", 18, True, NAVY)])])
    x, y, w, h = add_pic(s, "claude_app.jpg", 1.67, 1.95, w=10.0)
    add_text(s, x, y + h + 0.03, w, 0.35, [P([("▲ Claude Code の画面（ここにお願いを書くだけ）", 12, False, GRAY)])])
    for i, head in enumerate(["① 日本語で頼む", "② AIが作って直す", "③ 使ってもらい改善"]):
        bx = 0.8 + i * 4.1
        add_shape(s, MSO_SHAPE.RECTANGLE, bx, 4.6, 3.5, 0.75, fill=LIGHT, line=BLUE, line_w=1.5,
                  paras=[P([(head, 17, True, NAVY)])])
        if i < 2:
            add_shape(s, MSO_SHAPE.RIGHT_ARROW, bx + 3.6, 4.73, 0.4, 0.5, fill=LINE_GRAY)
    add_text(s, 0.8, 5.7, 11.7, 0.5, [P([("プログラミングの経験なしで、", 18, False, TX1), ("約15本", 18, True, RED),
                                         ("のツールを作成（【数を確認】）", 18, False, TX1)])], align=PP_ALIGN.CENTER)
    notes(s,
          "そこで取り組んだのが、生成AIを使って、業務効率化ツールを自分で作ることです。"
          "使ったのは、Anthropic社の Claude Code というAIです。画面のように、作りたいものを日本語で書いて送るだけです。\n"
          "作成の流れは3つです。1つ目、作りたいものを日本語で頼みます。2つ目、AIがプログラムを作り、動かして確認し、まちがいがあれば自分で直します。"
          "3つ目、できたツールを職場の方に使ってもらい、意見をもとに改善します。\n"
          "この方法で、プログラミングの経験がなくても、約15本のツールを作ることができました。"
          "どれもブラウザで開くだけで使えるので、インストールは要りません。")


# ---------------------------------------------------------------- 8. 作成したツール
def slide_tools(prs):
    s = new_slide(prs, "6. 作成したツール（主なもの）")
    tools = [
        ("計画準備", "フロー図・工程表作成ツール", "tool_flow.jpg"),
        ("資料の整理", "雨量データまとめツール", "tool_ame.jpg"),
        ("検討・設計", "遊水地候補地検討ツール", "tool_yusuichi.jpg"),
        ("数量計算", "図面・数量計算書チェック", "tool_zumen.jpg"),
        ("報告書作成", "A3見開き作成ツール", "a3-mihiraki-tool.jpg"),
        ("ほかの人へ", "AIの使い方 手順書", "tool_guide.jpg"),
    ]
    tw, gap = 3.5, 0.4
    x0 = (13.333 - (3 * tw + 2 * gap)) / 2
    for i, (stage, name, img) in enumerate(tools):
        x = x0 + (i % 3) * (tw + gap)
        y = 1.3 + (i // 3) * 2.68
        _, _, _, h = add_pic(s, img, x, y, w=tw)
        add_text(s, x, y + h + 0.02, tw, 0.6, [P([(stage, 12, True, BLUE)]), P([(name, 15, True, TX1)])],
                 align=PP_ALIGN.CENTER)
    notes(s,
          "作成したツールのうち、主なものを画面で紹介します。\n"
          "計画準備では、手順からフロー図と工程表を作るツール。資料の整理では、雨量のデータを年ごとのExcelにまとめるツール。"
          "検討・設計では、遊水地の候補地を地図の上で検討するツール。数量計算では、図面と数量計算書の数値をチェックするツール。"
          "報告書作成では、A3見開きを作るツールです。"
          "また、ほかの人も同じようにツールを作れるように、初心者向けの手順書も作りました。\n"
          "ほかにも、はい・いいえのフローチャートや、観測値のまとめ、資料一覧表の作成、報告書の厚さの計算などのツールを作りました。\n"
          "このうち2つを、次のページから紹介します。")


# ---------------------------------------------------------------- 9. 作成例①
def slide_example_flow(prs):
    s = new_slide(prs, "7. 作成例① フロー図・工程表作成ツール")
    x, y, w, h = add_pic(s, "flow_tool.png", 0.8, 1.4, w=7.4)
    k = w / 1800  # 画像 1 点あたりのインチ
    red_frame(s, x + 25 * k, y + 200 * k, 585 * k, 720 * k)
    red_frame(s, x + 1063 * k, y + 140 * k, 705 * k, 1015 * k)
    callout(s, "① 手順を\n1行ずつ入力", 3.5, 2.45, 1.55, 0.72, x + 610 * k, y + 450 * k)
    callout(s, "② フロー図が\n自動でできる", 3.5, 4.5, 1.55, 0.72, x + 1063 * k, y + 760 * k)
    add_text(s, 0.8, y + h + 0.05, 7.4, 0.35, [P([("※画面は見本データ（○○川）で作成", 11, False, GRAY)])])

    _, ky, _, kh = add_pic(s, "koutei_excel.png", 8.6, 1.4, w=4.1)
    add_text(s, 8.6, ky + kh + 0.02, 4.1, 0.35, [P([("▲ 同じ手順から工程表（Excel）も作成", 12, False, GRAY)])])
    add_shape(s, MSO_SHAPE.RECTANGLE, 8.6, 3.95, 4.1, 0.8, fill=NOTE_BG, line=LINE_GRAY,
              paras=[P([("これまで：", 15, True, GRAY), ("手で並べる", 16, False, TX1)])])
    add_shape(s, MSO_SHAPE.DOWN_ARROW, 10.38, 4.85, 0.55, 0.45, fill=LINE_GRAY)
    add_shape(s, MSO_SHAPE.RECTANGLE, 8.6, 5.4, 4.1, 0.8, fill=LIGHT, line=BLUE,
              paras=[P([("ツール：", 15, True, RED), ("書くだけ", 18, True, NAVY)])])
    notes(s,
          "1つ目の作成例は、フロー図と工程表を作るツールです。\n"
          "これまでは、PowerPointで四角や矢印を1つずつ並べてフロー図を描き、工程表はExcelで線を引いて作っていました。\n"
          "このツールでは、画面の左側に業務の手順を1行ずつ入力すると、右側にフロー図が自動でできます。"
          "同じ手順から、右上のように工程表もExcelで作れます。"
          "フロー図はPowerPointの図形のまま保存できるので、あとから手で修正することもできます。\n"
          "なお、画面は見本のデータで作ったものです。")


# ---------------------------------------------------------------- 10. 作成例②
def slide_example_report(prs):
    s = new_slide(prs, "7. 作成例② A3見開き作成ツール・報告書の厚さ計算ツール")
    cw = 5.75
    # 左：A3見開き
    add_text(s, 0.8, 1.4, cw, 0.45, [H("A3見開き作成ツール")])
    x, y, w, h = add_pic(s, "a3-mihiraki-tool.jpg", 0.8, 2.0, w=cw)
    k = w / 800
    red_frame(s, x + 35 * k, y + 190 * k, 730 * k, 245 * k)
    callout(s, "PDFを入れるだけ", x + 470 * k, y + 105 * k, 1.75, 0.42, x + 560 * k, y + 190 * k)
    add_text(s, 0.8, y + h + 0.3, cw, 0.5, [P([("→ ページの差し替え作業が不要に", 18, True, NAVY)])],
             align=PP_ALIGN.CENTER)
    # 右：厚さ計算
    rx = 0.8 + cw + 0.2
    add_text(s, rx, 1.4, cw, 0.45, [H("報告書の厚さ計算ツール")])
    x, y, w, h = add_pic(s, "atsusa-keisan-tool.jpg", rx, 2.0, w=cw)
    k = w / 800
    red_frame(s, x + 538 * k, y + 80 * k, 225 * k, 120 * k)
    callout(s, "厚さを自動で計算", x + 250 * k, y + 225 * k, 1.75, 0.42, x + 538 * k, y + 170 * k)
    add_text(s, rx, y + h + 0.3, cw, 0.5, [P([("→ 印刷の前に厚さが分かる", 18, True, NAVY)])],
             align=PP_ALIGN.CENTER)
    notes(s,
          "2つ目の作成例は、報告書の仕上げに使うツールです。\n"
          "左は、A3見開き作成ツールです。報告書をA3の見開きにまとめると、A3の図面のページまで縮小されてしまい、"
          "これまでは1枚ずつ手で差し替えていました。このツールでは、PDFを入れるだけで、A3のページは原寸のまま、"
          "見開きの形にまとめ、ページ番号も入れます。\n"
          "右は、報告書の厚さ計算ツールです。ファイルを入れると、ページ数を数えて、とじたときの厚さが分かります。"
          "印刷の前に、ファイルを何冊に分けるかを決められます。")


# ---------------------------------------------------------------- 11. 工夫した点
def flow_row(slide, y, label, steps):
    """左に見出しの四角、右に「小見出し＋短い言葉」の四角 3 つを矢印でつなぐ。"""
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0.8, y, 1.75, 0.85, fill=NOTE_BG, line=LINE_GRAY, line_w=1.0,
              paras=[P([(label, 15, True, NAVY)])])
    for i, (head, body) in enumerate(steps):
        x = 2.8 + i * 3.3
        add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, 2.95, 0.85, fill=WHITE, line=BLUE, line_w=1.25,
                  paras=[P([(head, 12, True, BLUE)]), P([(body, 15, False, TX1)])])
        if i < 2:
            add_shape(slide, MSO_SHAPE.RIGHT_ARROW, x + 2.99, y + 0.27, 0.27, 0.32, fill=LINE_GRAY)


def slide_care(prs):
    s = new_slide(prs, "8. 工夫した点")
    add_text(s, 0.8, 1.3, 6.0, 0.5, [H("業務での工夫", 20)])
    flow_row(s, 1.95, "現地調査", [("行く前", "確認リストを作る"), ("現地で", "場所・向きを記録"),
                                   ("あとで", "説明のメモを見返す")])
    flow_row(s, 3.05, "仕事の進め方", [("作業の前", "やり方・締め切りを確認"), ("作業中", "分からなければ早めに質問"),
                                      ("仕上げ", "図表を見やすく")])
    add_line(s, 0.8, 4.3, 12.53, 4.3, LINE_GRAY, 1.0)
    add_text(s, 0.8, 4.45, 6.0, 0.5, [H("ツール作りでの工夫", 20)])
    add_shape(s, MSO_SHAPE.RECTANGLE, 0.8, 5.1, 2.5, 1.0, fill=NOTE_BG, line=LINE_GRAY, paras=[
        P([("EXE・マクロ版", 14, True, TX1)]), P([("× 止められる", 13, True, RED)], before=2)])
    add_shape(s, MSO_SHAPE.RIGHT_ARROW, 3.4, 5.35, 0.5, 0.5, fill=LINE_GRAY)
    add_shape(s, MSO_SHAPE.RECTANGLE, 4.0, 5.1, 2.5, 1.0, fill=LIGHT, line=BLUE, paras=[
        P([("ブラウザ版", 14, True, NAVY)]), P([("○ 開くだけ", 13, True, BLUE)], before=2)])
    add_shape(s, MSO_SHAPE.RECTANGLE, 7.0, 5.1, 2.6, 1.0, line=BLUE, line_w=1.25,
              paras=[P([("画面は", 14, False, TX1)]), P([("手順と結果だけ", 15, True, NAVY)])])
    add_shape(s, MSO_SHAPE.RECTANGLE, 9.93, 5.1, 2.6, 1.0, line=BLUE, line_w=1.25,
              paras=[P([("最後は", 14, False, TX1)]), P([("人が確認", 15, True, NAVY)])])
    notes(s,
          "工夫した点は、業務での工夫と、ツール作りでの工夫に分けてお話しします。\n"
          "まず、業務での工夫です。現地調査では、行く前に、確認する場所、撮る写真、持ち物をリストにまとめました。"
          "現地では、写真の場所と向きがあとで分かるように記録し、先輩の説明もメモして、あとで見返しました。\n"
          "仕事の進め方では、作業の前に、やり方と締め切りを確認するようにしました。"
          "作業中に分からないことがあれば、一人で悩まず早めに質問しました。仕上げでは、図表を見る人に合わせて見やすく作りました。\n"
          "次に、ツール作りでの工夫です。最初はEXEやマクロで作りましたが、会社のセキュリティで止められたため、"
          "ブラウザで開くだけの形に変えました。画面には手順と結果だけを表示し、データは外部に送らないようにしました。"
          "また、AIの結果はそのまま使わず、最後は人が確認します。")


# ---------------------------------------------------------------- 12. まとめ
def slide_summary(prs):
    s = new_slide(prs, "9. まとめ")
    add_text(s, 0.8, 1.3, 6.0, 0.5, [H("学んだこと", 20)])
    learned = [("①", "現場を見ないと", "分からないことがある"),
               ("②", "業務の流れを知ると", "課題が見える"),
               ("③", "AIは道具", "判断には専門知識")]
    for i, (no, l1, l2) in enumerate(learned):
        x = 0.8 + i * 4.0
        add_shape(s, MSO_SHAPE.RECTANGLE, x, 1.95, 3.7, 1.35, fill=LIGHT, line=BLUE, line_w=1.25, paras=[
            P([(no, 18, True, BLUE)]), P([(l1, 17, True, NAVY)]), P([(l2, 17, True, NAVY)])])
    add_shape(s, MSO_SHAPE.DOWN_ARROW, 6.35, 3.5, 0.65, 0.55, fill=LINE_GRAY)
    add_text(s, 0.8, 4.2, 6.0, 0.5, [H("今後の目標", 20)])
    add_shape(s, MSO_SHAPE.RECTANGLE, 2.0, 4.8, 9.33, 0.95, line=RED, line_w=2.0, paras=[
        P([("河川の専門知識を深め、AIも使いこなせる技術者に", 20, True, NAVY)])])
    add_text(s, 0.8, 6.2, 11.7, 0.45, [P([("謝辞：実務訓練を受け入れてくださった訓練先の皆さまに、心より感謝いたします。", 14, False, GRAY)])])
    notes(s,
          "最後に、まとめです。\n"
          "学んだことは3つあります。1つ目は、現場を見ないと分からないことがある、ということです。"
          "図面や地図だけでなく、自分の目で確かめることが大切だと感じました。"
          "2つ目は、業務の全体の流れを知ったからこそ、どこに時間がかかっているか、つまり課題に気づけたことです。"
          "3つ目は、AIはあくまで道具で、結果が正しいかを判断するには、河川の専門知識が欠かせないということです。\n"
          "今後は、大学の授業や研究で河川の専門知識をさらに深め、AIも使いこなして、考える仕事に時間を使える技術者を目指したいと思います。\n"
          "最後に、実務訓練を受け入れてくださった訓練先の皆さまに、心より感謝いたします。")


# ---------------------------------------------------------------- 13. おわり
def slide_end(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_text(s, 1.0, 3.0, 11.33, 1.2, [P([("ご清聴ありがとうございました", 36, True, NAVY)])],
             anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    notes(s, "ご清聴ありがとうございました。")


def main():
    prs = Presentation()
    old_w = prs.slide_width
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    widen_master(prs, prs.slide_width / old_w)
    apply_theme(prs)
    prs.core_properties.title = "実務訓練 成果発表"
    prs.core_properties.subject = "河川の業務の補助と生成AIを使った業務効率化ツールの作成"
    slide_cover(prs)
    slide_toc(prs)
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
    slide_end(prs)
    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
