"""スライド生成の共通部品（図形・文字・はみ出し判定）。

build_pptx.py と build_template.py の両方から使う。
座標と大きさはすべてインチ（16:9 = 13.333 x 7.5 インチ）。
"""
import copy
import json
import re
import struct
import sys
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

SKILL_DIR = Path(__file__).resolve().parent.parent
STYLES_DIR = SKILL_DIR / "styles"

SLIDE_W = 13.333
SLIDE_H = 7.5

FONT_JA = "游ゴシック"
FONT_EN = "Arial"
# 文字の高さに対する1行の高さ。游ゴシックは行の高さが大きいので余裕を見ておく
LINE_HEIGHT = 1.38

# 文字の大きさの下限（digital-agency-design-system の Office 基準 S9：本文 18pt 以上、補助の文字も 12pt 以上）。
# 本文の種類（BODY_LABELS）は 18pt 未満にしない。それ以外の文字も 12pt 未満にしない。
# 枠に入りきらないときも、下限より小さくは縮めず「文字が多すぎて枠に収まりません」の警告を出す（スライドを分けるか文字を減らす）。
MIN_PT = 12
BODY_PT = 18
BODY_LABELS = {
    "カードの本文", "カードの箇条書き", "要点の補足", "補足の箇条書き", "比較の本文", "比較の箇条書き",
    "ステップの本文", "ステップの箇条書き", "根拠の本文", "根拠の箇条書き", "回答", "引用",
    "読み取りのポイント", "まとめの一文", "リード文", "サブタイトル", "図の要点",
}


def floor_pt(label=""):
    """その文字の種類の、大きさの下限。"""
    return BODY_PT if label in BODY_LABELS else MIN_PT

ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


# ---------------------------------------------------------------- 実行環境

def console_utf8():
    """日本語版 Windows でも表示が文字化けしないよう、出力を UTF-8 にする。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def as_text(v):
    """None は空文字、数字などは文字列にする（deck.json の書き間違いで止まらないように）。"""
    if v is None:
        return ""
    return v if isinstance(v, str) else str(v)


# XML に書けない制御文字（既存の資料から取り出した文字に混じる。python-pptx は改行を縦タブ \x0b で返す）。
# そのまま書くと「_x000B_」と表示されたり、代替テキストやグラフで止まったりする
_CTRL = re.compile(r"[\x00-\x08\x0c\x0e-\x1f]")


def clean_text(text):
    """制御文字を整える。縦タブ（\x0b）と復帰（\r）は改行にし、そのほかの制御文字は取り除く。"""
    return _CTRL.sub("", text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n"))


# ---------------------------------------------------------------- 設定の読み込み

def load_theme(style):
    """styles/<style>/theme.json を読み込む。"""
    path = STYLES_DIR / style / "theme.json"
    if not path.exists():
        raise SystemExit(f"テーマが見つかりません: {path}")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def rgb(hex_str):
    return RGBColor.from_string(hex_str.lstrip("#").upper())


# ---------------------------------------------------------------- 警告

class Warnings:
    """はみ出しや文字数超過の警告を集める。同じ文（何枚目かも含めて同じ）は 1 行にまとめ、
    行の終わりに数を添える（「…文を短くしてください（3 か所）」。文が括弧で終わるときは、
    括弧を続けずにその中に足す: 「…（目安 8 文字以内。3 か所）」）。"""

    def __init__(self):
        self.items = []
        self.where = ""

    @property
    def items(self):
        return self._items

    @items.setter
    def items(self, value):
        # 集め直すとき（build_pptx.build のはじめ）は、まとめた数も数え直す
        self._items = value
        self._count = {}

    @staticmethod
    def _counted(line, n):
        """n か所分をまとめた行。"""
        if n < 2:
            return line
        if line.endswith("）"):
            return f"{line[:-1]}。{n} か所）"
        return f"{line}（{n} か所）"

    def add(self, msg):
        line = f"{self.where}{msg}"
        n = self._count.get(line, 0) + 1
        self._count[line] = n
        prev = self._counted(line, n - 1)
        if n > 1 and prev in self._items:
            self._items[self._items.index(prev)] = self._counted(line, n)
        else:
            self._items.append(line)


WARN = Warnings()


# ---------------------------------------------------------------- 文字幅の見積もり

def char_em(ch, bold=False):
    """1文字の幅（em 単位）を見積もる。全角=1.0、半角英数≒0.6。"""
    if ch == "\t":
        return 2.0
    ea = unicodedata.east_asian_width(ch)
    if ea in ("F", "W", "A"):
        return 1.0
    if ch == " ":
        return 0.32
    if ch in "il.,:;|!'`":
        return 0.32
    if ch in "mwMW@%":
        return 0.9
    if ch.isupper() or ch.isdigit():
        return 0.66 if bold else 0.62
    return 0.58 if bold else 0.55


def text_em(text, bold=False, spacing_em=0.0):
    return sum(char_em(c, bold) + spacing_em for c in text)


# 行数の見積もり（count_lines）で使う行の幅の割合。枠の幅ちょうどで数えると、行がちょうど埋まる長さの文は、
# 游ゴシックの無い環境（LibreOffice の画像など。代わりのフォントではひらがなが全角の約 1.02〜1.03 倍の幅）で
# 1 文字手前で折り返し、警告なしで枠からはみ出す。その分だけ狭く見る（かなの多い行でも入る割合。
# 游ゴシックの PowerPoint ではかなも全角ちょうどなので、見積もりが少し控えめになるだけ）。
# 「枠に収まるか」の判定（fit_size・add_text）も、型が枠の大きさを決める見積もりも、この見積もりを使う
FIT_FILL = 0.98
# 行の幅と比べるときに、超えたと見ない計算の誤差（文字の幅から求めた枠の幅が、ちょうどで 2 行と数えられないように）
EPS = 1e-9
# 行頭に置かない文字（行頭禁則）。テンプレートは禁則処理と句読点のぶら下げが有効（eaLnBrk・hangingPunct）。
# 句読点（HANG_PUNCT）は 1 文字だけ前の行の終わりにぶら下げ、そのほかは前の 1 文字と一緒に次の行へ送る（追い出し。
# 送る文字も行頭に置かない文字なら、さらに前の文字も送る）。
# 見出しの折り返し（_wrap_chars。強調の帯の位置）は、どれも前の行に残す（_wrap_chars の説明）
NO_LINE_HEAD = set("、。，．,.）)〕］]｝}〉》」』】・ー！？!?：；:;々ゝゞヽヾ％%…‥")
HANG_PUNCT = set("、。，．")
# 行末に置かない文字（行末禁則。開き括弧）。行の終わりに来るときは次の行へ送る
NO_LINE_END = set("（(〔［[｛{〈《「『【“‘")
# 小さい「っ」「ゃ」など。PowerPoint の標準の禁則では行頭に置けるので NO_LINE_HEAD には入れないが、
# LibreOffice（画像での確認に使う）は行頭に置かず、前の 1 文字と一緒に次の行へ送る。行数ちょうどの帯に入れる文
# （カードの見出し）は、count_lines の no_head にこれも足して数える（styles_impl の _card_title_count）
SMALL_KANA = set("ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ")


def _units(para):
    """折り返しの単位に分ける。半角の空白以外の連続（英単語・数字・URL など）はひとかたまり、そのほかは 1 文字ずつ
    （テンプレートは半角の語を途中で切らない設定。latinLnBrk）。"""
    units, i = [], 0
    while i < len(para):
        j = i + 1
        if para[i].isascii() and not para[i].isspace():
            while j < len(para) and para[j].isascii() and not para[j].isspace():
                j += 1
        units.append(para[i:j])
        i = j
    return units


def count_lines(text, width_in, size_pt, bold=False, spacing_em=0.0, no_head=NO_LINE_HEAD):
    """幅 width_in に size_pt で流し込んだときの行数を見積もる。PowerPoint の折り返しに合わせて、
    行の幅は FIT_FILL 倍に見る。行頭に来る「、」「。」は前の行の終わりにぶら下げる（1 行多く数えない。
    ぶら下げるのは 1 文字だけ。「。。」と続くと、2 つ目は前の 1 文字・1 つ目と一緒に次の行へ送る）。
    そのほかの行頭に置かない文字（no_head。ふつうは NO_LINE_HEAD）は前の 1 文字と一緒に（その文字も行頭に置かない
    文字なら、さらに前の文字も）、行末に置かない開き括弧（NO_LINE_END）はその文字だけ、次の行へ送る。
    半角の英数の連続（英単語・数字）は途中で切らない（1 行より長い語だけ文字で切る）。行の幅ちょうどの文は入ると数える（計算の誤差 EPS は超えたと見ない）。"""
    if width_in <= 0:
        return 999
    width_em = width_in * 72.0 / size_pt * FIT_FILL + EPS
    lines = 0
    for para in text.split("\n"):
        n, line, cur = 1, [], 0.0      # line: いまの行の [(単位, 幅)]
        hung = False                   # 行の終わりに句読点を 1 つぶら下げたか
        for u in _units(para):
            uw = sum(char_em(ch, bold) + spacing_em for ch in u)
            if line and cur + uw > width_em:
                if u in HANG_PUNCT and not hung:
                    line.append((u, uw))      # ぶら下げ（行の幅を超えてよい。1 文字だけ）
                    cur += uw
                    hung = True
                    continue
                n += 1
                # 追い出し・行末禁則: 次の行の頭が行頭に置かない文字か、前の行の終わりが開き括弧のあいだは、
                # 前の行の最後の単位も次の行へ送る（「X。」」の「」」が溢れたら「。」と X も、
                # ぶら下げた句読点の後ろなら、その前の 1 文字も）。送れる所が無い（行頭に置かない文字だけが
                # 続く）ときは、溢れた所で切る
                k = len(line)
                while k > 0 and ((line[k][0] if k < len(line) else u)[0] in no_head
                                 or line[k - 1][0][-1] in NO_LINE_END):
                    k -= 1
                line = line[k:] if k else []
                cur = sum(w for _, w in line)
            hung = False
            if len(u) > 1 and uw > width_em:
                # 1 行より長い語だけは、文字で切る
                for ch in u:
                    cw = char_em(ch, bold) + spacing_em
                    if line and cur + cw > width_em:
                        n += 1
                        line, cur = [], 0.0
                    line.append((ch, cw))
                    cur += cw
                continue
            line.append((u, uw))
            cur += uw
        lines += n
    return lines


def text_height(text, width_in, size_pt, bold=False, line_spacing=1.0, spacing_em=0.0):
    n = count_lines(text, width_in, size_pt, bold, spacing_em)
    return n * size_pt * LINE_HEIGHT * line_spacing / 72.0


def fit_size(text, width_in, height_in, max_pt, min_pt, bold=False, line_spacing=1.0,
             spacing_em=0.0, label="", spacing_pt=0.0):
    """箱に収まる最大の文字サイズを返す。最小でも収まらなければ警告する。
    spacing_pt は字間（pt。書くときの spc と同じ値）。字間は文字を縮めても変わらないので、
    試す大きさごとに文字の大きさに対する割合（spacing_pt / 大きさ）に直して数える。"""
    size = max_pt
    while size >= min_pt:
        sp = spacing_em + (spacing_pt / size if spacing_pt else 0.0)
        if text_height(text, width_in, size, bold, line_spacing, sp) <= height_in:
            return size
        size -= 0.5
    WARN.add(f"文字が多すぎて枠に収まりません（{label or text[:16]}…）。文を短くしてください")
    return min_pt


def max_chars_warn(text, limit, label):
    # 表示するときに取る空白（日本語と数字の間など）は数えない
    n = len(tidy_ja(as_text(text)).replace("\n", "").replace("**", ""))
    if n > limit:
        WARN.add(f"{label}が {n} 文字です（目安 {limit} 文字以内）")


# ---------------------------------------------------------------- 文字の装飾

EMPH_RE = re.compile(r"\*\*(.+?)\*\*")


def split_emphasis(text):
    """'**強調**' を [(文字, 強調か)] に分ける。閉じていない「**」（対にならずに残った記号）は取り除く
    （警告は write_runs が出す）。"""
    parts = []
    pos = 0
    for m in EMPH_RE.finditer(text):
        if m.start() > pos:
            parts.append((text[pos:m.start()].replace("**", ""), False))
        parts.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        parts.append((text[pos:].replace("**", ""), False))
    return parts or [("", False)]


_CJK = r"\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uff00-\uffef"
# 記号（+ - など）の前の空白は、符号つきの数字（「前年比 +12%」）のときだけ取る。
# 「東京 - 大阪」のような区切りの記号は、前後の空白をそのまま残す
_SP1 = re.compile(rf"(?<=[{_CJK}]) (?=[0-9A-Za-z%]|[＋+\-−][0-9])")
_SP2 = re.compile(rf"(?<=[0-9A-Za-z%]) (?=[{_CJK}])")


_SP3 = re.compile(rf"(?<=[{_CJK}]) +(?=\*\*)|(?<=\*\*) +(?=[{_CJK}])")


def tidy_ja(text):
    """日本語と半角英数字の間の半角スペースを取る（「3,240 件」→「3,240件」）。
    強調（**…**）の前後で日本語と接するスペースも取る。"""
    return _SP2.sub("", _SP1.sub("", _SP3.sub("", text)))


def plain(text):
    return EMPH_RE.sub(r"\1", as_text(text))


def style_run(run, size=None, bold=None, color=None, font=None, latin=None, italic=None,
              spacing=None):
    f = run.font
    if size is not None:
        f.size = Pt(max(size, MIN_PT))
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    ja = font or FONT_JA
    lat = latin or ja
    for tag, face in (("a:latin", lat), ("a:ea", ja), ("a:cs", lat)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)
    # a:latin / a:ea / a:cs は solidFill より後ろに置く必要がある
    fill = rPr.find(qn("a:solidFill"))
    if fill is not None:
        rPr.remove(fill)
        rPr.insert(0, fill)
    if spacing is not None:
        rPr.set("spc", str(int(spacing * 100)))
    rPr.set("lang", "ja-JP")
    rPr.set("altLang", "en-US")


def set_paragraph(p, align="l", line_spacing=None, space_before=None, space_after=None):
    p.alignment = ALIGN[align]
    if line_spacing is not None:
        p.line_spacing = line_spacing
    if space_before is not None:
        p.space_before = Pt(space_before)
    if space_after is not None:
        p.space_after = Pt(space_after)


# 強調の帯: (強調の文字色, 帯の色)。デザイン（style）が決める。
# 見出し・リード文・表紙の強調語（EMPH_BAND[0] の色の文字）の後ろに、EMPH_BAND[1] の色の図形の帯を置く
# （emphasis_bands）。本文の強調は色と太字だけ。
# 下線・蛍光ペンで強調する方式は使わない（岸の判断。改善の提案があっても取り入れない）。
EMPH_BAND = None


def write_runs(p, text, size, color, bold=False, emph_color=None, emph_bold=True, font=None,
               latin=None, spacing=None, italic=None, tidy=True):
    """段落に文字を書く。'**強調**' は emph_color（なければ太字のみ）で表示。
    文字そのものに下線・蛍光ペンは付けない（見出しまわりの帯は emphasis_bands が図形で置く）。"""
    text = as_text(text)
    if tidy:
        text = tidy_ja(text)
    if "**" in EMPH_RE.sub("", text):
        head = text.replace("**", "")
        WARN.add(f"強調の ** が閉じていません（{head[:16]}{'…' if len(head) > 16 else ''}）。"
                 "強調する語の前後を ** ではさんでください（残った ** は取り除いて表示します）")
    for chunk, emph in split_emphasis(text):
        if not chunk:
            continue
        r = p.add_run()
        r.text = chunk
        style_run(
            r,
            size=size,
            bold=(emph_bold if emph else bold),
            color=(emph_color or color) if emph else color,
            font=font,
            latin=latin,
            spacing=spacing,
            italic=italic,
        )


# ---------------------------------------------------------------- 図形

def _no_shadow(shape):
    spPr = shape._element.spPr
    if spPr.find(qn("a:effectLst")) is None:
        etree.SubElement(spPr, qn("a:effectLst"))


def add_box(shapes, x, y, w, h, fill=None, line=None, line_w=0.75, geom="rect", radius=None,
            shadow=False, dash=None, rotation=0, adjustments=None, name=None):
    """塗り・線つきの図形を置く。radius は角丸の半径（インチ）。"""
    shape_type = {
        "rect": MSO_SHAPE.RECTANGLE,
        "round": MSO_SHAPE.ROUNDED_RECTANGLE,
        "round_top": MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
        "oval": MSO_SHAPE.OVAL,
        "pill": MSO_SHAPE.ROUNDED_RECTANGLE,
        "chevron": MSO_SHAPE.CHEVRON,
        "pentagon": MSO_SHAPE.PENTAGON,
        "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
        "rtriangle": MSO_SHAPE.RIGHT_TRIANGLE,
        "arc": MSO_SHAPE.BLOCK_ARC,
        "wave": MSO_SHAPE.WAVE,
        "diamond": MSO_SHAPE.DIAMOND,
        "callout": MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT,
        "parallelogram": MSO_SHAPE.PARALLELOGRAM,
        "star": MSO_SHAPE.STAR_6_POINT,
        "plus": MSO_SHAPE.CROSS,
        "donut": MSO_SHAPE.DONUT,
        "tear": MSO_SHAPE.TEAR,
        "moon": MSO_SHAPE.MOON,
        "heart": MSO_SHAPE.HEART,
    }[geom]
    shp = shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shp.name = name
    if geom in ("round", "round_top") and radius is not None:
        shp.adjustments[0] = max(0.0, min(0.5, radius / max(min(w, h), 0.01)))
    if geom == "pill":
        shp.adjustments[0] = 0.5
    if adjustments:
        for i, v in enumerate(adjustments):
            shp.adjustments[i] = v
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
        if dash:
            from pptx.enum.dml import MSO_LINE_DASH_STYLE
            shp.line.dash_style = {"dash": MSO_LINE_DASH_STYLE.DASH,
                                   "dot": MSO_LINE_DASH_STYLE.ROUND_DOT}[dash]
    else:
        shp.line.fill.background()
    if rotation:
        shp.rotation = rotation
    if shadow:
        set_soft_shadow(shp)
    else:
        _no_shadow(shp)
    # 図形の中の文字の既定値
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.04)
    return shp


def set_soft_shadow(shape, alpha=14, blur=0.06, dist=0.02, color="1F2937"):
    spPr = shape._element.spPr
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(int(Emu(Inches(blur)))),
                          dist=str(int(Emu(Inches(dist)))), dir="5400000", algn="t",
                          rotWithShape="0")
    clr = etree.SubElement(sh, qn("a:srgbClr"), val=color)
    etree.SubElement(clr, qn("a:alpha"), val=str(alpha * 1000))


def add_line(shapes, x1, y1, x2, y2, color, width=1.0, dash=None):
    ln = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width)
    if dash:
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        ln.line.dash_style = {"dash": MSO_LINE_DASH_STYLE.DASH,
                              "dot": MSO_LINE_DASH_STYLE.ROUND_DOT}[dash]
    return ln


def add_text(shapes, x, y, w, h, text, size=14, color="000000", bold=False, align="l",
             anchor="t", font=None, latin=None, line_spacing=1.0, spacing=None,
             emph_color=None, fit_min=None, label="", italic=None, para_space=0,
             margin=0.0, shape=None, wrap=True, bullet=None, bullet_color=None, tidy=True,
             bands=False):
    """文字を置く。text は文字列（改行で段落）か段落のリスト。

    fit_min を指定すると、枠に収まるよう size から fit_min まで縮める。
    shape を渡すとその図形の中に書く（新しい箱は作らない）。
    """
    paras = [as_text(t) for t in text] if isinstance(text, list) else as_text(text).split("\n")
    raw = "\n".join(plain(t) for t in paras)
    gx = 0.0
    if shape is not None:
        # 既存の図形の中に書くときは、その図形の大きさで判定する（角丸の四角形は、形が決める文字の枠の幅）
        gx = round_inset(shape)
        w = shape.width / 914400 - 2 * gx
        h = shape.height / 914400
    inner_w = w - 2 * margin - (0.22 if bullet else 0)
    inner_h = h - 2 * margin
    floor = floor_pt(label)
    size = max(size, floor)
    if fit_min is not None:
        fit_min = min(size, max(fit_min, floor))
    # 段落の間（para_space。pt）も高さに数える（数えないと、箇条書きが段落の間の分だけはみ出しても警告が出ない）
    gaps = para_space * (len(paras) - 1) / 72.0 if para_space else 0.0
    if fit_min is not None:
        size = fit_size(raw, inner_w, inner_h - gaps, size, fit_min, bold, line_spacing,
                        label=label, spacing_pt=spacing or 0.0)
    elif text_height(raw, inner_w, size, bold, line_spacing,
                     (spacing / size) if spacing else 0.0) + gaps > inner_h + 0.02 and label:
        WARN.add(f"「{label}」が枠からはみ出す可能性があります")
    if shape is None:
        shape = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if label:
            shape.name = label          # 読み上げ順を決めるときの手がかり（order_for_reading）
    tf = shape.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = ANCHOR[anchor]
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    for child in list(bodyPr):
        bodyPr.remove(child)
    for i, t in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        set_paragraph(p, align, line_spacing, space_before=para_space if i else 0)
        if bullet:
            _set_bullet(p, bullet, bullet_color or color, size)
        write_runs(p, t, size, color, bold=bold, emph_color=emph_color, font=font,
                   latin=latin, spacing=spacing, italic=italic, tidy=tidy)
    if bands and not bullet:
        # 見出しまわりの強調は、後ろの図形の帯（emphasis_bands）
        emphasis_bands(shapes, "\n".join(paras), shape.left / 914400 + gx + margin,
                       shape.top / 914400 + margin, inner_w, inner_h, size, bold, align, anchor,
                       emph_color, line_spacing, tidy=tidy)
    return shape


# 角丸の四角形（roundRect・round2SameRect）の中の文字の枠は、角の丸みの半径の 1 - √2/2（約 0.29）倍だけ
# 左右の内側にある（PowerPoint の形の定義。LibreOffice も同じ）。図形の中に書く文字は、その幅で折り返す
ROUND_TEXT_INSET = 1 - 2 ** 0.5 / 2


def round_inset(shape):
    """角丸の四角形の中の文字の枠が、図形の左右の端からそれぞれ内側に寄る幅（インチ）。そのほかの形は 0。
    上下にも寄るが、図形の中に書くのは上下の中央にそろえる 1〜2 行のラベルや帯なので、高さの判定には入れない
    （入れると、高さちょうどのラベル（pill）が 1 行も入らないと判定される）。"""
    geom = shape._element.spPr.find(qn("a:prstGeom"))
    prst = geom.get("prst") if geom is not None else ""
    if prst not in ("roundRect", "round2SameRect"):
        return 0.0
    adj = list(shape.adjustments)
    ratio = max(adj[:2] if prst == "round2SameRect" else adj[:1], default=0.0)
    return max(0.0, min(0.5, ratio)) * min(shape.width, shape.height) / 914400 * ROUND_TEXT_INSET


def _set_bullet(p, char, color, size):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Emu(Inches(0.22)))))
    pPr.set("indent", str(int(-Emu(Inches(0.22)))))
    for tag in ("a:buClr", "a:buSzPct", "a:buFont", "a:buChar", "a:buNone"):
        el = pPr.find(qn(tag))
        if el is not None:
            pPr.remove(el)
    buClr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(buClr, qn("a:srgbClr"), val=color.lstrip("#").upper())
    etree.SubElement(pPr, qn("a:buSzPct"), val="100000")
    etree.SubElement(pPr, qn("a:buFont"), typeface="Arial")
    etree.SubElement(pPr, qn("a:buChar"), char=char)


def fill_placeholder(ph, text, size, color, bold=True, align="l", anchor=None, font=None,
                     latin=None, emph_color=None, fit_min=None, w=None, h=None, label="",
                     line_spacing=1.0, spacing=None, bands=False):
    """プレースホルダー（タイトル等）に文字を入れる。位置はレイアウトに従う。
    bands=True なら、強調語の後ろに図形の帯（emphasis_bands）を置く。"""
    w = w if w is not None else ph.width / 914400
    h = h if h is not None else ph.height / 914400
    text = as_text(text)
    raw = plain(text)
    floor = floor_pt(label)
    size = max(size, floor)
    if fit_min is not None:
        fit_min = min(size, max(fit_min, floor))
    if fit_min is not None:
        size = fit_size(raw, w - 0.2, h - 0.1, size, fit_min, bold, line_spacing, 0.0,
                        label or raw[:16], spacing_pt=spacing or 0.0)
    tf = ph.text_frame
    tf.clear()
    if anchor:
        tf.vertical_anchor = ANCHOR[anchor]
    lines = text.split("\n")
    for i, t in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        set_paragraph(p, align, line_spacing)
        write_runs(p, t, size, color, bold=bold, emph_color=emph_color, font=font, latin=latin,
                   spacing=spacing)
    if bands:
        lins = _inset(ph, "lIns", 91440)
        tins = _inset(ph, "tIns", 45720)
        emphasis_bands(ph._parent, text, ph.left / 914400 + lins,
                       ph.top / 914400 + tins, w - 2 * lins, h - 2 * tins, size, bold, align,
                       anchor or "m", emph_color, line_spacing)
    return size


# 見出しの強調の帯（図形）: 強調語の後ろに置く長方形。高さは文字の 0.36 倍、上端は行の縦の中心のすぐ上（0.02 倍上）
# （文字の下半分に重なる。游ゴシックの PowerPoint の画面で確かめた値）。行の折り返しは heading_lines と同じ計算でたどるので、2 行の見出しにも付く。
BAND_H = 0.36
BAND_TOP = -0.02
BAND_PAD = 0.06       # 左右に広げる幅（文字の大きさに対する割合）

# 見出し・リード文・表紙の折り返しで使う幅の割合。文字幅の見積もり（char_em）の誤差の分だけ狭く見て、
# 枠の行数の判定（heading_line_count）と帯の位置（emphasis_bands）で同じ値を使う（1 行と判定した見出しは帯も 1 行に置く）
HEAD_FILL = 0.97


def _wrap_chars(chars, width_em, bold):
    """[(文字, 強調か)] を width_em で折り返し、行のリストにする（文字幅は char_em の見積もり）。
    PowerPoint の折り返しに合わせて、半角英数の連続（英単語・数字・URL など）は途中で切らずに次の行へ送り
    （1 語が 1 行より長いときだけ文字で切る）、行頭に来てはいけない文字（NO_LINE_HEAD）は前の行に残す。
    行の終わりの空白は行に含めない。
    行頭に来てはいけない文字の扱いは count_lines（前の 1 文字と一緒に次の行へ送る）と違う。見出しは行の幅の HEAD_FILL 倍
    （3% 狭く）で折り返しているので、はみ出した 1 文字は本当の行の幅に入っていることがある。count_lines と同じく送ると、
    描くと 1 行に入る見出し（表紙の「…」で囲んだ 20 文字の見出しなど）で、帯だけが 2 行に置かれる。
    枠の行数（heading_line_count）は count_lines との多い方なので、どちらの決まりでも枠は低くならない。"""
    # 折り返しの単位: 半角の空白以外の連続はひとかたまり、そのほかは 1 文字ずつ
    units, i = [], 0
    while i < len(chars):
        j = i + 1
        if chars[i][0].isascii() and not chars[i][0].isspace():
            while j < len(chars) and chars[j][0].isascii() and not chars[j][0].isspace():
                j += 1
        units.append(chars[i:j])
        i = j
    lines, cur, w = [], [], 0.0
    for u in units:
        uw = sum(char_em(ch, bold) for ch, _ in u)
        if cur and w + uw > width_em and not all(ch in NO_LINE_HEAD for ch, _ in u):
            while cur and cur[-1][0] == " ":
                cur.pop()
            lines.append(cur)
            cur, w = [], 0.0
            if u[0][0] == " ":
                continue
        if len(u) > 1 and uw > width_em:
            # 1 行より長い語だけは、文字で切る
            for ch, e in u:
                cw = char_em(ch, bold)
                if cur and w + cw > width_em:
                    lines.append(cur)
                    cur, w = [], 0.0
                cur.append((ch, e))
                w += cw
            continue
        cur += u
        w += uw
    while cur and cur[-1][0] == " ":
        cur.pop()
    lines.append(cur)
    return lines


def _heading_wrap(text, width_in, size_pt, bold=False, tidy=True):
    """見出し・リード文・表紙の文（'**強調**' を含んでよい）を、表示するときと同じ形（tidy_ja）にして
    幅 width_in の HEAD_FILL 倍で折り返し、行ごとの [(文字, 強調か)] にする。改行（\\n）はそこで切る。"""
    text = as_text(text)
    if tidy:
        text = tidy_ja(text)
    width_em = width_in * 72.0 / size_pt * HEAD_FILL
    lines = []
    for para in text.split("\n"):
        chars = [(ch, e) for chunk, e in split_emphasis(para) for ch in chunk]
        lines += _wrap_chars(chars, width_em, bold)
    return lines


def heading_lines(text, width_in, size_pt, bold=False):
    """見出し・リード文・表紙の文を幅 width_in に size_pt で書いたときの、行のリスト（強調の印 ** は除く）。
    強調の帯（emphasis_bands）と同じ折り返し。"""
    return ["".join(ch for ch, _ in ln) for ln in _heading_wrap(text, width_in, size_pt, bold)]


def heading_line_count(text, width_in, size_pt, bold=False):
    """見出し・リード文・表紙の枠を何行分の高さにするか。帯の折り返し（heading_lines）と、
    描くときの「枠に収まるか」の判定（fit_size。count_lines で数える）の多い方にする
    （1 行と判定した文は、帯も 1 行に置き、描くときにも 1 行で収まると判定される）。"""
    return max(len(heading_lines(text, width_in, size_pt, bold)),
               count_lines(plain(text), width_in, size_pt, bold))


def emphasis_bands(shapes, text, x, y, w, h, size, bold, align, anchor, color, line_spacing=1.0,
                   tidy=True):
    """枠 (x, y, w, h) に書いた文の **強調** の後ろに、図形の帯を置く。color は EMPH_BAND の帯の色。"""
    if not EMPH_BAND or shapes is None:
        return
    ec = (color or "").lstrip("#").upper()
    if ec != EMPH_BAND[0].lstrip("#").upper():
        return
    band = EMPH_BAND[1]
    em = size / 72.0
    line_h = em * LINE_HEIGHT * line_spacing
    lines = _heading_wrap(text, w, size, bold, tidy)
    if not any(e for ln in lines for _, e in ln):
        return
    block = len(lines) * line_h
    top = y if anchor == "t" else (y + h - block if anchor == "b" else y + (h - block) / 2)
    for i, ln in enumerate(lines):
        total = sum(char_em(ch, bold) for ch, _ in ln) * em
        x0 = x + ((w - total) / 2 if align == "c" else (w - total if align == "r" else 0))
        cx, start = x0, None
        for ch, e in ln + [("", False)]:
            if e and start is None:
                start = cx
            if not e and start is not None:
                center = top + line_h * (i + 0.5)
                pad = BAND_PAD * em
                add_box(shapes, start - pad, center + BAND_TOP * em, cx - start + 2 * pad,
                        BAND_H * em, fill=band, name="マーカー")
                start = None
            cx += char_em(ch, bold) * em if ch else 0


def _inset(ph, attr, default):
    """プレースホルダーの内側の余白（インチ）。スライド → レイアウトの順に探す。"""
    shape = ph
    while shape is not None:
        bodyPr = shape._element.find(".//" + qn("a:bodyPr"))
        if bodyPr is not None and bodyPr.get(attr) is not None:
            return int(bodyPr.get(attr)) / 914400
        try:
            shape = shape._base_placeholder
        except AttributeError:
            shape = None
    return default / 914400


def place(shape, x=None, y=None, w=None, h=None):
    """プレースホルダーの位置を変える。継承している位置を明示してから変える
    （一部だけ指定すると、残りが 0 になってしまうため）。"""
    cur = (shape.left, shape.top, shape.width, shape.height)
    shape.left, shape.top, shape.width, shape.height = cur
    if x is not None:
        shape.left = Inches(x)
    if y is not None:
        shape.top = Inches(y)
    if w is not None:
        shape.width = Inches(w)
    if h is not None:
        shape.height = Inches(h)


def clone_element(el):
    return copy.deepcopy(el)


# ---------------------------------------------------------------- 自由な形（モチーフ用）

def add_path(shapes, x, y, w, h, paths, fill=None, line=None, line_w=1.0, rotation=0,
             name=None, size=1000):
    """自由な形を置く。paths は 0〜size の座標で書いた
    [('M', x, y), ('L', x, y), ('C', x1, y1, x2, y2, x3, y3), ('Z',)] のリスト。
    複数の輪郭を描くときは paths をリストのリストにする。"""
    shp = add_box(shapes, x, y, w, h, fill=fill, line=line, line_w=line_w, rotation=rotation,
                  name=name)
    spPr = shp._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    cust = etree.Element(qn("a:custGeom"))
    for tag in ("a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"):
        etree.SubElement(cust, qn(tag))
    etree.SubElement(cust, qn("a:rect"), l="0", t="0", r="r", b="b")
    pl = etree.SubElement(cust, qn("a:pathLst"))
    groups = paths if paths and isinstance(paths[0], list) else [paths]
    for cmds in groups:
        pe = etree.SubElement(pl, qn("a:path"), w=str(size), h=str(size))
        if fill is None:
            pe.set("fill", "none")
        for cmd in cmds:
            op = cmd[0]
            if op == "Z":
                etree.SubElement(pe, qn("a:close"))
                continue
            tag = {"M": "a:moveTo", "L": "a:lnTo", "C": "a:cubicBezTo"}[op]
            el = etree.SubElement(pe, qn(tag))
            pts = cmd[1:]
            for i in range(0, len(pts), 2):
                etree.SubElement(el, qn("a:pt"), x=str(int(pts[i])), y=str(int(pts[i + 1])))
    spPr.replace(prst, cust)
    return shp


# ---------------------------------------------------------------- アイコン（デジタル庁の素材）
# assets/da-icons.json: デジタル庁「イラストレーション・アイコン素材」のアイコン 60 種（線 line・塗り fill）。
# SVG の輪郭（24×24 の座標）を、そのまま PowerPoint の図形（自由な形）にする。色は元の色（1A1A1C）のまま使う
# （色を変えると規約の「加工」に当たり、資料ごとに出典と加工の内容を書く必要が出るため）。

ICONS_PATH = Path(__file__).resolve().parent.parent / "assets" / "da-icons.json"
_ICONS = None
_SVG_TOKEN = re.compile(r"[MLHVCZ]|-?\d*\.?\d+(?:e-?\d+)?", re.I)


def icon_data():
    global _ICONS
    if _ICONS is None:
        with open(ICONS_PATH, encoding="utf-8") as f:
            _ICONS = json.load(f)
    return _ICONS


def icon_names():
    return sorted(icon_data()["icons"])


def _svg_cmds(d, scale):
    """SVG の d（絶対座標の M L H V C Z だけ）を add_path の形にする。"""
    out, cur, x, y = [], None, 0.0, 0.0
    nums = []
    toks = _SVG_TOKEN.findall(d)

    def emit(op, vals):
        nonlocal x, y
        if op == "M":
            x, y = vals
            out.append(("M", x * scale, y * scale))
        elif op == "L":
            x, y = vals
            out.append(("L", x * scale, y * scale))
        elif op == "H":
            x = vals[0]
            out.append(("L", x * scale, y * scale))
        elif op == "V":
            y = vals[0]
            out.append(("L", x * scale, y * scale))
        elif op == "C":
            out.append(("C",) + tuple(v * scale for v in vals))
            x, y = vals[4], vals[5]

    need = {"M": 2, "L": 2, "H": 1, "V": 1, "C": 6}
    for t in toks:
        if t.isalpha():
            if t.upper() != t:
                raise ValueError("相対座標のアイコンには対応していません")
            if t == "Z":
                out.append(("Z",))
                cur = None
            else:
                cur = t
            continue
        nums.append(float(t))
        if cur and len(nums) == need[cur]:
            emit(cur, nums)
            nums = []
            if cur == "M":
                cur = "L"            # M の後ろに続く数は L とみなす（SVG の決まり）
    return out


def add_icon(shapes, name, x, y, size, variant="line"):
    """アイコンを置く（x, y は左上、size は一辺のインチ）。name は「help」または「help_fill」。
    知らない名前なら None を返す。"""
    data = icon_data()
    base, kind = name, variant
    for suf in ("_line", "_fill"):
        if name.endswith(suf):
            base, kind = name[: -len(suf)], suf[1:]
    icon = data["icons"].get(base)
    if icon is None:
        return None
    vb = data["viewbox"]
    scale = 1000
    groups = [_svg_cmds(d, scale) for d in icon[kind]]
    return add_path(shapes, x, y, size, size, groups, fill=data["color"], line=None,
                    name="アイコン", size=vb * scale)


# assets/da-illustrations.zip: 同じ素材のイラスト 74 点（PNG。資料に使う大きさに縮めたもの）。
ILLUST_PATH = Path(__file__).resolve().parent.parent / "assets" / "da-illustrations.zip"


def illustration_names():
    import zipfile
    with zipfile.ZipFile(ILLUST_PATH) as z:
        return sorted(n[:-4] for n in z.namelist() if n.endswith(".png"))


def illustration_bytes(name):
    """同梱のイラストの PNG（知らない名前なら None）。"""
    import zipfile
    with zipfile.ZipFile(ILLUST_PATH) as z:
        try:
            return z.read(name + ".png")
        except KeyError:
            return None


# figure の image に書ける画像のファイルの拡張子（Pillow で読めて、PowerPoint に入れられる形にそろえられるもの）
IMAGE_EXT = (".png", ".jpg", ".jpeg", ".jfif", ".gif", ".bmp", ".tif", ".tiff", ".webp")
# python-pptx がそのまま入れられる形式（Pillow の形式名）。ほかの形式（WebP など）は PNG か JPEG にして入れる。
# MPO（スマートフォンの写真に多い、JPEG に別の画像を足した形式）は JPEG にして入れる
PPTX_IMAGE_FORMATS = ("PNG", "JPEG", "GIF", "BMP", "TIFF", "WMF")
# 壊れた画像で Pillow が出す例外（版と形式で違う。古い版の WebP は RuntimeError、途中で切れたものは EOFError など）。
# 読めない画像として OSError にそろえる（呼ぶ側が警告にする）。DecompressionBombError はここに入れない（別の警告にする）
BROKEN_IMAGE_ERRORS = (OSError, ValueError, SyntaxError, EOFError, RuntimeError, IndexError, KeyError,
                       struct.error, MemoryError)
# 大きすぎる画像を縮める基準。長い辺が、置く大きさの 220ppi（PowerPoint の「図の圧縮」の「印刷用」と同じ解像度）と
# 2560 ピクセルの大きい方を超えるときだけ、その大きさまで縮める（2560 ピクセルより小さくは縮めない。
# PowerPoint で画像を広げたり切り抜いたりしても粗くならないように）
IMAGE_PPI = 220
IMAGE_KEEP_PX = 2560
JPEG_QUALITY = 90
_EXIF_ORIENTATION = 0x0112
# 途中で切れた JPEG の、読めなかった所の色（Pillow は灰色の 128 で埋める。Adobe の CMYK は反転して 127）と、
# 読めない画像とする割合（欠けた所が 9 割以上＝読めた所が 1 割に満たない。全面が灰色の画像を入れないため）
_JPEG_FILL = (127, 128)
TRUNCATED_FILL_MAX = 0.9
# 途中で切れた JPEG の後ろに足して読み直す詰め物（意味の無いデータと終わりの印 FFD9）。読み直して画素が変わらなければ、
# 欠けたのは終わりの印だけとみなす。変われば、変わった所から下が欠けている。
# 詰め物のバイトは 0xAA にする。0x55 や 0x00 では、終わりの数バイトだけが欠けたときに、切れたまま読んだ画素と同じに読まれる
# ことが多く、欠けを見逃した。0xAA でも、まれに同じに読まれて見逃す（終わりの数バイトだけが欠けたとき）
_JPEG_PAD = b"\xaa" * 65536 + b"\xff\xd9"
# 切れたまま読んだ画素と詰め物を足して読んだ画素は、長い辺をこのピクセル以下に縮めた写しで比べる（時間とメモリを抑える）
_COMPARE_PX = 1024


class TruncatedImageError(OSError):
    """途中で切れた JPEG で、ほとんど読めなかったもの（欠けた所が TRUNCATED_FILL_MAX 以上）。読めない画像の一種。"""


def _orientation(im):
    """写真の向き（EXIF の Orientation。1〜8、1 がそのまま）。読めなければ 1。"""
    try:
        exif = im.getexif() if hasattr(im, "getexif") else (im._getexif() or {})
        o = int(exif.get(_EXIF_ORIENTATION, 1) or 1)
    except Exception:  # noqa: BLE001 - 壊れた EXIF は向きの指定なしとみなす
        o = _orientation_raw(im.info.get("exif"))
    return o if 1 <= o <= 8 else 1


def _orientation_raw(raw):
    """EXIF のバイト列から向きを読む（getexif が失敗したとき）。読めなければ 1。
    Pillow 6.x の getexif は、頭に「Exif\\0\\0」の無い EXIF（WebP の EXIF はこの形）を読めないので、頭を足して読み直す。"""
    from PIL import Image
    if not raw or not hasattr(Image, "Exif"):
        return 1
    if not raw.startswith(b"Exif\x00\x00"):
        raw = b"Exif\x00\x00" + raw
    try:
        exif = Image.Exif()
        exif.load(raw)
        return int(exif.get(_EXIF_ORIENTATION, 1) or 1)
    except Exception:  # noqa: BLE001 - 壊れた EXIF は向きの指定なしとみなす
        return 1


def _webp_lossy(data):
    """WebP が不可逆の圧縮（VP8。写真向き）か。可逆の圧縮（VP8L。画面の写し・図向き）や、読めないときは False。
    RIFF の塊を順に見て、最初の画像の塊の種類で決める（動く WebP は 1 コマ目の中を見る）。"""
    if data[:4] != b"RIFF" or data[8:12] != b"WEBP":
        return False
    i = 12
    while i + 8 <= len(data):
        tag = data[i:i + 4]
        if tag == b"VP8 ":
            return True
        if tag == b"VP8L":
            return False
        if tag == b"ANMF":   # 1 コマ目: 16 バイトの見出しのあとに、そのコマの塊が続く
            i += 8 + 16
            continue
        n = int.from_bytes(data[i + 4:i + 8], "little")
        i += 8 + n + (n & 1)
    return False


def _upright(im, orientation):
    """EXIF の向き（_orientation で読んだもの）を画素に反映した画像。ImageOps.exif_transpose と同じ回し方。
    exif_transpose は使わない（Pillow 6.x では、WebP の EXIF を読めずに何もしないで返すことがある）。
    TIFF には使わない（TIFF の向きの指定は、Pillow が読み込むときに画素に反映する。もう一度回すと二重になる）。"""
    from PIL import Image
    t = getattr(Image, "Transpose", Image)   # Pillow 9.1 より前は Image.ROTATE_90 など
    steps = {2: [t.FLIP_LEFT_RIGHT], 3: [t.ROTATE_180], 4: [t.FLIP_TOP_BOTTOM],
             5: [t.TRANSPOSE], 6: [t.ROTATE_270], 7: [t.TRANSVERSE], 8: [t.ROTATE_90]}
    for step in steps.get(orientation, []):
        im = im.transpose(step)
    return im


def _has_alpha(im):
    return im.mode in ("RGBA", "LA", "PA", "RGBa", "La") or "transparency" in im.info


# ICC プロファイルの色空間（見出しの 16〜19 バイト目）と、それを付けてよい画像の色の形式
_ICC_SPACE = {"RGB": b"RGB ", "RGBA": b"RGB ", "L": b"GRAY", "LA": b"GRAY", "1": b"GRAY", "I": b"GRAY",
              "I;16": b"GRAY", "CMYK": b"CMYK"}


def _icc_for(icc, mode):
    """入れ直す画像に付ける ICC プロファイル。色空間が画像の色の形式と合うときだけ返す
    （CMYK の画像を RGB の PNG にしたときに、CMYK のプロファイルを付けない。PNG に入れられず、読む側に捨てられる）。"""
    if not isinstance(icc, bytes) or len(icc) < 20:
        return None
    return icc if _ICC_SPACE.get(mode) == icc[16:20] else None


def _tiff_orientation(im):
    """TIFF の向きの指定（tag 274。1〜8、1 がそのまま）。無いか読めなければ 1。"""
    try:
        o = int(getattr(im, "tag_v2", {}).get(_EXIF_ORIENTATION, 1) or 1)
    except Exception:  # noqa: BLE001 - 壊れた指定は向きの指定なしとみなす
        return 1
    return o if 1 <= o <= 8 else 1


def _fill_mask(im):
    """どの色の成分も途中で切れた JPEG の埋め草の色（_JPEG_FILL）の画素だけ 255、ほかは 0 の画像（L）。"""
    from PIL import ImageChops
    lut = [255 if v in _JPEG_FILL else 0 for v in range(256)] * len(im.getbands())
    bands = im.point(lut).split()
    mask = bands[0]
    for b in bands[1:]:
        mask = ImageChops.darker(mask, b)   # すべての成分が埋め草の色の画素だけ 255
    return mask


def _fill_ratio(im):
    """画素のうち、どの色の成分も埋め草の色のものの割合（0〜1）。"""
    w, h = im.size
    return _fill_mask(im).histogram()[255] / float(max(1, w * h))


def _small(im):
    """比べる写し。長い辺が _COMPARE_PX 以下になるまで、整数分の 1 に縮める（升目の平均。小さい画像はそのまま）。"""
    f = -(-max(im.size) // _COMPARE_PX)
    if f <= 1:
        return im
    if hasattr(im, "reduce"):   # Image.reduce は Pillow 7 から
        return im.reduce(f)
    from PIL import Image
    return im.resize((-(-im.size[0] // f), -(-im.size[1] // f)), Image.BOX)


def _changed_box(a, b):
    """a と b で、どれかの色の成分が違う画素を囲む四角（左, 上, 右, 下）。違う画素が無ければ None。"""
    from PIL import ImageChops
    bands = ImageChops.difference(a, b).split()
    changed = bands[0]
    for band in bands[1:]:
        changed = ImageChops.lighter(changed, band)   # どれかの成分が変わった画素が 0 でない
    return changed.getbbox()


def _missing_ratio(cut, padded):
    """途中で切れた JPEG の欠けた所の割合（0〜1）。比べられないときは None。
    cut は切れたまま読んだ画像、padded は詰め物（_JPEG_PAD）を足して読んだ画像。
    縮めた写し（_small）で比べ、変わった画素が無ければ 0（欠けたのは終わりの印だけとみなす。終わりの数バイトだけが
    欠けたものも、まれに 0 になる。_JPEG_PAD）。変わった画素があれば、
    最初に変わった行から下にある埋め草の色の画素の数を、画像全体の画素の数で割ったもの（どちらも縮めた写しで数える。
    詰め物が埋めるのは欠けた所の頭だけなので、変わった画素の数そのものは欠けた割合にならない）。変わった画素があれば、0 にはしない。
    縮めた写しでは、画像の終わりの数ブロックだけの小さな変わりが平均で消えることがあるので、下の 32 行は原寸でも比べる。"""
    if padded.size != cut.size or padded.mode != cut.mode or cut.mode not in ("L", "RGB", "CMYK"):
        return None
    a = _small(cut)
    box = _changed_box(a, _small(padded))
    if box is None:
        w, h = cut.size
        tail = (0, max(0, h - 32), w, h)
        return 1e-6 if _changed_box(cut.crop(tail), padded.crop(tail)) else 0.0
    w, h = a.size
    below = _fill_mask(a.crop((0, box[1], w, h))).histogram()[255]
    return max(below / float(w * h), 1e-6)


def _scan_head(data):
    """JPEG の頭の区切りを、長さに従って順に読む（APP の中＝EXIF のサムネイルなどは見ない）。
    (最初の走査の区切り SOS が終わりまでそろっているか, リスタートマーカーの間隔 DRI（FFDD）が SOS より前にあるか) を返す。
    区切りを読めなければ (True, True)（見分けが付かないとき、リスタートマーカーはあるとみなす）。"""
    i, n = 2, len(data)
    restart = False
    while i + 1 < n:
        if data[i] != 0xFF:
            return True, True
        m = data[i + 1]
        if m == 0xFF:   # 詰め物の FF
            i += 1
            continue
        if m in (0x01, 0xD8) or 0xD0 <= m <= 0xD7:   # 長さの無い印
            i += 2
            continue
        if i + 4 > n:
            break
        end = i + 2 + int.from_bytes(data[i + 2:i + 4], "big")
        if m == 0xDD:
            restart = True
        elif m == 0xDA:
            return end <= n, restart
        i = end
    return False, restart


def _corner_filled(im):
    """右下の画素が埋め草の色か（途中で切れた JPEG は、最後に書かれる右下が読めずに埋め草の色になる）。"""
    px = im.getpixel((im.size[0] - 1, im.size[1] - 1))
    return all(v in _JPEG_FILL for v in (px if isinstance(px, tuple) else (px,)))


def _load_pixels(data, im, fmt):
    """画像の中身（画素）まで読む。(読んだ画像, 途中で切れていると警告するか) を返す。
    途中で切れた JPEG（終わりの印 FFD9 だけが無いもの・終わりが欠けたもの）は、Pillow の LOAD_TRUNCATED_IMAGES を
    この間だけ True にして読み直し（読めた分の画素を使う。読めなかった所は灰色で埋まる。回した写真では上や左右、
    CMYK の JPEG では黒や濃い灰色に見える）、詰め物（_JPEG_PAD）を足して読んだ画素と比べて、欠けた所の割合を出す
    （_missing_ratio）。LOAD_TRUNCATED_IMAGES は例外のときも必ず元に戻す。
    - 0（画素が変わらない。終わりの印だけが無いとみなす）: 警告しない。
    - 0 より大きく TRUNCATED_FILL_MAX 未満: 警告する。
    - TRUNCATED_FILL_MAX 以上: TruncatedImageError（ほとんど読めない画像。OSError の一種）。
    割合が分からないときは警告する。分からないのは、詰め物を足すと読めないもの、大きさや色の形式が変わるもの、
    比べるときに例外が出たものと、画素が変わらないが、プログレッシブの JPEG・終わりの 32 バイトが 0 ばかり・
    リスタートマーカーがあって右下が埋め草の色・最初の走査の区切り（SOS）が途中で切れているもの（_scan_head）。
    そのときは、画素全体のうち埋め草の色のものが TRUNCATED_FILL_MAX 以上なら TruncatedImageError。
    埋め草と同じ灰色がもとから多い画像は、割合が大きく出て、読めた所があっても TruncatedImageError になることがある。
    JPEG 以外の切れた画像と、読み直しても読めない JPEG は OSError（読めない画像）。"""
    import io
    from PIL import Image, ImageFile
    try:
        im.load()
        return im, False
    except OSError as e:
        if fmt != "JPEG" or "truncated" not in str(e):
            raise
    # 終わりが FF なら 00 を足す（FF のあとに詰め物が続くと、知らない印として読まれる）
    pad = (b"\x00" if data.endswith(b"\xff") else b"") + _JPEG_PAD
    before = ImageFile.LOAD_TRUNCATED_IMAGES
    ImageFile.LOAD_TRUNCATED_IMAGES = True
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        try:
            padded = Image.open(io.BytesIO(data + pad))
            padded.load()
        except BROKEN_IMAGE_ERRORS:
            padded = None
    finally:
        ImageFile.LOAD_TRUNCATED_IMAGES = before
    try:
        missing = None if padded is None else _missing_ratio(im, padded)
    except BROKEN_IMAGE_ERRORS:
        missing = None
    del padded
    # 詰め物を足しても画素が変わらないが、切れているかもしれないもの（分からないとする）:
    # - プログレッシブの JPEG（走査の切れ目で切れると変わらない）
    # - 終わりが 0 ばかりの JPEG（後半が 0 で埋まって壊れたもの）
    # - リスタートマーカーのある JPEG で、マーカーの所で切れたもの（詰め物を飛ばして終わりの印まで進む）。
    #   右下（最後に書かれる所）が埋め草の色のときだけ、分からないとする
    # - 最初の走査の区切り（SOS）が途中で切れたもの（Pillow 6.2.2 は読めてしまい、画素が変わらない）
    # リスタートマーカーと SOS は、頭の区切りを順に読んで見る（_scan_head。EXIF のサムネイルの中の印は見ない）
    progressive = bool(im.info.get("progressive") or im.info.get("progression"))
    scan, restart = _scan_head(data)
    if missing == 0 and (not scan or progressive or data[-32:] == bytes(32)
                         or (restart and _corner_filled(im))):
        missing = None
    if missing is None:
        missing = _fill_ratio(im) if im.mode in ("L", "RGB", "CMYK") else 0.0
        if missing < TRUNCATED_FILL_MAX:
            return im, True
    if missing >= TRUNCATED_FILL_MAX:
        raise TruncatedImageError("途中で切れた JPEG で、読めた所が 1 割に満たない")
    return im, missing > 0


def prepare_image(data, w, h, label=""):
    """画像（バイト列）を PowerPoint に入れる形にそろえる。(バイト列, 幅, 高さ) を返す（幅・高さはピクセル）。

    w・h は置く枠の大きさ（インチ）。label は警告に出す画像の名前（ファイル名）。
    直すのは次の 3 つで、どれも要らなければ元のバイト列をそのまま返す（画質を落とさない）。
    - 写真の向き（EXIF の Orientation）を画素に反映する（PowerPoint は向きの指定を見ないことがあり、写真が横倒しになる）。
    - 置く大きさに対して大きすぎる画像は縮める（IMAGE_PPI・IMAGE_KEEP_PX。資料のファイルが重くならないように）。
    - python-pptx が入れられない形式（WebP など）は PNG か JPEG にする（MPO は JPEG）。
    入れ直すときは、透過のある画像と、写真の圧縮でない画像（画面の写し・図・可逆の WebP など）は PNG（文字の輪郭がにじまない）、
    JPEG の写真と不可逆の WebP（写真）は JPEG（PNG にするとファイルが何倍にも重くなる）にする。
    色の情報（ICC プロファイル）は残し（色の形式が変わって合わなくなるもの＝CMYK を RGB にしたときなどは付けない）、
    EXIF（撮影場所などの記録）は入れない。
    TIFF の向きの指定は Pillow が読み込むときに反映するので、自分では回さず、向きの指定がある TIFF は PNG に入れ直す。
    途中で切れた JPEG は、読める分を読んで入れ（直すものが無ければ元のまま）、「途中で切れています」と警告する（WARN）。
    終わりの印 FFD9 だけが無い JPEG（画素はそろっている）は、詰め物を足して読み直しても画素が変わらないので警告しない
    （プログレッシブの JPEG など、見分けられないものは警告する。終わりの数バイトだけが欠けたものは、まれにこれと見分けられず
    警告しない）。ほとんど読めない JPEG（欠けた所が 9 割以上）は TruncatedImageError（OSError の一種）にする（_load_pixels）。
    読めない画像は OSError（PIL.UnidentifiedImageError を含む。Pillow が出すほかの例外も OSError にそろえる）か ValueError、
    大きすぎる画像は PIL.Image.DecompressionBombError になる（呼ぶ側で警告にする）。"""
    import io
    from PIL import Image
    try:
        im = Image.open(io.BytesIO(data))
        fmt = (im.format or "").upper()
        animated = fmt == "GIF" and getattr(im, "n_frames", 1) > 1
        # TIFF の向きの指定は、Pillow が読み込むときに画素に反映する（読み込んだあとの大きさは回したあとの大きさ）。
        # PowerPoint が TIFF の向きの指定を見るかは分からないので、向きの指定がある TIFF は PNG に入れ直す
        tiff_turned = fmt == "TIFF" and _tiff_orientation(im) != 1
        if fmt != "WMF":
            # 中身まで読む（途中で終わっている画像・Pillow が読めない画像を、ここで「読めない画像」にする。
            # 読まずに元のまま入れると、警告なしで壊れた画像が資料に入る。後半が 0 で埋まった画像など、
            # Pillow が読める壊れ方は見つけられない）。
            # 途中で切れた JPEG だけは、読める分を読んで入れ、警告する（終わりの印だけが無い JPEG はよくあり、
            # 画素はそろっているので警告しない。見分け方は _load_pixels）。欠けた所は、回した写真では上や左右に、
            # CMYK の JPEG では黒っぽく出るので、場所と色を決めつけずに確かめてもらう
            im, truncated = _load_pixels(data, im, fmt)
            if truncated:
                WARN.add((f"画像「{label}」は" if label else "画像が") + "途中で切れています（JPEG の終わりが欠けています）。"
                         "プレビューの画像で、灰色や黒で欠けた所が無いか確かめ、あれば元の画像を入れ直してください")
        raw = im.size
    except OSError:
        raise
    except BROKEN_IMAGE_ERRORS as e:   # 古い Pillow は、壊れた WebP で RuntimeError を出す
        raise OSError(f"{type(e).__name__}: {e}") from e
    iw, ih = raw
    if iw <= 0 or ih <= 0:   # 壊れた画像（古い Pillow は、高さ 0 の PNG を開ける）
        raise OSError(f"画像の大きさが {iw}x{ih} です")
    if fmt == "WMF":   # 図（ベクター）は画素にしない
        return data, iw, ih
    orientation = 1 if fmt == "TIFF" else _orientation(im)
    if orientation in (5, 6, 7, 8):   # 90 度回す向き（縦と横が入れ替わる）
        iw, ih = ih, iw
    k = min(w / iw, h / ih)
    keep = max(IMAGE_KEEP_PX, int(max(iw, ih) * k * IMAGE_PPI + 0.999))
    shrink = max(iw, ih) > keep and not animated   # 動く GIF は、縮めると動かなくなるのでそのまま
    convert = fmt not in PPTX_IMAGE_FORMATS or tiff_turned
    if orientation == 1 and not shrink and not convert:
        return data, iw, ih
    try:
        icc = im.info.get("icc_profile")
        if orientation != 1:
            im = _upright(im, orientation)
        if im.mode == "P" or (im.mode in ("1", "L", "RGB") and "transparency" in im.info):
            im = im.convert("RGBA" if _has_alpha(im) else "RGB")   # 色の表のままでは、なめらかに縮められない
        if shrink:
            r = keep / float(max(im.size))
            size = (max(1, int(round(im.size[0] * r))), max(1, int(round(im.size[1] * r))))
            im = im.resize(size, getattr(Image, "Resampling", Image).LANCZOS)  # Resampling は Pillow 9.1 から
        photo = fmt in ("JPEG", "MPO") or (fmt == "WEBP" and _webp_lossy(data))
        jpeg = photo and not _has_alpha(im)
        if jpeg and im.mode not in ("RGB", "L", "CMYK"):
            im = im.convert("RGB")
        elif not jpeg and im.mode not in ("1", "L", "LA", "I", "I;16", "RGB", "RGBA"):
            im = im.convert("RGBA" if _has_alpha(im) else "RGB")
        out = io.BytesIO()
        # exif=b"": 元の画像の EXIF を書かない（Pillow 8.x の PNG は、指定しないと元の EXIF を書く）。
        # icc_profile も必ず渡す（PNG は、渡さないと元の画像の ICC を書く。色の形式に合わないときは None で付けない）
        opts = {"icc_profile": _icc_for(icc, im.mode), "exif": b""}
        if jpeg:
            im.save(out, "JPEG", quality=JPEG_QUALITY, **opts)
        else:
            im.save(out, "PNG", **opts)
    except BROKEN_IMAGE_ERRORS as e:   # Pillow は壊れた画像で SyntaxError・RuntimeError なども出す
        if convert:
            # そのままでは入れられない形式なので、読めない画像として扱う（呼ぶ側が警告にする）
            raise OSError(f"{type(e).__name__}: {e}") from e
        # 入れ直せない画像（珍しい色の形式など）は、python-pptx が入れられる形式なら元のまま入れる
        return data, raw[0], raw[1]
    return out.getvalue(), im.size[0], im.size[1]


def add_image(shapes, data, x, y, w, h, alt, name="画像", valign="m", label=""):
    """画像（バイト列）を (x, y, w, h) の枠に縦横比を保って収め、左右の中央に置く。
    valign は縦の寄せ（"t" 上・"m" 中央）。label は警告に出す画像の名前（ファイル名）。置いた画像を返す。
    写真の向き・大きすぎる画像・入れられない形式は、prepare_image で直してから入れる。"""
    import io
    data, iw, ih = prepare_image(data, w, h, label=label)
    k = min(w / iw, h / ih)
    pw, ph = iw * k, ih * k
    top = y if valign == "t" else y + (h - ph) / 2
    pic = shapes.add_picture(io.BytesIO(data), Inches(x + (w - pw) / 2), Inches(top),
                             Inches(pw), Inches(ph))
    pic.name = name
    set_alt(pic, alt)
    return pic


def add_illustration(shapes, name, x, y, w, h, alt):
    """イラストを (x, y, w, h) の枠に縦横比を保って収め、中央に置く。知らない名前なら None。"""
    data = illustration_bytes(name)
    if data is None:
        return None
    return add_image(shapes, data, x, y, w, h, alt, name="イラスト")


# figure の画像の相対パスの基準（build_pptx.build が deck.json のフォルダにする）
DECK_DIR = Path.cwd()


# ---------------------------------------------------------------- 読み上げ順と代替テキスト
# スクリーンリーダーは、スライドの図形を spTree の並び順（＝重なりの順）に読む。
# 描く都合の順のままだと「見出し 3 つ → 本文 3 つ」「注記が本文より先」のように読まれるので、
# 1 枚描き終えたら order_for_reading で、見た目の順（上 → 下、左 → 右。カードはカードごと）に並べ替える。
# 文字の無い図形（カードの地・線・帯）は「装飾用」にして読み上げから外し、重なりの一番下に回す
# （文字の無い図形は文字の後ろにあるものなので、見た目は変わらない）。

HEADER_BOTTOM = 1.38   # これより上から始まる図形は、見出しまわり（ラベル・見出し・リード文）とみなす
HEADER_NAMES = ("リード文", "CONFIDENTIAL")   # 名前で見出しまわりと分かる図形（keep_drawn の型で使う）
READ_LAST = ("まとめの一文", "注記")   # 描いた順のまま読む型（keep_drawn）で、最後に読ませる図形の名前（この順）
DECORATIVE_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
ADEC_NS = "http://schemas.microsoft.com/office/drawing/2017/decorative"
_SHAPE_TAGS = {qn("p:sp"), qn("p:pic"), qn("p:graphicFrame"), qn("p:grpSp"), qn("p:cxnSp")}


def _c_nv_pr(el):
    return el.find(".//" + qn("p:cNvPr"))


def set_alt(shape, text):
    """図形に代替テキスト（読み上げられる説明）を付ける。"""
    el = shape._element if hasattr(shape, "_element") else shape
    _c_nv_pr(el).set("descr", clean_text(plain(as_text(text))))
    return shape


HIDDEN_TITLE_NAME = "読み上げ用の題名"


def add_hidden_title(slide, text):
    """スライドの外（上）に題名のプレースホルダーを置く。読み上げソフトと「タイトルが無い」の検査のため。"""
    sid = slide.shapes._next_shape_id
    xml = (
        '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="{HIDDEN_TITLE_NAME}"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{int(Inches(0.6))}" y="{int(Inches(-1.2))}"/>'
        f'<a:ext cx="{int(Inches(8))}" cy="{int(Inches(0.8))}"/></a:xfrm></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2800"/>'
        f'<a:t>{escape(as_text(text))}</a:t></a:r></a:p></p:txBody></p:sp>')
    slide.shapes._spTree.append(etree.fromstring(xml))


def set_decorative(el):
    """図形を「装飾用」にする（PowerPoint の［装飾用にする］と同じ。読み上げられない）。"""
    nv = _c_nv_pr(el)
    if nv is None:
        return
    ext_lst = nv.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(nv, qn("a:extLst"))
    for ext in ext_lst.findall(qn("a:ext")):
        if ext.get("uri") == DECORATIVE_URI:
            return
    ext = etree.SubElement(ext_lst, qn("a:ext"), uri=DECORATIVE_URI)
    etree.SubElement(ext, "{%s}decorative" % ADEC_NS, nsmap={"adec": ADEC_NS}, val="1")


def _has_text(el):
    return any((t.text or "").strip() for t in el.iter(qn("a:t")))


def _is_content(el):
    """読み上げる図形か。文字・表・グラフ・画像・代替テキストのある図形。"""
    if el.tag in (qn("p:graphicFrame"), qn("p:pic")):
        return True
    nv = _c_nv_pr(el)
    if nv is not None and (nv.get("descr") or "").strip():
        return True
    if el.find(".//" + qn("p:ph")) is not None:
        return True
    return _has_text(el)


def _rows(items, key):
    """items を行に分けて、上の行から、行の中は左から並べる。
    key(item) → (left, top, right, bottom)。縦の重なりが小さい方の高さの半分以上なら同じ行。"""
    rows = []
    for it in sorted(items, key=lambda i: (key(i)[1], key(i)[0])):
        l, t, r, b = key(it)
        for row in rows:
            rt, rb = row["t"], row["b"]
            over = min(b, rb) - max(t, rt)
            if over >= 0.5 * max(1, min(b - t, rb - rt)):
                row["items"].append(it)
                row["t"], row["b"] = min(rt, t), max(rb, b)
                break
        else:
            rows.append({"t": t, "b": b, "items": [it]})
    rows.sort(key=lambda r: r["t"])
    return [it for row in rows for it in sorted(row["items"], key=lambda i: key(i)[0])]


def order_for_reading(slide, first=(), keep_drawn=False):
    """スライドの図形を見た目の順に並べ替え、文字の無い図形を装飾用にする。

    first: 先に読ませる図形の名前（add_text の label）。例: ツリーの根。
    keep_drawn: True なら、読む図形は描いた順のまま（型の描き方がすでに読む順のとき）。
    まとめの一文と注記（READ_LAST）だけは最後に回す。
    カード（文字の無い箱）の中の図形はカードごとにまとめ、カードのすぐ上に接して置いた
    図形（process の矢羽根など）もそのカードの組に入れる。"""
    tree = slide.shapes._spTree
    shapes = list(slide.shapes)
    els = [sh._element for sh in shapes if sh._element.tag in _SHAPE_TAGS]
    if not els:
        return
    box = {}
    for sh in shapes:
        el = sh._element
        try:
            l, t, w, h = sh.left or 0, sh.top or 0, sh.width or 0, sh.height or 0
        except Exception:
            l = t = w = h = 0
        box[el] = (l, t, l + w, t + h)
    deco = [el for el in els if not _is_content(el)]
    content = [el for el in els if _is_content(el)]
    for el in deco:
        set_decorative(el)
    # カード: 文字の無い、ある程度大きい箱（線は除く）
    min_area = int(0.3 * 914400 * 914400)
    cards = [el for el in deco if el.tag == qn("p:sp")
             and (box[el][2] - box[el][0]) * (box[el][3] - box[el][1]) >= min_area]

    header_top = int(HEADER_BOTTOM * 914400)

    def above(el):
        """el のすぐ下に接しているカード（el より十分に背の高いもの）。無ければ None。
        見出しまわり（タイトルのプレースホルダーと、上端が HEADER_BOTTOM より上の図形）はカードの組に入れない
        （2 行の見出しの下端は本文のカードのすぐ上に来るが、見出しは見出しまわりとして先に読む）。"""
        l, t, r, b = box[el]
        ph = el.find(".//" + qn("p:ph"))
        if t < header_top or (ph is not None and ph.get("type") in ("title", "ctrTitle")):
            return None
        for cd in cards:
            cl, ct, cr, cb = box[cd]
            over = min(r, cr) - max(l, cl)
            if (cd is not el and r > l and over >= 0.7 * (r - l)
                    and -0.05 * 914400 <= ct - b <= 0.4 * 914400 and (b - t) <= 0.4 * (cb - ct)):
                return cd
        return None

    def owner(el):
        """el を読む組（カード）。カードの中ならそのカード、カードのすぐ上の小さな図形
        （process の矢羽根など）なら下のカード。"""
        own = _inside(el)
        up = above(own)
        return up if up is not None else own

    def _inside(el):
        l, t, r, b = box[el]
        cx, cy = (l + r) / 2, (t + b) / 2
        best = None
        for cd in cards:
            cl, ct, cr, cb = box[cd]
            if cl <= cx <= cr and ct <= cy <= cb:
                if best is None or (cr - cl) * (cb - ct) < (box[best][2] - box[best][0]) * (box[best][3] - box[best][1]):
                    best = cd
        return best if best is not None else el

    groups = {}
    for el in content:
        groups.setdefault(owner(el), []).append(el)

    def gbox(members, key_el):
        bs = [box[m] for m in members] + ([box[key_el]] if key_el in box else [])
        return (min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs))

    names = {el: (_c_nv_pr(el).get("name") if _c_nv_pr(el) is not None else "") for el in content}
    if keep_drawn:
        # 見出しまわり（上端が本文より上の図形）だけは見た目の順、残りは描いた順。
        # まとめの一文と注記は本体より先に描かれる（style.body）ので、最後（まとめ → 注記）に回す
        # 見出しまわりは「下端が境目より上」の図形と、名前で分かるもの（リード文・CONFIDENTIAL）・題名。
        # 上端だけで決めると、本体の図形（棒の上の値など）が境目ちょうどに来たときに揺れる
        top_lim = int(HEADER_BOTTOM * 914400)

        def in_header(el):
            ph = el.find(".//" + qn("p:ph"))
            return (box[el][3] <= top_lim or names[el] in HEADER_NAMES
                    or (ph is not None and ph.get("type") in ("title", "ctrTitle")))
        header = _rows([el for el in content if in_header(el)], key=lambda e: box[e])
        rest = [el for el in content if el not in header]
        tail = [el for nm in READ_LAST for el in rest if names[el] == nm]
        ordered = header + [el for el in rest if el not in tail] + tail
    else:
        glist = [(k, v, gbox(v, k)) for k, v in groups.items()]
        ordered = []
        for k, v, _ in _rows(glist, key=lambda g: g[2]):
            ordered += _rows(v, key=lambda e: box[e])
    # 先に読ませる図形（名前で指定）
    head = [el for nm in first for el in ordered if names[el] == nm]
    if head:
        # 見出しまわりの直後に入れる（見出しが 2 行のときは、リード文が HEADER_BOTTOM より下に来る。
        # リード文も見出しまわりなので、その後ろに入れる）
        top_lim = int(HEADER_BOTTOM * 914400)
        rest = [el for el in ordered if el not in head]
        k = 0
        while k < len(rest) and (box[rest[k]][1] < top_lim or names[rest[k]] == "リード文"):
            k += 1
        ordered = rest[:k] + head + rest[k:]
    # ページの題名（タイトルのプレースホルダー）は、上にラベルやバッジがあっても最初に読む
    def is_title(el):
        ph = el.find(".//" + qn("p:ph"))
        return ph is not None and ph.get("type") in ("title", "ctrTitle")
    ordered = [el for el in ordered if is_title(el)] + [el for el in ordered if not is_title(el)]
    # 並べ替え: 装飾（描いた順のまま）→ 読む図形（読む順）
    for el in els:
        tree.remove(el)
    for el in deco + ordered:
        tree.append(el)
