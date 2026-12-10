"""デザインの描き方（techvan）。

型（renderers.py）は「どこに何を置くか」だけを決め、
色・角丸・ラベルの形などの見た目はここで切り替える。
"""
from dataclasses import dataclass

from pptx.util import Inches, Pt
from pptx.oxml.ns import qn
from lxml import etree

import slidekit as K


@dataclass
class Area:
    x: float
    y: float
    w: float
    h: float

    @property
    def bottom(self):
        return self.y + self.h

    @property
    def right(self):
        return self.x + self.w


def make_style(prs, deck):
    style = deck.get("style", "techvan")
    if style == "techvan":
        return TechvanStyle(prs, deck, K.load_theme("techvan"))
    raise SystemExit(f"デザイン「{style}」はありません（使えるのは techvan だけです。"
                     "\"style\" は省くか \"techvan\" にしてください）")


class BaseStyle:
    def __init__(self, prs, deck, theme):
        self.prs = prs
        self.deck = deck
        self.t = theme
        self.c = theme["colors"]
        self.f = theme["fonts"]
        self.m = theme["metrics"]
        self.layouts = self._find_layouts(theme["layouts"])
        self.current_section = {}
        self.audience = deck.get("audience", "internal")
        # 見出し・リード文・表紙の強調語（emph の色で書いた文字）の後ろに、marker の色の図形の帯を置く
        K.EMPH_BAND = (self.c["emph"], self.c["marker"]) if self.c.get("marker") else None

    # ------------------------------------------------------------ 共通

    def _find_layouts(self, names):
        found = {}
        all_layouts = {}
        for master in self.prs.slide_masters:
            for layout in master.slide_layouts:
                all_layouts.setdefault(layout.name, layout)
        for kind, name in names.items():
            if name not in all_layouts:
                raise SystemExit(
                    f"テンプレートにレイアウト「{name}」がありません。"
                    "scripts/build_template.py で template.pptx を作り直してください")
            found[kind] = all_layouts[name]
        return found

    def new_slide(self, kind):
        return self.prs.slides.add_slide(self.layouts[kind])

    def cleanup(self, slide):
        """使わなかったプレースホルダーを消す（編集画面に「テキストを入力」が残らないように）。"""
        for ph in list(slide.placeholders):
            if not ph.has_text_frame or not ph.text_frame.text.strip():
                ph._element.getparent().remove(ph._element)

    def finish(self):
        pass

    def font(self, key="ja"):
        return self.f.get(key, K.FONT_JA)

    def shadow(self, shp):
        """影（デザインによっては付けない）。"""
        return shp

    # ------------------------------------------------------------ 型で共通に使う決まり
    #   文字サイズ: size("item_head"|"body"|"body_large"|"body_small"|"caption"|"quote", 既定)
    #   段組みの間隔: gutter()
    #   本体の置き方: 本体は style.body() が返す Area の上端（a.y）から上詰めで置く（上下中央に寄せない。例外はカードの型だけで、項目が少なく縮めたときは上下中央）
    #   番号の丸: marker(slide, x, y, text, size="m"|"l"|"s", solid=False) … 大きさは 3 段階だけ

    # xl はアイコンを大きく見せるとき（icon_size: "large"）だけに使う
    MARKER = {"s": (0.36, 11), "m": (0.46, 14), "l": (0.6, 18), "xl": (0.86, 22)}

    def gutter(self):
        return 0.28

    def marker(self, slide, x, y, text, size="m", solid=False, muted=False, icon=None):
        """番号や Q・A などの丸。左上 (x, y) に置き、直径を返す。
        solid=True は濃い丸（目次の番号・Q など）、muted=True は控えめな丸（選ばれていない項目など）。
        icon にアイコンの名前（assets/da-icons.json。例 "help"・"help_fill"）を渡すと、番号の代わりにアイコンを置く。"""
        d, pt = self.MARKER[size]
        c = self.c
        if icon:
            if self.icon_known(icon):
                fill, line, _ = self._marker_colors()
                K.add_box(slide.shapes, x, y, d, d, fill=fill, line=line, line_w=0.75, geom="oval")
                k = d * 0.62
                K.add_icon(slide.shapes, icon, x + (d - k) / 2, y + (d - k) / 2, k)
                return d
            K.WARN.add(f"アイコン「{icon}」はありません。references/slide-types.md の「アイコン」の一覧の名前にしてください")
        if muted:
            fill, line, color = c["bg_alt"], c.get("line_soft"), c["text_muted"]
        elif solid:
            fill, line, color = c["primary"], None, c["on_primary"]
        else:
            fill, line, color = self._marker_colors()
        b = K.add_box(slide.shapes, x, y, d, d, fill=fill, line=line, line_w=0.75, geom="oval")
        self.text(slide, 0, 0, 0, 0, K.as_text(text), pt, color, bold=True, align="c", anchor="m",
                  shape=b, margin=0, latin=self.font("number_latin"), tidy=False)
        return d

    def _marker_colors(self):
        c = self.c
        return c["bg_alt"], None, c["heading"]

    @staticmethod
    def icon_known(name):
        base = name[:-5] if name.endswith(("_line", "_fill")) else name
        return base in K.icon_data()["icons"]

    def radius(self):
        return self.m.get("radius", 0.08)

    def size(self, key, default):
        """文字サイズの段階（テーマの metrics.sizes）。なければ default。"""
        return self.m.get("sizes", {}).get(key, default)

    def emph_for(self, color):
        """その文字色のときの強調（**…**）の色。白い文字（紺・赤などの地の上）は、強調も白のまま太字だけで示す
        （強調色の青は、紺の地の上では読みにくいため）。"""
        if K.as_text(color).lstrip("#").upper() == "FFFFFF":
            return "FFFFFF"
        return self.c.get("emph")

    def text(self, slide, x, y, w, h, text, size, color=None, **kw):
        kw.setdefault("font", self.font("ja"))
        kw.setdefault("latin", self.font("latin"))
        kw.setdefault("emph_color", self.emph_for(color))
        return K.add_text(slide.shapes, x, y, w, h, text, size, color or self.c["text"], **kw)

    @staticmethod
    def warn_lines(text, w, size, lines, label, bold=False):
        """見出しと同じ数え方（K.heading_line_count。行の幅の K.HEAD_FILL 倍で折り返す）で lines 行に入らない文に、
        「枠に収まりません」の警告を出す。描くときの判定（fit_size。count_lines）でも入らないときは、
        描くときに同じ警告が出るので、ここでは出さない（同じ文に警告を 2 つ出さない）。"""
        if K.heading_line_count(text, w, size, bold) > lines >= K.count_lines(K.plain(text), w, size, bold):
            K.WARN.add(f"文字が多すぎて枠に収まりません（{label}…）。文を短くしてください")

    @classmethod
    def line_fit_size(cls, text, w, size, low, label, bold=False):
        """1 行に入れる大きな文（章扉の見出しと副題・表紙の顧客名）の大きさ。見出しと同じ数え方
        （K.heading_line_count）で 1 行に入る一番大きい大きさにする（0.5pt 刻み。下限は low と K.floor_pt）。
        描くときの判定（count_lines。幅の K.FIT_FILL 倍）でちょうど 1 行に入る大きさにすると、游ゴシックの無い環境
        （LibreOffice の画像）では、かなが少し広く、英数字と日本語の間（「01　」の後ろなど）に空きが足されて描かれるので、
        最後の 1〜2 文字が 2 行目に落ちる。low でも入らないときは low にして「枠に収まりません」と警告する。
        描くときは、返した大きさを fit_min にも渡す（それより縮めない）。"""
        low = max(low, K.floor_pt(label))
        while size > low and K.heading_line_count(text, w, size, bold) > 1:
            size -= 0.5
        cls.warn_lines(text, w, size, 1, label, bold)
        return size

    def content_area(self, top):
        m = self.m
        return Area(m["margin_x"], top, K.SLIDE_W - 2 * m["margin_x"], m["content_bottom"] - top)

    def reserve_bottom(self, slide, area, sd):
        """callout（まとめの一文）と note（注記）の場所を下から確保して描く。"""
        gap = 0.16
        note = self.note_text(sd["note"]).strip() if sd.get("note") else ""
        if note:   # 空の文字だけのリストは注記なし（「※ 」だけを描かない）
            K.max_chars_warn(note, 60, "注記")
            h = 0.34
            self.note(slide, Area(area.x, area.bottom - h, area.w, h), note)
            area = Area(area.x, area.y, area.w, area.h - h - 0.06)
        if sd.get("callout"):
            K.max_chars_warn(sd["callout"], 40, "まとめの一文（callout）")
            h = self.m.get("callout_h", 0.5)
            self.callout(slide, Area(area.x, area.bottom - h, area.w, h), sd["callout"])
            area = Area(area.x, area.y, area.w, area.h - h - gap)
        return area

    @staticmethod
    def short_text(v, label):
        """1 行の短い文字（表紙の日付・作成者、章扉の英字、カードの label・heading）にそろえる（K.as_text）。
        リストは「・」でつなぐ（体制のチームの名前と同じ）。辞書と true / false は書き方の誤りなので、警告して表示しない
        （文字にすると Python の書き方のまま表示される）。同じ枚の同じ警告は 1 つだけ出す（カードの見出しは、
        大きさを決めるときと描くときに何度も読む）。"""
        if isinstance(v, (list, tuple)):
            return "・".join(t for t in (BaseStyle.short_text(x, label) for x in v) if t)
        if isinstance(v, (dict, bool)):
            msg = f"{label}の書き方が違います。文字で書いてください（いまの書き方では表示しません）"
            if K.WARN.where + msg not in K.WARN.items:
                K.WARN.add(msg)
            return ""
        return K.as_text(v)

    @staticmethod
    def note_text(v):
        """注記の文字にそろえる（リストで書かれた注記は「／」でつないで 1 行に、数などは文字列にする）。"""
        if isinstance(v, (list, tuple)):
            return "　／　".join(t for t in (K.as_text(x).strip() for x in v) if t)
        return K.as_text(v)

    def note(self, slide, a, text):
        self.text(slide, a.x, a.y, a.w, a.h, "※ " + self.note_text(text), 9, self.c["text_muted"],
                  anchor="m", fit_min=8, label="注記")

    # ------------------------------------------------------------ 共通の部品（各デザインで上書き）
    #
    # 型（renderers*.py）はここにある部品だけを使って描く。見た目はデザインごとに違う。
    #   plain_card(slide, a, idx=None, highlight=False)  … 中身を入れる箱（カード）
    #   panel(slide, a)                                  … 淡い色の面（補足・まとめ）
    #   pill(slide, x, y, w, h, text, tone, size)        … ラベル（tone: primary / soft / accent0〜3）
    #   badge(slide, x, y, d, text)                      … 番号の丸
    #   sub_heading(slide, x, y, w, text, size)          … ブロックの小見出し（高さを返す）
    #   arrow(slide, x, y, w, h, direction)              … 矢印（right / down）
    #   level_style(level)                               … 高・中・低 の色 → (塗り, 文字色)
    #   status_style(status)                             … 完了・進行中・遅延・未着手 の色 → (塗り, 文字色)
    #   series_colors()                                  … グラフの系列の色

    def plain_card(self, slide, a, idx=None, highlight=False):
        c = self.c
        return K.add_box(slide.shapes, a.x, a.y, a.w, a.h,
                         fill=c["bg_alt"] if highlight else c["card_bg"],
                         line=c["card_border"], line_w=1.0, geom="round", radius=0.08)

    def panel(self, slide, a):
        return K.add_box(slide.shapes, a.x, a.y, a.w, a.h, fill=self.c["bg_alt"], geom="round",
                         radius=0.08)

    def pill(self, slide, x, y, w, h, text, tone="primary", size=11, align="c"):
        c = self.c
        if tone == "soft":
            fill, line, color = c["bg_alt"], c.get("line_soft") or c["card_border"], c["heading"]
        elif tone.startswith("accent"):
            accents = c["series"]
            fill, line, color = accents[int(tone[6:] or 0) % len(accents)], None, "FFFFFF"
        else:
            fill, line, color = c["primary"], None, c["on_primary"]
        b = K.add_box(slide.shapes, x, y, w, h, fill=fill, line=line, line_w=0.75, geom="pill")
        self.text(slide, 0, 0, 0, 0, text, size, color, bold=True, align=align, anchor="m",
                  shape=b, margin=0.06, fit_min=max(7.5, size - 3), label="ラベル")
        return b

    def sub_heading(self, slide, x, y, w, text, size=14):
        h = max(0.34, size * K.LINE_HEIGHT / 72 + 0.04)
        self.text(slide, x, y, w, h, text, size, self.c["heading"], bold=True, anchor="m",
                  fit_min=max(10, size - 3), label="小見出し")
        return h

    def arrow(self, slide, x, y, w, h, direction="right", color=None):
        """枠 (x, y, w, h) の中に、塗りつぶしの三角の矢印を置く（right＝右向き、down＝下向き）。"""
        fill = color or self.c["primary"]
        if direction == "right":
            # 二等辺三角形（頂点が上）を 90 度回して右に向ける。高さ（底辺）は幅の 1/0.78 まで
            th = min(h, w / 0.78)
            cx, cy = x + w / 2, y + h / 2
            return K.add_box(slide.shapes, cx - th / 2, cy - w / 2, th, w, fill=fill,
                             geom="triangle", rotation=90)
        return K.add_box(slide.shapes, x, y, w, h, fill=fill, geom="triangle", rotation=180)

    def level_style(self, level):
        lv = str(level).strip()
        levels = self.c["levels"]
        if lv in ("高", "大", "high", "最優先", "致命", "最大"):
            return tuple(levels["high"])
        if lv in ("中", "mid", "medium"):
            return tuple(levels["mid"])
        return tuple(levels["low"])

    def status_style(self, status):
        c = self.c
        st = str(status)
        table = {
            "done": ("完了", "済", "done", "ok", "達成"),
            "doing": ("進行中", "対応中", "doing", "on track", "順調"),
            "late": ("遅延", "遅れ", "要対応", "late", "ng", "未達", "注意"),
            "todo": ("未着手", "予定", "todo", "保留"),
        }
        for key, words in table.items():
            if st in words:
                return tuple(c["status"][key])
        return tuple(c["status"]["todo"])

    def series_colors(self):
        return list(self.c["series"])

    # ------------------------------------------------------------ 型から呼ばれる部品（既定）

    def kpi_value(self, slide, a, value, unit, size):
        self.number_runs(slide, a, value, unit, size, self.c["number"])

    def kpi_note(self, slide, a, text, label="数字の補足"):
        """数字の下の補足。label は警告に出る名前（費用の合計なら「合計の補足」）。"""
        self.text(slide, a.x + 0.2, a.y, a.w - 0.4, a.h, text, 12, self.c["text_muted"],
                  align="c", anchor="m", fit_min=9, label=label)

    def row_rule(self, slide, x1, x2, y):
        K.add_line(slide.shapes, x1, y, x2, y, self.c["rule"], 0.75)

    # ------------------------------------------------------------ 数字の強調

    def number_runs(self, slide, a, value, unit, size, color, align="c", unit_ratio=0.42,
                    anchor="m"):
        """大きな数字＋小さな単位（例: 1,824.2 億円）。枠に収まるよう縮める。"""
        value = str(value)
        unit = str(unit or "")
        # 数字と単位を合わせた幅で大きさを決める
        while size > 14:
            w = (K.text_em(value, True) * size + K.text_em(unit, True) * size * unit_ratio) / 72.0
            if w <= a.w - 0.1 and size * K.LINE_HEIGHT / 72.0 <= a.h + 0.05:
                break
            size -= 1
        box = slide.shapes.add_textbox(Inches(a.x), Inches(a.y), Inches(a.w), Inches(a.h))
        tf = box.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = K.ANCHOR[anchor]
        p = tf.paragraphs[0]
        K.set_paragraph(p, align, 1.0)
        r = p.add_run()
        r.text = value
        K.style_run(r, size=size, bold=True, color=color, font=self.font("ja"),
                    latin=self.font("number_latin"))
        if unit:
            r2 = p.add_run()
            r2.text = unit
            K.style_run(r2, size=max(10, round(size * unit_ratio)), bold=True, color=color,
                        font=self.font("ja"), latin=self.font("number_latin"))
        return box


# ====================================================================== techvan

class TechvanStyle(BaseStyle):
    """テクバン: 紺と白。英字アイブロウ → 見出し → リード文 → 本体。

    寸法は社内の分析資料（16:9）の実測値に合わせている。
    """

    def shadow(self, shp):
        K.set_soft_shadow(shp, alpha=35, blur=6 / 72, dist=2 / 72, color=self.c["shadow"])
        return shp

    def _marker_colors(self):
        c = self.c
        return c["bg_alt"], c["line_soft"], c["heading"]

    def row_rule(self, slide, x1, x2, y):
        # 淡い青の面の上でも見える線の色
        K.add_line(slide.shapes, x1, y, x2, y, self.c["line_soft"], 0.75)

    def white_card(self, slide, x, y, w, h, fill=None, line=None):
        shp = K.add_box(slide.shapes, x, y, w, h, fill=fill or self.c["card_bg"],
                        line=line or self.c["card_border"], line_w=1.0, geom="round", radius=0.06)
        self.shadow(shp)
        return shp

    # ------------------------------------------------------------ 機密のマーク

    CONFIDENTIAL_LEVELS = {
        "internal": "internal", "社外秘": "internal", "confidential": "internal",
        "strict": "strict", "厳秘": "strict", "secret": "strict",
        "none": None, "なし": None, "": None,
    }

    def confidential_level(self, sd, default_key=True):
        """そのページの機密の区分（internal / strict / None）。ページの指定 → 資料全体の指定の順。"""
        raw = sd.get("confidential")
        if raw is None and default_key:
            raw = self.deck.get("confidential")
        if raw is None or raw is False:
            return None
        if raw is True:
            return "internal"
        key = str(raw).strip().lower() if str(raw).isascii() else str(raw).strip()
        if key not in self.CONFIDENTIAL_LEVELS:
            K.WARN.add(f"confidential は internal（社外秘）/ strict（厳秘）/ none のどれかにしてください（{raw}）")
            return None
        return self.CONFIDENTIAL_LEVELS[key]

    def confidential_mark(self, slide, level, x, y, w=1.95, h=0.38):
        """CONFIDENTIAL のマーク。internal = 赤枠の白地、strict = 赤地に白文字。"""
        red = self.c["confidential"]
        if level == "strict":
            box = K.add_box(slide.shapes, x, y, w, h, fill=red, name="CONFIDENTIAL")
            color = "FFFFFF"
        else:
            box = K.add_box(slide.shapes, x, y, w, h, fill="FFFFFF", line=red, line_w=2.0,
                            name="CONFIDENTIAL")
            color = red
        self.text(slide, 0, 0, 0, 0, "CONFIDENTIAL", 15, color, bold=True, align="c", anchor="m",
                  shape=box, margin=0.02, font="Arial", latin="Arial", spacing=0.5, tidy=False)
        return box

    # ------------------------------------------------------------ 表紙・章扉・最終ページ

    COVER_MARK_XY = (0.9, 0.75)   # 表紙のマークの位置（カードの左上）

    def cover(self, sd):
        s = self.new_slide("cover")
        c = self.c
        cx, w = 0.9, 9.8
        y = 2.15
        if sd.get("badge"):
            badge = K.plain(sd["badge"])
            K.max_chars_warn(badge, 6, "表紙のラベル（badge）")
            # 短い語は字間を広げて見せる（空白を挟むと読み上げで 1 文字ずつ読まれるので、字間 spc で広げる）
            sp = 9 if len(badge) <= 4 else 4
            # 幅は文字に合わせて広げるが、文字の列の幅（w）までにする（長いと表紙のカードやスライドからはみ出すため）。
            # 入らなければ 12pt まで縮め、それでも入らなければ「枠に収まりません」と出る
            bw = min(w, max(2.1, K.text_em(badge, True, sp / 15) * 15 / 72 + 0.7))
            b = K.add_box(s.shapes, cx + (w - bw) / 2, y, bw, 0.5, fill=c["primary"], geom="pill")
            self.text(s, 0, 0, 0, 0, badge, 15, c["on_primary"], bold=True, align="c",
                      anchor="m", shape=b, spacing=sp, margin=0.04, fit_min=12, label="表紙のラベル")
        y = 2.85
        title = sd.get("title", self.deck.get("title", ""))
        K.max_chars_warn(title, 26, "表紙のタイトル")
        ph = s.shapes.title
        lines = 2 if K.heading_line_count(title, w - 0.2, 34, True) > 1 else 1
        # 枠の高さは、34pt の行の高さ × 行数と上下の余白（0.1）に少し足した高さ（1 行は 0.8）。
        # 2 行の枠が低いと、34pt の 2 行が入らず、どの長さでも 0.5pt 小さく縮んでしまう
        th = max(0.8, 0.12 + lines * 34 * K.LINE_HEIGHT / 72)
        K.place(ph, cx, y, w, th)
        K.fill_placeholder(ph, title, 34, c["primary"], bold=True, align="c", anchor="m",
                           font=self.font("ja"), latin=self.font("latin"), fit_min=24,
                           emph_color=c["emph"], label="表紙のタイトル", bands=True)
        y += th + 0.1
        if sd.get("subtitle"):
            # 副題は本文と同じ 18pt（長ければ 2 行。2 行に入らなければ警告する）
            K.max_chars_warn(sd["subtitle"], 65, "表紙のサブタイトル")
            sub = "― " + K.as_text(sd["subtitle"]) + " ―"
            n = min(2, K.heading_line_count(sub, w, 18))
            self.warn_lines(sub, w, 18, 2, "サブタイトル")
            sh = n * 18 * K.LINE_HEIGHT / 72 + 0.06
            self.text(s, cx, y, w, sh, sub, 18, c["text"],
                      align="c", anchor="m", fit_min=18, label="サブタイトル", bands=True)
            y += sh + 0.25
        K.add_line(s.shapes, cx + w / 2 - 1.65, y, cx + w / 2 + 1.65, y, c["line_soft"], 1.0)
        y += 0.2
        if sd.get("client"):
            # 顧客名は 14pt の 1 行（長ければ 12pt まで縮める。行の幅いっぱいにはしない）
            client = K.as_text(sd["client"])
            K.max_chars_warn(client, 45, "表紙の顧客名（client）")
            size = self.line_fit_size(client, w, 14, 12, "表紙の顧客名")
            self.text(s, cx, y, w, 0.4, client, size, c["text"], align="c", anchor="m",
                      fit_min=size, label="表紙の顧客名")
            y += 0.65
        meta = [self.short_text(sd.get(k, self.deck.get(k, "")), f"表紙の{name}（{k}）")
                for k, name in (("date", "日付"), ("author", "作成者"))]
        meta_txt = "\n".join(t for t in meta if t)
        if meta_txt:
            self.text(s, cx, y, w, 0.75, meta_txt, 12.5, c["heading"], align="c", anchor="t",
                      line_spacing=1.4)
        # 表紙は、ページか資料全体に機密の指定があるときだけマークを付ける
        level = self.confidential_level(sd)
        if level:
            self.confidential_mark(s, level, *self.COVER_MARK_XY)
        self.cleanup(s)
        return s

    def section(self, sd):
        dark = sd.get("variant") == "dark"
        s = self.new_slide("section_dark" if dark else "section")
        c = self.c
        en = self.short_text(sd.get("en", ""), "章の英字（en）")
        self.current_section = {"title": sd.get("title", ""), "en": en, "ja": sd.get("title", "")}
        title = sd.get("title", "")
        if sd.get("number"):
            title = f"{sd['number']}　{title}"
        ill = None if dark else sd.get("illustration")
        # 目安（slide-types.md の section）: 見出しは番号と空白も数えて 14 文字（挿絵あり 9・紺 20 文字）、
        # 副題は 30 文字（挿絵あり 20・紺 35 文字）
        K.max_chars_warn(title, 20 if dark else (9 if ill else 14), "章のタイトル")
        sub = K.as_text(sd.get("subtitle", ""))
        if sub:
            K.max_chars_warn(sub, 35 if dark else (20 if ill else 30), "章のサブタイトル")
        # 見出しと副題は 1 行。大きさは line_fit_size で選ぶ（1 行に余裕を残して入る一番大きい大きさ）
        ph = s.shapes.title
        if dark:
            # 枠は、上下の中央はレイアウトのまま、32pt の 1 行が入る高さにする
            # （レイアウトの枠の高さ 0.71 では 32pt の 1 行が入らず、どの長さでも 31.5pt に縮むため）
            th = 0.12 + 32 * K.LINE_HEIGHT / 72
            K.place(ph, y=(ph.top + ph.height / 2) / 914400 - th / 2, h=th)
            size = self.line_fit_size(title, ph.width / 914400 - 0.2, 32, 20, "章のタイトル", True)
            K.fill_placeholder(ph, title, size, "FFFFFF", bold=True, anchor="m", font=self.font("ja"),
                               fit_min=size, label="章のタイトル")
            if sub:
                size = self.line_fit_size(sub, 8.6, 16, 12, "章のサブタイトル")
                self.text(s, 1.57, 3.85, 8.6, 0.45, sub, size, "FFFFFF", fit_min=size,
                          label="章のサブタイトル")
        else:
            cx, w = 1.2, 7.5
            if ill:
                # 挿絵があるときは、文字を左に寄せ、右（斜めの飾りの手前）に挿絵を置く
                cx, w = 0.8, 5.0
                alt = sd.get("illustration_alt") or "イラスト"
                if not sd.get("illustration_alt"):
                    K.WARN.add("挿絵（illustration）には、何の絵かを書いた illustration_alt を付けてください")
                if K.add_illustration(s.shapes, ill, 5.9, 2.2, 2.7, 3.0, alt) is None:
                    K.WARN.add(f"イラスト「{ill}」はありません。references/slide-types.md の「イラスト」の一覧の名前にしてください")
            K.place(ph, cx, 2.9, w, 0.9)
            size = self.line_fit_size(title, w - 0.2, 40, 24, "章のタイトル", True)
            K.fill_placeholder(ph, title, size, c["primary"], bold=True, align="c", anchor="m",
                               font=self.font("ja"), fit_min=size, label="章のタイトル")
            if sub:
                size = self.line_fit_size(sub, w, 16, 12, "章のサブタイトル")
                self.text(s, cx, 3.85, w, 0.45, sub, size, c["text"], align="c",
                          anchor="m", fit_min=size, label="章のサブタイトル")
            if en:
                en_txt = "-  " + en + "  -"
                # 英字は英語の短い語（slide-types.md）。枠は 1 行の高さなので、2 行になる長さは警告する
                # （名前（label）を付けない枠なので、add_text の「はみ出す可能性」の判定が働かない。同じ判定をここでする）
                if K.text_height(en_txt, w, 13, spacing_em=6 / 13) > 0.4 + 0.02:
                    K.WARN.add("章の英字（en）が長く、1 行に入りません。英語の短い語にしてください")
                self.text(s, cx, 4.4, w, 0.4, en_txt, 13,
                          c["text_muted"], align="c", anchor="m", latin=self.font("eyebrow_latin"),
                          spacing=6)
        self.cleanup(s)
        return s

    def closing(self, sd):
        """テンプレートの最終ページ（Thank you と会社情報）をそのまま使う。
        message・contact は使わない（写真と文字に重なるため）。"""
        s = self.new_slide("closing")
        if sd.get("message") or sd.get("contact"):
            K.WARN.add("techvan の最終ページはテンプレートのまま（Thank you と会社情報）なので、"
                       "message・contact は表示されません")
        self.cleanup(s)
        # レイアウトの「Thank you」は読み上げられないので、題名をスライドの外（上）に置いて読ませる
        # （PowerPoint の「スライドのタイトルを非表示にする」と同じ方法。見た目は変わらない）
        K.add_hidden_title(s, "Thank you")
        return s

    # ------------------------------------------------------------ 本文ページ

    def body(self, sd):
        """テンプレートの「ユーザー設定レイアウト」（左上の旗の飾り付き）で本文ページを作る。
        英字ラベル（旗の上端 y0.30）→ 見出し（y0.52。ラベルが無ければレイアウトの位置 y0.29）→ リード文 →
        本体（y1.42〜。リード文や 2 行の見出しがあれば、その下）。読み上げは見出しが先（order_for_reading）。"""
        s = self.new_slide("body")
        c = self.c
        m = self.m
        x = m["margin_x"]
        en = K.as_text(sd.get("eyebrow") or self.current_section.get("en", ""))
        ja = sd.get("eyebrow_ja") or sd.get("label") or self.current_section.get("ja", "")
        parts = []
        if en:
            parts.append(en.upper())
        if ja:
            parts.append("-  " + K.plain(ja) + "  -")
        level = self.confidential_level(sd)
        mark_w = 1.95
        mark_x = K.SLIDE_W - x - mark_w
        title = sd.get("title", "")
        K.max_chars_warn(title, 36, "見出し")
        ph = s.shapes.title
        tx, ty = ph.left / 914400, ph.top / 914400
        tw, th = ph.width / 914400, ph.height / 914400
        lins = K._inset(ph, "lIns", 91440)
        lx = tx + lins
        right = (mark_x - 0.15) if level else K.SLIDE_W - x
        if level:
            # CONFIDENTIAL のマークは右上（見出しより上に収める）
            self.confidential_mark(s, level, mark_x, 0.12, mark_w)
        size = m["title_size"]
        anchor = "m"
        if parts:
            # 英字ラベルは旗の上端の高さに置き、見出しはその下に下げる
            self.text(s, lx, 0.30, right - lx, 0.24, "  ".join(parts), 10.5, c["primary"],
                      bold=True, latin=self.font("eyebrow_latin"), spacing=3, anchor="m", tidy=False)
            ty = 0.52
            anchor = "t"
        elif level:
            # ラベルが無いと見出しはマークと同じ高さに来るので、見出しの幅をマークの手前までにする
            # （スライド上の枠だけを狭める。レイアウトは変えない）
            tw = right - tx
        # 見出しの枠は 1 行か 2 行かで高さを変える（ラベルが無いページも 2 行に伸ばす）
        lines = 2 if K.heading_line_count(title, tw - 2 * lins, size, True) > 1 else 1
        th = 0.1 + lines * size * K.LINE_HEIGHT / 72
        K.place(ph, tx, ty, tw, th)
        K.fill_placeholder(ph, title, size, c["heading"], bold=True,
                           anchor=anchor, font=self.font("ja"), latin=self.font("latin"),
                           emph_color=c["emph"], fit_min=16, label="見出し", w=tw, h=th, bands=True)
        y = ty + th + 0.02
        top = max(1.42, y + 0.12)
        if sd.get("lead"):
            # リード文は本文と同じ 18pt（1 行に約 45 文字。長ければ 2 行にして、本体を下げる）。
            # 枠は 2 行まで。2 行に入らなければ「枠に収まりません」と出す（3 行目が本体に重なるため。縮めない）
            K.max_chars_warn(sd["lead"], 60, "リード文")
            lw = K.SLIDE_W - x - lx
            lead_pt = 18
            n = min(2, K.heading_line_count(sd["lead"], lw, lead_pt))
            self.warn_lines(sd["lead"], lw, lead_pt, 2, "リード文")
            lh = n * lead_pt * K.LINE_HEIGHT / 72 + 0.04
            self.text(s, lx, y, lw, lh, sd["lead"], lead_pt, c["text"], anchor="t",
                      fit_min=lead_pt, label="リード文", bands=True)
            top = max(1.42, y + lh + 0.12)
        area = self.content_area(top)
        area = self.reserve_bottom(s, area, sd)
        self.cleanup(s)
        return s, area

    def callout(self, slide, a, text):
        box = K.add_box(slide.shapes, a.x, a.y, a.w, a.h, fill=self.c["primary"],
                        line=self.c["primary"], line_w=1.0, geom="round", radius=0.06,
                        name="まとめの一文")
        self.text(slide, 0, 0, 0, 0, text, 13, "FFFFFF", bold=True, align="c", anchor="m",
                  shape=box, margin=0.1, fit_min=10.5, label="まとめの一文",
                  emph_color="FFFFFF")

    def note(self, slide, a, text):
        """注記は飾りのない小さな文字（淡い箱はまとめの一文用にとっておく）。"""
        self.text(slide, a.x, a.y, a.w, a.h, "※ " + self.note_text(text), self.size("note", 9.5),
                  self.c["text_muted"], anchor="m", fit_min=8, label="注記")

    # ------------------------------------------------------------ 部品

    def badge(self, slide, x, y, d, text):
        """淡い青の丸に紺の数字（アイコンの丸と同じ形）。"""
        b = K.add_box(slide.shapes, x, y, d, d, fill=self.c["bg_alt"], line=self.c["line_soft"],
                      line_w=0.75, geom="oval")
        self.text(slide, 0, 0, 0, 0, str(text), max(9, d * 30), self.c["heading"], bold=True,
                  align="c", anchor="m", shape=b, margin=0, latin=self.font("number_latin"))
        return b

    def bullet_marker(self, slide, x, y, size, idx, item):
        return self.badge(slide, x, y, size, item.get("mark", idx + 1))

    # カードの左右の内側の余白。カードの高さの見積もり（renderers.card_needed_height）も同じ値を使う
    CARD_PAD = 0.24

    def _card_title_w(self, w, large=False):
        """カードの見出しの文字の幅（番号の丸の右から、カードの右の余白まで。card と同じ寸法）。"""
        return w - self.CARD_PAD - self.MARKER["xl" if large else "m"][0] - 0.14 - 0.18

    def _card_title_lines(self, size, large=False):
        """カードの見出しを折り返してよい行数。普通の丸は 2 行まで（帯を 2 行ぶんに広げる）。
        大きいアイコンは、帯（丸の高さ）に入る行数まで（2〜3 行。帯は広げない）。"""
        if not large:
            return 2
        return max(2, int(self.MARKER["xl"][0] / (size * K.LINE_HEIGHT * 0.95 / 72)))

    def card_title_size(self, items, w, large=False):
        """横に並ぶカード（幅 w）の見出しの大きさ。行の中で同じ大きさにそろえる（1 枚ずつ縮めると、見出しの長さで
        大きさがばらつく）。どの見出しも 1 行に入る大きさが本文の大きさ（18pt）以上ならその大きさで 1 行に、
        そうでなければ 2 行までに入る一番大きい大きさにする（帯を 2 行ぶんに広げる）。
        大きいアイコンは、帯に入る行数（_card_title_lines）までに入る一番大きい大きさにする。
        行数は見出しと同じ数え方（_card_title_count。行の幅の K.HEAD_FILL 倍）で数え、行の幅いっぱいの大きさは選ばない
        （ちょうど入る大きさにすると、游ゴシックの無い環境（LibreOffice の画像）では、かなが少し広く描かれて
        最後の文字が次の行に落ち、帯の外（本文の上）に出る）。
        下限より小さくはしない（入らなければ描くときに警告が出る）。"""
        base = self.size("card_title", 14)
        tw = self._card_title_w(w, large)
        titles = [self.card_title(it) for it in items]

        def largest(lines, low):
            size = base
            while size > low and any(self._card_title_count(t, tw, size) > lines(size) for t in titles):
                size -= 0.5
            return size

        low = K.floor_pt("カードの見出し")
        if large:
            return max(largest(lambda v: self._card_title_lines(v, True), low), low)
        one = largest(lambda v: 1, K.BODY_PT)
        if all(self._card_title_count(t, tw, one) <= 1 for t in titles):
            return one
        return max(largest(lambda v: 2, low), low)

    @staticmethod
    def _card_title_count(title, w, size):
        """カードの見出しの行数の見積もり。見出しと同じ数え方（K.heading_line_count。行の幅の K.HEAD_FILL 倍）と、
        小さい「っ」「ゃ」などを行頭に置かずに前の文字と一緒に次の行へ送る数え方（LibreOffice の禁則。
        K.SMALL_KANA）の多い方。帯は見出しの行数ちょうどの高さなので、1 文字でも次の行に送られると帯の外に出る。
        どちらも描くときの判定（count_lines）以上の行数になるので、ここで入ると数えた見出しは、描くときにも入ると判定される。"""
        return max(K.heading_line_count(title, w, size, True),
                   K.count_lines(K.plain(title), w, size, True, no_head=K.NO_LINE_HEAD | K.SMALL_KANA))

    def card_header_h(self, item, w, large=False, size=None):
        """カードの上端から本文までの高さの見積もり。見出しが 2 行になるときは、その分だけ高くする。
        size は見出しの大きさ（省略するとこのカードだけで決める。横に並ぶカードは card_title_size でそろえた大きさ）。"""
        d = self.MARKER["xl" if large else "m"][0]
        if size is None:
            size = self.card_title_size([item], w, large)
        lines = min(self._card_title_lines(size, large),
                    self._card_title_count(self.card_title(item), self._card_title_w(w, large), size))
        # 帯（丸の高さ）に入るなら広げない。入らない分だけ広げる
        # （0.02 は計算の誤差の余裕。帯がちょうど文字の高さだと、描くときの判定で入らないことがある）
        need = lines * size * K.LINE_HEIGHT * 0.95 / 72
        extra = need + 0.02 - d if need > d else 0.0
        return (0.34 + d if large else 0.8) + extra

    @staticmethod
    def card_title(item):
        """カードの見出しの帯に書く文字。label は見出しの前に全角の空白で続けて同じ帯に書く
        （型の文字数の目安も、この長さで数える）。番号の丸と同じ番号を見出しで繰り返さない
        （「理由1」などの数字で終わるラベルは省く）。"""
        label = BaseStyle.short_text(item.get("label", ""), "カードのラベル（label）")
        heading = BaseStyle.short_text(item.get("heading", ""), "カードの見出し（heading）")
        if label and not label[-1].isdigit():
            return f"{label}　{heading}"
        return heading

    def card(self, slide, a, item, idx, highlight=False, large=False, title_size=None,
             header_h=None):
        """カード 1 枚。large=True はアイコンを大きく置く（icon_size: "large"）。

        横に並ぶカードは、見出しの大きさ（title_size。card_title_size でそろえる）と、上端から本文までの高さ
        （header_h。省略すると card_header_h）を同じ値にして呼ぶ。見出しは 2 行まで帯を広げて入れる
        （大きいアイコンは帯を広げず、帯に入る行数まで）。"""
        c = self.c
        self.plain_card(slide, a, highlight=highlight)
        pad = self.CARD_PAD
        key = "xl" if large else "m"
        d = self.MARKER[key][0]
        size = title_size or self.card_title_size([item], a.w, large)
        if header_h is None:
            header_h = self.card_header_h(item, a.w, large)
        # 見出しの帯の高さ（番号の丸の高さ＋見出しが 2 行になる分）。丸は帯の上下中央に置く
        band = d + max(0.0, header_h - (0.34 + d if large else 0.8))
        y = a.y + 0.2
        self.marker(slide, a.x + pad, y + (band - d) / 2, item.get("mark", idx + 1), key,
                    icon=item.get("icon"))
        hx = a.x + pad + d + 0.14
        hw = a.right - hx - 0.18
        self.text(slide, hx, y, hw, band, self.card_title(item), size,
                  c["heading"], bold=True, anchor="m", fit_min=size, label="カードの見出し",
                  line_spacing=0.95)
        y = a.y + (0.2 + d + 0.18 if large else 0.84) + (band - d)
        return Area(a.x + pad, y, a.w - 2 * pad, a.bottom - y - 0.18)

    def plain_card(self, slide, a, idx=None, highlight=False):
        c = self.c
        if highlight:
            return self.white_card(slide, a.x, a.y, a.w, a.h, fill=c["tint"], line=c["line_soft"])
        return self.white_card(slide, a.x, a.y, a.w, a.h)

    def panel(self, slide, a):
        return K.add_box(slide.shapes, a.x, a.y, a.w, a.h, fill=self.c["bg_alt"],
                         line=self.c["card_border"], line_w=1.0, geom="round", radius=0.06)

    def sub_heading(self, slide, x, y, w, text, size=13):
        h = max(0.32, size * K.LINE_HEIGHT / 72)
        self.text(slide, x, y, w, h, text, size, self.c["heading"], bold=True, anchor="m",
                  fit_min=max(10, size - 3), label="小見出し")
        return h

    # 数字のタイルの項目名の帯（kpi_tile）の角の丸み（インチ）。帯の中の文字の枠はその分だけ左右に狭い
    # （K.round_inset）。帯に入るかを先に見積もる型（体制のチーム名）も、この値で幅を求める
    KPI_BAND_RADIUS = 0.06

    def kpi_tile(self, slide, a, item, idx, label="数字の項目名", band_h=0.44):
        """数字のタイル（上に項目名の帯）。label は帯の文字の名前（警告に出る。体制ならチーム名、費用なら合計の名前）。
        band_h は帯の高さ（項目名が 2 行になるときに広げる）。"""
        c = self.c
        self.white_card(slide, a.x, a.y, a.w, a.h)
        hh = band_h
        band = K.add_box(slide.shapes, a.x, a.y, a.w, hh, fill=c["primary"], geom="round_top",
                         radius=self.KPI_BAND_RADIUS)
        self.text(slide, 0, 0, 0, 0, item.get("label", ""), 12, "FFFFFF", bold=True, align="c",
                  anchor="m", shape=band, fit_min=9, label=label)
        return Area(a.x, a.y + hh, a.w, a.h - hh)

    def kpi_value(self, slide, a, value, unit, size):
        self.number_runs(slide, a, value, unit, size, self.c["number"], unit_ratio=0.36)

    def table_colors(self):
        c = self.c
        return {"head_bg": c["primary"], "head_text": "FFFFFF", "row_bg": c["bg_alt"],
                "row_alt": "FFFFFF", "line": c["card_border"], "text": c["text"],
                "first_col": c["heading"]}
