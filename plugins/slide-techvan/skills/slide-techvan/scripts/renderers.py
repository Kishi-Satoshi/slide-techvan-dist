"""スライドの型ごとの組み立て。

各関数は (style, sd) を受け取る。sd は deck.json の slides の1要素。
見た目の違いは style（styles_impl.py）に任せ、ここでは配置だけを決める。
"""
import re
from pathlib import Path

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import slidekit as K
from styles_impl import Area

REGISTRY = {}


def register(name):
    def deco(fn):
        REGISTRY[name] = fn
        return fn
    return deco


def as_items(items):
    """文字列だけの項目も {text: ...} にそろえる。
    リストの代わりに文字列1つ・オブジェクト1つが来ても、1項目として扱う。"""
    if items is None:
        return []
    if isinstance(items, (str, dict, int, float)):
        items = [items]
    out = []
    for it in items:
        if it is None:
            continue
        if isinstance(it, dict):
            out.append(dict(it))
        else:
            out.append({"text": K.as_text(it)})
    return out


def as_texts(v):
    """文字列のリストにそろえる（リストの代わりに文字列 1 つが来ても、1 文字ずつに分けず 1 項目として扱う。
    types_plan.py の _texts と同じそろえ方）。"""
    if not v:
        return []
    return [K.as_text(it.get("text", "")) for it in as_items(v)]


def check_count(items, lo, hi, what):
    n = len(items)
    if n < lo or n > hi:
        K.WARN.add(f"{what}は {lo}〜{hi} 個にしてください（いまは {n} 個）")


# ====================================================================== 構造

@register("cover")
def cover(style, sd):
    style.cover(sd)


@register("section")
def section(style, sd):
    style.section(sd)


@register("closing")
def closing(style, sd):
    style.closing(sd)


# ====================================================================== 箇条書き

# 要点の補足（detail）の目安の文字数。項目の数（1〜6 個）ごと。"m" は番号の丸、"xl" は大きいアイコン（4 個まで）
BULLET_DETAIL_CHARS = {"m": (120, 120, 120, 80, 40, 40), "xl": (75, 75, 75, 35)}


@register("bullets")
def bullets(style, sd):
    """要点＋根拠。items: [{text, detail}] または文字列のリスト（1〜6個）。"""
    s, a = style.body(sd)
    c = style.c
    items = as_items(sd.get("items"))
    check_count(items, 1, 6, "箇条書きの項目")
    if not items:
        return
    n = len(items)
    has_detail = any(it.get("detail") for it in items)
    mk = "xl" if icon_large(sd, items) else "m"
    # 補足の目安（文字数）は、lead・callout・note を付けないときに入る数の 9 割（slide-types.md の bullets）。
    # 付けるときに入らなければ「箇条書きが枠に収まりません」が出る
    det_limits = BULLET_DETAIL_CHARS[mk]
    det_limit = det_limits[min(n, len(det_limits)) - 1]
    d = style.MARKER[mk][0]
    tx = a.x + d + 0.25
    tw = a.w - d - 0.25
    head_size = style.size("list_head", 17) if has_detail else style.size("list_head", 17) + 1
    det_size = style.size("list_detail", 13)
    # 各項目の高さを見積もり、項目の間隔（ピッチ）をそろえる
    blocks = []
    for it in items:
        # 大きいアイコンは要点の幅が狭く、20pt の 1 行は 40 文字ちょうどで余裕が無い（LibreOffice では 2 行に折れる）
        K.max_chars_warn(it.get("text", ""), 35 if mk == "xl" else 40, "箇条書きの要点")
        hh = max(0.42 if mk == "m" else d,
                 K.text_height(K.plain(it.get("text", "")), tw, head_size, True) + 0.06)
        dh = 0.0
        if it.get("detail"):
            K.max_chars_warn(it["detail"], det_limit, "要点の補足")
            dh = K.text_height(K.plain(it["detail"]), tw, det_size, line_spacing=1.05) + 0.06
        blocks.append((hh, dh))
    need = max(h + dd for h, dd in blocks)
    pitch = min(a.h / n, need + (0.62 if has_detail else 0.5))
    pitch = max(pitch, min(a.h / n, need + 0.2))
    if need > a.h / n + 0.01:
        # 項目は等間隔に置くので、いちばん背の高い項目が 1 項目分の間隔に入らなければ収まらない。
        # 間隔は必要な高さより小さくしない（詰めると、補足と次の要点の文字が重なる）
        K.WARN.add("箇条書きが枠に収まりません。項目を減らすか、文を短くするか、callout・note・lead を外してください")
        pitch = need
    y = a.y
    for i, (it, (hh, dh)) in enumerate(zip(items, blocks)):
        style.marker(s, a.x, y + (hh - d) / 2, it.get("mark", i + 1), mk, icon=it.get("icon"))
        if has_detail:
            style.text(s, tx, y, tw, hh, it.get("text", ""), head_size, c["heading"], bold=True,
                       anchor="m", fit_min=12, label="要点")
            if it.get("detail"):
                style.text(s, tx, y + hh, tw, max(dh, pitch - hh - 0.2), it["detail"], det_size,
                           c["text"], anchor="t", fit_min=10, label="要点の補足", line_spacing=1.05)
        else:
            style.text(s, tx, y, tw, hh, it.get("text", ""), head_size, c["text"], anchor="m",
                       fit_min=12, label="要点")
        if i < n - 1:
            # 区切り線は、この項目の下端と次の項目の上端のちょうど中間に引く
            gap_mid = y + (hh + dh + pitch) / 2
            style.row_rule(s, a.x, a.right, gap_mid)
        y += pitch


# ====================================================================== 数字の強調

@register("kpi")
def kpi(style, sd):
    """数字の強調。items: [{label, value, unit, note}]（1〜4個）。points で下に補足を置ける。"""
    s, a = style.body(sd)
    c = style.c
    items = as_items(sd.get("items"))
    check_count(items, 1, 4, "数字の項目")
    if not items:
        return
    if any("text" in it and "value" not in it for it in items):
        # 文字列だけの項目は、数字も項目名も表示されない
        K.WARN.add("数字の項目（items）は {label, value, unit} で書いてください（文字列だけの項目は表示されません）")
    n = len(items)
    gap = style.gutter()
    points = as_texts(sd.get("points"))
    tile_h = min(a.h, 3.2) if not points else min(a.h * 0.62, 2.8)
    tile_w = (a.w - gap * (n - 1)) / n
    if n == 1:
        tile_w = min(a.w, 6.0)
    x0 = a.x + (a.w - (tile_w * n + gap * (n - 1))) / 2
    y0 = a.y
    # 補足の高さは、描く大きさ（kpi_note は 12pt。補足の下限）で入る行数から決める（3 行まで）。
    # 小さい文字を前提にした高さのままだと、タイルに空きがあってもはみ出す。数字の位置がそろうよう、どのタイルも同じ高さ
    note_pt = K.floor_pt("数字の補足")
    note_hs = [K.text_height(K.plain(it["note"]), tile_w - 0.4, note_pt) + 0.06
               for it in items if it.get("note")]
    note_box = max([0.5] + [min(h, 3 * note_pt * K.LINE_HEIGHT / 72 + 0.06) for h in note_hs])
    # 目安の文字数（slide-types.md の kpi）。項目名は 4 枚で 12pt の 1 行（17 文字）に入る数の 9 割。
    # 補足は 12pt で 3 行（1〜2 枚 99・3 枚 60・4 枚 42 文字）に入る数の 9 割（lead・callout・note には関係しない）
    note_limit = {1: 85, 2: 85, 3: 50}.get(n, 35)
    for i, it in enumerate(items):
        K.max_chars_warn(it.get("label", ""), 15, "数字の項目名")
        x = x0 + i * (tile_w + gap)
        inner = style.kpi_tile(s, Area(x, y0, tile_w, tile_h), it, i)
        note = it.get("note", "")
        note_h = note_box if note else 0
        num_h = inner.h - note_h - 0.2
        style.kpi_value(s, Area(inner.x + 0.15, inner.y + 0.05, inner.w - 0.3, num_h),
                        it.get("value", ""), it.get("unit", ""),
                        style.size("kpi_number", [80, 72, 62, 52])[min(n, 4) - 1])
        if note:
            K.max_chars_warn(note, note_limit, "数字の補足")
            style.kpi_note(s, Area(inner.x, inner.bottom - note_h - 0.12, inner.w, note_h), note)
    if points:
        # 補足の箇条書きは 18pt で 1 行に約 47 文字。3 個までは 2 行まで、4 個以上は 1 行ずつの目安
        for p in points:
            K.max_chars_warn(p, 80 if len(points) <= 3 else 40, "補足の箇条書き")
        py = y0 + tile_h + 0.3
        ph = a.bottom - py
        style.text(s, a.x + 0.1, py, a.w - 0.2, ph, [K.plain(p) if False else p for p in points],
                   14, c["text"], anchor="t", fit_min=10, label="補足の箇条書き", bullet="●",
                   bullet_color=c["primary"], para_space=4)


# ====================================================================== カード

def grid_rows(n):
    """n 枚のカードの段組み。5枚は上2・下3。"""
    if n <= 3:
        return [n]
    if n == 4:
        return [2, 2]
    if n == 5:
        return [2, 3]
    return [3, n - 3]


def card_grid(n, a, gap=0.28, needed=None, min_h=1.9):
    """n 枚のカードの配置を返す。needed（各カードに必要な高さ）を渡すと、
    中身が少ないときはカードを縮め、全体を上下中央に寄せる。"""
    rows = grid_rows(n)
    nrows = len(rows)
    full_h = (a.h - gap * (nrows - 1)) / nrows
    heights = []
    k = 0
    for cols in rows:
        if needed:
            need = max(needed[k:k + cols])
            heights.append(min(full_h, max(min_h, need)))
        else:
            heights.append(full_h)
        k += cols
    # カードは例外として、縮めたときは全体を上下中央に寄せる（下に大きな空きを残さない）。
    # 中身で領域が埋まるときは上詰めと同じ位置になる
    total = sum(heights) + gap * (nrows - 1)
    y = a.y + max(0.0, (a.h - total) / 2)
    boxes = []
    for cols, rh in zip(rows, heights):
        w = (a.w - gap * (cols - 1)) / cols
        for j in range(cols):
            boxes.append(Area(a.x + j * (w + gap), y, w, rh))
        y += rh + gap
    return boxes


def icon_large(sd, items):
    """icon_size: "large" なら、アイコンを大きく置く（項目は 4 個まで。アイコンのある項目が無いときや 5 個以上は、警告して普通の大きさ）。"""
    v = K.as_text(sd.get("icon_size", "")).strip().lower()
    if not v or v in ("normal", "m"):
        return False
    if v != "large":
        K.WARN.add(f"icon_size は large か normal にしてください（いまは {v}）")
        return False
    if not any(it.get("icon") for it in items):
        K.WARN.add("icon_size が large ですが、icon のある項目がありません")
        return False
    if len(items) > 4:
        K.WARN.add(f"アイコンを大きく置けるのは項目が 4 個までです（いまは {len(items)} 個）。普通の大きさにしました")
        return False
    return True


def card_points_size(size):
    """カードの箇条書きの大きさ（本文より 0.5pt 小さく。ただし箇条書きの下限より小さくしない）。"""
    return max(size - 0.5, K.floor_pt("カードの箇条書き"))


def card_needed_height(style, it, w, size=13, large=False, header_h=None):
    """カード1枚に必要な高さの見積もり。header_h は上端から本文までの高さ（省略すると style.card_header_h）。"""
    # 内側の幅は、実際のカード（style.card）と同じ余白から計算する（食い違うと、折り返しの境目で 1 行ずれる）
    inner_w = w - 2 * style.CARD_PAD
    h = style.card_header_h(it, w, large) if header_h is None else header_h
    body = K.plain(it.get("body", ""))
    points = it.get("points") or []
    if body:
        h += K.text_height(body, inner_w, size, line_spacing=1.08) + 0.1
    if points:
        # 箇条書きの段落の間（para_space=2pt）も数える（描くときの「収まりません」の判定と同じ）
        h += K.text_height("\n".join(K.plain(p) for p in points), inner_w - 0.22,
                           card_points_size(size)) + 2 * (len(points) - 1) / 72 + 0.1
    return h + 0.3


# カードの本文の目安の文字数（枚数ごと。ここに無い 5〜6 枚は 35 文字）。大きいアイコンは見出しの帯が高い分だけ少ない
CARD_BODY = {1: 205, 2: 205, 3: 125, 4: 55}
CARD_BODY_LARGE = {1: 185, 2: 185, 3: 115, 4: 55}


@register("cards")
def cards(style, sd):
    """並列の項目をカードで並べる。items: [{label, heading, body, points}]（2〜6個）。"""
    s, a = style.body(sd)
    c = style.c
    items = as_items(sd.get("items"))
    check_count(items, 2, 6, "カード")
    if not items:
        return
    large = icon_large(sd, items)
    rows = grid_rows(len(items))
    widths = []
    heads = []
    for cols in rows:
        w = (a.w - 0.28 * (cols - 1)) / cols
        widths += [w] * cols
        # 横に並ぶカード（同じ行）の見出しは、同じ大きさにそろえ、帯の高さも一番高いものにそろえる
        row = items[len(heads):len(heads) + cols]
        tsize = style.card_title_size(row, w, large)
        hh = max(style.card_header_h(it, w, large, tsize) for it in row)
        heads += [(tsize, hh)] * len(row)
    # 余裕があれば本文を大きく（3 枚までは card_body_large）、入らなければ本文の下限（18pt）で見積もり直す。
    # 下限より小さくは見積もらない（描くときに下限へ引き上げられて、はみ出すため）。
    # それでも入らなければカードは枠いっぱいの高さになり、描くときに「収まりません」の警告が出る
    low = K.floor_pt("カードの本文")
    full_h = (a.h - 0.28 * (len(rows) - 1)) / len(rows)
    size = style.size("card_body_large", 16) if len(items) <= 3 else style.size("card_body", 14)
    size = max(size, low)
    needed = [card_needed_height(style, it, w, size, large, hh)
              for it, w, (_, hh) in zip(items, widths, heads)]
    if max(needed) > full_h and size > low:
        size = low
        needed = [card_needed_height(style, it, w, size, large, hh)
                  for it, w, (_, hh) in zip(items, widths, heads)]
    psize = card_points_size(size)
    # カードは中身に合わせた高さ（少し余白を足す）。低すぎると貧弱なので 1.6 インチ以上
    boxes = card_grid(len(items), a, needed=[n + 0.25 for n in needed],
                      min_h=min(full_h, 1.6))
    # 目立たせるカードは highlight で指定したものだけ（枚数で自動には付けない）
    highlight = sd.get("highlight")
    if highlight is None:
        highlight = []
    if isinstance(highlight, int):
        highlight = [highlight]
    for i, (it, box, (tsize, hh)) in enumerate(zip(items, boxes, heads)):
        # 見出しの目安は、見出しの前に同じ帯に書く label も数える（style.card_title。数字で終わる label は書かない）
        title = style.card_title(it)
        K.max_chars_warn(title, 24, "カードの見出し" if title == it.get("heading", "") else
                         "カードの見出し（label を含む）")
        inner = style.card(s, box, it, i, highlight=i in highlight, large=large, title_size=tsize,
                           header_h=hh)
        body = it.get("body", "")
        points = it.get("points") or []
        if body:
            # 目安は、見出しが 2 行・lead・callout・note なしのときに入る数の 9 割（slide-types.md の cards）
            K.max_chars_warn(body, (CARD_BODY_LARGE if large else CARD_BODY).get(len(items), 35),
                             "カードの本文")
        if body and points:
            # 本文の箱は、箇条書きに要る高さ（描く大きさ psize で）を残した残りまで使う（内側の 6 割で切ると、
            # 箇条書きの下に空きがあっても本文が入らない）。両方は入らないときだけ、本文に 6 割を残す。
            # カードが見積もり（card_needed_height）どおりの高さなら、本文も箇条書きも見積もりの高さが取れる
            body_need = K.text_height(K.plain(body), inner.w, size, line_spacing=1.08)
            pts_h = (K.text_height("\n".join(K.plain(p) for p in points), inner.w - 0.22, psize)
                     + 2 * (len(points) - 1) / 72 + 0.02)
            body_h = min(body_need + 0.12, max(inner.h - pts_h - 0.06, min(inner.h * 0.6, body_need)))
            style.text(s, inner.x, inner.y, inner.w, body_h, body, size, c["text"],
                       anchor="t", fit_min=9.5, label="カードの本文", line_spacing=1.08)
            py = inner.y + body_h + 0.06
            style.text(s, inner.x, py, inner.w, inner.bottom - py, points, psize, c["text"],
                       anchor="t", fit_min=9, label="カードの箇条書き", bullet="・",
                       bullet_color=c["primary"], para_space=2)
        elif body:
            style.text(s, inner.x, inner.y, inner.w, inner.h, body, size, c["text"],
                       anchor="t", fit_min=9.5, label="カードの本文", line_spacing=1.08)
        elif points:
            style.text(s, inner.x, inner.y, inner.w, inner.h, points, psize, c["text"],
                       anchor="t", fit_min=9, label="カードの箇条書き", bullet="・",
                       bullet_color=c["primary"], para_space=2)


# ====================================================================== 画像（図）

IMAGE_EXT = K.IMAGE_EXT   # 書ける画像の拡張子（WebP・.jfif も。入れる前に slidekit の prepare_image でそろえる）


def _add_image(s, data, name, x, y, w, h, alt, valign="m"):
    """画像を置く（K.add_image）。読めない画像・大きすぎる画像は、警告して None を返す
    （資料の作成は止めず、画像なしで続ける）。途中で切れた JPEG は、警告して入れる
    （ほとんど読めないもの＝読めた所が 1 割に満たないものは、K.TruncatedImageError で、入れずに警告する。K.prepare_image）。"""
    from PIL import Image  # python-pptx が使う Pillow
    try:
        return K.add_image(s.shapes, data, x, y, w, h, alt, valign=valign, label=name)
    except Image.DecompressionBombError:
        K.WARN.add(f"画像「{name}」が大きすぎます（長辺を 4000 ピクセルほどに縮めてください）")
    except K.TruncatedImageError:   # OSError の一種なので、OSError より先に捕まえる
        K.WARN.add(f"画像「{name}」は途中で切れていて、ほとんど読めませんでした（元の画像を入れ直してください）")
    except (OSError, ValueError):
        # 中身が画像でない・壊れている（PIL.UnidentifiedImageError は OSError の一種）、PowerPoint に入れられない形式
        K.WARN.add(f"画像「{name}」を読めませんでした（壊れているか、画像ではありません。PNG・JPEG にしてください）")
    return None


@register("figure")
def figure(style, sd):
    """画像（画面の写し・図）。image: 画像のファイル（deck.json のフォルダからの相対パスか、絶対パス）
    または illustration: 同梱のイラストの名前、alt: 代替テキスト（必須）、caption: 図の説明（任意）、
    points: 要点（任意、2〜4 個）。points があれば左に画像・右に要点、なければ画像を大きく置く。"""
    s, a = style.body(sd)
    c = style.c
    alt = K.as_text(sd.get("alt", "")).strip()
    caption = K.as_text(sd.get("caption", "")).strip()
    points = [p for p in as_texts(sd.get("points")) if p.strip()]
    if not alt:
        K.WARN.add("figure には、何の画像かを書いた alt（代替テキスト）が必要です")
        alt = caption or K.plain(sd.get("title", "")) or "画像"
    if points:
        check_count(points, 2, 4, "図の要点")
    data = None
    name = ""
    if sd.get("image"):
        path = Path(K.as_text(sd["image"]))
        if not path.is_absolute():
            path = K.DECK_DIR / path
        name = path.name
        if path.suffix.lower() not in IMAGE_EXT:
            K.WARN.add(f"画像「{path.name}」は使えない形式です（PNG・JPEG などにしてください。SVG・HEIC は使えません）")
        else:
            try:
                found = path.is_file()   # フォルダに入る権限が無いと、ここで PermissionError になる
                data = path.read_bytes() if found else None
            except OSError:
                found = True
                K.WARN.add(f"画像「{path.name}」を開けませんでした（ファイルを読む権限があるか確かめてください）")
            if not found:
                K.WARN.add(f"画像が見つかりません: {path}")
    elif sd.get("illustration"):
        name = K.as_text(sd["illustration"])
        data = K.illustration_bytes(K.as_text(sd["illustration"]))
        if data is None:
            K.WARN.add(f"イラスト「{sd['illustration']}」はありません。references/slide-types.md の「イラスト」の一覧の名前にしてください")
    else:
        K.WARN.add("figure には image（画像のファイル）か illustration（イラストの名前）が必要です")
    gap = style.gutter()
    cap_size = style.size("caption", 14)
    if points:
        iw = (a.w - gap) * 0.6
        px = a.x + iw + gap
        pw = a.right - px
    else:
        iw = a.w
    # 説明の高さは、描く幅（画像の幅 iw）で見積もる（a.w * 0.6 で数えると、1 行の境目の長さで「収まりません」が出る）
    cap_h = (K.text_height(caption, iw, cap_size) + 0.1) if caption else 0
    ih = a.h - (cap_h + 0.08 if caption else 0)
    pic = None
    if data is not None:
        pic = _add_image(s, data, name, a.x, a.y, iw, ih, alt, valign="t" if points else "m")
    if pic is not None:
        bottom = (pic.top + pic.height) / 914400
        # 画像の輪郭（白い画像が地に溶けないように、細い線で囲む）
        pic.line.color.rgb = K.rgb(c["card_border"])
        pic.line.width = Pt(0.75)
    else:
        bottom = a.y + ih
    if caption:
        K.max_chars_warn(caption, 60, "図の説明")
        style.text(s, a.x, bottom + 0.08, iw, cap_h, caption, cap_size, c["text_muted"],
                   align="l" if points else "c", anchor="t", fit_min=12, label="図の説明")
    if points:
        size = style.size("list_detail", 18)
        # 目安は、lead・callout・note なしで入る数の 9 割（2 個 126・3 個 90・4 個 54 文字。slide-types.md の figure）
        for p in points:
            K.max_chars_warn(p, {1: 110, 2: 110, 3: 80}.get(len(points), 45), "図の要点")
        style.text(s, px, a.y, pw, a.h, points, size, c["text"], anchor="t", fit_min=18,
                   label="図の要点", bullet="・", bullet_color=c["primary"], para_space=6)


# ====================================================================== 表

def _cell_border(cell, color, width_pt=0.75, sides=("L", "R", "T", "B")):
    tcPr = cell._tc.get_or_add_tcPr()
    for side in ("L", "R", "T", "B"):
        tag = qn(f"a:ln{side}")
        old = tcPr.find(tag)
        if old is not None:
            tcPr.remove(old)
    # 線の指定は塗りより前に置く
    insert_at = 0
    for side in ("L", "R", "T", "B"):
        ln = etree.Element(qn(f"a:ln{side}"), w=str(int(width_pt * 12700)), cap="flat",
                           cmpd="sng", algn="ctr")
        if side in sides:
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr"), val=color)
        else:
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.insert(insert_at, ln)
        insert_at += 1


def _col_widths(header, rows, total, given=None):
    ncol = len(header)
    if given and len(given) == ncol:
        s = float(sum(given))
        return [total * g / s for g in given]
    weights = []
    for j in range(ncol):
        texts = [K.plain(str(header[j]))] + [K.plain(str(r[j])) if j < len(r) else "" for r in rows]
        longest = max(K.text_em(t) for t in texts)
        weights.append(min(max(longest, 3.0), 22.0))
    s = sum(weights)
    return [total * w / s for w in weights]


DATE = re.compile(r"^(\d{2,4}[/.\-年]\d{1,2}([/.\-月]\d{1,2}日?)?|\d{1,2}/\d{1,2}|\d{1,2}月(\d{1,2}日)?)$")
NUMERIC = re.compile(r"^[+\-−±]?[\d,，.]+\s*[%％件人回分秒点円倍個台日年月週名社]*"
                     r"(時間|万円|億円|千円|か月|ヶ月|ポイント|pt)?$")


def render_table(style, s, a, header, rows, col_widths=None, aligns=None, emph_col=None,
                 cell_style=None, size_max=None, size_min=9.0, grow=True, label="表",
                 highlight_rows=()):
    """表を描く（ほかの型からも使う）。

    header: 列名のリスト、rows: 行のリスト。
    aligns: {列番号: "l"/"c"/"r"}。emph_col: 太字にする列。
    cell_style(i, j, text) が dict(fill=, color=, bold=, align=) を返すと、そのセルだけ上書きする
    （i は本文の行番号 0〜、j は列番号）。
    size_max: 文字の大きさの上限。省くとテーマの table_body（14pt）。入らなければ 0.5pt ずつ縮める（12pt まで）。
    戻り値: 実際に使った高さ（インチ）。
    """
    if size_max is None:
        size_max = style.size("table_body", 14)
    tc = style.table_colors()
    header = [str(h) for h in header]
    rows = [[str(v) for v in r] for r in rows]
    ncol = len(header)
    widths = _col_widths(header, rows, a.w, col_widths)
    aligns = {int(k): v for k, v in (aligns or {}).items()}
    # 列の寄せ（指定がなければ自動）: 数字だけの列は右、日付や短い記号の列は中央
    for j in range(ncol):
        if j in aligns or not rows:
            continue
        cells = [K.plain(r[j]) if j < len(r) else "" for r in rows]
        if j > 0 and all(NUMERIC.match(t) for t in cells):
            aligns[j] = "r"
        elif all(DATE.match(t) or len(t) <= 2 for t in cells):
            aligns[j] = "c"
    pad = 0.12

    def needed(size):
        total = 0
        heights = []
        for r_i, r in enumerate([header] + rows):
            lines = 1
            for j in range(ncol):
                t = K.plain(r[j]) if j < len(r) else ""
                lines = max(lines, K.count_lines(t, widths[j] - 2 * pad, size, r_i == 0))
            h = lines * size * K.LINE_HEIGHT / 72 + 0.14
            heights.append(max(h, 0.38))
            total += heights[-1]
        return total, heights

    # 下限（12pt）より小さくは見積もらない（描くときは下限まで大きくなるため、見積もりもそろえる）
    size_min = max(size_min, K.MIN_PT)
    size = max(size_min, min(size_max, style.size("table_body", size_max)))
    while size > size_min:
        total, heights = needed(size)
        if total <= a.h:
            break
        size -= 0.5
    total, heights = needed(size)
    if total > a.h + 0.05:
        K.WARN.add(f"{label}が枠に収まりません。行を減らすか、文を短くしてください")
    elif grow and len(heights) > 1:
        # 余白が大きいときは本文の行を広げて読みやすくする（1行 0.62 インチまで。見出し行はそのまま）
        spare = a.h - total
        g = min(spare / (len(heights) - 1), max(0.0, 0.62 - min(heights[1:])))
        if g > 0:
            heights = [heights[0]] + [h + g for h in heights[1:]]
            total = sum(heights)
    gf = s.shapes.add_table(len(rows) + 1, ncol, Inches(a.x), Inches(a.y), Inches(a.w),
                            Inches(min(total, a.h)))
    tbl = gf.table
    tbl.first_row = True
    tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # 「スタイルなし、表のグリッドなし」（色と線は下で指定）
    for j, w in enumerate(widths):
        tbl.columns[j].width = Inches(w)
    for i, h in enumerate(heights):
        tbl.rows[i].height = Inches(h)
    for i, r in enumerate([header] + rows):
        for j in range(ncol):
            cell = tbl.cell(i, j)
            text = r[j] if j < len(r) else ""
            cell.margin_left = cell.margin_right = Inches(pad)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = K.ANCHOR["m"]
            if i == 0:
                bg, color, bold = tc["head_bg"], tc["head_text"], True
                # 見出しの寄せは、その列の中身の寄せにそろえる
                align = aligns.get(j, "l")
                fsize = min(size, style.size("table_head", size))
            else:
                bg = tc["row_alt"] if i % 2 == 0 else tc["row_bg"]
                color = tc["first_col"] if j == 0 else tc["text"]
                bold = j == 0 or (emph_col is not None and j == emph_col)
                if emph_col is not None and j == emph_col:
                    color = tc["first_col"]
                align = aligns.get(j, "l")
                fsize = size
                if (i - 1) in highlight_rows:
                    bg = style.c.get("tint", style.c["bg_alt"]) if j else bg
                    bold = True
                    color = tc["first_col"]
                if cell_style:
                    over = cell_style(i - 1, j, text) or {}
                    bg = over.get("fill", bg)
                    color = over.get("color", color)
                    bold = over.get("bold", bold)
                    align = over.get("align", align)
            cell.fill.solid()
            cell.fill.fore_color.rgb = K.rgb(bg)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            K.set_paragraph(p, align, 1.0)
            K.write_runs(p, text, fsize, color, bold=bold, emph_color=style.emph_for(color),
                         font=style.font("ja"), latin=style.font("latin"))
            _cell_border(cell, tc["line"], 0.75, ("L", "R", "T", "B"))
    return min(total, a.h)


def _table_cells(header, rows):
    """table 型の header と rows を、文字列の表（どの行も見出しと同じ列の数）にそろえる。
    空のセル（null）は空文字にし、{列名: 値} で書いた行は見出しの順に取り出す。
    リストでない行・列の数が見出しと違う行は警告する（値が黙って欠けないように）。"""
    header = [K.as_text(h) for h in header]
    ncol = len(header)

    def key(v):
        # {列名: 値} の列名と見出しは、** と制御文字・前後の空白を除いた形で比べる
        return K.plain(K.clean_text(K.as_text(v))).strip()
    hkeys = [key(h) for h in header]
    out = []
    for i, r in enumerate(rows, start=1):
        if isinstance(r, dict):
            byk = {key(k): v for k, v in r.items()}
            extra = [key(k) for k in r if key(k) not in hkeys]
            if extra:
                K.WARN.add(f"表の {i} 行目に、見出し（header）に無い列名があります（{'・'.join(extra)}）。"
                           "その値は表示されません")
            cells = [byk.get(h) for h in hkeys]
        elif isinstance(r, (list, tuple)):
            cells = list(r)
            if len(cells) > ncol:
                K.WARN.add(f"表の {i} 行目に列が {len(cells)} 個あります（見出しは {ncol} 列）。"
                           "余った列は表示されません")
            elif len(cells) < ncol:
                K.WARN.add(f"表の {i} 行目に列が {len(cells)} 個しかありません（見出しは {ncol} 列）。"
                           "足りない列は空欄になります")
        else:
            K.WARN.add(f"表の {i} 行目がリスト（[ … ]）になっていません")
            cells = [r]
        cells = [K.as_text(v) for v in cells[:ncol]]
        out.append(cells + [""] * (ncol - len(cells)))
    return header, out


def _table_index(v, n, what):
    """0〜n-1 の番号にそろえる（"2" のように文字列で書いた数も受け付ける）。範囲の外や数でないものは、警告して None。"""
    try:
        k = -1 if isinstance(v, bool) else int(v)
    except (TypeError, ValueError):
        k = -1
    if not 0 <= k < n:
        K.WARN.add(f"{what} は 0〜{n - 1} の番号にしてください（いまは {v}）")
        return None
    return k


@register("table")
def table(style, sd):
    """表。header: [列名], rows: [[...]]。col_widths で列幅の比率、emphasis_col で強調列、
    align で列ごとの寄せ（{"1": "r"} など）。"""
    # 注記は表のすぐ下に置くので、下に確保させない
    note = sd.get("note")
    sd = {k: v for k, v in sd.items() if k != "note"}
    s, a = style.body(sd)
    if note:
        a = Area(a.x, a.y, a.w, a.h - 0.5)
    header = sd.get("header", [])
    rows = sd.get("rows", [])
    if not header or not rows:
        K.WARN.add("表には header と rows が必要です")
        return
    if not isinstance(header, (list, tuple)) or not isinstance(rows, (list, tuple)):
        K.WARN.add("表の header と rows は、リスト（[ … ]）で書いてください")
        return
    if len(rows) > 10:
        K.WARN.add(f"表の行が {len(rows)} 行あります（10 行以内を推奨。分けるか要約してください）")
    if len(header) > 7:
        K.WARN.add(f"表の列が {len(header)} 列あります（7 列以内を推奨）")
    header, rows = _table_cells(header, rows)
    ncol = len(header)
    widths = sd.get("col_widths")
    if widths and not (isinstance(widths, (list, tuple)) and len(widths) == ncol and all(
            isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0 for v in widths)):
        K.WARN.add(f"col_widths は、列と同じ {ncol} 個の数（列幅の比率）にしてください。列幅は自動で決めました")
        widths = None
    hl = sd.get("highlight_row")
    if hl is None or hl is False:
        hl = []
    elif not isinstance(hl, (list, tuple)):
        hl = [hl]
    hl = [k for k in (_table_index(v, len(rows), "highlight_row") for v in hl) if k is not None]
    emph = sd.get("emphasis_col")
    if emph is not None and emph is not False:
        emph = _table_index(emph, ncol, "emphasis_col")
    used = render_table(style, s, a, header, rows, widths, sd.get("align"), emph, highlight_rows=hl)
    note = style.note_text(note).strip() if note else ""
    if note:
        K.max_chars_warn(note, 60, "注記")
        style.note(s, Area(a.x, a.y + used + 0.12, a.w, 0.34), note)


# ====================================================================== 追加の型
# types_*.py に書いた型をここで読み込む（ファイルを足すだけで型が増える）。
def _load_type_modules():
    import importlib
    for path in sorted(Path(__file__).resolve().parent.glob("types_*.py")):
        importlib.import_module(path.stem)


_load_type_modules()
