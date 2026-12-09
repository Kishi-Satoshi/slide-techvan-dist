"""図の型（venn / pyramid / waterfall / swimlane）。

renderers.py が自動で読み込む。図の作り方の考え方は references/diagram-rules.md
（diagram-design の基準を参考にしたもの）。見本にした図の画像はリポジトリの design-refs/diagram-design/ にある。
どの図も PowerPoint の図形で描く（あとから PowerPoint で直せる）。強調（紺の塗り）は 1 か所だけ。
本体は style.body() の Area に収め、文字の大きさは style.size() の段階を使う。
"""
import math

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Pt

import slidekit as K
from styles_impl import Area
from renderers import register, check_count, as_items


def _s(v):
    return "" if v is None else str(v)


def _index(v, n):
    return v if isinstance(v, int) and not isinstance(v, bool) and 0 <= v < n else None


def _finite(v):
    """有限の数か（True・False、NaN・Infinity は数に数えない）。"""
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def _z(style):
    return {k: style.size(k, d) for k, d in (("item_head", 20), ("body", 18), ("body_small", 14),
                                             ("caption", 12))}


def _alpha(shp, pct):
    """塗りを透かす（pct は不透明の割合。0〜100）。"""
    clr = shp.fill._xPr.find(".//" + qn("a:srgbClr"))
    if clr is not None:
        etree.SubElement(clr, qn("a:alpha"), val=str(int(pct * 1000)))
    return shp


def _arrow(s, x1, y1, x2, y2, color, width=1.25, dash=None):
    """終点に三角の矢じりのある線。"""
    ln = K.add_line(s.shapes, x1, y1, x2, y2, color, width, dash=dash)
    etree.SubElement(ln.line._get_or_add_ln(), qn("a:tailEnd"), type="triangle", w="med", len="med")
    return ln


def _arc(cx, cy, r, t0, t1):
    """円弧（角度 t0 → t1、ラジアン）を 3 次ベジェ曲線の列にする。最初の点は含めない。"""
    out = []
    n = max(1, math.ceil(abs(t1 - t0) / (math.pi / 2)))
    d = (t1 - t0) / n
    k = 4 / 3 * math.tan(d / 4)
    for i in range(n):
        a, b = t0 + d * i, t0 + d * (i + 1)
        p0 = (cx + r * math.cos(a), cy + r * math.sin(a))
        p3 = (cx + r * math.cos(b), cy + r * math.sin(b))
        p1 = (p0[0] - k * r * math.sin(a), p0[1] + k * r * math.cos(a))
        p2 = (p3[0] + k * r * math.sin(b), p3[1] - k * r * math.cos(b))
        out.append(("C",) + p1 + p2 + p3)
    return out


def _short(t0, t1):
    """t0 から t1 への、短い方の回り方の角度の終点。"""
    d = (t1 - t0 + math.pi) % (2 * math.pi) - math.pi
    return t0 + d


def _meet(c1, c2, r):
    """同じ半径の 2 つの円の交点（2 つ）。"""
    (x1, y1), (x2, y2) = c1, c2
    dx, dy = x2 - x1, y2 - y1
    d = math.hypot(dx, dy)
    a = d / 2
    h = math.sqrt(max(r * r - a * a, 0))
    mx, my = x1 + dx / 2, y1 + dy / 2
    return [(mx - h * dy / d, my + h * dx / d), (mx + h * dy / d, my - h * dx / d)]


def _region(s, pts_paths, fill, line=None):
    """スライドの座標（インチ）で書いた閉じた形を描く。図形の枠は形にぴったり合わせる。"""
    xs = [v for op in pts_paths if op[0] != "Z" for v in op[1::2]]
    ys = [v for op in pts_paths if op[0] != "Z" for v in op[2::2]]
    x, y = min(xs), min(ys)
    w, h = max(max(xs) - x, 0.01), max(max(ys) - y, 0.01)
    size = 10000
    cmds = []
    for op in pts_paths:
        if op[0] == "Z":
            cmds.append(("Z",))
        else:
            cmds.append((op[0],) + tuple((v - x) / w * size if i % 2 == 0 else (v - y) / h * size
                                         for i, v in enumerate(op[1:])))
    return K.add_path(s.shapes, x, y, w, h, cmds, fill=fill, line=line, size=size)


# ====================================================================== ベン図

@register("venn")
def venn(style, sd):
    """ベン図（2〜3 個の集まりの重なり）。sets: [{label, note}]（2〜3 個）、
    center: 全部が重なるところの言葉（強調。紺の塗り）、overlaps: [{sets: [0, 1], label}]（3 個のときの 2 つずつの重なり）、
    points: 右に置く要点（任意、2〜3 個）。"""
    s, a = style.body(sd)
    c = style.c
    z = _z(style)
    sets = as_items(sd.get("sets"))
    check_count(sets, 2, 3, "ベン図の集まり（sets）")
    if len(sets) < 2:
        return
    sets = sets[:3]
    n = len(sets)
    center = _s(sd.get("center"))
    points = [p for p in (K.as_text(it.get("text", "")) for it in as_items(sd.get("points"))) if p.strip()]
    if points:
        check_count(points, 2, 3, "ベン図の要点")
    for st in sets:
        K.max_chars_warn(st.get("label", ""), 10, "集まりの名前")
        K.max_chars_warn(st.get("note", ""), 16, "集まりの補足")
    K.max_chars_warn(center, 10, "重なりの言葉")
    gap = style.gutter()
    dw = (a.w - gap) * 0.62 if points else a.w
    # 円の大きさ: 3 個は正三角形に並べ、中心の間は半径と同じ。2 個は横に並べる
    if n == 3:
        r = min(a.h / (2 + math.sqrt(3) / 2), dw / 3)
        side = 2 * r + r * math.sqrt(3) / 2
        width = 3 * r
    else:
        r = min(a.h / 2, dw / 3)
        side = 2 * r
        width = 3 * r
    ox = a.x + (dw - width) / 2
    oy = a.y + (a.h - side) / 2
    if n == 3:
        cs = [(ox + 1.5 * r, oy + r), (ox + r, oy + r + r * math.sqrt(3) / 2),
              (ox + 2 * r, oy + r + r * math.sqrt(3) / 2)]
    else:
        cs = [(ox + r, oy + r), (ox + 2 * r, oy + r)]
    # 円（淡い塗りを重ねると、重なりが自然に濃くなる）
    for (cx, cy) in cs:
        o = K.add_box(s.shapes, cx - r, cy - r, 2 * r, 2 * r, fill=c["primary"], line=c["primary"],
                      line_w=1.0, geom="oval")
        _alpha(o, 9)
    # 全部が重なるところ（強調）
    if center:
        if n == 2:
            p1, p2 = _meet(cs[0], cs[1], r)
            path = [("M",) + p1]
            t0 = math.atan2(p1[1] - cs[1][1], p1[0] - cs[1][0])
            t1 = math.atan2(p2[1] - cs[1][1], p2[0] - cs[1][0])
            path += _arc(cs[1][0], cs[1][1], r, t0, _short(t0, t1))
            t0 = math.atan2(p2[1] - cs[0][1], p2[0] - cs[0][0])
            t1 = math.atan2(p1[1] - cs[0][1], p1[0] - cs[0][0])
            path += _arc(cs[0][0], cs[0][1], r, t0, _short(t0, t1))
            path.append(("Z",))
            mid = ((cs[0][0] + cs[1][0]) / 2, cs[0][1])
            lw = r * 0.85
        else:
            def inner(i, j, k):
                return min(_meet(cs[i], cs[j], r),
                           key=lambda p: math.hypot(p[0] - cs[k][0], p[1] - cs[k][1]))
            v01, v12, v20 = inner(0, 1, 2), inner(1, 2, 0), inner(2, 0, 1)
            path = [("M",) + v01]
            for (p, q, ci) in ((v01, v12, 1), (v12, v20, 2), (v20, v01, 0)):
                cx, cy = cs[ci]
                t0 = math.atan2(p[1] - cy, p[0] - cx)
                t1 = math.atan2(q[1] - cy, q[0] - cx)
                path += _arc(cx, cy, r, t0, _short(t0, t1))
            path.append(("Z",))
            mid = (sum(p[0] for p in cs) / 3, sum(p[1] for p in cs) / 3 + r * 0.05)
            lw = r * 0.95
        _region(s, path, c["primary"])
    # それぞれの集まりの名前は、重ならないところ（円の外寄り）に置く
    if n == 3:
        spots = [(cs[0][0], cs[0][1] - r * 0.55), (cs[1][0] - r * 0.48, cs[1][1] + r * 0.22),
                 (cs[2][0] + r * 0.48, cs[2][1] + r * 0.22)]
        tw = r * 0.95
    else:
        spots = [(cs[0][0] - r * 0.5, cs[0][1]), (cs[1][0] + r * 0.5, cs[1][1])]
        tw = r * 0.85
    # 3 個のときは円が小さいので、名前と補足を 1 段小さくする
    name_pt = z["body"] if n == 3 else z["item_head"]
    note_pt = z["caption"] if n == 3 else z["body_small"]
    for st, (x, y) in zip(sets, spots):
        style.text(s, x - tw / 2, y - 0.42, tw, 0.5, st.get("label", ""), name_pt, c["heading"],
                   bold=True, align="c", anchor="b", fit_min=12, label="集まりの名前")
        if st.get("note"):
            style.text(s, x - tw / 2, y + 0.1, tw, 0.6, st["note"], note_pt, c["text"],
                       align="c", anchor="t", fit_min=12, label="集まりの補足")
    # 2 つずつの重なり（3 個のとき）
    if n == 2 and as_items(sd.get("overlaps")):
        K.WARN.add("overlaps は、集まり（sets）が 3 個のときだけ描きます（2 個のときの重なりは center に書いてください）")
    if n == 3:
        g = (sum(p[0] for p in cs) / 3, sum(p[1] for p in cs) / 3)
        pairs = set()
        for ov in as_items(sd.get("overlaps")):
            pair = ov.get("sets") or []
            if (not isinstance(pair, list) or len(pair) != 2
                    or any(_index(i, 3) is None for i in pair) or pair[0] == pair[1]):
                K.WARN.add("overlaps の sets は、0〜2 の番号 2 つにしてください（例 [0, 1]）")
                continue
            i, j = pair
            if (min(i, j), max(i, j)) in pairs:
                K.WARN.add(f"overlaps に同じ組（[{i}, {j}]）が 2 回あります。2 つ目は描きません（1 つにまとめてください）")
                continue
            pairs.add((min(i, j), max(i, j)))
            mx, my = (cs[i][0] + cs[j][0]) / 2, (cs[i][1] + cs[j][1]) / 2
            # 2 つだけが重なるところの中ほど（中心の強調の外側）
            px, py = mx + (mx - g[0]) * 1.25, my + (my - g[1]) * 1.25
            K.max_chars_warn(ov.get("label", ""), 6, "重なりの言葉")
            style.text(s, px - r * 0.3, py - 0.3, r * 0.6, 0.6, ov.get("label", ""), z["body_small"],
                       c["heading"], bold=True, align="c", anchor="m", fit_min=12, label="重なりの言葉")
    # 全部が重なるところの言葉は、集まりの名前と 2 つずつの重なりのあとに描く（読み上げで結論として最後に読む）
    if center:
        style.text(s, mid[0] - lw / 2, mid[1] - 0.4, lw, 0.8, center, z["body"], c["on_primary"],
                   bold=True, align="c", anchor="m", fit_min=12, label="重なりの言葉")
    if points:
        px = a.x + dw + gap
        style.text(s, px, a.y + a.h * 0.15, a.right - px, a.h * 0.7, points, z["body"], c["text"],
                   anchor="m", fit_min=14, label="図の要点", bullet="・", bullet_color=c["primary"],
                   para_space=8)


# ====================================================================== ピラミッド・ファネル

@register("pyramid")
def pyramid(style, sd):
    """ピラミッド（上ほど少ない・大事）とファネル（"variant": "funnel"。上から絞り込む）。
    layers: [{label, note, side}]（3〜6 段。上の段から書く）、highlight: 強調する段（省略すると
    ピラミッドは一番上、ファネルは一番下）。ファネルで全部の段に value（数）があれば、幅を数に合わせる。"""
    s, a = style.body(sd)
    c = style.c
    z = _z(style)
    layers = as_items(sd.get("layers"))
    check_count(layers, 3, 6, "段（layers）")
    if len(layers) < 2:
        return
    layers = layers[:6]
    n = len(layers)
    funnel = sd.get("variant") == "funnel"
    hl = sd.get("highlight")
    hl = (n - 1 if funnel else 0) if hl is None else _index(hl, n)
    for ly in layers:
        K.max_chars_warn(ly.get("label", ""), 14, "段の名前")
        K.max_chars_warn(ly.get("note", ""), 24, "段の補足")
        K.max_chars_warn(ly.get("side", ""), 12, "段の横の注記")
    has_side = any(ly.get("side") for ly in layers)
    side_w = 2.4 if has_side else 0
    dw = a.w - side_w - (0.3 if has_side else 0)
    W = min(dw, a.h * (1.9 if not funnel else 2.2))
    x0 = a.x + (dw - W) / 2
    gap = 0.06
    lh = min(1.05, (a.h - gap * (n - 1)) / n)
    total = lh * n + gap * (n - 1)
    y0 = a.y + (a.h - total) / 2
    vals = [ly.get("value") for ly in layers]
    honest = funnel and all(_finite(v) and v > 0 for v in vals)
    if funnel and not honest and any(v is not None for v in vals):
        K.WARN.add("ファネルの value は、全部の段に 0 より大きい数で書いてください（そろっていないので、幅を数に合わせていません）")

    def width_at(i, bottom):
        """i 段目の上（bottom=False）または下の幅。"""
        if honest:
            top_v = vals[i] / max(vals)
            bot_v = (vals[i + 1] / max(vals)) if i + 1 < n else top_v * 0.85
            return W * max(0.12, bot_v if bottom else top_v)
        t = (i + (1 if bottom else 0)) / n
        if funnel:
            return W * (1 - 0.72 * t)
        # 上を少し平らにして、一番上の段にも文字を入れる
        return W * (0.24 + 0.76 * t)

    cx = x0 + W / 2
    for i, ly in enumerate(layers):
        y = y0 + i * (lh + gap)
        wt, wb = width_at(i, False), width_at(i, True)
        focal = i == hl
        fill = c["primary"] if focal else (c["tint"] if i % 2 == 0 else c["bg_alt"])
        path = [("M", cx - wt / 2, y), ("L", cx + wt / 2, y), ("L", cx + wb / 2, y + lh),
                ("L", cx - wb / 2, y + lh), ("Z",)]
        _region(s, path, fill)
        ink = c["on_primary"] if focal else c["heading"]
        sub = c["on_primary"] if focal else c["text"]
        # 文字は狭い方の幅に収める（名前は上半分、補足は下半分）
        tw = min(wt, wb) * 0.88
        note = ly.get("note", "")
        if note:
            style.text(s, cx - tw / 2, y, tw, lh * 0.55, ly.get("label", ""), z["body"], ink,
                       bold=True, align="c", anchor="b", fit_min=12, label="段の名前")
            style.text(s, cx - tw / 2, y + lh * 0.55, tw, lh * 0.45, note, z["body_small"], sub,
                       align="c", anchor="t", fit_min=12, label="段の補足")
        else:
            style.text(s, cx - tw / 2, y, tw, lh, ly.get("label", ""), z["body"], ink, bold=True,
                       align="c", anchor="m", fit_min=12, label="段の名前")
        if ly.get("side"):
            sx = a.x + dw + 0.3
            K.add_line(s.shapes, cx + max(wt, wb) / 2 + 0.12, y + lh / 2, sx - 0.08, y + lh / 2,
                       c["line_soft"], 0.75, dash="dot")
            style.text(s, sx, y, side_w, lh, ly["side"], z["body_small"],
                       c["emph"] if focal else c["text"], bold=focal, anchor="m", fit_min=12,
                       label="段の横の注記")


# ====================================================================== ウォーターフォール

def _nice(v):
    """目盛りの間隔（1・2・5 × 10 のべき）。"""
    if v <= 0:
        return 1
    e = 10 ** math.floor(math.log10(v))
    for m in (1, 2, 5, 10):
        if v <= m * e:
            return m * e
    return 10 * e


def _fmt(v):
    return f"{v:,.0f}" if float(v).is_integer() else f"{v:,.1f}"


def _minus(v):
    """負の数は、増減の値と同じ「−」（U+2212）を付けて書く。"""
    return ("−" if v < 0 else "") + _fmt(abs(v))


@register("waterfall")
def waterfall(style, sd):
    """ウォーターフォール（始まりの合計 → 増減 → 終わりの合計）。
    items: [{label, value, kind}]。kind は "total"（合計。最初と最後）・"subtotal"（途中の小計。1 個まで）・
    省略で増減（value は 64・-38 のような数。減少は負の数）。合計の value を省くと計算した値を使う。合計は負でもよい。
    unit: 単位（任意）、highlight: 一番伝えたい増減の番号（任意、1 個）。"""
    s, a = style.body(sd)
    c = style.c
    z = _z(style)
    items = as_items(sd.get("items"))
    check_count(items, 3, 8, "ウォーターフォールの棒（items）")
    if len(items) < 3:
        return
    items = items[:8]
    if items[0].get("kind") != "total" or items[0].get("value") is None:
        K.WARN.add("ウォーターフォールの最初の棒は、value のある合計（\"kind\": \"total\"）にしてください")
        return
    if not _finite(items[0]["value"]):
        K.WARN.add("ウォーターフォールの最初の棒の value は数で書いてください（例 240。\"240\" のように引用符で囲まない）")
        return
    hl = _index(sd.get("highlight"), len(items))
    unit = _s(sd.get("unit"))
    # 足し上げて、合計が合っているかを確かめる
    run = 0.0
    bars = []          # (label, lo, hi, kind, value, items の番号)
    subtotals = 0
    for i, it in enumerate(items):
        kind = it.get("kind") or "delta"
        v = it.get("value")
        if kind in ("total", "subtotal"):
            if kind == "subtotal":
                subtotals += 1
            if i == 0:
                run = float(v)
            elif isinstance(v, (int, float)) and abs(float(v) - run) > 1e-6:
                K.WARN.add(f"「{it.get('label', '')}」の value（{_fmt(v)}）が、足し上げた値（{_fmt(run)}）と合いません")
            bars.append((it.get("label", ""), min(0.0, run), max(0.0, run), "total", run, i))
        else:
            if not _finite(v):
                K.WARN.add(f"「{it.get('label', '')}」の value は数で書いてください（例 64・-38。引用符や + は付けない）")
                continue
            if v == 0:
                K.WARN.add(f"「{it.get('label', '')}」は 0 なので描きません（注記に書いてください）")
                continue
            lo, hi = sorted((run, run + v))
            bars.append((it.get("label", ""), lo, hi, "up" if v > 0 else "down", float(v), i))
            run += v
    if subtotals > 1:
        K.WARN.add("途中の小計は 1 個までにしてください（多いときは 2 枚に分ける）")
    if bars[-1][3] != "total":
        bars.append(("合計", min(0.0, run), max(0.0, run), "total", run, None))
    vmin = min(0.0, min(b[1] for b in bars))
    vmax = max(0.0, max(b[2] for b in bars))
    step = _nice((vmax - vmin) / 4)
    top = math.ceil(vmax / step) * step
    bot = math.floor(vmin / step) * step
    if top == bot:
        K.WARN.add("ウォーターフォールの合計と増減がすべて 0 なので、棒を描けません（value を確かめてください）")
        return
    # 目盛り・凡例の場所
    ax_w = 0.75
    leg_h = 0.4
    lab_h = 0.62
    px, pw = a.x + ax_w, a.w - ax_w
    py, ph = a.y + 0.3, a.h - 0.3 - lab_h - leg_h

    def Y(v):
        return py + ph * (top - v) / (top - bot)

    # 値を棒の下に書く棒（減少・負の合計）が目盛りの下端に近いと、値が棒の名前に重なる。
    # そのときは目盛りを下に 1 つ足して、値を書く場所を空ける
    if any(b[4] < 0 and Y(b[1]) + 0.34 > py + ph + 0.08 for b in bars):
        bot = (math.floor(vmin / step) - 1) * step
    if unit:
        style.text(s, a.x, a.y - 0.05, ax_w + 1.5, 0.3, f"（{unit}）", z["caption"], c["text_muted"],
                   anchor="m", label="単位")
    k = int(round((top - bot) / step))
    for j in range(k + 1):
        v = bot + j * step
        y = Y(v)
        K.add_line(s.shapes, px, y, px + pw, y, c["rule"] if v else c["text_faint"], 0.75 if v else 1.0)
        style.text(s, a.x, y - 0.15, ax_w - 0.1, 0.3, _minus(v), z["caption"], c["text_muted"], align="r",
                   anchor="m", label="目盛り")
    nb = len(bars)
    pitch = pw / nb
    bw = pitch * 0.58
    prev = None
    for i, (label, lo, hi, kind, v, src) in enumerate(bars):
        bx = px + pitch * i + (pitch - bw) / 2
        focal = kind in ("up", "down") and src is not None and src == hl
        if kind == "total":
            fill, line = c["primary"], c["primary"]
        elif focal:
            fill, line = c["emph"], c["emph"]
        elif kind == "up":
            fill, line = c["tint"], c["primary"]
        else:
            fill, line = "FFFFFF", c["primary"]
        bar = K.add_box(s.shapes, bx, Y(hi), bw, max(0.02, Y(lo) - Y(hi)), fill=fill, line=line,
                        line_w=1.0)
        K.set_alt(bar, f"{K.plain(label)}: " + (_minus(v) if kind == "total" else
                                                ("+" if v > 0 else "−") + _fmt(abs(v))) + (unit or ""))
        # 名前（値より先に描く。読み上げで「名前 → 値」の順になる）
        style.text(s, px + pitch * i + 0.04, py + ph + 0.08, pitch - 0.08, lab_h - 0.08, label,
                   z["body_small"], c["heading"], bold=focal or kind == "total", align="c", anchor="t",
                   fit_min=12, label="棒の名前")
        # 値（合計と増加は棒の上、減少と負の合計は棒の下）
        txt = _minus(v) if kind == "total" else ("+" if v > 0 else "−") + _fmt(abs(v))
        ly = Y(lo) + 0.04 if v < 0 else Y(hi) - 0.34
        style.text(s, bx - 0.3, ly, bw + 0.6, 0.3, txt, z["body_small"],
                   c["emph"] if focal else c["heading"], bold=True, align="c", anchor="m",
                   label="棒の値")
        # つなぎの線（この棒のあとの累計の高さを、次の棒まで運ぶ）
        if prev is not None:
            K.add_line(s.shapes, prev[0], Y(prev[1]), bx, Y(prev[1]), c["text_muted"], 0.75)
        prev = (bx + bw, v if kind == "total" else (lo if kind == "down" else hi))
    # 凡例
    ly = a.bottom - leg_h + 0.08
    x = px
    for fill, line, name in ((c["primary"], c["primary"], "合計"), (c["tint"], c["primary"], "増加"),
                             ("FFFFFF", c["primary"], "減少")):
        K.add_box(s.shapes, x, ly + 0.07, 0.22, 0.16, fill=fill, line=line, line_w=1.0)
        style.text(s, x + 0.3, ly, 1.0, 0.3, name, z["caption"], c["text"], anchor="m", label="凡例")
        x += 1.3


# ====================================================================== スイムレーン

@register("swimlane")
def swimlane(style, sd):
    """スイムレーン（担当ごとの段に手順を置き、受け渡しを矢印で示す）。
    lanes: 担当の名前（2〜5 個）、steps: [{id, lane, label, note}]（9 個まで。lane は番号か名前）、
    flows: [{from, to, label, kind}]（省略すると steps の順に 1 本ずつつなぐ。kind: "loop" は差し戻し＝点線）、
    highlight: 強調する手順の id（任意、1 個）。"""
    s, a = style.body(sd)
    c = style.c
    z = _z(style)
    lanes = [K.as_text(it.get("text", "")) for it in as_items(sd.get("lanes"))]
    check_count(lanes, 2, 5, "担当（lanes）")
    steps = as_items(sd.get("steps"))
    if len(steps) > 9:
        K.WARN.add(f"手順が {len(steps)} 個あります（9 個まで。多いときは全体図と詳しい図の 2 枚に分ける）")
    if not steps:
        K.WARN.add("スイムレーンの手順（steps）がありません（[{id, lane, label}] の形で書いてください）")
    if len(lanes) < 2 or not steps:
        return
    ids = []
    for i, st in enumerate(steps):
        st["id"] = _s(st.get("id") or f"s{i + 1}")
        if st["id"] in ids:
            K.WARN.add(f"steps の id「{st['id']}」が 2 回あります（手順「{st.get('label', '')}」）。"
                       "id は手順ごとに別の名前にしてください")
            st["id"] = f"s{i + 1}"
            while st["id"] in ids:
                st["id"] += "_"
        ln = st.get("lane")
        if isinstance(ln, str) and ln in lanes:
            ln = lanes.index(ln)
        if _index(ln, len(lanes)) is None:
            K.WARN.add(f"手順「{st.get('label', '')}」の lane は、0〜{len(lanes) - 1} の番号か担当の名前にしてください")
            ln = 0
        st["_lane"] = ln
        ids.append(st["id"])
        K.max_chars_warn(st.get("label", ""), 12, "手順の名前")
        K.max_chars_warn(st.get("note", ""), 16, "手順の補足")
    flows = as_items(sd.get("flows"))
    if not sd.get("flows"):
        flows = [{"from": ids[i], "to": ids[i + 1]} for i in range(len(ids) - 1)]
    by = {st["id"]: st for st in steps}
    flows = [f for f in flows if _s(f.get("from")) in by and _s(f.get("to")) in by
             or K.WARN.add(f"flows の from・to（{f.get('from')} → {f.get('to')}）が steps の id にありません")]
    flows = [f for f in flows if _s(f["from"]) != _s(f["to"])
             or K.WARN.add(f"flows の from と to が同じです（{f['from']} → {f['to']}）。この矢印は描きません")]
    if len([f for f in flows if f.get("kind") != "loop"]) > 12:
        K.WARN.add("矢印が多すぎます（12 本まで）")
    # 列: 前の手順より右に置く（差し戻しの矢印は数えない）。同じ担当・同じ列には並べない
    col = {i: 0 for i in ids}
    for _ in range(len(ids)):
        for f in flows:
            if f.get("kind") == "loop":
                continue
            fr, to = _s(f["from"]), _s(f["to"])
            if col[to] < col[fr] + 1 and ids.index(to) > ids.index(fr):
                col[to] = col[fr] + 1
    taken = set()
    for i in ids:
        while (by[i]["_lane"], col[i]) in taken:
            col[i] += 1
        taken.add((by[i]["_lane"], col[i]))
    ncol = max(col.values()) + 1
    if ncol > 6:
        K.WARN.add(f"手順が横に {ncol} 列並びます（6 列まで。流れを分けるか、手順をまとめる）")
    hl = _s(sd.get("highlight"))
    # 配置
    # 担当の名前の列は、いちばん長い名前が 1 行に入る幅（1.0〜1.8 インチ）
    lw = max(1.0, min(1.8, max(K.text_em(K.plain(x), True) for x in lanes) * z["body_small"] / 72 + 0.4))
    nl = len(lanes)
    lane_h = a.h / nl
    gx = a.x + lw
    cw = (a.right - gx) / ncol
    bw = min(2.4, cw - 0.24)
    bh = min(lane_h - 0.24, 0.95)
    for j, name in enumerate(lanes):
        y = a.y + j * lane_h
        if j % 2 == 0:
            K.add_box(s.shapes, a.x, y, a.w, lane_h, fill=c["bg_alt"])
        K.add_line(s.shapes, a.x, y, a.right, y, c["rule"], 0.75)
        style.text(s, a.x + 0.12, y, lw - 0.24, lane_h, name, z["body_small"], c["heading"], bold=True,
                   anchor="m", fit_min=12, label="担当の名前")
    K.add_line(s.shapes, a.x, a.bottom, a.right, a.bottom, c["rule"], 0.75)
    K.add_line(s.shapes, gx, a.y, gx, a.bottom, c["rule"], 0.75)
    pos = {}
    for st in steps:
        x = gx + col[st["id"]] * cw + (cw - bw) / 2
        y = a.y + st["_lane"] * lane_h + (lane_h - bh) / 2
        pos[st["id"]] = (x, y)
        focal = st["id"] == hl
        box = K.add_box(s.shapes, x, y, bw, bh, fill=c["primary"] if focal else "FFFFFF",
                        line=c["primary"], line_w=1.25, geom="round", radius=0.06)
        ink = c["on_primary"] if focal else c["heading"]
        note = st.get("note", "")
        # 補足が無い手順は、名前を箱の中央に置く（補足があるときは上半分）
        style.text(s, x + 0.08, y + 0.04, bw - 0.16, (bh / 2 if note else bh - 0.04) - 0.04,
                   st.get("label", ""), z["body_small"], ink, bold=True, align="c",
                   anchor="b" if note else "m", fit_min=12, label="手順の名前")
        if note:
            style.text(s, x + 0.08, y + bh / 2 + 0.02, bw - 0.16, bh / 2 - 0.06, note, z["caption"],
                       c["on_primary"] if focal else c["text"], align="c", anchor="t", fit_min=12,
                       label="手順の補足")
    # 矢印（直角に曲げる。斜めには引かない）。同じ辺に出入りする矢印は、辺を等分した位置にずらす
    def route(f):
        fr, to = _s(f["from"]), _s(f["to"])
        if f.get("kind") != "loop" and pos[to][0] > pos[fr][0]:
            return "side"
        if abs(pos[fr][0] - pos[to][0]) < 1e-6:
            return "vertical"
        return "loop"
    outs, ins, gaps = {}, {}, {}
    for f in flows:
        if route(f) == "side":
            outs.setdefault(_s(f["from"]), []).append(f)
            ins.setdefault(_s(f["to"]), []).append(f)
            gaps.setdefault(col[_s(f["from"])], []).append(f)
    for d in ins.values():
        d.sort(key=lambda f: pos[_s(f["from"])][1])
    for d in outs.values():
        d.sort(key=lambda f: pos[_s(f["to"])][1])

    def port(lst, f, y):
        k, m = lst.index(f), len(lst)
        return y + bh * (k + 1) / (m + 1)

    def name(i):
        """警告に書く手順の名前（名前が無ければ id）。"""
        return K.plain(by[i].get("label", "")) or i

    for f in flows:
        fr, to = _s(f["from"]), _s(f["to"])
        (x1, y1), (x2, y2) = pos[fr], pos[to]
        kind = route(f)
        color = c["emph"] if f.get("kind") == "focal" else c["text_muted"]
        dash = "dash" if f.get("kind") == "loop" else None
        label = _s(f.get("label"))
        if kind == "side":
            sy, ey = port(outs[fr], f, y1), port(ins[to], f, y2)
            if abs(sy - ey) < 1e-6:
                _arrow(s, x1 + bw, sy, x2, ey, color, dash=dash)
                segs = [(x1 + bw, sy, x2, ey)]
                lx, ly = (x1 + bw + x2) / 2, sy - 0.32
            else:
                g = gaps[col[fr]]
                gap_w = cw - bw
                mx = x1 + bw + gap_w / 2 + (g.index(f) - (len(g) - 1) / 2) * min(0.14, gap_w / (len(g) + 1))
                K.add_line(s.shapes, x1 + bw, sy, mx, sy, color, 1.25, dash=dash)
                K.add_line(s.shapes, mx, sy, mx, ey, color, 1.25, dash=dash)
                _arrow(s, mx, ey, x2, ey, color, dash=dash)
                segs = [(x1 + bw, sy, mx, sy), (mx, sy, mx, ey), (mx, ey, x2, ey)]
                lx, ly = mx + 0.08 + 0.6, (sy + ey) / 2 - 0.15
        elif kind == "vertical":
            down = y2 > y1
            sy, ey = (y1 + bh, y2) if down else (y1, y2 + bh)
            _arrow(s, x1 + bw / 2, sy, x1 + bw / 2, ey, color, dash=dash)
            segs = [(x1 + bw / 2, sy, x1 + bw / 2, ey)]
            lx, ly = x1 + bw / 2 + 0.08 + 0.6, (sy + ey) / 2 - 0.15
        else:
            # 差し戻し（左へ戻る）: 下を回る点線
            below = max(y1, y2) + bh + 0.12
            K.add_line(s.shapes, x1 + bw / 2, y1 + bh, x1 + bw / 2, below, color, 1.25, dash="dash")
            K.add_line(s.shapes, x1 + bw / 2, below, x2 + bw / 2, below, color, 1.25, dash="dash")
            _arrow(s, x2 + bw / 2, below, x2 + bw / 2, y2 + bh, color, dash="dash")
            segs = [(x1 + bw / 2, y1 + bh, x1 + bw / 2, below), (x1 + bw / 2, below, x2 + bw / 2, below),
                    (x2 + bw / 2, below, x2 + bw / 2, y2 + bh)]
            lx, ly = (x1 + x2 + bw) / 2, below + 0.02
        # 矢印の線が、出どころ・行き先以外の箱の中を通っていないか（箱の縁に触れるだけなら数えない）
        hit = [i for i in ids if i not in (fr, to) and any(
            min(xa, xb) < pos[i][0] + bw - 0.01 and max(xa, xb) > pos[i][0] + 0.01
            and min(ya, yb) < pos[i][1] + bh - 0.01 and max(ya, yb) > pos[i][1] + 0.01
            for (xa, ya, xb, yb) in segs)]
        if hit:
            K.WARN.add(f"矢印（{name(fr)} → {name(to)}）が、手順「{'」「'.join(name(i) for i in hit)}」の箱を横切ります。"
                       "手順の並びか flows を見直してください")
        if label:
            K.max_chars_warn(label, 8, "矢印の言葉")
            style.text(s, lx - 0.6, ly, 1.2, 0.3, label, z["caption"], color, bold=True, align="c",
                       anchor="m", label="矢印の言葉")
