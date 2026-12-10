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


# 文字幅の見積もりの余裕。画像（LibreOffice）で確かめると、漢字は見積もりどおり（全角の 1.000 倍）だが、
# かなは約 1.022〜1.026 倍の幅で描かれ、見積もりでちょうど入る文字は 1 文字だけ次の行に送られる（ピラミッドの
# 一番上の段の補足が 3 行になって、白い文字が下の淡い段にはみ出した）。この余裕は K.count_lines が持つ（K.FIT_FILL。
# 行の幅をその割合で見る）ので、行数を数えるときは枠の幅をそのまま渡す。文字の幅から枠の幅を求めるとき
# （言葉の幅 ew・名前の幅など）だけ、この割合で割って広く取る（count_lines で 1 行に入る幅。行の幅ちょうどの文は、
# 計算の誤差 K.EPS の分は超えたと見ないので 1 行と数えられる）
SAFE = K.FIT_FILL


def _fits(text, w, h, size, bold=False):
    """text が枠（幅 w・高さ h）に size で入るか（余裕は K.count_lines が見る）。"""
    return K.text_height(K.plain(K.as_text(text)), w, size, bold) <= h


def _cap(w, h, size):
    """枠（幅 w・高さ h）に size で入る全角の文字数（幅は count_lines と同じ SAFE 倍に見る。文字数の目安に使う）。"""
    return int(w * SAFE * 72 / size + 1e-6) * max(1, int(h / (size * K.LINE_HEIGHT / 72) + 1e-6))


def _same_pt(boxes, size, low, bold=False):
    """boxes [(文字, 幅, 高さ)] のどれもが入る、いちばん大きな文字の大きさ（size から low まで 0.5pt きざみ。最小 low）。
    並ぶ文字（段・棒の名前など）の大きさを 1 つにそろえるときに使う。"""
    while size > low and not all(_fits(t, w, h, size, bold) for t, w, h in boxes):
        size -= 0.5
    return size


def _text(style, s, x, y, w, h, text, size, color, low=None, label="", **kw):
    """文字を描く。大きさは size から low（省略すると size のまま。縮めない）までで、枠に入るいちばん大きいもの。
    low でも入らなければ、add_text が「収まりません」と警告する（add_text の判定も同じ余裕 K.FIT_FILL で見る）。"""
    bold = kw.get("bold", False)
    size = _same_pt([(text, w, h)], size, size if low is None else low, bold)
    return style.text(s, x, y, w, h, text, size, color, fit_min=size, label=label, **kw)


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


def _inner_w(cs, r, cy, h):
    """円（中心 cs・半径 r）が全部重なる面に入る長方形（縦の中心 cy・高さ h、横の中心は円の中心の平均）の、
    いちばん広い幅。長方形の 4 つの角がどの円にも入る幅（円は凸なので、角が入れば長方形全体が入る）。"""
    gx = sum(p[0] for p in cs) / len(cs)
    return max(0.0, 2 * min(math.sqrt(max(r * r - (y - py) ** 2, 0)) - abs(px - gx)
                            for px, py in cs for y in (cy - h / 2, cy + h / 2)))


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


# 図の関係（どの集まりが重なるか・誰から誰へ渡すか）をまとめた代替テキストを持たせる図形の名前と大きさ（インチ）。
# 図の文字は 1 つずつ読まれるが、それだけでは重なりや矢印の向きが伝わらないので、まとめを 1 つだけ足す
SUMMARY_NAME = "読み上げ用の図の説明"   # figure の図の説明（caption）と分けるため「読み上げ用の」を付ける
SUMMARY_SIZE = 0.01


def _summary_holder(s, a):
    """図のまとめの代替テキストを持たせる、透明で小さな図形を本体の枠の左上（a.x, a.y）に置く（文字は持たない）。
    本体の図形より先に描く。代替テキストのある図形は order_for_reading で読む図形として残り（装飾用にならない）、
    見た目の順では本体のいちばん左上なので見出しまわりのすぐ後、描いた順のまま読む型（READING の keep_drawn）でも
    本体のはじめに読まれる。文字を持たないので、読み上げでは代替テキストだけが 1 回読まれる。
    代替テキストは描き終えてから _summary_set で付ける。"""
    return K.add_box(s.shapes, a.x, a.y, SUMMARY_SIZE, SUMMARY_SIZE, name=SUMMARY_NAME)


def _summary_set(holder, parts):
    """まとめ（文のリスト。空の文は除く）を代替テキストにする。まとめが無ければ図形を取り除く。"""
    text = "".join(p for p in parts if p)
    if text:
        K.set_alt(holder, text)
    else:
        holder._element.getparent().remove(holder._element)


def _q(v):
    """まとめの文に入れる名前（強調の印と改行を除き、図の文字と同じく日本語と英数字の間の空白を取って「」で囲む）。"""
    t = K.tidy_ja(K.plain(K.as_text(v)).replace("\n", "")).strip()
    return f"「{t}」" if t else ""


# ====================================================================== ベン図

# 文字数の目安（lead・callout・note を付けないときに入る全角の数の 9 割ほど。references/slide-types.md の venn の節と
# 同じ数）。集まりの名前・補足・中央の言葉は集まりの数（3 個／2 個）ごと。2 個で要点（points）を置くと円が小さくなるので、
# 名前は 1 文字、中央の言葉は 5 文字少なくする（VENN_POINTS_LESS）
VENN_NAME = {3: 6, 2: 7}
VENN_NOTE = {3: 18, 2: 18}
VENN_CENTER = {3: 13, 2: 25}
VENN_POINTS_LESS = {"name": 1, "center": 5}
VENN_OVERLAP = 4
VENN_POINT = {2: 75, 3: 45}      # 要点 1 つあたり（要点の数ごと）
VENN_GAP = 0.04                  # 3 個のときの名前・補足の文字と、円の線との間（インチ）


def _ink(top, lines, size):
    """上端 top から size の文字を lines 行流したときの、文字の形がある縦の範囲（行の高さ LINE_HEIGHT のうち、
    上の約 0.2 文字ぶんと下の約 0.18 文字ぶんは行の間の空き）。"""
    return top + 0.2 * size / 72, top + ((lines - 1) * K.LINE_HEIGHT + 1.2) * size / 72


def _free_span(cs, r, i, y0, y1, gap):
    """円 i の中で、ほかの円に入らないところに置ける横の範囲（lo, hi）。縦の範囲 y0〜y1 のどの高さでも
    円 i の中にあり、ほかの円の線から gap 以上離れる、いちばん広いもの。"""
    cx, cy = cs[i]
    far = max(abs(y0 - cy), abs(y1 - cy))
    half = math.sqrt(max((r - gap) ** 2 - far ** 2, 0))
    segs = [(cx - half, cx + half)]
    for j, (ox, oy) in enumerate(cs):
        near = 0 if y0 <= oy <= y1 else min(abs(y0 - oy), abs(y1 - oy))
        if j == i or near >= r + gap:
            continue
        e = math.sqrt((r + gap) ** 2 - near ** 2)
        segs = [p for lo, hi in segs for p in ((lo, min(hi, ox - e)), (max(lo, ox + e), hi)) if p[1] > p[0]]
    return max(segs, key=lambda p: p[1] - p[0], default=(cx, cx))


def _overlap_spot(cs, r, i, j, g, text, size):
    """3 個のベン図で、円 i・j の 2 つだけが重なるところに置く言葉の中心（x, y）。
    言葉（幅 r*0.6・高さ 0.6 の枠に、size から下限までで入る大きさ。幅は SAFE の分だけ広く見る）が、3 つ目の円の外
    （紺の面にかからない）で、円 i・j の中に収まる位置を、いつもの位置（中心の強調の外側）から重なりの先の方へ
    0.01 インチずつ探す（円の半径の半分まで）。見つからなければ None。"""
    raw = K.plain(K.as_text(text))
    w, h = r * 0.6, 0.6
    low = K.floor_pt("重なりの言葉")
    while size > low and K.text_height(raw, w, size, True) > h:
        size -= 0.5
    ew = min(w, K.text_em(raw.replace("\n", ""), True) * size / 72) / SAFE
    eh = K.count_lines(raw, w, size, True) * size * K.LINE_HEIGHT / 72
    k = 3 - i - j
    mx, my = (cs[i][0] + cs[j][0]) / 2, (cs[i][1] + cs[j][1]) / 2
    d = math.hypot(mx - g[0], my - g[1])
    ux, uy = (mx - g[0]) / d, (my - g[1]) / d
    t = d * 1.25
    while t <= r * 0.5:
        qx, qy = mx + ux * t, my + uy * t
        x0, x1, y0, y1 = qx - ew / 2, qx + ew / 2, qy - eh / 2, qy + eh / 2
        nx, ny = min(max(cs[k][0], x0), x1), min(max(cs[k][1], y0), y1)
        if (math.hypot(nx - cs[k][0], ny - cs[k][1]) >= r
                and all(math.hypot(x - cs[m][0], y - cs[m][1]) <= r
                        for m in (i, j) for x in (x0, x1) for y in (y0, y1))):
            return qx, qy
        t += 0.01
    return None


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
        for p in points:
            K.max_chars_warn(p, VENN_POINT[min(max(len(points), 2), 3)], "図の要点")
    if n == 2:   # 3 個のときは、補足の枠の幅を決めてから目安を示す（下の名前・補足を描くところ）
        for st in sets:
            K.max_chars_warn(st.get("note", ""), VENN_NOTE[n], "集まりの補足")
    less = VENN_POINTS_LESS if n == 2 and points else {"name": 0, "center": 0}
    K.max_chars_warn(center, VENN_CENTER[n] - less["center"], "中央の言葉")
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
    # 図のまとめ（どの集まりが重なるか）の代替テキスト。本体のはじめに置き、描き終えてから文を付ける
    holder = _summary_holder(s, a)
    said = []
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
    lim = VENN_NAME[n] - less["name"]
    for i, (st, (x, y)) in enumerate(zip(sets, spots)):
        note = st.get("note")
        nx, nw = x, tw          # 補足の枠の横の中心と幅
        if n == 3 and note:
            # 3 個のときは円が小さく、名前の下の補足が円の外寄りの線や隣の円の線にかかりやすい。補足の枠は、文字のある
            # 高さのどこでも円 i の中にあり、ほかの円に入らない幅にする（1 行で入れば 1 行の高さで、入らなければ 2 行の
            # 高さで求める）。名前もその枠の中心にそろえる（名前がほかの円にかからない範囲で）。2 行に入らない補足は、
            # その枠に入る文字数を目安として示す
            lh = note_pt * K.LINE_HEIGHT / 72
            for k in (1, 2):
                lo, hi = _free_span(cs, r, i, *_ink(y + 0.1, k, note_pt), VENN_GAP)
                if _fits(note, hi - lo, k * lh, note_pt):
                    break
            name = K.plain(K.as_text(st.get("label", ""))).replace("\n", "")
            name_w = min(tw, K.text_em(name, True) * name_pt / 72 / SAFE)
            a0, a1 = _free_span(cs, r, i, *_ink(y + 0.08 - name_pt * K.LINE_HEIGHT / 72, 1, name_pt), VENN_GAP)
            if a1 - a0 >= name_w:
                nx = min(max((lo + hi) / 2, a0 + name_w / 2), a1 - name_w / 2)
            nw = max(0.1, 2 * min(nx - lo, hi - nx))
            K.max_chars_warn(note, VENN_NOTE[n] if _fits(note, nw, 2 * lh, note_pt)
                             else min(VENN_NOTE[n], _cap(nw, 2 * lh, note_pt)), "集まりの補足")
            x = nx
        # 名前は 1 行で入る大きさ（name_pt）で描く。文字数の目安は lim。1 行に入らない名前は、入る文字数に下げた目安を
        # 警告してから縮める（文字数が目安の中でも、改行を入れたために 1 行に入らない名前は、改行のことを警告する）
        if _fits(st.get("label", ""), tw, 0.5, name_pt, True):
            K.max_chars_warn(st.get("label", ""), lim, "集まりの名前")
        else:
            one = K.as_text(st.get("label", "")).replace("\n", "")
            if _fits(one, tw, 0.5, name_pt, True):
                K.WARN.add(f"集まりの名前「{K.plain(one)}」に改行があります。1 行に入る名前なので、"
                           "改行を取ってください（改行があると小さく描きます）")
            else:
                K.max_chars_warn(st.get("label", ""), min(lim, _cap(tw, 0.5, name_pt)), "集まりの名前")
        _text(style, s, x - tw / 2, y - 0.42, tw, 0.5, st.get("label", ""), name_pt, c["heading"],
              low=K.floor_pt("集まりの名前"), label="集まりの名前", bold=True, align="c", anchor="b")
        if note:
            style.text(s, nx - nw / 2, y + 0.1, nw, 0.6, note, note_pt, c["text"],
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
            said.append((i, j, ov.get("label", "")))
            mx, my = (cs[i][0] + cs[j][0]) / 2, (cs[i][1] + cs[j][1]) / 2
            # 2 つだけが重なるところの中ほど（中心の強調の外側）
            px, py = mx + (mx - g[0]) * 1.25, my + (my - g[1]) * 1.25
            text = ov.get("label", "")
            K.max_chars_warn(text, VENN_OVERLAP, "重なりの言葉")
            if center and text:
                # 紺の面（3 つとも重なるところ）に文字がかかると読めない。かかるときは、2 つの円の重なりの先の方へ
                # （紺の面から離れる向きに。重なりの外には出さない）、かからない位置まで動かす。動かしてもかかれば警告する
                pos = _overlap_spot(cs, r, i, j, g, text, z["body_small"])
                if pos:
                    px, py = pos
                else:
                    K.WARN.add(f"重なりの言葉「{K.plain(K.as_text(text))}」が長く、中央の紺の面にかかります。"
                               "短くしてください")
            style.text(s, px - r * 0.3, py - 0.3, r * 0.6, 0.6, text, z["body_small"],
                       c["heading"], bold=True, align="c", anchor="m", fit_min=12, label="重なりの言葉")
    # 全部が重なるところの言葉は、集まりの名前と 2 つずつの重なりのあとに描く（読み上げで結論として最後に読む）。
    # 白い文字が紺の面の外に出ないよう、文字の枠は面の中に収める。1〜3 行のそれぞれで面に入る枠を求め、
    # 言葉が入るいちばん少ない行数の枠に描く（面の縁との間は、左右に 0.03 インチずつ空ける）。3 個のときの面は
    # 下ほど広いので、mid の高さで入らなければ、上下 0.3 インチの中で入るいちばん近い高さに動かす。
    # 3 行でも入らなければ、縮めずに警告する
    if center:
        line_h = z["body"] * K.LINE_HEIGHT / 72

        def box(k, dy):
            """k 行ぶんの枠（幅, 高さ, mid から下へのずれ）。"""
            h = k * line_h + 0.02
            return max(0.1, _inner_w(cs, r, mid[1] + dy, h) - 0.06), h, dy

        tries = (box(k, d / 100) for k in (1, 2, 3) for d in sorted(range(-30, 31), key=abs))
        lw, lh, dy = next((b for b in tries if _fits(center, b[0], b[1], z["body"], True)),
                          max((box(k, 0) for k in (1, 2, 3)), key=lambda b: _cap(b[0], b[1], z["body"])))
        _text(style, s, mid[0] - lw / 2, mid[1] + dy - lh / 2, lw, lh, center, z["body"], c["on_primary"],
              label="中央の言葉", bold=True, align="c", anchor="m")
    if points:
        px = a.x + dw + gap
        style.text(s, px, a.y + a.h * 0.15, a.right - px, a.h * 0.7, points, z["body"], c["text"],
                   anchor="m", fit_min=14, label="図の要点", bullet="・", bullet_color=c["primary"],
                   para_space=8)
    _summary_set(holder, _venn_summary(sets, said, center))


def _venn_summary(sets, said, center):
    """ベン図のまとめの文（集まりの名前・2 つずつの重なり・全部の重なり）。補足と要点は、それぞれの文字が読まれる。"""
    n = len(sets)
    names = [_q(st.get("label")) or f"{k + 1}つ目の集まり" for k, st in enumerate(sets)]
    parts = [f"ベン図。{'、'.join(names)}の{n}つの集まり。"]
    parts += [f"{names[i]}と{names[j]}の重なりは{_q(text)}。" for i, j, text in said if _q(text)]
    if _q(center):
        parts.append(f"{'3つすべて' if n == 3 else '2つ'}の重なりは{_q(center)}。")
    return parts


# ====================================================================== ピラミッド・ファネル

# 文字数の目安（references/slide-types.md の pyramid の節と同じ数。広い段で lead・callout を付けないとき）。
# 細い段（ピラミッドの上・ファネルの下）では、名前は 18pt の 1 行に、補足は下限（12pt）で入る数に下げて示す
PYR_NAME = 14
PYR_NOTE = 24
PYR_SIDE = 12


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
        K.max_chars_warn(ly.get("side", ""), PYR_SIDE, "段の横の注記")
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
    # 文字は狭い方の幅に収める（補足がある段は、名前を上半分、補足を下半分に）。rows: (上端, 上の幅, 下の幅, 文字の幅, 名前の高さ)
    rows = []
    for i, ly in enumerate(layers):
        wt, wb = width_at(i, False), width_at(i, True)
        rows.append((y0 + i * (lh + gap), wt, wb, min(wt, wb) * 0.88, lh * 0.55 if ly.get("note") else lh))
    # 名前が本文の大きさで入らない段（上の細い段など）は、その段に入る文字数の目安を警告する。
    # 補足も、下限の大きさで入らない段は、その段に入る文字数の目安を警告する
    note_low = K.floor_pt("段の補足")
    for ly, (_, _, _, tw, nh) in zip(layers, rows):
        big = _fits(ly.get("label", ""), tw, nh, z["body"], True)
        K.max_chars_warn(ly.get("label", ""), PYR_NAME if big else min(PYR_NAME, _cap(tw, nh, z["body"])),
                         "段の名前")
        if ly.get("note"):
            fit = _fits(ly["note"], tw, lh * 0.45, note_low)
            K.max_chars_warn(ly["note"], PYR_NOTE if fit else min(PYR_NOTE, _cap(tw, lh * 0.45, note_low)),
                             "段の補足")
    # 名前と補足は、それぞれ全段で同じ大きさにそろえる（全部の段に入るいちばん大きい大きさ。下限でも入らない段は警告する）
    name_pt = _same_pt([(ly.get("label", ""), r[3], r[4]) for ly, r in zip(layers, rows)], z["body"],
                       K.floor_pt("段の名前"), True)
    note_pt = _same_pt([(ly["note"], r[3], lh * 0.45) for ly, r in zip(layers, rows) if ly.get("note")],
                       z["body_small"], note_low)
    for i, (ly, (y, wt, wb, tw, nh)) in enumerate(zip(layers, rows)):
        focal = i == hl
        fill = c["primary"] if focal else (c["tint"] if i % 2 == 0 else c["bg_alt"])
        path = [("M", cx - wt / 2, y), ("L", cx + wt / 2, y), ("L", cx + wb / 2, y + lh),
                ("L", cx - wb / 2, y + lh), ("Z",)]
        _region(s, path, fill)
        ink = c["on_primary"] if focal else c["heading"]
        sub = c["on_primary"] if focal else c["text"]
        note = ly.get("note", "")
        _text(style, s, cx - tw / 2, y, tw, nh, ly.get("label", ""), name_pt, ink, label="段の名前",
              bold=True, align="c", anchor="b" if note else "m")
        if note:
            _text(style, s, cx - tw / 2, y + lh * 0.55, tw, lh * 0.45, note, note_pt, sub, label="段の補足",
                  align="c", anchor="t")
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


# 棒の名前の文字数の目安（描く棒の本数ごと。14pt の 2 行に入る全角の数の 9 割ほど。1 行に入るのはその半分ほど）。
# references/slide-types.md の waterfall の節と同じ数
WF_NAME = {3: 30, 4: 25, 5: 19, 6: 16, 7: 12, 8: 10}
WF_UNIT = 8          # 単位（括弧に入れて 14pt の 1 行に入る 9 文字の 9 割ほど）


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
    # 目盛り・凡例・単位・棒の名前（横の軸の目盛り）・棒の値は、グラフの目盛・凡例・値のラベルと同じく 14pt 以上
    # （README「文字の大きさの下限」。chart 型の _font と同じ）。縮めない
    tick_pt = max(z["body_small"], 14)
    leg_h = 0.4
    lab_h = 0.62
    # 上は単位（a.y の高さ）と一番上の目盛りの数が重ならないだけ空ける
    py, ph = a.y + 0.4, a.h - 0.4 - lab_h - leg_h

    def Y(v):
        return py + ph * (top - v) / (top - bot)

    # 値を棒の下に書く棒（減少・負の合計）が目盛りの下端に近いと、値が棒の名前に重なる。
    # そのときは目盛りを下に 1 つ足して、値を書く場所を空ける
    if any(b[4] < 0 and Y(b[1]) + 0.34 > py + ph + 0.08 for b in bars):
        bot = (math.floor(vmin / step) - 1) * step
    k = int(round((top - bot) / step))
    ticks = [bot + j * step for j in range(k + 1)]
    # 目盛りの列は、いちばん長い目盛りの数（例 −10,000）が 1 行に入る幅（0.75 インチ以上。数との間は 0.1 インチ）
    ax_w = max(0.75, max(K.text_em(_minus(v)) for v in ticks) * tick_pt / 72 / SAFE + 0.12)
    px, pw = a.x + ax_w, a.w - ax_w
    if unit:
        K.max_chars_warn(unit, WF_UNIT, "単位")
        style.text(s, a.x, a.y - 0.05, ax_w + 1.5, 0.3, f"（{unit}）", tick_pt, c["text_muted"],
                   anchor="m", label="単位")
    for v in ticks:
        y = Y(v)
        K.add_line(s.shapes, px, y, px + pw, y, c["rule"] if v else c["text_faint"], 0.75 if v else 1.0)
        style.text(s, a.x, y - 0.15, ax_w - 0.1, 0.3, _minus(v), tick_pt, c["text_muted"], align="r",
                   anchor="m", label="目盛り")
    nb = len(bars)
    pitch = pw / nb
    bw = pitch * 0.58
    # 棒の名前は 14pt。1 行に入らない名前は 2 行に折り返す。文字数の目安は棒の本数ごと（WF_NAME。2 行に入る数の
    # 9 割ほど）で、2 行に入らない名前は、入る数に下げて示す
    name_w, name_h = pitch - 0.08, lab_h - 0.08
    name_pt = tick_pt
    lim = WF_NAME[min(max(nb, 3), 8)]      # 0 の増減を除いて 3 本より少ないとき・合計を足して 9 本のときも
    for b in bars:
        fit = _fits(b[0], name_w, name_h, name_pt, True)
        K.max_chars_warn(b[0], lim if fit else min(lim, _cap(name_w, name_h, name_pt)), "棒の名前")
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
        _text(style, s, px + pitch * i + 0.04, py + ph + 0.08, name_w, name_h, label, name_pt,
              c["heading"], label="棒の名前", bold=focal or kind == "total", align="c", anchor="t")
        # 値（合計と増加は棒の上、減少と負の合計は棒の下）
        txt = _minus(v) if kind == "total" else ("+" if v > 0 else "−") + _fmt(abs(v))
        ly = Y(lo) + 0.04 if v < 0 else Y(hi) - 0.34
        style.text(s, bx - 0.3, ly, bw + 0.6, 0.3, txt, tick_pt,
                   c["emph"] if focal else c["heading"], bold=True, align="c", anchor="m",
                   label="棒の値")
        # つなぎの線（この棒のあとの累計の高さを、次の棒まで運ぶ）
        if prev is not None:
            K.add_line(s.shapes, prev[0], Y(prev[1]), bx, Y(prev[1]), c["text_muted"], 0.75)
        prev = (bx + bw, v if kind == "total" else (lo if kind == "down" else hi))
    # 凡例（強調の青の棒があれば、その意味も書く。色だけに頼らない）
    ly = a.bottom - leg_h + 0.08
    x = px
    # 描いた棒の色だけを書く（増加の無い図に「増加」を出さない。強調の青の 1 本は「注目の増減」で書く）
    kinds = {b[3] for b in bars if not (b[3] in ("up", "down") and b[5] is not None and b[5] == hl)}
    legend = [(fill, line, name) for fill, line, name, kd in
              ((c["primary"], c["primary"], "合計", "total"), (c["tint"], c["primary"], "増加", "up"),
               ("FFFFFF", c["primary"], "減少", "down")) if kd in kinds]
    if any(b[3] in ("up", "down") and b[5] is not None and b[5] == hl for b in bars):
        legend.append((c["emph"], c["emph"], "注目の増減"))
    for fill, line, name in legend:
        # 凡例の文字の幅は、文字の長さに合わせる（14pt の「注目の増減」が次の色の印に近づかないように）
        tw = K.text_em(name) * tick_pt / 72 / SAFE + 0.06
        K.add_box(s.shapes, x, ly + 0.07, 0.22, 0.16, fill=fill, line=line, line_w=1.0)
        style.text(s, x + 0.3, ly, tw, 0.3, name, tick_pt, c["text"], anchor="m", label="凡例")
        x += 0.3 + tw + 0.3


# ====================================================================== スイムレーン

# 文字数の目安（references/slide-types.md の swimlane の節と同じ数。箱に入る全角の数の 9 割ほど）。
# 手順の名前・補足は、横に並ぶ列の数で決まる（SW_COLS。5・6 列は箱が狭い）。それでも箱に入らないとき
# （担当が多く、lead・callout も付けたときなど）は、箱に入る数に下げて示す。
# 矢印の言葉は 1 行（幅 1.2 インチ・12pt）に入る 7 文字の 9 割ほど
SW_NAME = 11
SW_NOTE = 11
SW_COLS = {5: 9, 6: 7}      # 列の数ごとの名前・補足の目安（4 列までは SW_NAME・SW_NOTE）
SW_ARROW = 6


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
    # 図のまとめ（誰から誰へ何を渡すか）の代替テキスト。本体のはじめに置く
    _summary_set(_summary_holder(s, a), _swim_summary(lanes, by, flows, hl))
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
        nh = (bh / 2 if note else bh - 0.04) - 0.04
        # 文字数の目安は列の数ごと（SW_NAME・SW_NOTE・SW_COLS）。箱に入らないときは、箱に入る数に下げる（名前は
        # 下限まで縮めたときに入る数）。数字や英字は全角より狭いので、入っている文には下げた目安を出さない
        low = K.floor_pt("手順の名前")
        fit = _fits(st.get("label", ""), bw - 0.16, nh, low, True)
        lim = SW_COLS.get(min(ncol, 6), SW_NAME)
        K.max_chars_warn(st.get("label", ""), lim if fit else min(lim, _cap(bw - 0.16, nh, low)), "手順の名前")
        _text(style, s, x + 0.08, y + 0.04, bw - 0.16, nh, st.get("label", ""), z["body_small"], ink,
              low=low, label="手順の名前", bold=True, align="c", anchor="b" if note else "m")
        if note:
            # 箱が低い（担当が多く、lead・callout もある）ときも、補足の 1 行ぶんの高さは取る（箱の下の縁との間は
            # 0.02 インチ以上空く）
            th = max(bh / 2 - 0.06, min(bh / 2 - 0.04, z["caption"] * K.LINE_HEIGHT / 72))
            fit = _fits(note, bw - 0.16, th, z["caption"])
            lim = SW_COLS.get(min(ncol, 6), SW_NOTE)
            K.max_chars_warn(note, lim if fit else min(lim, _cap(bw - 0.16, th, z["caption"])), "手順の補足")
            _text(style, s, x + 0.08, y + bh / 2 + 0.02, bw - 0.16, th, note, z["caption"],
                  c["on_primary"] if focal else c["text"], low=K.floor_pt("手順の補足"), label="手順の補足",
                  align="c", anchor="t")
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
            K.max_chars_warn(label, SW_ARROW, "矢印の言葉")
            # 言葉（文字の幅と行数で見る）が、手順の箱に重なっていないか（重なると箱の文字が読めない）
            raw = K.plain(K.as_text(label))
            ew = min(1.2, K.text_em(raw.replace("\n", ""), True) * z["caption"] / 72) / SAFE
            eh = K.text_height(raw, 1.2, z["caption"], True)
            ex, ey = (lx - ew / 2, lx + ew / 2), (ly + 0.15 - eh / 2, ly + 0.15 + eh / 2)
            over = [i for i in ids if ex[0] < pos[i][0] + bw and ex[1] > pos[i][0]
                    and ey[0] < pos[i][1] + bh and ey[1] > pos[i][1]]
            if over:
                K.WARN.add(f"矢印の言葉「{raw}」が、手順「{'」「'.join(name(i) for i in over)}」の箱に重なります。"
                           "言葉を短くするか、手順の並びか flows を見直してください")
            style.text(s, lx - 0.6, ly, 1.2, 0.3, label, z["caption"], color, bold=True, align="c",
                       anchor="m", label="矢印の言葉")


def _swim_summary(lanes, by, flows, hl):
    """スイムレーンのまとめの文（担当と、矢印ごとに、どの担当のどの手順からどの手順へ渡すか）。
    手順の名前と補足は、それぞれの文字が読まれる。"""
    def lane(i):
        return K.tidy_ja(K.plain(lanes[by[i]["_lane"]])).replace("\n", "").strip() or f"{by[i]['_lane'] + 1}段目"

    def step(i):
        return _q(by[i].get("label")) or f"「{i}」"

    parts = [f"スイムレーン。担当は{'、'.join(_q(x) or f'{k + 1}段目' for k, x in enumerate(lanes))}。"]
    for f in flows:
        fr, to = _s(f["from"]), _s(f["to"])
        dest = step(to) if by[fr]["_lane"] == by[to]["_lane"] else f"{lane(to)}の{step(to)}"
        note = "、".join(x for x in ("差し戻し" if f.get("kind") == "loop" else "",
                                     K.tidy_ja(K.plain(_s(f.get("label")))).replace("\n", "").strip()) if x)
        parts.append(f"{lane(fr)}の{step(fr)}から{dest}へ" + (f"（{note}）" if note else "") + "。")
    if hl in by:
        parts.append(f"強調は{step(hl)}。")
    return parts
