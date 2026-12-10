#!/usr/bin/env python3
"""作った PowerPoint（.pptx）を、読み上げソフトで使えるかの点から調べる（アクセシビリティの確認）。

使い方:
    python check_access.py 資料.pptx

調べること:
  1. 見出しの無いスライド。見出しは、タイトルのプレースホルダーの文字（読み上げソフトとスライドの一覧が、
     これでページを区別する）。最終ページのようにスライドの外に置いた見出し（slidekit の「読み上げ用の題名」）も、
     タイトルのプレースホルダーなので見出しに数える
  2. 代替テキストの無い画像・グラフ（表は文字が読まれるので除く。装飾用の印を付けたものも除く）
  3. 読み上げ順の明らかな誤り（スクリーンリーダーは図形を重なりの順＝spTree の並び順に読む）
     - 見出しより前に読まれる図形がある（見出しは最初に読む）
     - 見出しまわり（ラベル・リード文・CONFIDENTIAL のマーク）が、本文の図形より後に読まれる
     - まとめの一文より後に、注記ではない図形が読まれる（まとめの一文 → 注記 の順で最後に読む）
     - 文字のある図形に装飾用の印が付いていて、読まれない
     決まりは build_pptx.py が並べ替えに使う slidekit.py の order_for_reading と同じ
     （見出しまわりの境目 HEADER_BOTTOM・名前 HEADER_NAMES、最後に読む READ_LAST、装飾用の印）。

指摘は日本語の文のリストで返す（check）。build_pptx.py や関門（evolution/gate.py）から呼べる。
build_pptx.py は 1・2 だけを「確認が必要な点」に出す（3 は並べ替えのコードの誤りで、deck.json では直せないため。
3 は関門とこのファイルの単体の実行で調べる）。
終了コード: 0 = 指摘なし、1 = 指摘あり、2 = ファイルを読めない
"""
import argparse
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import slidekit as K  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402

EMU = 914400
# 代替テキストの要らない図の枠（表は文字が読まれる）
TABLE_URI = "http://schemas.openxmlformats.org/drawingml/2006/table"
CHART_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_SHAPE_TAGS = (qn("p:sp"), qn("p:pic"), qn("p:graphicFrame"), qn("p:grpSp"), qn("p:cxnSp"))


def _nv(el):
    """図形の cNvPr（名前・代替テキスト・装飾用の印を持つ要素）。"""
    return el.find(".//" + qn("p:cNvPr"))


def _name(el):
    nv = _nv(el)
    return (nv.get("name") if nv is not None else "") or ""


def _descr(el):
    nv = _nv(el)
    return ((nv.get("descr") if nv is not None else "") or "").strip()


def _decorative(el):
    """装飾用の印（PowerPoint の［装飾用にする］）が付いているか。"""
    nv = _nv(el)
    if nv is None:
        return False
    for ext in nv.iter(qn("a:ext")):
        if ext.get("uri") == K.DECORATIVE_URI:
            dec = ext.find("{%s}decorative" % K.ADEC_NS)
            return dec is None or dec.get("val") in ("1", "true")
    return False


def _text(el):
    return "".join(t.text or "" for t in el.iter(qn("a:t"))).strip()


def _ph_type(el):
    ph = el.find(".//" + qn("p:nvPr") + "/" + qn("p:ph"))
    if ph is None:
        return None
    return ph.get("type") or "body"


def _is_title(el):
    return _ph_type(el) in ("title", "ctrTitle")


def _box(el):
    """図形の位置（左・上・右・下。EMU）。位置の無い図形は None。"""
    # 位置は図形の xfrm（表・グラフの枠は p:xfrm）。cNvPr の extLst の a:ext（装飾用の印など）と取り違えない
    xf = next((x for x in el.iter(qn("a:xfrm"), qn("p:xfrm"))), None)
    off = xf.find(qn("a:off")) if xf is not None else None
    ext = xf.find(qn("a:ext")) if xf is not None else None
    if off is None or ext is None:
        return None
    x, y = int(off.get("x")), int(off.get("y"))
    return x, y, x + int(ext.get("cx")), y + int(ext.get("cy"))


def _read(el):
    """読み上げられる図形か（装飾用でなく、文字・代替テキスト・画像・表・グラフ・プレースホルダーのどれかがある）。
    slidekit の order_for_reading が「読む図形」とするものと同じ。"""
    if _decorative(el):
        return False
    if el.tag in (qn("p:graphicFrame"), qn("p:pic")):
        return True
    return bool(_descr(el) or _ph_type(el) or _text(el))


def _label(el):
    """指摘に書く図形の呼び名（名前と、文字の頭）。"""
    t = _text(el).replace("\n", " ")
    t = t if len(t) <= 20 else t[:20] + "…"
    return f"「{_name(el)}」" + (f"（{t}）" if t else "")


def _figures(el):
    """el とグループの中の、代替テキストが要る図（画像・グラフ・表以外の図の枠）を (図形, 種類) で返す。
    装飾用の印を付けたもの（グループなら中身ごと）は除く。"""
    if _decorative(el):
        return []
    if el.tag == qn("p:grpSp"):
        return [f for ch in el if ch.tag in _SHAPE_TAGS for f in _figures(ch)]
    if el.tag == qn("p:pic"):
        return [(el, "画像")]
    if el.tag == qn("p:graphicFrame"):
        gd = el.find(".//" + qn("a:graphicData"))
        uri = gd.get("uri") if gd is not None else ""
        if uri == TABLE_URI:
            return []
        return [(el, "グラフ" if uri == CHART_URI else "図")]
    return []


def check_slide(slide, title=True, order=True):
    """1 枚を調べて、指摘（何枚目かを付けない文）のリストを返す。
    title=False なら見出しの有無は見ない（build_pptx.py の check_title が見出しの無い本文ページを警告するとき）。
    order=False なら読み上げ順（上の 3）を見ない（build_pptx.py。並べ替えのコードの誤りで、deck.json では直せないため）。"""
    notes = []
    els = [el for el in slide.shapes._spTree.iterchildren() if el.tag in _SHAPE_TAGS]
    read = [el for el in els if _read(el)]
    # 1. 見出し
    titles = [el for el in els if _is_title(el)]
    if title and not any(_text(el) for el in titles):
        notes.append("見出しがありません（タイトルのプレースホルダーが無いか、空です）。"
                     "読み上げソフトとスライドの一覧はページを見出しで区別するので、見出しを入れてください")
    # 2. 代替テキスト
    for el in els:
        for fig, kind in _figures(el):
            if not _descr(fig):
                notes.append(f"{kind}{_label(fig)}に代替テキストがありません。"
                             + ("何の画像かを書いてください（飾りなら装飾用にする）" if kind == "画像"
                                else "種類と読み取れること（値）を書いてください"))
    if not order:
        return notes
    # 3. 読み上げ順
    head = next((el for el in read if _is_title(el) and _text(el)), None)
    if head is not None:
        before = read[:read.index(head)]
        if before:
            notes.append(f"見出しより前に{'・'.join(_label(el) for el in before[:3])}"
                         + (f" ほか {len(before) - 3} 個" if len(before) > 3 else "")
                         + "が読まれます。見出しを最初に読む順にしてください")
    lim = int(K.HEADER_BOTTOM * EMU)

    def header(el):
        b = _box(el)
        return (_is_title(el) or _name(el) in K.HEADER_NAMES
                or (b is not None and b[3] <= lim))
    seen_body = None
    for el in read:
        if _is_title(el):
            continue   # 見出しの位置は上で見た
        if not header(el):
            seen_body = seen_body if seen_body is not None else el
        elif seen_body is not None:
            notes.append(f"見出しまわりの{_label(el)}が、本文の{_label(seen_body)}より後に読まれます。"
                         "見出しまわり（ラベル・リード文）は本文より先に読む順にしてください")
            break
    names = [_name(el) for el in read]
    last = K.READ_LAST   # まとめの一文 → 注記
    if last[0] in names:
        k = names.index(last[0])
        after = [el for el in read[k + 1:] if _name(el) not in last[1:] and not _is_title(el)]
        if after:
            notes.append(f"まとめの一文より後に{_label(after[0])}が読まれます。"
                         "まとめの一文と注記は最後に読む順にしてください")
    for el in els:
        if _decorative(el) and _text(el):
            notes.append(f"文字のある図形{_label(el)}が装飾用になっていて、読み上げられません")
    return notes


def check(src):
    """src（.pptx のパスか、python-pptx の Presentation）を調べ、指摘（「n枚目: …」の文）のリストを返す（無ければ空）。"""
    prs = src if hasattr(src, "slides") else Presentation(str(src))
    return [f"{n}枚目: {x}" for n, slide in enumerate(prs.slides, start=1) for x in check_slide(slide)]


def main():
    K.console_utf8()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx", help="調べる .pptx")
    args = ap.parse_args()
    try:
        notes = check(args.pptx)
    except Exception as e:  # noqa: BLE001 - 読めないファイルは理由を 1 行で示す
        print(f"読めませんでした: {args.pptx}（{type(e).__name__}: {e}）")
        return 2
    if notes:
        print(f"アクセシビリティの確認（{len(notes)} 件）:")
        for x in notes:
            print("  - " + x)
        return 1
    print("アクセシビリティの確認: 指摘はありません")
    return 0


if __name__ == "__main__":
    sys.exit(main())
