#!/usr/bin/env python3
"""内容ファイル（deck.json）から PowerPoint を作る。

使い方:
    python build_pptx.py deck.json -o 出力.pptx

deck.json の書き方は references/slide-types.md を参照。
生成後、文字数の超過やはみ出しの可能性があれば「確認が必要な点」として表示する。
読み上げ（見出し・代替テキスト）の確認（check_access.py）の指摘も、ここに出る。読み上げ順は出さない
（並べ替えのコードの誤りで、deck.json では直せないため。関門と check_access.py の単体の実行で調べる）。

終了コード: 0 = 作成できた（確認が必要な点があっても 0）、1 = 作成できなかった
（表示された理由を直す。型名（type）の誤りは 1）
"""
import argparse
import difflib
import json
import sys
import unicodedata
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import slidekit as K  # noqa: E402

K.console_utf8()

try:
    from pptx import Presentation  # noqa: E402
except ImportError:
    print("python-pptx が入っていません。次のコマンドで入れてください:\n"
          "  python -m pip install python-pptx")
    sys.exit(1)

from styles_impl import make_style  # noqa: E402
import renderers  # noqa: E402

TEMPLATE = HERE.parent / "assets" / "template.pptx"

APP_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    "<Application>Microsoft Office PowerPoint</Application>"
    "<PresentationFormat>Widescreen</PresentationFormat><Slides>{n}</Slides></Properties>"
)


class DeckError(Exception):
    """deck.json の内容の誤り（日本語のメッセージを持つ）。"""


class SaveError(Exception):
    """作った資料を保存できなかった（同じ名前のファイルを PowerPoint で開いている、など）。"""


def remove_all_slides(prs):
    """テンプレートの説明用スライドを除く（マスター・レイアウトはそのまま）。"""
    lst = prs.slides._sldIdLst
    for sld in list(lst):
        prs.part.drop_rel(sld.rId)
        lst.remove(sld)


def set_properties(prs, deck):
    cp = prs.core_properties
    cp.title = K.plain(K.as_text(deck.get("title")))
    cp.author = K.as_text(deck.get("author"))
    cp.last_modified_by = K.as_text(deck.get("author"))
    cp.subject = K.plain(K.as_text(deck.get("subtitle")))
    cp.keywords = ""
    cp.comments = ""
    cp.category = ""
    cp.revision = 1


def scrub_package(prs):
    """テンプレート由来のファイル情報を消す。

    サムネイル（テンプレートの表紙の画像）、テンプレートのスライド名の一覧（app.xml）、
    社内の文書管理の情報（custom.xml・customXml）が、作った資料に残らないようにする。
    """
    pkg = prs.part.package
    for rId, rel in list(pkg._rels.items()):
        kind = rel.reltype.rsplit("/", 1)[-1]
        if kind in ("thumbnail", "custom-properties"):
            pkg.drop_rel(rId)
        elif kind == "extended-properties":
            rel.target_part._blob = APP_XML.format(n=len(prs.slides)).encode("utf-8")
    for rId, rel in list(prs.part.rels.items()):
        if rel.reltype.endswith("/customXml"):
            prs.part.drop_rel(rId)


def type_name(t):
    """型名をそろえる（大文字と _ で書かれていても探せるように。例: Next_Actions → next-actions）。"""
    return t.strip().lower().replace("_", "-")


# 無い型の名前を書いたときに示す、意味の近い型（自動では置き換えない。示すだけ）
TYPE_HINTS = {
    "image": "figure", "photo": "figure", "picture": "figure", "screenshot": "figure",
    "timeline": "schedule", "gantt": "schedule", "roadmap": "schedule",
    "pie": "chart", "bar": "chart", "line": "chart", "graph": "chart",
    "title": "cover", "end": "closing", "thanks": "closing",
    "steps": "process", "flow": "process", "funnel": "pyramid",
    "qa": "faq", "q&a": "faq", "toc": "agenda",
    "stat": "kpi", "metric": "kpi", "number": "kpi",
}


def near_types(name):
    """無い型の名前に近い型（意味の近いもの → 綴りの近いもの）。"""
    near = [TYPE_HINTS[name]] if name in TYPE_HINTS else []
    near += [n for n in difflib.get_close_matches(name, list(renderers.REGISTRY), n=3, cutoff=0.7)
             if n not in near]
    return near


def check_deck(deck):
    if not isinstance(deck, dict):
        raise DeckError("deck.json の一番外側は { … } （オブジェクト）にしてください")
    slides = deck.get("slides")
    if not isinstance(slides, list):
        raise DeckError("deck.json に \"slides\": [ … ] （スライドのリスト）がありません")
    if not slides:
        raise DeckError("deck.json の \"slides\" が空です。スライドを 1 枚以上書いてください")
    unknown = []
    for i, sd in enumerate(slides, start=1):
        if not isinstance(sd, dict):
            raise DeckError(f"{i}枚目のスライドが {{ … }} （オブジェクト）になっていません")
        t = sd.get("type")
        if not t:
            raise DeckError(f"{i}枚目のスライドに \"type\" がありません")
        if not isinstance(t, str):
            raise DeckError(f"{i}枚目のスライドの \"type\" は、型の名前を文字で書いてください（例 \"bullets\"）")
        if type_name(t) not in renderers.REGISTRY:
            near = near_types(type_name(t))
            unknown.append(f"{i}枚目の型「{t}」" + (f"（近い名前: {'・'.join(near)}）" if near else ""))
    if unknown:
        # 誤りは全部まとめて示す（1 回に 1 つずつ直さなくて済むように）
        raise DeckError(f"{'、'.join(unknown)}はありません。"
                        "意図した型かを references/slide-types.md で確かめて直してください")


def _clean(v, found):
    """v の中の文字列の制御文字を整える（K.clean_text）。直した所があれば found に True を入れる。"""
    if isinstance(v, str):
        new = K.clean_text(v)
        if new != v:
            found.append(True)
        return new
    if isinstance(v, list):
        return [_clean(x, found) for x in v]
    if isinstance(v, dict):
        return {k: _clean(x, found) for k, x in v.items()}
    return v


def clean_deck(deck):
    """deck を作る前に整える（deck そのものを書き換える。あとの文面の確認も同じ内容を見る）。

    型名は REGISTRY の書き方（小文字と -）にそろえる。既存の資料から取り出した文字に混じる
    制御文字は、縦タブ（PowerPoint の段落の中の改行）を改行にし、そのほかを取り除いて、1 回だけ警告する。"""
    where = []
    for key in list(deck):
        if key == "slides":
            continue
        found = []
        deck[key] = _clean(deck[key], found)
        if found and "資料全体の項目" not in where:
            where.append("資料全体の項目")
    for i, sd in enumerate(deck["slides"], start=1):
        found = []
        for key in list(sd):
            sd[key] = _clean(sd[key], found)
        if found:
            where.append(f"{i}枚目")
        sd["type"] = type_name(sd["type"])
    if where:
        K.WARN.add("文字に制御文字（縦タブ・改ページ・復帰など）が入っていたので整えました"
                   f"（{'・'.join(where)}）。縦タブと復帰は改行に、ほかは取り除いています。表示を確かめてください")


def check_title(slide, t, i, seen):
    """見出しの無い本文ページと、同じ見出しのページを警告する
    （読み上げソフトやスライドの一覧は、ページを見出しで区別する）。seen: 見出し → 最初に出た枚数。
    見出しは空白を除き、全角・半角をそろえて（NFKC）比べる（文面の確認 check_text.py と同じ。「２名」と「2名」は同じ見出し）。"""
    if t == "closing":
        return
    ph = slide.shapes.title
    title = unicodedata.normalize("NFKC", "".join(ph.text_frame.text.split())) if ph is not None else ""
    if not title:
        if t not in ("cover", "section"):
            K.WARN.add("見出し（title）がありません。本文ページには見出しを書いてください")
    elif title in seen:
        K.WARN.add(f"見出しが {seen[title]}枚目と同じです。ページごとに違う見出しにしてください"
                   + ("（目次を再掲するときは、見出しに今の章を入れる）" if t == "agenda" else ""))
    else:
        seen[title] = i


def check_access_slide(slide, t):
    """読み上げの確認（check_access.py。見出し・代替テキスト）の指摘を「確認が必要な点」に足す。
    見出しの有無は check_title が本文ページを見るので、ここでは表紙・章扉・最終ページだけ見る。作成の成否には関係させない。
    読み上げ順は見ない（order_for_reading の並べ方の誤りで、deck.json では直せない。関門が見本・limits・依頼の資料で調べる）。"""
    try:
        import check_access
        notes = check_access.check_slide(slide, title=t in ("cover", "section", "closing"), order=False)
    except Exception as e:  # noqa: BLE001 - 読み上げの検査が失敗しても作成は成功のまま
        notes = [f"読み上げの確認ができませんでした（{type(e).__name__}）"]
    for msg in notes:
        K.WARN.add(msg)


def notes_paragraphs(v):
    """発表者ノート（speaker_notes）を段落のリストにする。文字の中の改行と、リストの 1 個が 1 段落。
    数は文字にする。強調の印（**）は取り除く（ノートでは強調しない。日本語と接する前後の空白も、
    スライドと同じく取る）。辞書と true / false は書き方の誤りなので、警告してその所は書かない。"""
    paras = []
    bad = []

    def walk(x):
        if isinstance(x, (list, tuple)):
            for y in x:
                walk(y)
        elif isinstance(x, (dict, bool)):
            bad.append(x)
        elif x is not None:
            text = "".join(t for t, _ in K.split_emphasis(K.tidy_ja(K.as_text(x))))
            paras.extend(line.rstrip() for line in text.split("\n"))

    walk(v)
    if bad:
        K.WARN.add("発表者ノート（speaker_notes）の書き方が違います。文字か、文字のリストで書いてください"
                   "（いまの書き方の所はノートに書きません）")
    while paras and not paras[0].strip():
        paras.pop(0)
    while paras and not paras[-1].strip():
        paras.pop()
    return paras


def write_notes(slide, v):
    """speaker_notes をスライドの発表者ノート（ノートの欄）に書く。書くものが無ければノートを作らない。"""
    paras = notes_paragraphs(v)
    if not paras:
        return
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        K.WARN.add("テンプレートに発表者ノートの欄が無いため、speaker_notes を書けませんでした")
        return
    tf.text = paras[0]
    for t in paras[1:]:
        tf.add_paragraph().text = t


# 型ごとの読み上げ順の指定（order_for_reading の引数）。ツリーは根を先に読み、
# 枝と葉は描いた順（枝 → その葉）のまま読ませる。
# 図の型（ウォーターフォール・ベン図）と、案の比較・引用・Q&A も、描いた順がそのまま読む順
# （棒ごと・集まりごと・案ごと・発言ごと・質問ごと）なので、描いた順のまま読ませる
READING = {
    "tree": {"first": ("ツリーの根",), "keep_drawn": True},
    "waterfall": {"keep_drawn": True},
    "venn": {"keep_drawn": True},
    "options": {"keep_drawn": True},
    "quote": {"keep_drawn": True},
    "faq": {"keep_drawn": True},
}


def build(deck, out_path, template=TEMPLATE, base_dir=None):
    """base_dir: figure の画像の相対パスの基準（deck.json のフォルダ。省略すると今のフォルダ）。
    deck は、型名と制御文字を整えた形に書き換える（clean_deck）。"""
    # 警告は呼び出しごとに集め直す（同じプロセスで続けて呼んでも、前の資料の警告を持ち越さない）
    K.WARN.items = []
    K.WARN.where = ""
    check_deck(deck)
    clean_deck(deck)
    K.DECK_DIR = Path(base_dir) if base_dir else Path.cwd()
    prs = Presentation(str(template))
    remove_all_slides(prs)
    set_properties(prs, deck)
    style = make_style(prs, deck)
    titles = {}
    for i, sd in enumerate(deck["slides"], start=1):
        t = sd["type"]
        K.WARN.where = f"{i}枚目（{t}）: "
        before = len(prs.slides)
        try:
            renderers.REGISTRY[t](style, sd)
            # 読み上げ順を見た目の順にそろえ、文字の無い図形を装飾用にする
            new = list(prs.slides)[before:]
            for slide in new:
                K.order_for_reading(slide, **READING.get(t, {}))
                check_title(slide, t, i, titles)
                check_access_slide(slide, t)
            if new and sd.get("speaker_notes") is not None:
                write_notes(new[0], sd["speaker_notes"])
        except DeckError:
            raise
        except Exception as e:  # noqa: BLE001 - 型の中の例外は、何枚目かを付けた日本語の理由に変える
            raise DeckError(f"{i}枚目（{t}）を作れませんでした。このページの書き方を "
                            "references/slide-types.md の例と見比べてください"
                            f"（{type(e).__name__}: {e}）") from e
    K.WARN.where = ""
    style.finish()
    scrub_package(prs)
    try:
        prs.save(str(out_path))
    except PermissionError as e:
        raise SaveError(str(out_path)) from e
    return K.WARN.items


def default_out(deck_path):
    """「資料.deck.json」→「資料.pptx」、「資料.json」→「資料.pptx」。"""
    name = deck_path.name
    for suffix in (".deck.json", ".json"):
        if name.endswith(suffix):
            return deck_path.with_name(name[: -len(suffix)] + ".pptx")
    return deck_path.with_suffix(".pptx")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", help="内容ファイル deck.json")
    ap.add_argument("-o", "--out", help="出力する .pptx（既定: 資料.deck.json → 資料.pptx）")
    ap.add_argument("--template", default=str(TEMPLATE), help=argparse.SUPPRESS)
    args = ap.parse_args()

    deck_path = Path(args.deck)
    try:
        # utf-8-sig: メモ帳などで保存した BOM 付きの UTF-8 も読める
        with open(deck_path, encoding="utf-8-sig") as f:
            deck = json.load(f)
    except FileNotFoundError:
        print(f"内容ファイルが見つかりません: {deck_path}")
        return 1
    except UnicodeDecodeError:
        print(f"内容ファイルを UTF-8 として読めません: {deck_path}（UTF-8 で保存し直してください）")
        return 1
    except json.JSONDecodeError as e:
        print(f"内容ファイルの JSON の書き方に誤りがあります（{e.lineno} 行目 {e.colno} 文字目付近）: {e.msg}")
        return 1

    out = Path(args.out) if args.out else default_out(deck_path)
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
    except OSError:
        print(f"保存先のフォルダを作れませんでした: {out.parent}\n"
              "書き込める場所を -o で指定して、もう一度実行してください。")
        return 1
    try:
        warnings = build(deck, out, args.template, base_dir=deck_path.resolve().parent)
    except DeckError as e:
        print(f"作成できませんでした: {e}")
        return 1
    except SaveError:
        # 保存（prs.save）で権限の誤りになったときだけ。画像を読めないなど、ほかの権限の誤りはここに来ない
        return save_failed(out)
    except SystemExit:
        raise
    print(f"作成しました: {out}")
    if warnings:
        print(f"確認が必要な点（{len(warnings)} 件）:")
        for w in warnings:
            print("  - " + w)
    else:
        print("確認が必要な点はありません")
    print_text_notes(deck)
    return 0


def save_failed(out):
    print(f"保存できませんでした: {out}\n"
          "同じ名前のファイルを PowerPoint で開いていれば閉じてから、もう一度実行してください。")
    return 1


def print_text_notes(deck):
    """文面の確認（check_text.py）。作成の成否には関係させない。"""
    try:
        import check_text
        notes = check_text.check(deck)
    except Exception as e:  # noqa: BLE001 - 文面の検査が失敗しても作成は成功のまま
        print(f"文面の確認ができませんでした（{type(e).__name__}）")
        return
    if notes:
        print(f"文面の確認（{len(notes)} 件。references/ai-smell-ja.md の言い換えの例を参考に）:")
        for n in notes:
            print("  - " + n)
    else:
        print("文面の確認: 指摘はありません")


if __name__ == "__main__":
    sys.exit(main())
