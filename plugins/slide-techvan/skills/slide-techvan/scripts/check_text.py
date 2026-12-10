#!/usr/bin/env python3
"""deck.json の文面を調べ、「機械が書いたように見える」ところを指摘する（文面の確認）。

調べること（語の一覧とパターンの説明は references/ai-smell-ja.md）:
  1. 確度「高」の語（決まり文句・誇張・先送り・絵文字・全角ダッシュなど）
  2. ラベル・題名のままの見出し（「課題」「スケジュール」「〜について」「〜の概要」「まとめ」など）
  3. 見出しの語尾のそろいすぎ（です・ます で終わる見出しが半分以上、同じ語尾が 3 枚以上続く）
  4. 列挙の数のそろいすぎ（ほとんどが 3 個。3 個のページを示す）
  5. 文頭の接続詞の連発
  6. 次のアクション・進捗の担当と期限の空欄
  7. 同じ見出しのページ・見出しの無い本文ページ（単体で動かしたときだけ。作成のときは build_pptx.py が
     「確認が必要な点」に出すので、check() の既定では調べない）

比べる前に、全角・半角のゆれをそろえる（英数字・記号は半角、カタカナは全角。NFKC）。
引用（quote の quotes）と出典（notes の sources、文の中の「出典：」から後ろ）は調べない
（利用者の言葉・他人の文を書き換えないため）。発表者ノート（speaker_notes）も調べない
（話すための原稿で、話し言葉の決まりが違う。元の資料のノートを移したものは利用者の言葉）。

指摘は直すきっかけで、作成は止めない。build_pptx.py が作成のあとに自動で呼ぶ。
単体でも使える:
  python3 check_text.py 資料.deck.json
type と title だけの下書き（構成案。{"slides": [{"type": "kpi", "title": "…"}, …]}）も通せる。
本文の無いページは、見出しだけを調べる（ラベル・題名、語尾のそろい、同じ見出し）。
標準ライブラリだけで動く（Python 3.8 以上）。
"""
import json
import re
import sys
import unicodedata
from pathlib import Path

LEXICON = Path(__file__).resolve().parent.parent / "references" / "ai-smell-ja.md"

# 見出しが短いのが正常な型（ラベル・題名の見出しの検査をしない）。表紙・目次・章扉・Q&A・注記・最終ページ・引用
LABEL_OK_TYPES = {"cover", "section", "agenda", "faq", "notes", "closing", "quote"}
# 見出しのそろいを数えない型
NOT_BODY_TYPES = LABEL_OK_TYPES
# 列挙の数として数える項目（ページの中心に並べる項目の数。書き手が数を選べるもの）。
# 数えないもの: 中の項目（カードの中の points など）、データで数が決まるもの（費用の内訳・進捗・体制・表・グラフの値・
# スケジュール・ウォーターフォール・スイムレーン）、型で数がほぼ決まるもの（matrix・options・faq・quote・agenda）。
# compare は左右を 1 か所ずつ（2 か所）数え、venn は集まり（sets）を数える
ENUM_KEYS = {
    "summary": ["points"], "kpi": ["items"], "bullets": ["items"], "cards": ["items"],
    "tree": ["branches"], "process": ["steps"], "risks": ["items"], "next-actions": ["items"],
    "chart": ["points"], "compare": ["left.points", "right.points"], "figure": ["points"], "venn": ["sets"], "pyramid": ["layers"],
}
# 担当（owner）と期限（due）を必ず書く型
OWNER_DUE_TYPES = {"next-actions", "status"}
# 担当・期限で、空として数える書き方（記号だけ・TBD）。「未定」は利用者が「決まっていない」と答えたときの値なので数えない
NO_VALUE = re.compile(r"[—―\-－\s]*|TBD", re.IGNORECASE)
HEAD_KEYS = {"title", "lead", "subtitle"}
TABLE_KEYS = {"rows", "header"}
SKIP_KEYS = {"type", "confidential", "en", "number", "variant", "chart", "unit", "start", "end",
             "milestone", "status", "level", "score", "scores", "icon", "color", "illustration",
             "image"}
# 調べない項目: 引用と出典（利用者の言葉・他人の文。書き換えさせない）= quote の発言（quotes）・notes の出典（sources）、
# 発表者ノート（speaker_notes。話すための原稿で、話し言葉の決まりが違う。元の資料のノートを移したものは利用者の言葉）
QUOTED_KEYS = {"quotes", "sources", "speaker_notes"}
# 文の中の出典の書き出し（「出典：」「【出典】」など）。ここから後ろは調べない。全角・半角をそろえた文に当てる
SOURCE_MARK = re.compile(r"[【\[(〈《<]\s*(?:出典|出所|引用元|参考文献|参考資料|source)\s*[】\])〉》>]"
                         r"|(?:出典|出所|引用元|参考文献|参考資料|source)\s*:", re.IGNORECASE)
CONNECTIVES = ("また", "さらに", "加えて", "したがって", "そのため", "このように")
# 「★3」のように星の直後に数字が続くもの（評価制度の段階名など）は絵文字として数えない
EMOJI = re.compile("(?!★[0-9０-９])[\U0001F300-\U0001FAFF☀-➿⭐⭕✅❌❗‼⁉]")
DASH = re.compile("[—―]")
# 値の全体が記号だけ（表・進捗・費用などの空欄に書く「—」）。全角ダッシュとして数えない
BLANK_MARK = re.compile(r"[\s—―\-－‐]+")
POLITE_END = re.compile(r"(です|ます|ました|でした|ません|ください)[。.]?$")
# 見出しの終わりの句点・感嘆符・疑問符（語尾を比べる前に外す。全角・半角をそろえ、空白を消したあとの形）。
# 正規表現でなく rstrip で外す（「。」が長く続く見出しで遅くならないように）
END_MARKS = "。.!?"

# ラベル・題名の見出し（主張のない名詞句）。SKILL.md「見せる前に、見出しを確かめる」・writing-rules.md §2 の例と同じ形
# 1) 長さに関係なく題名とみなす終わり方と、見出しの全体（「失敗事例から学ぶ」は研修・講演の題名の決まった形）
TITLE_END = re.compile(r"(について|に関して|とは|に向けて|から学ぶ)$")
TITLE_WHOLE = {"まとめ", "はじめに", "おわりに", "結論", "概要", "補足", "参考"}
# 2) 題名の名詞。数字・読点・「は・が・も・を」・時や場所を表す「に・で・から・まで・へ」・「こそ・だけ」などの無い見出しが、
#    これで終われば題名とみなす（「〜の概要」「背景と課題」）。それらがあれば結論の文（「全社展開は2月の予定」
#    「人手不足が最大の課題」「3チーム・9名の体制」「年内に本番移行の予定」「現場主導の改善こそ最大の効果」）
TITLE_NOUNS = (
    "概要", "現状", "推移", "状況", "動向", "見通し", "予定", "一覧", "背景", "目的", "前提", "範囲", "内容", "詳細",
    "結果", "全体像", "構成", "流れ", "手順", "方法", "進め方", "考え方", "役割", "まとめ", "総括", "振り返り",
    "紹介", "説明", "報告", "お知らせ", "お願い", "比較", "分析", "検討", "整理", "課題", "問題点", "原因", "要因",
    "対策", "リスク", "体制", "方針", "計画", "施策", "取り組み", "取組", "効果", "メリット", "デメリット",
    "特長", "特徴", "ポイント", "スケジュール", "日程", "実績", "進捗", "提案", "費用", "見積もり", "見積り",
    "狙い", "ねらい", "違い", "扱い", "戦略", "予算", "予算案",
)
# 語の中のひらがなを助詞と数えないよう、決まった語は書き方をそろえてから見る（「見積もりの内訳」の「も」、「はじめての」の「は」）
SAME_WORDS = (("見積もり", "見積り"), ("ものづくり", "モノづくり"), ("子ども", "子供"), ("はじめて", "初めて"))
# 「3つの課題」「導入による5つのメリット」「3点の改善ポイント」「10点の改善提案」「今年度5点の重点施策」（数だけを足した題名）。
# 外してから数字の有無を見る。点数の「点」（「平均85点の理解度」「満足度4点の高評価」「評価4点の高水準」「スコア85点の高評価」
# 「4.5点の評価」）と点数の差（「前回比10点の改善」「NPS20点の向上」）は外さない（「平均」「〜度」（「年度」は除く）「評価」「スコア」の
# すぐ後ろの点、小数の点、「の改善・向上・増加・減少・アップ・ダウン」で見出しが終わる点は、数を数える「点」としない）。
# 「の上昇・低下」で終わる見出し（「前回比3点の上昇」）は、結果の語（RESULT_END）で終わるので、点を外しても指摘されない。ここには並べない
TITLE_COUNT = re.compile(r"(?<![0-9.])(?:[0-9]+(?:つ|個|項目)|(?<!平均)(?<![^年]度)(?<!評価)(?<!スコア)[0-9]+点"
                         r"(?!の(?:改善|向上|増加|減少|アップ|ダウン)$))の")
# 期間・回の数字（「第3四半期の」「2025年度の」「2025年4月の」「4月の」「Q3の」「第1フェーズの」）。
# 外してから数字の有無を見る（期間の数字は結論の数字ではない。「4月に全社展開」の「に」は残るので結論のまま）
PERIOD_OF = re.compile(r"(?:第[0-9]+(?:四半期|期|フェーズ|段階|弾|回)|[0-9]{4}年(?:度|[0-9]{1,2}月)?(?:上期|下期|上半期|下半期)?"
                       r"|[0-9]{4}/[0-9]{1,2}|[0-9]{1,2}月|Q[1-4]|[1-4]Q|[12]H|H[12]|FY[0-9]{2,4})の")
# 数字のあとの単位（これが続く数は、項目の番号でなく量。「3.2 億円」「1.5 倍」「10.5 件」。HEAD_NO で使う）
NUM_UNIT = r"(?![0-9]|[億万千百倍%割円件人名社分秒日年歳度点個回]|時間|か月|ヶ月|カ月|ケ月|ポイント|pt|[KMGT]B)"
# 終わりの括弧書き。中に期間（PAREN_PERIOD）と n= のほかの数字が無いときだけ外す。数字の無い括弧書き（「（税抜）」「（案）」）も外す
# （「売上推移（2025年度）」「売上推移（2025年1〜3月）」「在庫の状況（4月1日時点）」「売上推移（2025/4〜2026/3）」
# 「売上推移（直近5年）」「満足度調査の結果（n=1,200）」「費用の内訳（税抜）」）。
# 「コスト削減（年間300万円）」「売上増加（前年比+12%）」の括弧の数字は結論の数字なので残す。
# 期間を外した残りが結果の語（PAREN_CLAIM）で終われば、期間と結論の括弧書きなので残す
# （「本番移行（4月1日完了）」「売上増加（過去3年で最高）」「売上推移（10/1時点で目標超え）」）。
# 結果の語の後ろには、次のものをこの順に付けてよい（どれも無くてよい）。
# 1. 「中」「済」「済み」「益」「記録を」（「稼働中」「完了済」「完了済み」「過去最高益」「最多記録を更新」）。
# 2. 2 つ目の語（更新・記録・予定・決定・確定・合意・確認・延期・前倒し・見送り・中止・遅れ・遅延・困難・断念・終了）。
#    前に助詞（を・が・で・に・は・も・へ・には・では・にて・ならずに）と「大きく」「大幅に」を、後ろに「中」「済」「済み」を付けてよい
#    （「過去最高を大きく更新」「開始を見送り」「完了が大幅に遅延」「完了には遅れ」「開始で合意済み」「稼働終了」）。
# 3. ひらがな 8 字まで（「した」「しました」「する」「となる」「されました」「できず」「できていません」など。
#    「本番移行（4月1日に完了しました）」「受注（2025年度 目標を超えた）」「新制度（2026年4月 施行されました）」）。
#    ただし「の」で始まるもの（「最大のとき」）と、「もの・こと・ところ・まで・から・より・ため・の」で終わるもの
#    （「稼働するもの」「開始までにやること」「完了したところ」「開始から」）は結論とみなさない。
# 4. 「予定・見込み・見込・見通し」（前に「の」を挟んでもよい。後ろに「なし」「無し」を付けてよい）か「へ」。そのあとに「です」「でした」
#    （「本番移行（4月1日完了予定）」「新機能の提供（2026年2月 開始する予定）」「新システム（4月 稼働へ）」
#    「新サービス（2026年4月 開始の見込みなし）」「本番移行（4月1日 完了の見込みです）」）。
# 5. 区切り（「、」「,」「・」「。」「!」）か「ても」のあとの、次の語で終わる 20 字まで。ゼロ・なし・無し・どおり・通り・好調・順調・
#    堅調・好評・前倒し・軽微・無事故・増収増益・未達・延期・遅延・遅れ・増・減・運用中（「本番移行（4月1日完了、障害なし）」
#    「システム統合（2025年12月 完了、予定どおり）」「本番移行（4月1日完了。障害なし）」「新サービス（10月1日開始、申込好調）」
#    「本番移行（4月1日 完了しても遅延なし）」）。20 字までにするのは、長い入力で遅くならないため。
# 区切りのあとがほかの語で終わるもの（「応答時間（2025年10月 最大、平均）」「処理件数（2025年12月 最大、集計中）」）は
# 結論とみなさない。終わりの「!」「。」は付いてよい。
# 結果の語は括弧の終わりにあるときだけ見る。語の途中にあるもの
# （「対象システム一覧（2026年4月稼働分）」「KPIの状況（2025年度 達成率）」「気温の推移（2025年8月 最高気温）」）は
# データの説明の括弧書きなので外す。
# 期間を外した残りが結果の語を含まないときは、区切り・助詞とデータの説明の語（PAREN_DESC）だけでできているときだけ外す
# （「売上推移（2025年度 速報）」「問い合わせ件数（2025年度、月別）」「満足度調査の結果（2025年10月に実施）」
# 「売上推移（2025年度は見込み）」は外す）。ほかの語があれば結論とみなして残す（「売上推移（2025年度は増収）」
# 「新会社（2026年4月 設立）」「問い合わせ件数（4月がピーク）」は指摘しない）。一覧に無いデータの説明の語も残すので、
# 題名の見出しを見逃す（「売上推移（2025年度 抜粋）」「売上推移（2025年度 国内）」。誤って指摘するより、見逃すほうがよい）。
# 期間と空白を除き、括弧も含めて 40 字より長い括弧書きは、PAREN_DESC を当てずに残す（遅くならないように）。
# 結果の語を含む残りは PAREN_CLAIM の形に合わなければ外すので、ほかの語が続く結論は指摘する（「工場の設備（2025年度 稼働率が改善）」）。
# 「対象・全社・全社員・適用・実施」「〜部」だけでできた結論（「在宅勤務手当（2026年4月から全社員が対象）」）も、データの説明として外す。
# 期間の無い括弧書きは、数字が無ければ外す（「費用の内訳（税抜）」「業務フローの全体像（イメージ）」「夜間の問い合わせ件数の推移（最大）」
# 「業務改善の取り組み（コスト削減）」は外して指摘する）。ただし、中が文（助詞「は・が・を・も」がある）か結論の語で終わるもの
# （「問い合わせ件数（減少傾向）」「監査結果（重大な指摘なし）」「顧客満足度（全項目で向上）」）は、PAREN_DESC の語だけ
# （「活動報告（営業部が作成）」）でなければ残す（paren_is_data）
TRAIL_PAREN = re.compile(r"\([^()]*\)$")
# 結果の語（PAREN_CLAIM と、PAREN_PERIOD の年/月のあとに来てよいものの両方で使う）
PAREN_RESULT = r"完了|達成|施行|開始|最高|最多|最大|最少|最低|超え|突破|稼働"
PAREN_CLAIM = re.compile(r"(?:" + PAREN_RESULT + r")(?:中|済み?|益|記録(?=を))?"
                         r"(?:(?:には|では|にて|ならずに|[をがでにはもへ])?(?:大きく|大幅に)?(?:更新|記録|予定|決定|確定|合意|確認|延期|前倒し|見送り|中止|遅れ|遅延|困難|断念|終了)(?:中|済み?)?)?"
                         r"(?:(?!の)[ぁ-ゖ]{1,8}(?<!もの)(?<!こと)(?<!ところ)(?<!まで)(?<!から)(?<!より)(?<!ため)(?<!の))?"
                         r"(?:の?(?:予定|見込み?|見通し)(?:なし|無し)?|へ)?(?:です|でした)?"
                         r"(?:(?:[、,・。!]|ても)[^()]{0,20}(?:ゼロ|なし|無し|どおり|通り|好調|順調|堅調|好評|前倒し|軽微|無事故|増収増益|未達|延期|遅延|遅れ|増|減|運用中))?"
                         r"[!。]?\)$")
# データの説明の括弧書き（期間を外した残りが、区切り・助詞と、次の語だけのもの。paren_is_data）。
# 語は 1 つずつ「(?=(…))\1」で取り、取り直さない（語の切り方を何通りも試して遅くならないように）。前の語から試すので、
# ほかの語で始まる長い語は、その語より前に置く（「計画比」は「計画値?」より前。後ろに置くと「計画」で取られて通らない）
PAREN_DESC = re.compile(r"(?:(?=([^\s、,・:：()別]{1,6}別|[^\s、,・:：()]{1,5}(?:部|課|室|班|チーム)|にて|における|から|まで|より"
                        r"|時点|現在|以[降後前]|[上中下]旬|[上下]半?期|期[中末]?|末|付け?|版|号|実績値?|見込み?|見通し|予定|予測"
                        r"|計画比|計画値?|目標値?|基準|締め|集計中?|実施|調査|結果|速報値?|確報値?|暫定値?|確定値?|累計|単月|月次|年次|作成|発行|策定"
                        r"|更新|改[定正訂編]後?|制定|適用|公表|発表|公開|リリース|分|間|vs|平均|中央値|合計|内訳|推移|比較|前年同?月?比|予算比|予算案?"
                        r"|当初|修正後?|税抜き?|税込み?|単位|[億万千百]*(?:円|ドル)|対象|全社員|全社|全体|案|仮|素案|続き|試算|概算"
                        r"|参考値?|数値|データ|ごろ|頃|含む|入社|次|[にはのでとへをが]|[\s\-‐–—―−ー〜~/.・,、:：()]|後|前|時))\1)*", re.IGNORECASE)
# 年（「2025年度」「2025年」。続く月と日は下の月の枝で外す）、年/月（「2025/4」「2025.4」「2025/12/1」）、年だけ（「2021-2025」）、
# 月と日（「4月」「4〜6月」「4月1日」）、時点の月/日（「10/1時点」「10/1現在」）、直近・過去の年数（「直近5年」「過去6か月」）、
# 四半期・半期（「第3四半期」「Q1」「2Q」「1H」「H2」）、n=。
# 年/月は、あとに来てよいものが続くときだけ外す（見出しの空白は先に消すので、「2025.4 vs 2025.10」は「vs」が続く形になる）。
# 来てよいものは次のとおり。
# 区切り（「-」「〜」「~」「/」「.」「・」「,」「、」など）と括弧の終わり。ひらがな（「2025.10に実施」「2025.4と2025.10」「2025.4より」）。
# 「vs」。期間とデータの説明の語（「時点・現在・以降・以後・以前・前後・上旬・中旬・下旬・期・末・付・版・実績・見込・見通し・予定・予測・
# 基準・締め・集計・実施・調査・速報・確報・暫定・確定・累計・単月・作成・発行・策定・更新・改定・改正・改訂・改編・制定・適用・公表・
# 発表・公開・リリース」。「売上の推移（2025.4見通し）」は外す）。
# 結果の語（PAREN_RESULT。「2026.4稼働分」は外し、「2026.4稼働」は残った「稼働」で結論とみなす）。「2025/12分」の「分」。
# 単位が続く数（「2034.6億円」「1950.2百万円」「2034.6t」「1980.5kg」「2033.4MWh」「2034.5ケース」）は外さない。
# 一覧に無い語が続く年/月（「2025.4号」「2026.4導入」）も外さない（見逃す。見つけたら語を一覧と title_examples に足す）。
# 「2025.12分」の「分」は時間の単位（「停止時間（2025.5分）」）と見分けられないので外さない。「2025.12月分」は、年と月を
# 下の枝で外す
PAREN_PERIOD = re.compile(r"FY[0-9]{2,4}|[0-9]{4}年度?|(?:19|20)[0-9]{2}[./][0-9]{1,2}(?:[./][0-9]{1,2})?"
                          r"(?=[-‐–—―−ー〜~/.・,、)]|[ぁ-ゖ]|[vV][sS]|時点|現在|以[降後前]|前後|[上中下]旬|期|末|付|版"
                          r"|実績|見込|見通し|予定|予測|基準|締め|集計|実施|調査|速報|確報|暫定|確定|累計|単月|作成|発行|策定|更新|改[定正訂編]"
                          r"|制定|適用|公表|発表|公開|リリース|" + PAREN_RESULT + r"|(?<=/[0-9])分|(?<=/[0-9]{2})分)"
                          r"|(?:19|20)[0-9]{2}(?![0-9])(?=\s*(?:[-〜~/.・,)]|$))"
                          r"|[0-9]{1,2}(?:\s*[-〜~]\s*[0-9]{1,2})?月(?:[0-9]{1,2}日)?|[0-9]{1,2}/[0-9]{1,2}(?=\s*(?:時点|現在))"
                          r"|(?:直近|過去)[0-9]+(?:年|[かヶカケ]月)"
                          r"|第[0-9]+四半期|Q[1-4]|[1-4]Q|[12]H|H[12]|[nN]\s*=\s*[0-9,]+")
# 見出しの頭の章・項目の番号（「第2章 現状分析」「1. 背景」「(3)」「II. 課題」「【第2部】」）。外してからラベル・題名かを見る。
# 「1.5倍」は外さない
CHAPTER_NO = re.compile(r"^(?:第[0-9]+[章部節]|[0-9]+[.)](?![0-9])|\([0-9]+\)|[IVX]+[.)](?![0-9])|【第?[0-9]+[章部節]?】)")
# 見出しの頭の、空白か区切りで分けた項目の番号（「1.1 調査の目的」「フェーズ1の概要」「STEP1：現状の把握」「Phase 2 の実施計画」）。
# 空白を消す前に外す。項目の番号は 1〜2 桁の数だけにする（年から始まる日付「2025-12-01 本番移行」「2026.4.1 新制度スタート」は外さない。
# 月.日・月-日の日付「12.10 本番移行」「4.1 新店舗オープン」は、番号「4.1 背景」と見分けられないので外す）。
# 単位が続くもの（「3.2 億円の削減」「1.5 倍に増加」「10.5 件の改善」「1.2 人月の削減」）は外さない（NUM_UNIT）
HEAD_NO = re.compile(r"^(?:[0-9]{1,2}(?:[.\-][0-9]{1,2})+\.?\s+" + NUM_UNIT +
                     r"|(?:phase|step|フェーズ|ステップ)\s*[0-9]+\s*(?:[:.)]\s*|の|\s+))", re.IGNORECASE)
# 見出しの頭と終わりの、空白で分けた期間（「2026年度 事業計画」「FY2026 営業戦略」「2026.4 事業計画」「第2四半期 業績概要」
# 「売上高の推移 2021-2025」）。頭の期間の後ろに単位の字や数字が続いても外す（「FY2026 年間計画」「2026年度 3つの重点施策」。
# 残った数字は、ほかの見出しと同じに見る）。ただし年.月の形（「2026.4 」）は、後ろに金額か数の単位が続けば外さない
# （「2034.6 億円の投資計画」「1980.5 万円の予算」「2034.6 ドルの予算」「2034.6 万人の来場計画」は、期間でなく量）。
# 「兆・億・万・千・百」は、後ろに「円・ドル」が続くときと、「億・万・千・百」のあとに「人・件・台・個・社・名・回」が続くときだけ
# 単位とみなす（「2026.4 千葉支店の体制」「2026.4 百貨店事業の計画」は外す）。「円・ドル」のあとに
# 「高・安・滑・卓・満・建・円・ドル・形・借款・相場・の為替」か、「・」と通貨の名前（ドル・円・ユーロ・元・ポンド）が続くものは
# 単位とみなさない（「2026.4 円高対策」「2026.4 円滑な移行の手順」「2026.4 円建て取引の方針」「2026.4 ドル円相場の見通し」
# 「2026.4 円形劇場の改修計画」「2026.4 円借款の供与計画」「2026.4 円の為替相場の見通し」「2026.4 円・ドル相場の見通し」は外す。
# 一覧に無い通貨の名前が続くもの（「2026.4 円・人民元相場の見通し」）は見逃す）。
# 「人・件・台・個・社・名・回」のあとに「体制」が続くものも単位とみなさない（「2026.4 千人体制への移行計画」は外す）。
# 「円・ドル」「人・件」などのあとに、上の一覧に無い語が続くものは、単位とみなして外さないので、題名の見出しを見逃す
# （「2026.4 円山動物園の改修計画」「2026.4 円グラフの改訂方針」「2026.4 ドル箱路線の見直し計画」
# 「2026.4 円とドルの相場の見通し」「2026.4 円/ドル相場の見通し」「2026.4 円金利の見通し」「2026.4 千人規模の採用計画」
# 「2026.4 百人規模の採用計画」「2026.4 万人単位の動員計画」「2026.4 億円単位の投資計画」）。
# 反対に、ここに無い単位の量（「1999.8 万トンの出荷計画」「2030.5 万kWの発電計画」）は、期間とみなして外すので、
# 題名と誤って指摘する。
# 題名の名詞で終わるか（is_title_phrase）を見るときだけ外す。短いラベルか（is_label）を見るときは外さない
# （「2026年4月 本番稼働」「FY2027 上場」「全社展開 2026年度」は、期間と結論の見出しでラベルではない）
HEAD_PERIOD = re.compile(r"^(?:FY[0-9]{2,4}|(?:19|20)[0-9]{2}[./][0-9]{1,2}"
                         r"(?=\s+(?![兆億万千百]*(?:円|ドル)(?![高安滑卓満建円]|相場|ドル|形|借款|の為替|・(?:ドル|円|ユーロ|元|ポンド))"
                         r"|[億万千百]+(?:人|件|台|個|社|名|回)(?!体制)))"
                         r"|[0-9]{4}年(?:度|[0-9]{1,2}月)?(?:上期|下期|上半期|下半期)?|第[0-9]+四半期)\s+",
                         re.IGNORECASE)
TAIL_PERIOD = re.compile(r"\s+(?:FY)?(?:19|20)[0-9]{2}(?:年度?)?(?:\s*[-〜~]\s*(?:FY)?[0-9]{2,4}(?:年度?)?)?$")
# 頭の丸数字・ローマ数字の番号（「①現状」「Ⅱ 課題」）。全角・半角をそろえる前に外す
# （そろえると「1現状」「II課題」になり、数字の入った見出しと見分けられない）
CIRCLED_NO = re.compile("^[\u2460-\u2473\u24ea\u24f5-\u24fe\u2776-\u2793\u3251-\u325f\u32b1-\u32bf"
                        "\u2160-\u217f]+" r"[.)．）:：、]?\s*")
CLAIM_MARKS = set("はがもを、,。")
# 結論の文の印になる語（「現場主導の改善こそ最大の効果」「夜間対応だけ未達」「夜間のみ増加」）。
# 「だけの」「のみの」は名詞をつなぐだけ（「軸の名前だけのマトリクス」）なので数えない。
# 「いただける」の「だけ」（「ご利用いただける範囲」）も数えない
CLAIM_WORDS = re.compile(r"こそ|(?<!た)だけ(?!の)|のみ(?!の)|しか")
# 名詞をつなぐだけの「に・で・から・まで・へ」（「全社展開に向けた課題」「夜間対応における課題」「利用者からの要望」
# 「受付から完了までの流れ」）。
# 外したあとに「に・で・から・まで・へ」が残れば、時や場所を表す語で、結論の文とみなす（「年内に本番移行の予定」
# 「来月から全拠点で試行の予定」）
LINKING = re.compile(r"(?:から[^はがをもにで、,]{1,12}?までの|における|に於ける|に向けた|に向けて|に関する|に対する"
                     r"|に対して|についての|に伴う|による|によって|に基づく|にあたって|に当たって|に係る|にかかる|にとっての|での|からの|までの|への)")
PLACE_TIME = re.compile(r"に|で|から|まで|へ")
# 3) 12 文字までの短いラベル（「課題」「売上推移」）。助詞・数字・読点を含むもの、言い切りの形・結果の語で終わるものは除く
LABEL_PARTICLES = set("はがをにでへも")   # 「と」は数えない（「背景と課題」「まとめ」もラベルとして拾う）
PREDICATE_END = ("。", "る", "た", "い", "す", "だ")
# 結果を言い切る語（「コスト半減」「受注目標達成」「影響なし」「B案推奨」は短くても結論）。程度や結果の決まった語だけにする。
# 後ろに「傾向・基調・見込み・見通し」が付いても結論（「達成の見込み」「黒字化の見通し」）
RESULT_END = re.compile(
    r"(半減|倍増|急増|急減|激増|激減|微増|微減|純増|純減|悪化|低下|上昇|下落|達成|未達|完了|開始|終了|"
    r"決定|確定|採用|中止|延期|継続|見送り|成功|失敗|好調|不調|堅調|順調|横ばい|回復|黒字|赤字|黒字化|"
    r"最高|最低|最大|最小|最多|最少|最良|最適|ゼロ|不要|必要|可能|不可|推奨|優位|前倒し|遅れ|遅延|集中|不足|"
    r"超過|突破|到達|合格|承認|急務|必須|十分|不十分|同等|並み|済み|なし|無し|あり|有り)(?:の?(?:傾向|基調|見込み|見通し))?$")
# 目標や向きを表す語（「業務改善」「コスト削減」「品質向上」「販路拡大」「売上増加」は、目指すことの名前でラベル）。
# 「増加傾向」「改善の見込み」「回復の見通し」のように、傾向・基調・見込み・見通しが付けば結論とみなす
GOAL_TREND_END = re.compile(r"(増|減|増加|減少|改善|向上|低減|削減|拡大|縮小|短縮|強化|解消|解決|定着|一本化)"
                            r"の?(傾向|基調|見込み|見通し)$")
# 結果の語で終わる決まった名前（「新卒採用」「申請・承認」「事業継続」は活動や手続きの名前でラベル。「B案採用」「予算承認」は結論）。
# LABEL_ALONE は、それだけの見出しのときにラベルとみなす語
LABEL_COMPOUNDS = ("新卒採用", "中途採用", "人材採用", "経験者採用", "申請・承認", "稟議・承認", "申請承認",
                   "事業継続", "全体最適", "部分最適")
LABEL_ALONE = ("採用", "承認")
# 半角カナの濁点・半濁点（前の字とまとめて全角にする: ｶﾞ → ガ）
VOICED_MARKS = "\uff9e\uff9f\u3099\u309a"


def fold(s):
    """全角・半角のゆれをそろえる（NFKC。英数字・記号は半角、カタカナは全角）。"""
    return unicodedata.normalize("NFKC", s)


def fold_with_index(s):
    """fold した文字と、その 1 文字ずつが元の文字のどこから来たか（始まりと終わりの位置）を返す。
    指摘の文には、利用者が書いたとおりの文字を出すため。"""
    out, starts, ends = [], [], []
    i = 0
    while i < len(s):
        j = i + 1
        while j < len(s) and s[j] in VOICED_MARKS:
            j += 1
        n = fold(s[i:j])
        out.append(n)
        starts.extend([i] * len(n))
        ends.extend([j] * len(n))
        i = j
    return "".join(out), starts, ends


def load_lexicon(path=LEXICON):
    """ai-smell-ja.md の表から、確度「高」の語を (正規表現, 語, 範囲, 言い換え) で返す。
    普通の語の正規表現は、全角・半角をそろえた文（fold）に当てる形で作る。"""
    words = []
    text = Path(path).read_text(encoding="utf-8")
    in_table = False
    for line in text.splitlines():
        if line.startswith("## "):
            in_table = line.strip() == "## 語の一覧"
            continue
        if not in_table or not line.startswith("|"):
            continue
        cols = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cols) < 5 or cols[1] != "高":
            continue
        word, _, scope, _, hint = cols[:5]
        if word == "<絵文字>":
            rx = EMOJI
        elif word == "<全角ダッシュ>":
            rx = DASH
        else:
            rx = re.compile(".{0,20}?".join(re.escape(fold(p)) for p in re.split("[〜～]", word)))
        words.append((rx, word.strip("<>"), scope, hint))
    return words


def plain(s):
    return s.replace("**", "").strip()


def one_line(s):
    """指摘の文に出す見出し（改行を含む空白の続きは 1 つの空白にする）。
    「\\s*\\n\\s*」で置き換えると、改行の無い長い空白の続きで遅くなるので、空白の続きごとに見る。"""
    return re.sub(r"\s+", lambda m: " " if "\n" in m.group(0) else m.group(0), plain(s))


def strings(slide):
    """ページの文字を (種類, 文字) で返す。種類は head / body / table。引用と出典（QUOTED_KEYS）は返さない。"""
    out = []

    def walk(v, kind):
        if isinstance(v, str):
            if v.strip():
                out.append((kind, plain(v)))
        elif isinstance(v, list):
            for x in v:
                walk(x, kind)
        elif isinstance(v, dict):
            for k, x in v.items():
                if k in SKIP_KEYS:
                    continue
                walk(x, "table" if k in TABLE_KEYS or kind == "table" else kind)

    for k, v in slide.items():
        if k in SKIP_KEYS or k in QUOTED_KEYS:
            continue
        if k in TABLE_KEYS:
            walk(v, "table")
        elif k in HEAD_KEYS or (slide.get("type") == "cover" and k == "badge"):
            walk(v, "head")
        else:
            walk(v, "body")
    return out


def sentences(text):
    return [s for s in re.split(r"[。\n]", text) if s.strip()]


def get_path(d, dotted):
    for part in dotted.split("."):
        if not isinstance(d, dict):
            return None
        d = d.get(part)
    return d


def title_text(title):
    """見出しを比べる形にする（強調の印・改行と空白・終わりの句点などを外し、全角・半角をそろえる）。"""
    return re.sub(r"\s+", "", fold(plain(title))).rstrip(END_MARKS)


def title_body(title, periods=True):
    """ラベル・題名かを見る部分（頭の章や項目の番号「第2章」「1.」「(3)」「①」「Ⅱ」「1.1 」「フェーズ1の」を外し、
    決まった語の書き方をそろえる）。periods=True なら、頭と終わりの空白で分けた期間「2026年度 」「 2021-2025」も外す
    （is_title_phrase だけ。is_label は外さない）。"""
    # 続いた空白は 1 つにまとめる（TAIL_PERIOD が長い空白の続きで遅くならないように）
    t = re.sub(r"\s+", " ", fold(CIRCLED_NO.sub("", plain(title).strip()))).strip()
    t = HEAD_NO.sub("", t)
    if periods:
        t = TAIL_PERIOD.sub("", HEAD_PERIOD.sub("", t))
    t = CHAPTER_NO.sub("", title_text(t))
    for a, b in SAME_WORDS:
        t = t.replace(a, b)
    return t


def paren_is_data(rest, had_period):
    """数字の無い括弧書き（rest。期間を外した残り）が、データの説明だけか（外してよいか）。had_period: 期間を外したか。
    期間の無い括弧書き（「（税抜）」「（案）」「（イメージ）」「（最大）」）は外す。ただし、中が文か結論の語で終わるもの
    （「（減少傾向）」「（重大な指摘なし）」）は、PAREN_DESC の語だけでなければ残す。
    期間を外したもので、結果の語（PAREN_RESULT）を含むものは、PAREN_CLAIM で見る。含まないものは、区切り・助詞と
    データの説明の語（PAREN_DESC）だけでできているときだけ外す（「（2025年度は増収）」「（4月がピーク）」は残す。
    誤って指摘するより、見逃すほうがよい）。括弧も含めて 40 字より長いもの（rest の長さ）は、PAREN_DESC を当てずに残す
    （遅くならないように）。"""
    if not had_period:
        # 括弧の中が文（助詞「は・が・を・も」がある）か、結論の語で終わるもの（「（減少傾向）」「（指摘事項なし）」
        # 「（全項目で向上）」）は、データの説明の語だけ（PAREN_DESC。「（営業部が作成）」）でなければ残す。
        # 「（最大）」「（税抜）」「（イメージ）」「（コスト削減）」は外す
        inner = rest[1:-1]
        claim = (re.search("[はがをも]", inner) or GOAL_TREND_END.search(inner)
                 or (RESULT_END.search(inner) and not RESULT_END.fullmatch(inner))
                 or re.search(r"[ぁ-ゖ](?:増|減|増加|減少|改善|向上|低減|削減|拡大|縮小|短縮|強化|解消|定着)$", inner))
        return not claim or (len(rest) <= 40 and bool(PAREN_DESC.fullmatch(rest)))
    if re.search(PAREN_RESULT, rest):
        return not PAREN_CLAIM.search(rest)
    return len(rest) <= 40 and bool(PAREN_DESC.fullmatch(rest))


def without_periods(t):
    """数字の有無を見る前に、期間の数字（「4月の」「2025年度の」）・数だけの「3つの」と、終わりの括弧書きのうち
    期間とデータの説明だけのもの（期間の無い補足の括弧書きを含む。paren_is_data）を外す。"""
    m = TRAIL_PAREN.search(t)
    if m:
        rest = PAREN_PERIOD.sub("", m.group(0))
        # 「（年間300万円）」は結論の数字、「（4月1日完了）」「（過去3年で最高）」「（2025年度は増収）」は期間と結論なので残す
        if not re.search(r"[0-9]", rest) and paren_is_data(rest, rest != m.group(0)):
            t = t[:m.start()]
    return TITLE_COUNT.sub("", PERIOD_OF.sub("", t))


def is_claim_like(t):
    """結論の文の印（「こそ・だけ」など）があるか。"""
    return bool(CLAIM_WORDS.search(t))


def is_label(title):
    """12 文字までの短いラベル（「課題」「売上推移」「背景と課題」「業務改善」「4月の進捗」）。
    英語の語と語の間の空白は 1 文字と数える（「Sales doubled」は 13 文字で、短い結論として扱う）。
    空白で分けた頭と終わりの期間は外さず、数字として残す（「2026年4月 本番稼働」「会員数 2000」は指摘しない）。"""
    t = without_periods(title_body(title, periods=False))
    gaps = len(re.findall(r"(?<=[A-Za-z])\s+(?=[A-Za-z])", fold(plain(title))))
    name = t in LABEL_ALONE or t.endswith(LABEL_COMPOUNDS)
    return (0 < len(t) + gaps <= 12 and not (set(t) & LABEL_PARTICLES) and not re.search(r"[0-9、,]", t)
            and not re.search("から|まで", LINKING.sub("", t)) and not is_claim_like(t)
            and not t.endswith(PREDICATE_END)
            and (name or (not RESULT_END.search(t) and not GOAL_TREND_END.search(t))))


def is_title_phrase(title):
    """主張のない題名（「〜について」「〜とは」「まとめ」「〜の概要」「情報セキュリティ対策の実施状況」）。"""
    t = title_body(title)
    if TITLE_END.search(t) or t in TITLE_WHOLE:
        return True
    t = without_periods(t)
    if RESULT_END.search(t) or GOAL_TREND_END.search(t):   # 「改善の見通し」「黒字化の見通し」は結論
        return False
    noun = next((n for n in sorted(TITLE_NOUNS, key=len, reverse=True) if t.endswith(n)), None)
    if noun is None:
        return False
    head = t[:-len(noun)]   # 題名の名詞より前（「見積もり」の「も」を助詞と数えないため）
    if set(head) & CLAIM_MARKS or is_claim_like(head):
        return False
    if PLACE_TIME.search(LINKING.sub("", head)):   # 時や場所を表す「に・で・から」など（「年内に本番移行の予定」）
        return False
    return not re.search(r"[0-9]", t)


def slides_of(deck):
    """deck のページの一覧。ページの一覧だけを書いた下書き（[{…}, …]）も受け付ける。読めない形は空。"""
    slides = deck.get("slides") if isinstance(deck, dict) else deck
    return slides if isinstance(slides, list) else []


def find_words(words, kind, text, found):
    """確度「高」の語を探し、(語, 見つけた所の文字, 言い換え) を返す。found: このページで見つけた語（同じ語は 1 回だけ）。"""
    folded, starts, ends = fold_with_index(text)
    cut = SOURCE_MARK.search(folded)
    if cut:   # 「出典：」から後ろは調べない
        folded = folded[:cut.start()]
        text = text[:starts[cut.start()]]
    hits = []
    for rx, word, scope, hint in words:
        if word in found or (scope == "head" and kind != "head"):
            continue
        if word in ("全角ダッシュ", "絵文字"):
            if kind == "table" or (word == "全角ダッシュ" and BLANK_MARK.fullmatch(text)):
                continue   # 表の中と、値が「—」だけの欄（空欄の印）は数えない
            m = rx.search(text)
            shown = m.group(0) if m else ""
        else:
            m = rx.search(folded)
            shown = text[starts[m.start()]:ends[m.end() - 1]] if m and m.end() > m.start() else ""
        if m:
            found.add(word)
            hits.append((word, shown, hint))
    return hits, folded


def check(deck, lexicon=None, same_titles=False):
    """文面の指摘の一覧（文字列）を返す。
    same_titles: True なら、同じ見出しのページと見出しの無い本文ページも調べる（単体で動かすとき。
    作成のときは build_pptx.py が「確認が必要な点」に出すので False のまま）。"""
    words = load_lexicon() if lexicon is None else lexicon
    notes = []
    titles = []      # (枚目, 見出し) 本文の型だけ
    enum_counts = []  # (枚目, 個数)
    seen = {}        # 見出し（比べる形）→ 最初に出た枚数
    conn = 0
    for i, s in enumerate(slides_of(deck), start=1):
        if not isinstance(s, dict):
            continue
        t = s.get("type", "")
        # 型名は build_pptx.py と同じ形にそろえる（単体で動かしたときも Next_Actions などを見る）
        t = t.strip().lower().replace("_", "-") if isinstance(t, str) else ""
        where = f"{i}枚目（{t}）: "
        found = set()
        for kind, text in strings(s):
            hits, folded = find_words(words, kind, text, found)
            for word, shown, hint in hits:
                what = "が残っています" if word == "（仮）" else "は機械的に見えます"
                notes.append(f"{where}「{shown}」{what}。{hint}")
            if kind != "table":
                conn += sum(1 for sen in sentences(folded) if sen.lstrip().startswith(CONNECTIVES))
        title = s.get("title")
        has_title = isinstance(title, str) and bool(title_text(title))
        if has_title and t not in NOT_BODY_TYPES:
            titles.append((i, title_text(title)))
            if is_label(title):
                notes.append(f"{where}見出し「{one_line(title)}」がラベルのままです。結論を言い切る文にしてください")
            elif is_title_phrase(title):
                notes.append(f"{where}見出し「{one_line(title)}」が題名のままで、主張がありません。"
                             "結論を言い切る文にしてください（例:「売上の推移」→「売上は3期連続で増加」）")
        if same_titles and t != "closing":
            if not has_title:
                if t not in ("cover", "section"):
                    notes.append(f"{where}見出し（title）がありません。本文ページには見出しを書いてください")
            elif title_text(title) in seen:
                notes.append(f"{where}見出しが {seen[title_text(title)]}枚目と同じです。ページごとに違う見出しにしてください")
            else:
                seen[title_text(title)] = i
        if t in OWNER_DUE_TYPES and isinstance(s.get("items"), list):
            # 文字列だけの項目も 1 行として数える（担当・期限の欄が無いまま描かれるため）
            rows = [it if isinstance(it, dict) else {} for it in s["items"]
                    if isinstance(it, dict) or (isinstance(it, str) and it.strip())]
            no_owner = sum(1 for it in rows if NO_VALUE.fullmatch(fold(plain(str(it.get("owner", "") or "")))))
            no_due = sum(1 for it in rows if NO_VALUE.fullmatch(fold(plain(str(it.get("due", "") or "")))))
            ask = ("（「—」や TBD だけの行も数えます）。利用者に選択式で確かめてから書いてください（SKILL.md「推測の確認」）。"
                   "「決まっていない」と答えられたときだけ「未定」と書きます")
            if no_owner:
                notes.append(f"{where}担当が空の行が {no_owner} 行あります{ask}")
            if no_due:
                notes.append(f"{where}期限が空の行が {no_due} 行あります{ask}")
        for key in ENUM_KEYS.get(t, []):
            v = get_path(s, key)
            if isinstance(v, list) and len(v) >= 2:
                enum_counts.append((i, len(v)))

    # 資料全体のそろい
    if len(titles) >= 4:
        polite = [n for n, tt in titles if POLITE_END.search(tt)]
        if len(polite) * 2 >= len(titles):
            notes.append(f"資料全体: 本文の見出し {len(titles)} 枚のうち {len(polite)} 枚が「です・ます」で終わっています。"
                         "見出しは言い切り・体言止めを中心にしてください")
    run, prev = [], None
    for n, tt in titles + [(None, None)]:   # 最後の (None, None) で、続いている語尾を締める
        end = tt[-2:] if tt is not None else None
        if end is not None and end == prev:
            run.append(n)
            continue
        if len(run) >= 3:
            notes.append(f"資料全体: {run[0]}〜{run[-1]}枚目の見出しが同じ語尾（「…{prev}」）で続いています。文の形を変えてください")
        run, prev = [n], end
    threes = sorted({n for n, c in enum_counts if c == 3})
    n_threes = sum(1 for _, c in enum_counts if c == 3)
    if len(enum_counts) >= 4 and n_threes * 10 >= len(enum_counts) * 7:
        pages = "・".join(str(n) for n in threes[:10]) + "枚目" + ("ほか" if len(threes) > 10 else "")
        notes.append(f"資料全体: 列挙 {len(enum_counts)} か所のうち {n_threes} か所が 3 個です（{pages}）。"
                     "数は内容の重さで 2〜4 に決め、毎回 3 点にそろえないでください")
    if conn >= 4:
        notes.append(f"資料全体: 文頭の接続詞（また・さらに・そのため など）が {conn} 回あります。大半は消しても意味が通ります")
    return notes


def console_utf8():
    """日本語版 Windows でも、指摘の文（「—」や絵文字を含む）で止まらないよう、出力を UTF-8 にする
    （slidekit.console_utf8 と同じ。このファイルは標準ライブラリだけで動かすので、ここにも置く）。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def main():
    console_utf8()
    if len(sys.argv) != 2:
        print(__doc__)
        return 0
    path = Path(sys.argv[1])
    try:
        # utf-8-sig: メモ帳などで保存した BOM 付きの UTF-8 も読める
        with open(path, encoding="utf-8-sig") as f:
            deck = json.load(f)
    except FileNotFoundError:
        print(f"内容ファイルが見つかりません: {path}")
        return 1
    except UnicodeDecodeError:
        print(f"内容ファイルを UTF-8 として読めません: {path}（UTF-8 で保存し直してください）")
        return 1
    except json.JSONDecodeError as e:
        print(f"内容ファイルの JSON の書き方に誤りがあります（{e.lineno} 行目 {e.colno} 文字目付近）: {e.msg}")
        return 1
    except IsADirectoryError:
        print(f"フォルダが指定されています: {path}（deck.json のファイルを指定してください）")
        return 1
    except OSError:
        print(f"内容ファイルを読めません: {path}（読む権限があるかを確かめてください）")
        return 1
    if not slides_of(deck):
        print(f"ページの一覧（slides）がありません: {path}"
              '（{"slides": [{"type": "…", "title": "…"}, …]} の形で書いてください）')
        return 1
    notes = check(deck, same_titles=True)
    if notes:
        print(f"文面の確認（{len(notes)} 件）:")
        for n in notes:
            print("  - " + n)
    else:
        print("文面の確認: 指摘はありません")
    return 0


if __name__ == "__main__":
    sys.exit(main())
