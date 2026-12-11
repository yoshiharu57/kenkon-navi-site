"""光AI（社外の生成AIサービス）に貼り付ける指示文を作る。

サーバーはAIに接続しない。ここでは業務台帳と書類ごとの指示から「指示文（テキスト）」を組み立てるだけである。
利用者が指示文をコピーして光AIに貼り付け、光AIの回答（Markdown）を drafts/ に貼り戻す。

伏せ字：業務名・発注者・業務箇所・技術者名などを〔業務名〕のような記号に置き換えて指示文を作る。
光AIの回答を保存するとき・Wordにするとき・整合チェックのときに、台帳の値に戻す（fill_tokens）。
"""

from __future__ import annotations

import csv
from pathlib import Path

from .ledger import Ledger

ROOT = Path(__file__).resolve().parent.parent
TERMS_FILE = ROOT / "standards" / "company" / "terms.csv"
MAX_ATTACH = 30_000  # 添付する資料の最大文字数

# 光AIの社内データに登録しておくとよい基準の要点（社内の整理。原本PDFは公開資料）
STANDARD_FILES = (
    ("standards/tochigi/common-spec.md", "栃木県業務委託共通仕様書（令和2年度版）要点"),
    ("standards/design/design-work.md", "設計業務の要点"),
    ("standards/bridge/road-bridge-inspection.md", "道路橋定期点検要領（令和6年3月）要点"),
    ("standards/environment/environmental-survey.md", "環境調査の要点"),
    ("standards/company/terms.csv", "用語統一表"),
)

COMMON_RULES = """\
## 守ること（建設コンサルタント業務の書類のルール）
1. 数量・金額・集計は計算しない。数値は下の「業務の基本情報」と「資料」にある値だけをそのまま使う。計算が必要な箇所は [要確認：数量計算書の値] と書く。
2. 技術的な判断はしない。設計条件の決定、健全性の診断の区分（I〜IV）の確定、照査の合否は書かない。案を示すときは「（案）」と明記し、根拠を添える。
3. 資料にないことを推測で埋めない。わからない箇所は [要確認：何を確認するか] と書く。
4. 文体は「である調」。発注者あての連絡文・打合せ記録の回答は「です・ます調」。
5. 基準を引用するときは、基準名・版（年月）・条項またはページを書く。資料から読み取った値は資料名とページを書く。
6. 日付は和暦（令和○年○月○日）で書く。単位は m、m2、m3、t、本、箇所 のように半角で書く。
7. 〔業務名〕〔発注者〕のような〔〕つきの記号は伏せ字である。記号のまま書き、別の言葉に置き換えない。

## 出力の形式
- Markdown だけを出力する（前置きや説明文、コードブロックの囲み ``` は付けない）。
- 1行目は「# 書類名」、章は「## 1 章名」、節は「### 1.1 節名」とする。
- 表は Markdown の表（| 項目 | 内容 |）で書く。
- 最後に「## 要確認事項」を置き、[要確認：…] とした箇所を一覧にする。
"""

YAML_FORMAT = """## 出力の形式
- YAML だけを出力する（前置きや説明文、コードブロックの囲み ``` は付けない）。
- 1項目ごとに「- 段階:」で始め、字下げは半角スペース2つにする。
"""


def _rules(spec: dict) -> str:
    if spec.get("format") == "YAML":
        return COMMON_RULES.split("## 出力の形式")[0] + YAML_FORMAT
    return COMMON_RULES


PLAN_COMMON = """\
- 章立ては栃木県業務委託共通仕様書（令和2年度版）第1112条の11項目とする：1 業務概要、2 実施方針、3 業務工程、4 業務組織計画、5 打合せ計画、6 成果品の品質を確保するための計画、7 成果品の内容・部数、8 使用する主な図書及び基準、9 連絡体制（緊急時含む）、10 使用する主な機器、11 その他。特記仕様書で追加された項目があれば足す。
- 業務概要は「| 項目 | 内容 |」の表とし、業務名・業務番号・発注者・業務箇所・履行期間・業務内容（数量）を基本情報からそのまま書く。
- 実施方針は業務内容の項目ごとに「何を・どの基準で・どう進めるか」を書く。一般論だけで埋めない。
- 業務工程の章には、本文の後に 〔業務工程表〕 とだけ書く（工程表は建コンナビが工程データから作り、Word にするときに差し込む）。作業の日付を作らない。
- 成果品の品質を確保するための計画の章に「照査計画」の節を置き、本文の後に 〔照査計画〕 とだけ書く（照査の段階・時期・項目・方法の表は建コンナビが照査チェックリストと工程データから作る）。照査の日付を作らない。
- 業務組織計画は基本情報の体制を使う（主任技術者・照査技術者・担当技術者。担当技術者は8名まで、照査技術者は担当技術者を兼ねない）。
- 照査計画の節の本文には、照査技術者が照査チェックリストで段階ごとに照査することを書く（表は 〔照査計画〕 で入る）。
- その他に、個人情報の取扱い（第1131条）、安全等の確保（第1132条）、行政情報流出防止対策（第1136条）を書く。
"""

DOCS = {
    "plan": {
        "title": "業務計画書",
        "kinds": ("設計", "橋梁点検", "環境調査"),
        "attach_hint": "特記仕様書（input/_text の文字データ）",
        "body": {
            "設計": PLAN_COMMON + "- 詳細設計の場合は、照査計画に赤黄チェックの実施（第1108条）を書く。\n",
            "橋梁点検": PLAN_COMMON + (
                "- 点検は道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局 による。近接目視を基本とし、"
                "点検方法（足場・点検車など）と交通規制・安全対策を実施方針に書く。点検の方法が決まっていない橋は [要確認：点検方法] とする。\n"
                "- 健全性の診断は技術者が行うことを品質確保の計画に書く。\n"),
            "環境調査": PLAN_COMMON + (
                "- 調査項目ごとに調査時期（季節）・調査方法・調査地点を書く。重要種の確認位置は公表しない取り扱いを「その他」に書く。\n"),
        },
    },
    "survey": {
        "title": "現地踏査報告書",
        "kinds": ("設計",),
        "attach_hint": "踏査メモ（drafts/ のメモ）",
        "body": {"*": (
            "- 添付した踏査メモに書かれた事実だけで書く。メモにない状況を補わない。\n"
            "- 章立て：1 踏査概要（日時・天候・参加者・踏査範囲の表）、2 地点ごとの状況（地点名・写真番号・状況・設計上の留意点）、"
            "3 設計上の課題と対応方針（案）、4 発注者に確認する事項。\n"
            "- 写真はメモにある写真番号で「写真-1」のように参照する。\n")},
    },
    "meeting": {
        "title": "打合せ記録簿",
        "kinds": ("設計", "橋梁点検", "環境調査"),
        "attach_hint": "打合せメモ（drafts/ のメモ）",
        "body": {"*": (
            "- 1行目の「# 打合せ記録簿」の次に、次の項目を「項目：値」の形で1行ずつ書く（栃木県の打合せ簿に差し込むため、項目名を変えない）。"
            "日付は和暦で書く。メモにない項目は値を [要確認] とする。\n"
            "  発議年月日：／発議事項：（指示・協議・通知・承諾・提出・報告から選ぶ）／打合年月日：／打合場所：／"
            "出席者（発注者）：／出席者（受注者）：／路線・河川名：\n"
            "- その後に「## 内容」の見出しを置き、協議事項・発注者の指示事項・受注者の回答・次回までの対応を書く。\n"
            "- 協議事項と回答は「| No. | 区分 | 協議・指示事項 | 回答 |」の見出しの表にする（協議・指示事項の処理一覧に読み込むため、見出しを変えない）。"
            "区分は 指示・協議・確認・報告 のいずれか。1行に1つの事項を書く。回答は「です・ます調」とする。\n"
            "- メモに書かれていない発言や決定事項を補わない。\n")},
    },
    "report": {
        "title": "報告書（章の下書き）",
        "kinds": ("設計", "環境調査"),
        "attach_hint": "その章の材料（踏査報告・検討メモ・集計表など）",
        "save_name": "報告書_第1章.md",  # 章の番号に直して保存する（「報告書をまとめる」が番号順につなぐ）
        "body": {"*": (
            "- 1行目は「# 第n章 題名」の見出しにし、節は「## n.1 節名」とする（報告書をまとめるときに目次に使う）。\n"
            "- 依頼された章だけを書く。章の目的、条件、検討・調査の内容、結果、考察、今後の課題の順に書く。\n"
            "- 結果の数値は資料の値をそのまま使い、出典（資料名・ページ・表番号）を書く。\n"
            "- 設計条件・比較案の採否は「（案）」とし、決定は技術者が行うことを明記する。\n"),
            "環境調査": (
            "- 1行目は「# 第n章 題名」の見出しにし、節は「## n.1 節名」とする（報告書をまとめるときに目次に使う）。\n"
            "- 依頼された章だけを書く。調査の目的、調査時期・方法・地点、結果、考察の順に書く。\n"
            "- 確認種数・個体数は資料（確認種リスト）の値をそのまま使う。\n"
            "- 重要種の確認位置は地点名や座標を詳しく書かない（[要確認：公表範囲] とする）。\n")},
    },
    "bridge": {
        "title": "点検調書の所見（下書き）",
        "kinds": ("橋梁点検",),
        "attach_hint": "点検データ（bridge/*.yaml）",
        "body": {"*": (
            "- 道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局 の様式2・様式3の所見欄に書く文章の下書きを作る。\n"
            "- 構成要素（上部構造・下部構造・上下部接続部・その他（伸縮装置）・その他（フェールセーフ）・その他）ごとに、"
            "損傷の種類・位置・程度・前回からの変化を資料の記録どおりに文章にする。\n"
            "- 特定事象（疲労・塩害・アルカリ骨材反応・防食機能の低下・洗掘・その他）は資料の有無の記録をそのまま書く。\n"
            "- 技術的な評価（A・B・C）と健全性の診断の区分（I〜IV）は資料にある「案」を転記するだけとし、"
            "「診断は技術者が行う」と明記する。区分を自分で決めない・変えない。\n")},
    },
    "env": {
        "title": "確認種の整理と考察（下書き）",
        "kinds": ("環境調査",),
        "attach_hint": "確認種データ（env/*.csv）",
        "body": {"*": (
            "- 季節別・分類群別に確認状況を文章で整理する。種数・個体数は資料の値をそのまま使い、自分で数え直さない"
            "（集計値は建コンナビの確認種リストを正とし、必要なら [要確認：確認種リストの値] とする）。\n"
            "- 重要種の該当の判断は資料の照合結果だけを使う。照合結果にない種を重要種と書かない。\n"
            "- 重要種の確認位置は詳しく書かない。\n")},
    },
    "checklist": {
        "title": "照査項目の追加（業務固有）",
        "kinds": ("設計", "橋梁点検", "環境調査"),
        "attach_hint": "特記仕様書の文字データ（input/_text/）",
        "save_name": "照査項目_追加.yaml",
        "format": "YAML",
        "body": {"*": (
            "- 社内標準の照査チェックリストは別に自動で作る。ここでは、添付した特記仕様書から、この業務に固有の照査項目"
            "（特記仕様書で追加・変更された業務内容、指定された基準・様式・成果品、打合せの指示など）だけを挙げる。\n"
            "- 標準項目と重なるもの（業務計画書の記載事項、技術者の配置、赤黄チェック、数量計算の根拠、用語の統一など）は書かない。\n"
            "- 出力は次の形式の YAML だけとし、説明文を付けない。根拠には特記仕様書の条項またはページを書く。\n"
            "  - 段階: 2 基本条件\n"
            "    項目: （短い項目名）\n"
            "    確認内容: （照査技術者が確かめること。「〜か」で終える）\n"
            "    根拠: 特記仕様書 第○条（p.○）\n"
            "- 段階は、設計業務では「1 実施体制・計画」「2 基本条件」「3 細部条件」「4 成果品」、"
            "橋梁点検では「1 実施体制・計画」「2 状態の把握」「3 診断」「4 成果品」、"
            "環境調査では「1 実施体制・計画」「2 調査計画・実施」「3 整理・照合」「4 成果品」から選ぶ。\n"
            "- 根拠が読み取れない項目は、確認内容の末尾に [要確認：特記仕様書の該当箇所] と書く。照査の合否は書かない。\n")},
    },
}


def docs_for(kind: str) -> list[tuple[str, str]]:
    return [(k, d["title"]) for k, d in DOCS.items() if kind in d["kinds"]]


# ---- 伏せ字 ----

def token_map(data: dict) -> list[tuple[str, str]]:
    """(伏せ字, 台帳の値) の一覧。長い値から置き換えるため、値の長い順に並べる。"""
    pairs = [(f"〔{k}〕", str(data.get(k) or "").strip()) for k in ("業務名", "業務番号", "発注者", "業務箇所")]
    team = data.get("体制") or {}
    pairs += [(f"〔{k}〕", str(team.get(k) or "").strip()) for k in ("主任技術者", "照査技術者")]
    pairs += [(f"〔担当技術者{i}〕", str(n).strip()) for i, n in enumerate(team.get("担当技術者") or [], 1)]
    pairs = [(t, v) for t, v in pairs if len(v) >= 2 and not v.startswith("[")]
    return sorted(pairs, key=lambda p: len(p[1]), reverse=True)


def mask(text: str, data: dict) -> str:
    for token, value in token_map(data):
        text = text.replace(value, token)
    return text


def fill_tokens(text: str, data: dict | Ledger) -> str:
    """伏せ字〔業務名〕などを台帳の値に戻す。"""
    if isinstance(data, Ledger):
        data = data.data
    for token, value in token_map(data):
        text = text.replace(token, value)
    return text


def strip_fence(text: str) -> str:
    """光AIの回答が ```markdown … ``` で囲まれていたら外す。"""
    t = text.replace("\r\n", "\n").strip()
    if t.startswith("```") and t.endswith("```"):
        t = t.split("\n", 1)[1] if "\n" in t else ""
        t = t[: t.rfind("```")].rstrip()
    return t + "\n"


# ---- 指示文 ----

def _terms() -> str:
    if not TERMS_FILE.exists():
        return ""
    with TERMS_FILE.open(encoding="utf-8-sig", newline="") as f:
        rows = [f"{r['誤']}→{r['正']}" for r in csv.DictReader(f) if r.get("誤") and r.get("正")]
    return "、".join(rows)


def _basic_info(d: dict) -> str:
    period = d.get("履行期間") or {}
    team = d.get("体制") or {}
    meet = d.get("打合せ") or {}
    lines = ["| 項目 | 内容 |", "|---|---|"]
    for k in ("業務名", "業務番号", "発注者", "業務区分", "業務箇所"):
        lines.append(f"| {k} | {d.get(k) or '[要確認]'} |")
    lines.append(f"| 履行期間 | {period.get('着手') or '[要確認]'} 〜 {period.get('完了') or '[要確認]'}（西暦。書類では和暦にする） |")
    lines.append(f"| 主任技術者 | {team.get('主任技術者') or '[要確認]'} |")
    lines.append(f"| 照査技術者 | {team.get('照査技術者') or '[要確認]'} |")
    lines.append(f"| 担当技術者 | {'、'.join(team.get('担当技術者') or []) or '[要確認]'} |")
    if meet.get("回数") is not None or meet.get("時期"):
        lines.append(f"| 打合せ | {meet.get('回数') if meet.get('回数') is not None else '[要確認]'}回（{'、'.join(meet.get('時期') or [])}） |")
    out = ["\n".join(lines)]
    work = [r for r in d.get("業務内容") or [] if r.get("項目")]
    if work:
        out.append("業務内容（数量はこの値を使う）\n\n| 項目 | 数量 | 単位 | 備考 |\n|---|---|---|---|\n" + "\n".join(
            f"| {r.get('項目', '')} | {r.get('数量') if r.get('数量') is not None else '[要確認]'} | {r.get('単位', '')} | {r.get('備考', '')} |"
            for r in work))
    for k in ("適用基準", "貸与資料", "成果品", "特記事項"):
        if d.get(k):
            out.append(f"{k}\n" + "\n".join(f"- {v}" for v in d[k]))
    return "\n\n".join(out)


def build_prompt(data: dict, doc: str, masked: bool = True, request: str = "",
                 attach_name: str = "", attach_text: str = "") -> tuple[str, list[str]]:
    """指示文と注意事項を返す。"""
    if doc not in DOCS:
        raise ValueError(f"書類の種類が正しくありません: {doc}")
    spec = DOCS[doc]
    kind = data.get("業務区分", "")
    body = spec["body"].get(kind) or spec["body"].get("*") or ""
    notes: list[str] = []
    parts = [
        f"あなたは建設コンサルタント（{kind}業務）の技術者を補助し、「{spec['title']}」の下書きを作る担当です。",
        "発注者は栃木県等の公共機関で、栃木県業務委託共通仕様書（令和2年度版、令和3年4月一部改訂）が適用されます。",
        "作るのは下書きです。最終的な判断と責任は技術者が担います。",
        "",
        _rules(spec),
        f"## この書類の書き方（{spec['title']}）",
        body,
    ]
    terms = _terms()
    if terms:
        parts += ["## 用語の統一（左を右に直す）", terms, ""]
    hide = (lambda t: mask(t, data)) if masked else (lambda t: t)
    parts += ["## 業務の基本情報（業務台帳。値を書き換えない）", hide(_basic_info(data)), ""]
    if request.strip():
        parts += ["## 技術者からの依頼", hide(request.strip()), ""]
    if attach_text:
        if len(attach_text) > MAX_ATTACH:
            attach_text = attach_text[:MAX_ATTACH]
            notes.append(f"資料が長いため先頭の{MAX_ATTACH:,}文字だけを入れました。残りは光AIにファイルとしてアップロードしてください。")
        parts += [f"## 資料：{hide(attach_name)}", "-----資料ここから-----", hide(attach_text.strip()), "-----資料ここまで-----", ""]
    else:
        notes.append(f"資料を添付していません。{spec['attach_hint']}を添付するか、光AIにファイルをアップロードしてください。")
    parts += [f"以上の情報だけを使って「{spec['title']}」の下書きを {spec.get('format', 'Markdown')} で出力してください。"]
    text = "\n".join(parts)
    if masked:
        notes.insert(0, "業務名・発注者・業務箇所・技術者名を〔〕の伏せ字にしています。資料の中の地名・人名・電話番号などは伏せ字になりません。貼り付ける前に確認してください。")
    else:
        notes.insert(0, "伏せ字にしていません。会社の光AI利用ルールで発注者情報の入力が認められていることを確認してください。")
    return text, notes
