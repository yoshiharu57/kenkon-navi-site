"""表の差し込みの確認（python -m kenkon tables、画面の「表の差し込みを確かめる」）。

下書き（drafts/*.md）に書いた 〔業務工程表〕〔設計条件〕〔橋梁点検結果一覧〕 などの印が、Word にするとき
どんな表になるかを、Word を作る前に output/表の差し込みの確認.md に並べる。
- 印ごとに、使っている下書き、もとの記録、表から出る [要確認] の件数と、できる表の見本を書く。
- 使える印の一覧（業務区分に合うもの）もつける。
表の中身は記録から写すだけ。値を直すときは、もとの記録（業務台帳・工程データ・設計条件の一覧など）を直す。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

OUT_NAME = "表の差し込みの確認.md"

# 印, 表の中身, もとの記録, 業務区分（空はすべて）
CATALOG = (
    ("〔業務概要〕", "業務概要（業務名・業務番号・業務箇所・履行期間・業務内容・発注者・受注者）。〔業務概要：履行期間〕のように項目を1つ書くとその値だけになる", "業務台帳と会社情報", ()),
    ("〔業務項目〕", "業務項目（項目・数量・単位・備考）", "業務台帳の業務内容", ()),
    ("〔貸与資料〕", "貸与資料（資料名・形態・受領日）", "貸与資料管理簿（なければ業務台帳の貸与資料）", ()),
    ("〔業務内容の条〕", "設計種別・調査種別ごとの条と業務内容の項目（共通仕様書の各条の第2項）", "業務台帳の業務内容と共通仕様書の写し", ("設計", "環境調査")),
    ("〔業務フロー〕", "業務のフローチャート（START から納品まで。左に照査・貸与資料、右に打合せ。Word の中で文字を直せる）", "業務フローの一覧 drafts/業務フロー.csv（なければ特記仕様書・共通仕様書・業務台帳の業務内容から作る案）", ()),
    ("〔業務工程表〕", "業務工程表（月単位）", "工程データ schedule/工程表.yaml", ()),
    ("〔業務組織計画〕", "業務組織計画（役割・氏名・資格）", "業務台帳の体制と技術者名簿", ()),
    ("〔打合せ計画〕", "打合せ計画（回・時期・予定日）", "工程データの打合せ（なければ業務台帳の打合せ）", ()),
    ("〔照査計画〕", "照査計画（段階・時期・照査項目）", "照査チェックリストと工程データ", ()),
    ("〔使用する主な機器〕", "使用する主な機器（パソコン・記録媒体と計算プログラム）", "行政情報の流出防止対策の機器の一覧と設計条件・調査条件の一覧の計算プログラム", ()),
    ("〔連絡体制〕", "連絡体制（発注者・監督職員・主任技術者・照査技術者と電話）", "業務台帳と会社情報", ()),
    ("〔緊急連絡体制〕", "緊急時の連絡先と、連絡の順番の図（事故発生 → 119・110 → 主任技術者 → 監督職員 → 事故報告書）", "緊急連絡先の一覧 drafts/緊急連絡先.csv（発注者・受注者の空欄は業務台帳と会社情報）", ()),
    ("〔その他の事項〕", "業務計画書の「その他」（個人情報・安全・行政情報流出防止・再委託）", "業務台帳の体制・個人情報管理台帳・再委託の管理表", ()),
    ("〔協議事項〕", "打合せの協議・指示事項と対応（対応状況は技術者が書いたもの）", "協議・指示事項の処理一覧 drafts/協議事項一覧.csv", ()),
    ("〔関係機関協議〕", "関係官公庁・地元関係者との協議（日付・相手・内容・監督職員への報告）", "関係者との協議の記録 drafts/関係者との協議.csv", ()),
    ("〔現地作業〕", "現地作業の予定（作業日・時間・場所・作業内容・人数・立入・休日夜間）", "現地作業の記録 drafts/現地作業.csv", ()),
    ("〔コスト縮減〕", "コスト縮減の検討の表（検討の内容・従来の方法・費用・採否・理由。縮減率はプログラムが計算する）", "コスト縮減・新技術・生産性向上の検討の記録 drafts/改善の検討.csv", ("設計",)),
    ("〔新技術〕", "新技術・新工法の活用の検討の表（登録番号・従来の方法・効果・採否・理由）", "コスト縮減・新技術・生産性向上の検討の記録 drafts/改善の検討.csv", ("設計",)),
    ("〔生産性向上〕", "後の設計に向けた生産性向上の提案の表（概略・予備設計。検討の内容・効果・採否）", "コスト縮減・新技術・生産性向上の検討の記録 drafts/改善の検討.csv", ("設計",)),
    ("〔リサイクル計画〕", "リサイクル計画書の表（建設資材利用計画・建設副産物搬出計画。総量・計・利用率はプログラムが計算する）。〔リサイクル計画：1工区〕のように工区で絞れる", "リサイクル計画の記録 drafts/リサイクル計画_資材.csv・リサイクル計画_副産物.csv", ("設計",)),
    ("〔現況〕", "現況の整理（地形・地質、気象、土地利用など）。〔現況：土地利用〕は文と図と出典、〔現況：法規制〕のように区分（自然条件・社会条件・法規制・施設の現況・上位計画）を書くと表になる", "現況の整理 drafts/現況の整理.csv", ("設計",)),
    ("〔計算結果〕", "計算結果の表（構造物・部位・状態・照査の項目・計算値・許容値・大小の比較。割合と比較はプログラムで計算）。〔計算結果：竪壁〕のように絞れる（「＋」は両方に当たる行）", "計算結果の一覧 drafts/計算結果.csv", ("設計",)),
    ("〔支障物件〕", "支障物件・埋設物の表（位置・種類・管理者・土被り・支障の有無と、支障となる物件の対応・管理者との協議）。〔支障物件：地下埋設物〕〔支障物件：支障あり〕のように絞れる", "支障物件・埋設物の一覧 drafts/支障物件一覧.csv", ("設計",)),
    ("〔申し送り事項〕", "申し送り事項（次の設計・施工・維持管理などに向けた課題・留意事項の表。載せるかは技術者が決めたもの）。〔申し送り事項：施工〕のように申し送り先で絞れる", "申し送り事項の一覧 drafts/申し送り事項.csv", ()),
    ("〔現地踏査〕", "現地踏査の結果（踏査日、地点ごとに確認したことと設計への反映の表、貸与資料との相違、写真）。〔現地踏査：写真〕は写真だけ", "現地踏査の記録 drafts/現地踏査の記録.csv", ()),
    ("〔写真〕", "写真と「写真3　説明」の題。〔写真：P001.jpg〕のようにファイル名をつける（「、」で区切ると2枚ずつ並べる）", "写真一覧 photos/写真台帳.csv", ()),
    ("〔写真番号〕", "文の中の写真番号（「写真3」）。〔写真番号：P001.jpg〕のようにファイル名をつける", "写真一覧 photos/写真台帳.csv", ()),
    ("〔位置図〕", "業務の位置図と「図1　業務位置図」の題（どの書類にも同じ図が入る）", "位置図の画像 figures/位置図.png（画面の「位置図」で設計書の PDF から切り出す）", ()),
    ("〔図〕", "図と「図1　題」。〔図：位置図.png｜業務位置図〕のようにファイル名と題をつける（番号は出てくる順。「、」で区切ると2枚ずつ並べる）", "図の画像 figures/（PNG・JPEG）", ()),
    ("〔図番号〕", "文の中の図の番号（「図1」）。〔図番号：位置図.png〕のようにファイル名をつける", "図の画像 figures/（PNG・JPEG）", ()),
    ("〔表題〕", "表の番号と題（「表1　題」）。表のすぐ上に〔表題：設計条件の一覧〕と1行で書く（番号の形は画面の「図・表の番号と題」で選ぶ）", "下書きの表と drafts/図表番号の付け方.txt", ()),
    ("〔表番号〕", "文の中の表の番号（「表1」）。〔表番号：設計条件の一覧〕のように表題と同じ題をつける", "下書きの表題の印", ()),
    ("〔成果品〕", "成果品の内容・部数", "成果品の構成 delivery/成果品.yaml（なければ業務台帳の成果品）", ()),
    ("〔使用する技術基準〕", "使用する主な図書及び基準", "使用する技術基準の一覧（なければ業務台帳の適用基準）", ()),
    ("〔数量集計表〕", "数量集計表（工種・種別・規格・単位・区間ごとの数量・合計。プログラムで計算）", "数量計算データ quantities/*.yaml", ("設計",)),
    ("〔設計条件〕", "設計条件（項目・設定値・根拠・承諾）。〔設計条件：樋管〕のように言葉で絞れる", "設計条件の一覧 drafts/設計条件.csv", ("設計",)),
    ("〔概算工事費〕", "概算工事費の表（数量は数量計算データから、金額・小計・諸経費・合計はプログラムで計算）。〔概算工事費：第1案〕のように案・工区で絞れる", "概算工事費の一覧 drafts/概算工事費.csv と数量計算データ quantities/*.yaml", ("設計",)),
    ("〔施工計画〕", "施工計画（施工条件・施工方法・使用機械・施工管理・仮設備計画・特記事項の表）。〔施工計画：使用機械〕のように区分で絞れる", "施工計画の記録 drafts/施工計画.csv", ("設計",)),
    ("〔計画工程表〕", "工事の計画工程表（施工数量と日当り施工量からプログラムで計算した日数と、30日ごとの棒の表）", "施工計画の工程 drafts/施工計画_工程.csv と数量計算データ quantities/*.yaml", ("設計",)),
    ("〔比較検討〕", "比較表（案を横に並べ、工事費の比率はプログラムで計算）と採用した案・選定理由。〔比較検討：橋梁形式〕のように検討の名前をつける", "比較検討の記録 drafts/比較検討.csv", ("設計",)),
    ("〔調査条件〕", "調査条件（項目・設定値・根拠・承諾・確認）", "調査条件の一覧 drafts/調査条件.csv", ("橋梁点検", "環境調査")),
    ("〔橋梁点検結果一覧〕", "橋ごとの点検結果（健全性の診断の区分は確定したものだけ）", "点検データ bridge/*.yaml", ("橋梁点検",)),
    ("〔点検対象橋梁一覧〕", "点検する橋の一覧（橋梁名・路線名・所在地・橋長・幅員・形式・架設年度）", "橋梁一覧 bridge/橋梁一覧.csv（空欄は点検データの諸元）", ("橋梁点検",)),
    ("〔橋梁諸元〕", "橋梁諸元", "点検データ bridge/*.yaml", ("橋梁点検",)),
    ("〔点検・調査履歴〕", "点検・調査履歴", "点検データの前回点検・履歴", ("橋梁点検",)),
    ("〔補修・補強履歴〕", "補修・補強履歴", "点検データの履歴", ("橋梁点検",)),
    ("〔損傷一覧〕", "損傷の一覧（状態の記録 様式2）", "点検データ bridge/*.yaml", ("橋梁点検",)),
    ("〔調査計画〕", "調査計画（分類群・調査時期・期間・地点・手法・調査努力量・実施日）。〔調査計画：地点〕のように列を選べる", "調査計画の一覧 drafts/調査計画.csv", ("環境調査",)),
    ("〔確認種一覧〕", "確認種の一覧（分類群・和名・学名・確認時期・重要種。地点は出さない）", "確認記録 env/observations.csv", ("環境調査",)),
    ("〔確認種数〕", "分類群・時期ごとの確認種数", "確認記録 env/observations.csv", ("環境調査",)),
    ("〔重要種一覧〕", "重要種の一覧（選定基準の区分。確認位置は出さない）", "確認記録と重要種リスト", ("環境調査",)),
    ("〔第三者被害の記録〕", "第三者被害のおそれと応急措置", "第三者被害の記録 drafts/第三者被害の記録.csv", ("橋梁点検",)),
)
_FOUND = re.compile(r"〔(?:" + "|".join(re.escape(t[1:-1]) for t, *_ in CATALOG) + r")(?:[：:][^〕]+)?〕")


@dataclass
class Use:
    token: str
    files: list[str] = field(default_factory=list)
    pending: int = 0
    table: str = ""
    what: str = ""
    source: str = ""


@dataclass
class Result:
    path: Path
    uses: list[Use]
    available: list[tuple[str, str, str]]
    unknown: dict[str, list[str]] = field(default_factory=dict)

    @property
    def pending(self) -> int:
        return sum(u.pending for u in self.uses)


def _meta(token: str) -> tuple[str, str]:
    base = re.sub(r"[：:][^〕]+〕$", "〕", token)
    return next(((w, s) for t, w, s, _ in CATALOG if t == base), ("", ""))


def find(project: Path) -> dict[str, list[str]]:
    """下書きにある表の差し込みの印 → 使っている下書き（drafts/ からのパス）。"""
    from . import review_plan
    d = Path(project) / "drafts"
    out: dict[str, list[str]] = {}
    for f in sorted(d.rglob("*.md")) if d.is_dir() else []:
        if f.name.startswith((".", "~$")) or "_前のひな形" in f.parts:
            continue
        try:
            text = review_plan.clean(f.read_text(encoding="utf-8"))
        except (OSError, UnicodeDecodeError):
            continue
        for token in dict.fromkeys(_FOUND.findall(text)):
            out.setdefault(token, []).append(f.relative_to(project).as_posix())
    return out


def run(project_dir: str | Path) -> Result:
    from . import ledger, review_plan
    project = Path(project_dir)
    led = ledger.load(project)
    kind = str(led.get("業務区分") or "")
    uses = []
    for token, files in find(project).items():
        what, src = _meta(token)
        try:
            table = review_plan.expand_all(token, project).strip()
        except Exception as e:  # 記録の誤りはそのまま示す（各コマンドで直す）
            table = f"[要確認：表を作れません（{e}）]"
        uses.append(Use(token, files, review_plan.pending(table), table, what, src))
    order = {t: i for i, (t, *_) in enumerate(CATALOG)}
    uses.sort(key=lambda u: (order.get(re.sub(r"[：:][^〕]+〕$", "〕", u.token), 99), u.token))
    used = {re.sub(r"[：:][^〕]+〕$", "〕", u.token) for u in uses}
    available = [(t, w, s) for t, w, s, kinds in CATALOG if t not in used and (not kinds or kind in kinds)]
    lines = ["# 表の差し込みの確認", "",
             "【下書き】下書きの印が Word にするとき置き換わる表の見本。表の中身はもとの記録から写すだけなので、"
             "値を直すときはもとの記録を直す。この確認は成果品に入れない。", ""]
    if not uses:
        lines += ["下書き（drafts/*.md）に表の差し込みの印はありません。", ""]
    for u in uses:
        lines += [f"## {u.token}　{u.what}", "",
                  f"- 使っている下書き：{'、'.join(u.files)}",
                  f"- もとの記録：{u.source}",
                  f"- 表から出る [要確認]：{u.pending}件" + ("（もとの記録を書くと消える）" if u.pending else ""), "",
                  u.table, ""]
    if available:
        lines += ["## 使える印（まだ使っていないもの）", "", "| 印 | 表 | もとの記録 |", "|---|---|---|"]
        lines += [f"| {t} | {w} | {s} |" for t, w, s in available]
        lines.append("")
    unknown: dict[str, list[str]] = {}
    for f in sorted((project / "drafts").rglob("*.md")) if (project / "drafts").is_dir() else []:
        if f.name.startswith((".", "~$")) or "_前のひな形" in f.parts:
            continue
        try:
            left = review_plan.leftover(review_plan.render(f.read_text(encoding="utf-8"), project, led))
        except Exception:
            continue
        for t in left:
            unknown.setdefault(t, []).append(f.relative_to(project).as_posix())
    if unknown:
        lines += ["## 置き換わらない印", "", "Word にしてもそのまま残る 〔…〕。印の名前の書き違いか、業務台帳にない値（〔業務名〕など）。", ""]
        lines += [f"- {t}（{'、'.join(fs)}）" for t, fs in unknown.items()]
        lines.append("")
    out = project / "output" / OUT_NAME
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines), encoding="utf-8")
    return Result(out, uses, available, unknown)
