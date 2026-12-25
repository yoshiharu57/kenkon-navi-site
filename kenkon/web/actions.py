"""業務の画面のボタンの一覧（目的ごとのまとまり・説明・書く記録の表）。

- ボタンは「（…）」の前を名前、中を説明として出す。
- ボタンの横に、そのボタンが使う記録の表へのリンクを出す（表に書く → ボタンを押す、を同じところでできる）。
"""

from __future__ import annotations

import csv
import io
from pathlib import Path
from urllib.parse import quote

from . import formedit, tableedit

D, B, E = ("設計",), ("橋梁点検",), ("環境調査",)
ALL = D + B + E

# まとまりの題 → （コマンド, ボタンの名前（説明）, 業務区分）
GROUPS = (
    ("はじめに（資料・業務計画書・工程）", (
        ("extract", "発注者資料（PDF・Word・Excel）から文字を取り出す", ALL),
        ("ocr", "スキャンのページの文字を読み取る（文字のない設計書・計算書など。サーバーの中だけで読む。読み違いがあるので見比べる）", ALL),
        ("schedule", "業務工程表を作る（Excel）", ALL),
        ("flow", "業務フローを作る（START から納品までの図。照査・打合せつき。Word）", ALL),
        ("emergency", "緊急時の連絡体制を作る（事故のときの連絡先と順番の図。現地に持って行く1枚。Word）", ALL),
        ("outline_plan", "参考の業務計画書の章立てから業務計画書のひな形を作る（第1112条の記載事項を補う）", ALL),
        ("plancheck", "業務計画書の記載事項を確かめる（第1112条）", ALL),
    )),
    ("現地踏査・検討・計算をまとめる", (
        ("survey", "現地踏査報告書を作る（現地踏査の記録と写真から。Word）", ALL),
        ("siteinfo", "現況・法規制の整理を作る（地形・土地利用・指定区域など。出典と手続きの抜けを知らせる。Excel）", D),
        ("compare", "比較検討表を作る（比べる案を並べた表。工事費の比率を計算する。Word）", D),
        ("specs", "設計諸元の一覧を作る（決めた寸法・規格を規定値と比べる。平面・縦断・横断・舗装・排水など。Excel）", D),
        ("calcs", "計算結果の一覧を作る（計算値と許容値を比べる。Excel）", D),
        ("improve", "コスト縮減・新技術・生産性向上の検討の表を作る（縮減率を計算する。Word）", D),
        ("recycling", "リサイクル計画書を作る（建設資材利用計画・建設副産物搬出計画。Word）", D),
        ("obstacles", "支障物件・埋設物の一覧を作る（支障の有無・対応・管理者との協議。Excel）", D),
        ("quantity", "数量計算書を作る（Excel）", ALL),
        ("construction", "施工計画書を作る（計画工程表の日数を、数量と日当り施工量から計算する。Word）", D),
        ("estimate", "概算工事費を作る（数量計算データの数量に協議した単価を掛ける。Word）", D),
        ("bridge", "点検調書と国交省の点検記録様式1〜3を作る（Excel）", B),
        ("bridgestatus", "橋ごとの点検の進み具合を作る（予定日・区分の確定・前回から5年）", B),
        ("thirdparty", "第三者被害・応急措置の記録を作る（報告の要否を確かめる橋）", B),
        ("envplan", "調査計画と実施状況を作る（Excel。確認記録と突き合わせ）", E),
        ("env", "確認種リスト・重要種照合を作る（Excel）", E),
        ("sensitive", "重要種の位置の確認（公開版に確認地点・座標が出ていないか）", E),
    )),
    ("報告書をつくる", (
        ("outline", "参考報告書の章立てから報告書の下書きのひな形を作る（見出しと [要確認] だけ。Word の参考報告書なら書式の見本も作る）", ALL),
        ("handover", "申し送り事項を作る（今後の課題・留意事項。終わっていない協議事項などを候補に足す。Word）", ALL),
        ("todo", "[要確認] の一覧表を作る（どの書類のどの節に何が残っているか。Excel）", ALL),
        ("tables", "表の差し込みを確かめる（〔設計条件〕〔業務工程表〕などが Word でどんな表になるか）", ALL),
        ("photos", "写真台帳を作る（Excel、A4に3枚）", ALL),
        ("report", "報告書をまとめる（章の下書きを順に、目次つきWord）", ALL),
    )),
    ("業務の管理（期限・打合せ・報告・現地作業・資料）", (
        ("submittals", "提出書類の管理簿を作る（期限と提出日）", ALL),
        ("basis", "使用する技術基準の一覧を作る（監督職員の承諾。第1201条）", ALL),
        ("conditions", "設計条件の一覧を作る（監督職員の承諾。第1209条）", D),
        ("conditions", "調査条件の一覧を作る（監督職員の承諾。第1207条）", B + E),
        ("eco", "環境配慮・維持管理の検討一覧を作る（第1212条・第1213条）", D),
        ("meetings", "打合せの協議・指示事項の処理一覧を作る（Excel）", ALL),
        ("inquiries", "質疑応答の記録を作る（質問・問合せと回答までの日数）", ALL),
        ("monthly", "履行状況報告書を作る（Excel、月ごと）", ALL),
        ("sitework", "現地作業の管理表を作る（休日・夜間の届出、身分証明書）", ALL),
        ("loans", "貸与資料の管理簿を作る（Excel）", ALL),
        ("privacy", "個人情報の管理台帳を作る（複製・返却等、従事者への周知）", ALL),
        ("infosec", "行政情報の流出防止対策の記録を作る（パソコン・媒体、移送、周知。第1136条）", ALL),
    )),
    ("起きたときに記録する（変更・協議・再委託・事故）", (
        ("planchange", "業務計画書の変更を確かめる（変更業務計画書。第1112条第3項）", ALL),
        ("changes", "業務内容の変更対比表を作る（Excel、変更契約の協議用）", ALL),
        ("extension", "履行期間の変更を整理する（延長理由書・変更工程表）", ALL),
        ("liaison", "関係者との協議記録を作る（関係官公庁・地元関係者）", ALL),
        ("subcontract", "再委託の管理表を作る（区分・承諾・書面の契約）", ALL),
        ("incidents", "事故・一時中止等の記録を作る（安全確認表つき）", ALL),
    )),
    ("照査・成果品の提出・検査", (
        ("roadwork", "業務内容を確かめる（設計：道路編・橋梁設計・河川構造物設計の設計種別と貸与資料、環境調査：環境影響評価・河川水辺環境調査の調査種別）", D + E),
        ("deliverables", "設計種別の成果品一覧表と照らし合わせる（道路編 第6433条・第6517条・第6611条・第6716条・第6811条、河川編 第2323条）", D),
        ("results", "調査業務の成果を確かめる（調査項目・写真・文献・成果品。第1210条）", B + E),
        ("check", "整合チェック・照査チェックリストを作る", ALL),
        ("review", "照査報告書を作る（Word）", ALL),
        ("delivery", "成果品をまとめる（提出前の確認とZIP）", ALL),
        ("edelivery", "電子納品の事前確認（栃木県ガイドライン第11版。図面のレイヤ名・禁則文字も）", ALL),
        ("completion", "完了検査の準備表を作る（成果品と管理状況の記録）", ALL),
        ("repairs", "修補の管理表を作る（検査での修補の指示と完了の確認）", ALL),
    )),
)
# 「技術者が確認した（下書き表示を外す）」の欄だけがつくボタン
FINAL = frozenset("specs siteinfo calcs schedule flow emergency survey compare handover estimate construction obstacles recycling improve quantity photos meetings loans changes extension sitework submittals completion repairs subcontract liaison incidents privacy basis planchange envplan inquiries thirdparty sensitive bridgestatus conditions infosec eco results deliverables roadwork".split())
# 記録の表（CSV）でない、画面で書くところ：コマンド → （アドレス, 名前）
PAGES = {
    "calcs": (("calcread", "計算書（PDF）のページを見ながら照査を写す"),),
    "schedule": (("schedule", "業務工程（作業・打合せ・照査の日）"),),
    "outline_plan": (("locmap", "位置図（設計書の PDF から業務計画書・報告書へ）"),),
    "report": (("captions", "図・表の番号と題（図3.1・表3.1 など）"),),
    "photos": (("photos", "写真の説明（写真を見ながら書く）"),),
    "delivery": (("delivery", "成果品の構成（名称・部数・ファイル）"),),
}


def rows_in(path: Path) -> int | None:
    """記録の表に書いてある行の数（区分だけのひな形の行は数えない）。表がまだないか読めなければ None。"""
    try:
        raw = path.read_bytes()
    except OSError:
        return None
    for code in ("utf-8-sig", "cp932"):
        try:
            rows = list(csv.reader(io.StringIO(raw.decode(code))))
            return sum(1 for r in rows[1:] if sum(bool(v.strip()) for v in r) >= 2)
        except UnicodeDecodeError:
            continue
        except csv.Error:
            return None
    return None


def _split(label: str) -> tuple[str, str]:
    at = label.find("（")
    return (label[:at], label[at + 1:-1]) if at > 0 and label.endswith("）") else (label, "")


def groups(folder: str, project: Path, kind: str) -> list[dict]:
    """業務区分に当たるボタンを、まとまりごとに。links は書くところ（アドレス・名前・書いてある行の数）。"""
    base = f"/p/{quote(folder)}"
    out = []
    for title, acts in GROUPS:
        shown = []
        for act, label, kinds in acts:
            if kind not in kinds:
                continue
            links = [{"url": f"{base}/{page}", "label": name, "rows": None} for page, name in PAGES.get(act, ())]
            links += [{"url": f"{base}/form/{f.name}", "label": f.title, "rows": None} for f in formedit.FORMS.values() if f.action == act]
            links += [{"url": f"{base}/table?path={quote(t.path, safe='')}", "label": t.label, "rows": rows_in(project / t.path)}
                      for t in tableedit.TABLES.values() if t.action == act and kind in t.kinds]
            if act == "quantity" and kind == "設計":
                links += [{"url": f"{base}/quantity?path={quote('quantities/' + f.name, safe='')}", "label": f.name, "rows": None}
                          for f in sorted((project / "quantities").glob("*.yaml"))]
            name, note = _split(label)
            shown.append({"key": act, "name": name, "note": note, "final": act in FINAL, "links": links})
        if shown:
            out.append({"title": title, "acts": shown, "links": [x for a in shown for x in a["links"]]})
    return out
