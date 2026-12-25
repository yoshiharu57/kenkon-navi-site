"""記録の表（drafts/・env/・bridge/・photos/ の CSV）を、画面の表でそのまま書くための読み書き。

- 列は CSV の見出しのまま。値は判断せず、書いたとおりに入れる。日付として読めない値は保存したうえで知らせる。
- まだない記録は、各コマンドの列で空の表を出し、保存したときに作る。
- 決まった言葉がある列（区分・種類など）は選べるようにするが、ほかの言葉も書ける（各コマンドが知らせる）。
- 記録を読む側は1行に1件とみなすので、値の中の改行は空白にする。空欄だけの行は保存しない。
"""

from __future__ import annotations

import csv
import hashlib
import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .. import (basis, bridge, calcs, changes, compare, conditions, construction, ecodesign, emergency, env, envplan, estimate, flow, handover, improve, incidents, infosec, inquiries, liaison, loans, meeting_items, monthly, obstacles,
                photobook, planchange, privacy, recycling, repairs, sitework, subcontract, submittals, survey, thirdparty, siteinfo, specs)

MAX_ROWS = 2000
ALL, D, B, E = ("設計", "橋梁点検", "環境調査"), ("設計",), ("橋梁点検",), ("環境調査",)
_YN = ("有", "無")


@dataclass(frozen=True)
class Table:
    """画面で書ける記録の表。choices は 列 → 言葉。"""
    name: str
    label: str
    columns: tuple[str, ...]
    action: str               # 書いたあとに押すボタン（progress.BUTTONS のキー）
    kinds: tuple[str, ...] = ALL
    choices: dict[str, tuple[str, ...]] = field(default_factory=dict)
    area: str = "drafts"
    reuse: tuple[str, ...] = ()     # 同じ言葉をくり返し書く列。表にある言葉から選べるようにする
    note: str = ""
    move: bool = False              # 行の順番に意味がある（上へ・下へのボタンを出す）

    @property
    def path(self) -> str:
        return f"{self.area}/{self.name}"


TABLES = {t.name: t for t in (
    Table(submittals.LIST_NAME, "提出書類（提出日）", submittals.COLUMNS, "submittals"),
    Table(conditions.LIST_NAME, "設計条件と承諾", conditions.COLUMNS, "conditions", D,
          {"区分": tuple(conditions.KINDS), "図書等に": (conditions.SHOWN, conditions.NOT_SHOWN)}),
    Table(conditions.SURVEY_LIST_NAME, "調査条件と承諾", conditions.COLUMNS, "conditions", B + E,
          {"区分": tuple(conditions.SURVEY_KINDS), "図書等に": (conditions.SHOWN, conditions.NOT_SHOWN)}),
    Table(flow.LIST_NAME, "業務のフローチャート", flow.COLUMNS, "flow", ALL, move=True,
          note="上から順に、START から納品までの作業になる。内訳・照査・打合せは「、」で区切ると分かれて並ぶ（内訳には①②がつく）。"
               "業務計画書・報告書の 〔業務フロー〕 が、Word にするときこの図になる。まだ一覧がなければ、特記仕様書などから作った案を出す。"),
    Table(compare.LIST_NAME, "比較検討", compare.COLUMNS, "compare", D, {compare.RANK: compare.RANKS, compare.ADOPT: (compare.YES, compare.NO)},
          reuse=(compare.STUDY,), move=True,
          note="比べる案を1案1行で書く。「検討」は何の比較か（橋梁形式・擁壁構造など。同じ比較の案は同じ名前）。"
               "使わない項目は、すべての案で空欄にすると表に出ない。概算工事費は千円の数字だけを書く（比率は計算する）。"
               "図は「報告書に入れる図」のファイル名。評価・採用・選定理由は技術者が決める。"
               "報告書の 〔比較検討：橋梁形式〕 が、Word にするとき比較表になる。"),
    Table(estimate.LIST_NAME, "概算工事費", estimate.COLUMNS, "estimate", D, {"費目": estimate.KINDS}, reuse=("案・工区", "工種", "単価の根拠"), move=True,
          note="1項目1行。単価は監督職員と協議したもの（円の数字だけ）を技術者が書く。数量を空欄にすると、数量計算データの同じ工種・種別・規格・単位の数量を使う。"
               "諸経費・消費税は、単位に「%」、数量に率を書くと計算する。比較案や工区ごとに分けるときは「案・工区」に名前を書く。金額・合計はプログラムが計算する。"),
    Table(construction.LIST_NAME, "施工計画", construction.COLUMNS, "construction", D, {"区分": construction.KINDS}, move=True,
          note="施工方法・使用機械・施工管理・仮設備計画・特記事項を1件1行で書く（共通仕様書 第1211条(6)）。ないときは、内容に「なし」と書く。"
               "報告書の 〔施工計画〕 が、Word にするときこの表になる。"),
    Table(construction.STEP_NAME, "施工計画の工程", construction.STEP_COLUMNS, "construction", D, reuse=("根拠",), move=True,
          note="作業を1行ずつ書く。施工日数は「数量 ÷（日当り施工量 × 班数）」、工程の日数はそれに割増係数（雨天・休日など）を掛けて計算する。"
               "数量を空欄にすると数量計算データの数量を使う。日数を直接書くときは「施工日数」に書く。"
               "「前の作業」が空欄なら上の行の作業の後に始まる。ほかの作業の後なら作業の名前（「、」で区切る）、工事の始めからなら「着手」と書く。"),
    Table(siteinfo.LIST_NAME, "現況・法規制の整理", siteinfo.COLUMNS, "siteinfo", D, {"区分": siteinfo.KINDS, "該当": siteinfo.STATES},
          reuse=("窓口", "出典", "確認日"), move=True,
          note="計画箇所の現況を、資料で確かめて1項目1行で書く（地形・地質、自然・気象、土地利用、公共施設、遺跡・文化財など）。"
               "法規制は、砂防指定地・保安林・鳥獣保護区などを1つ1行にして、該当するか・必要な手続き・窓口を技術者が確かめて書く。"
               "図は「報告書に入れる図」に入れた画像のファイル名。出典は資料名・年月・ページまで書く。"
               "報告書の 〔現況：土地利用〕 は文と図と出典に、〔現況：法規制〕 は表になる。"),
    Table(specs.LIST_NAME, "設計諸元", specs.COLUMNS, "specs", D, {"比較": specs.SIGNS}, reuse=("箇所", "節", "単位", "適用基準", "図面・計算書"), move=True,
          note="設計で決めた寸法・規格を1つ1行で書く（例：平面計画・最小曲線半径・200・≧・150・m・理由・適用基準の名前とページ・平面図）。"
               "規定値が数字のときは比較を選ぶと、大小をプログラムが比べる。工種や規格の名前のように比べないものは、比較を空欄にする。"
               "項目の名前だけの行は候補なので、要らないものは行を消す。値・理由・適用基準は技術者が決める。"
               "報告書の 〔設計諸元：平面計画〕 が、Word にするときその節の表になる（交差点など箇所を分けるときは「箇所」に書いて〔設計諸元：交差点＋縦断計画〕）。"),
    Table(calcs.LIST_NAME, "計算結果", calcs.COLUMNS, "calcs", D, {"区分": calcs.KINDS, "比較": calcs.SIGNS},
          reuse=("構造物", "部位", "状態", "単位", "適用基準"), move=True,
          note="設計計算の照査を1つ1行で、計算書から写す（例：A1橋台・竪壁・地震時・コンクリートの圧縮応力度・5.2・≦・12.0・N/mm2）。"
               "「計算書のページ」は「安定計算書.pdf p.12」のように書くと、そのページに値があるかも確かめる（ページは PDF の先頭から数える）。"
               "範囲で決まる許容値は、比較を「範囲」にして -1.80〜16.00 のように書く。大小はプログラムが比べる。"
               "計算の条件・方法と照査の合否は照査技術者が確かめる。満たさない照査は、見直しか扱いを「対応」に書く。"
               "報告書の 〔計算結果：竪壁〕 が、Word にするときその言葉の行の表になる（〔計算結果：A1橋台＋竪壁〕は両方に当たる行）。"),
    Table(improve.LIST_NAME, "コスト縮減・新技術・生産性向上", improve.COLUMNS, "improve", D, {"区分": improve.KINDS, "採否": improve.CHOICES}, move=True,
          note="検討したことを1件1行で書く（共通仕様書 第1209条第11項・第12項）。登録番号は NETIS などの番号。費用は数字だけを書き、「費用の単位」に 円/m などを書くと、縮減率をプログラムが計算する。"
               "概略・予備設計の生産性向上の提案は、採否を「後の設計で検討」にする。検討して当たるものがなかったときは、項目に「なし」、理由にそのわけを書く。"),
    Table(recycling.MATERIAL_NAME, "リサイクル計画（資材）", recycling.MATERIAL_COLUMNS, "recycling", D, {"単位": recycling.UNITS}, reuse=("工区", "根拠"), move=True,
          note="工事で使う建設資材を1種類1行で、現場内利用・再生材・新材の内訳の量を書く（共通仕様書 第1209条第9項）。総利用量と再生資源利用率はプログラムが計算する。"
               "再生材利用可能量には他工事からの流用材も含める。土砂の量は地山換算。使わない種類は行を消すか、総利用量に 0 と書く。"),
    Table(recycling.WASTE_NAME, "リサイクル計画（副産物）", recycling.WASTE_COLUMNS, "recycling", D, {"単位": recycling.UNITS}, reuse=("工区", "根拠"), move=True,
          note="工事で発生する建設副産物を1種類1行で、現場内利用・他工事への搬出・再資源化施設への搬出・最終処分の内訳の量を書く。発生量と現場内利用率、発生土の計はプログラムが計算する。"
               "発生土の量は地山換算。発生しない種類は行を消すか、発生量に 0 と書く。最終処分するものは、再利用できない理由を備考に書く。"),
    Table(obstacles.LIST_NAME, "支障物件・埋設物", obstacles.COLUMNS, "obstacles", D,
          {"区分": obstacles.KINDS, "確認の方法": obstacles.WAYS, "支障": obstacles.STATES, "対応": obstacles.ACTIONS},
          reuse=("位置", "管理者", "確認した資料・日"), move=True,
          note="地下埋設物（水道・下水道・ガス・通信・電力など）と地上物件（電柱・標識・樹木など）を1件1行で書く。土被りは数字（m）で書く。"
               "支障になるか、どう対応するかは技術者が決める。区分に当たる物件がないときは、種類に「なし」と書く。"
               "報告書の 〔支障物件〕 が、Word にするときこの表になる。"),
    Table(handover.LIST_NAME, "申し送り事項", handover.COLUMNS, "handover", ALL, {"申し送り先": handover.STAGES, "載せる": (handover.YES, handover.NO)}, move=True,
          note="次の設計・施工・維持管理などに向けた課題・留意事項を1件1行で書く。「候補：」の行は、終わっていない協議事項などからプログラムが足したもの。"
               "載せるかを「載せる」の列で決め、内容・理由を読み手に合わせて書き直す（「もとの記録」は書き換えない）。ないときは、申し送る内容に「なし」と書く。"
               "報告書の 〔申し送り事項〕 が、Word にするときこの表になる。"),
    Table(survey.LIST_NAME, "現地踏査の記録", survey.COLUMNS, "survey", ALL, {"項目": survey.KINDS}, reuse=("地点",), move=True,
          note="現地で確かめたことを1件1行で書く。「設計への反映」「貸与資料との相違」は、なければ「なし」と書く。"
               "写真は、アップロードした写真のファイル名（P001.jpg など。いくつもあるときは「、」で区切る）。"
               "報告書の 〔現地踏査〕 が、Word にするときこの表と写真になる。"),
    Table(emergency.LIST_NAME, "緊急時の連絡先", emergency.COLUMNS, "emergency", ALL, {"区分": emergency.KINDS}, move=True,
          note="事故・災害のときの連絡先。発注者・受注者の行は、空欄なら業務台帳（発注者・監督職員・主任技術者）と会社情報から入る。"
               "最寄りの消防署・警察署・救急病院、管轄の労働基準監督署の名称と電話は、技術者が確かめて書く。"
               "業務計画書の 〔緊急連絡体制〕 が、Word にするとき表と連絡の順番の図になる。"),
    Table(basis.LIST_NAME, "使用する技術基準と承諾", basis.COLUMNS, "basis"),
    Table(envplan.LIST_NAME, "調査計画と実施日", envplan.COLUMNS, "envplan", E),
    Table(meeting_items.LIST_NAME, "打合せの協議・指示事項", meeting_items.COLUMNS, "meetings", ALL,
          {"対応状況": ("未", "対応中", "済", "対象外")}),
    Table(inquiries.LIST_NAME, "質問・問合せ・設計図書の点検", inquiries.COLUMNS, "inquiries", ALL, {"区分": inquiries.KINDS}),
    Table(loans.LIST_NAME, "貸与資料", loans.COLUMNS, "loans", ALL, {"形態": loans.FORMS}),
    Table(sitework.WORK_NAME, "現地作業", sitework.WORK_COLUMNS, "sitework", ALL, {"第三者の土地への立入": _YN}),
    Table(sitework.ID_NAME, "身分証明書", sitework.ID_COLUMNS, "sitework"),
    Table(thirdparty.LIST_NAME, "第三者被害・応急措置", thirdparty.COLUMNS, "thirdparty", B),
    Table(ecodesign.LIST_NAME, "環境配慮・維持管理の検討", ecodesign.COLUMNS, "eco", D),
    Table(liaison.LIST_NAME, "関係官公庁・地元関係者との協議", liaison.COLUMNS, "liaison", ALL, {"種類": liaison.KINDS}),
    Table(incidents.LIST_NAME, "事故・中止等", incidents.COLUMNS, "incidents", ALL, {"種類": incidents.KINDS}),
    Table(subcontract.LIST_NAME, "再委託", subcontract.COLUMNS, "subcontract", ALL, {"区分": subcontract.KINDS}),
    Table(privacy.LIST_NAME, "個人情報を含む資料", privacy.COLUMNS, "privacy", ALL,
          {"入手の区分": privacy.SOURCES, "返却等の方法": privacy.METHODS}),
    Table(infosec.DEVICE_NAME, "業務で使うパソコン・記録媒体", infosec.DEVICE_COLUMNS, "infosec"),
    Table(infosec.MOVE_NAME, "重要情報の移送", infosec.MOVE_COLUMNS, "infosec"),
    Table(changes.LIST_NAME, "業務内容の変更", changes.COLUMNS, "changes"),
    Table(planchange.LIST_NAME, "変更業務計画書", planchange.COLUMNS, "planchange", ALL, {"区分": ("提出", "不要と判断")}),
    Table(repairs.LIST_NAME, "修補の指示と完了", repairs.COLUMNS, "repairs"),
    Table(monthly.LIST_NAME, "履行状況（実績の進捗率・実施内容）", monthly.COLUMNS, "monthly", ALL, reuse=("報告月", "作業"),
          note="報告月は 2026-10 のように書く。月ごとの行は「履行状況報告書を作る」を押すと工程データから入る。実績は技術者が書く。"),
    Table("observations.csv", "確認記録（確認した種）", env.OBS_COLUMNS, "env", E, area="env", reuse=("調査時期", "地点", "分類群", "和名"),
          note="和名は、ひらがな・表記のゆれを「確認種リスト・重要種照合を作る」がそろえる。重要種の確認位置は取扱注意。"),
    Table(bridge.LIST_NAME, "橋梁一覧（諸元・点検予定日）", bridge.LIST_COLUMNS, "bridge", B, {"前回の区分": ("I", "II", "III", "IV")}, area="bridge",
          reuse=("路線名", "所在地", "管理者名", "橋梁形式"), note="点検調書を作ると、一覧の橋ごとに点検データができる（既にある点検データは書き換えない）。"),
    Table(photobook.LIST_NAME, "写真の一覧（写真台帳）", tuple(photobook.COLUMNS), "photos", kinds=(), choices={"台帳": (photobook.SKIP,)}, area="photos",
          reuse=("撮影場所",), note="写真を見ながら書くときは、業務の画面の「写真の説明」を使う。並べた順に台帳になる。"),
)}
# 名前が日・期限で終わっていても、日付を1つだけ書く欄ではないもの
_NOT_DAY = {"実施日"}


class TableError(ValueError):
    pass


def known(rel: str) -> Table | None:
    """業務フォルダからのパス → 決まった記録の表。"""
    t = TABLES.get(rel.rsplit("/", 1)[-1])
    return t if t is not None and t.path == rel else None


def choices(table: Table | None, head: list[str], rows: list[list[str]]) -> dict[str, tuple[str, ...]]:
    """列 → 選べる言葉。くり返し書く列は、表にもう書いてある言葉（多すぎるときは出さない）。"""
    if table is None:
        return {}
    out = dict(table.choices)
    for n, c in enumerate(head):
        if c in table.reuse:
            words = tuple(dict.fromkeys(r[n] for r in rows if r[n]))
            if len(words) <= 300:
                out[c] = words
    return out


def is_day(column: str, name: str = "") -> bool:
    """YYYY-MM-DD を1つ書く欄か。"""
    if name == envplan.LIST_NAME and column in ("開始", "終了"):
        return True
    return column not in _NOT_DAY and bool(re.search(r"(?:日|日付|期限)$", column))


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else ""


def _one_line(v) -> str:
    return re.sub(r"\s*[\r\n]+\s*", " ", str(v if v is not None else "")).strip()


def read(path: Path) -> tuple[list[str], list[list[str]]]:
    """（見出し, 行）。まだない記録は決まった列で空の表。列の数が合わない行があれば、黙って値を落とさずに TableError。"""
    if not path.is_file():
        table = known(f"{path.parent.name}/{path.name}")
        if table is None:
            raise TableError(f"{path.name} がありません")
        return list(table.columns), []
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            text = raw.decode("cp932")      # Excel で「CSV」保存したもの
        except UnicodeDecodeError:
            raise TableError(f"{path.name} の文字を読めません。Excel で「CSV UTF-8」で保存し直してください") from None
    got = [r for r in csv.reader(io.StringIO(text, newline="")) if any(c.strip() for c in r)]
    if not got:
        raise TableError(f"{path.name} に見出しの行がありません")
    head = [_one_line(c) for c in got[0]]
    rows = []
    for n, r in enumerate(got[1:], 2):
        if any(c.strip() for c in r[len(head):]):
            raise TableError(f"{path.name} の{n}行目は、見出しより列が多くなっています（値の中の「,」など）。「文字のまま編集」で直してください")
        rows.append([_one_line(c) for c in r[:len(head)]] + [""] * (len(head) - len(r)))
    if len(rows) > MAX_ROWS:
        raise TableError(f"{path.name} は {len(rows)}行あります。画面の表は {MAX_ROWS}行までです。Excel で直してください")
    return head, rows


def to_day(text: str) -> str:
    """「2026/10/5」「令和8年10月5日」「R8.10.5」を YYYY-MM-DD にする。日付として読めなければそのまま。"""
    t = re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))
    m = re.fullmatch(r"(令和|R|r)?(\d{1,4}|元)[-/.年](\d{1,2})[-/.月](\d{1,2})日?", t)
    if not m:
        return text
    y = 1 if m.group(2) == "元" else int(m.group(2))
    if m.group(1):
        y += 2018
    try:
        return date(y, int(m.group(3)), int(m.group(4))).isoformat() if y >= 1900 else text
    except ValueError:
        return text


def bad_days(name: str, head: list[str], rows: list[list[str]]) -> list[str]:
    """日付の欄のうち、日付として読めないもの（[要確認…] は除く）。"""
    out = []
    for n, r in enumerate(rows, 1):
        for c, v in zip(head, r):
            if v and is_day(c, name) and not v.startswith("[要確認"):
                try:
                    date.fromisoformat(v)
                except ValueError:
                    out.append(f"{n}行目の{c}「{v}」")
    return out


def save(path: Path, rows, seen: str) -> list[list[str]]:
    """表を書き、書いた行を返す。日付の欄は YYYY-MM-DD にそろえる。見出しは変えない。画面を開いたあとに書き換わっていれば TableError。"""
    if digest(path) != seen:
        raise TableError(f"{path.name} は、画面を開いたあとに書き換えられています。開き直してから書いてください（保存していません）")
    head, _ = read(path)
    if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
            isinstance(r, list) and len(r) == len(head) and all(isinstance(c, str) for c in r) for r in rows):
        raise TableError("表の形が正しくありません（保存していません）。画面を開き直してください")
    clean = [[to_day(v) if v and is_day(c, path.name) else v for c, v in zip(head, r)]
             for r in ([_one_line(c) for c in r] for r in rows) if any(r)]
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as f:     # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(head)
        w.writerows(clean)
    tmp.replace(path)
    return clean
