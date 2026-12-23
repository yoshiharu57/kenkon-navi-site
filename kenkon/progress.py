"""業務の進み具合（業務の画面と python -m kenkon status）。

業務フォルダのファイルから、手順ごとの状態を機械的に調べる。内容の良し悪しは判断しない。
- 済：成果がある
- 要確認：成果はあるが、元のデータの方が新しい（作り直しが必要）、照査技術者の記入待ち など
- 未：まだ作っていない
- 対象外：資料がないなど、この業務では手順に当たらない
ページを開くたびに調べるので、ファイルの有無と更新日時だけを見る（重い読み込みはしない）。
"""

from __future__ import annotations

import csv
import re

from dataclasses import dataclass
from datetime import date
from pathlib import Path

from . import calcs, compare, construction, estimate, handover, improve, keep, ledger, obstacles, ocr, pdftext, recycling, siteinfo, specs, survey as _survey
from . import basis, bridgestatus, env, records, conditions, deliverables, roadwork, ecodesign, studyresults, envplan, infosec, incidents, inquiries, thirdparty, sensitive, planchange, liaison, loans, meeting_items, privacy, repairs, subcontract, report, sitework, submittals

DONE, CHECK, TODO, NA = "済", "要確認", "未", "対象外"
PLAN_DAYS = 14   # 業務計画書：契約締結後14日（休日等を含む）以内（栃木県 業務委託共通仕様書 第1112条）
SOON_DAYS = 7    # この日数以内の期限は「近い」として目立たせる


@dataclass
class Step:
    label: str
    status: str
    detail: str = ""
    action: str = ""   # 次に使うボタン（BUTTONS のキー）

    @property
    def button(self) -> str:
        return BUTTONS.get(self.action, "")

    @property
    def phase(self) -> str:
        """行う時期の目安（着手のとき／業務の途中／まとめ・提出）。"""
        if self.label.startswith("設計図書の点検") or self.action in _FIRST or self.action == "docx" and "計画書" in self.label:
            return FIRST
        return LAST if self.action in _LAST or self.action == "docx" else MIDDLE


FIRST, MIDDLE, LAST = PHASES = ("着手のとき", "業務の途中", "まとめ・提出")
_FIRST = frozenset("ledger extract ocr plancheck schedule flow emergency submittals basis conditions loans infosec roadwork".split())
_LAST = frozenset("report check review delivery edelivery completion repairs deliverables results sensitive".split())
NOW_MAX = 8        # 「いま行うこと」に出す数


# 業務の画面のボタン名（web/actions.py と合わせる）。CLI では python -m kenkon <キー> に当たる
BUTTONS = {
    "todo": "[要確認] の一覧表を作る",
    "tables": "表の差し込みを確かめる",
    "ledger": "台帳を開く",
    "extract": "発注者資料（PDF・Word・Excel）から文字を取り出す",
    "ocr": "スキャンのページの文字を読み取る",
    "docx": "Wordを作る",
    "form": "様式に差し込む",
    "schedule": "業務工程表を作る",
    "plancheck": "業務計画書の記載事項を確かめる",
    "quantity": "数量計算書を作る",
    "bridge": "点検調書と国交省の点検記録様式1〜3を作る",
    "env": "確認種リスト・重要種照合を作る",
    "envplan": "調査計画と実施状況を作る",
    "photos": "写真台帳を作る",
    "meetings": "打合せの協議・指示事項の処理一覧を作る",
    "outline": "参考報告書の章立てから報告書の下書きのひな形を作る",
    "outline_plan": "参考の業務計画書の章立てから業務計画書のひな形を作る",
    "report": "報告書をまとめる",
    "flow": "業務フローを作る",
    "emergency": "緊急時の連絡体制を作る",
    "survey": "現地踏査報告書を作る",
    "compare": "比較検討表を作る",
    "estimate": "概算工事費を作る",
    "construction": "施工計画書を作る",
    "siteinfo": "現況・法規制の整理を作る",
    "specs": "設計諸元の一覧を作る",
    "calcs": "計算結果の一覧を作る",
    "improve": "コスト縮減・新技術・生産性向上の検討の表を作る",
    "recycling": "リサイクル計画書を作る",
    "obstacles": "支障物件・埋設物の一覧を作る",
    "handover": "申し送り事項を作る",
    "basis": "使用する技術基準の一覧を作る",
    "planchange": "業務計画書の変更を確かめる",
    "inquiries": "質疑応答の記録を作る",
    "thirdparty": "第三者被害・応急措置の記録を作る",
    "bridgestatus": "橋ごとの点検の進み具合を作る",
    "conditions": "設計条件・調査条件の一覧を作る",
    "eco": "環境配慮・維持管理の検討一覧を作る",
    "results": "調査業務の成果を確かめる",
    "deliverables": "設計種別の成果品一覧表と照らし合わせる",
    "roadwork": "設計種別・調査種別の業務内容を確かめる",
    "sensitive": "重要種の位置の確認",
    "loans": "貸与資料の管理簿を作る",
    "monthly": "履行状況報告書を作る",
    "changes": "業務内容の変更対比表を作る",
    "extension": "履行期間の変更を整理する",
    "sitework": "現地作業の管理表を作る",
    "submittals": "提出書類の管理簿を作る",
    "check": "整合チェック・照査チェックリストを作る",
    "review": "照査報告書を作る",
    "delivery": "成果品をまとめる",
    "edelivery": "電子納品の事前確認",
    "completion": "完了検査の準備表を作る",
    "repairs": "修補の管理表を作る",
    "subcontract": "再委託の管理表を作る",
    "liaison": "関係者との協議記録を作る",
    "incidents": "事故・一時中止等の記録を作る",
    "privacy": "個人情報の管理台帳を作る",
    "infosec": "行政情報の流出防止対策の記録を作る",
}


def _pending(paths: list[Path], project: Path | None = None, led=None) -> int:
    """[要確認] の件数。project があれば、Word にするとき表の差し込みから出るものも数える。"""
    from . import review_plan
    n = 0
    for f in paths:
        try:
            text = f.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError):
            continue
        n += len(re.findall(r"\[要確認[^\]]*\]", text))
        if project is not None:
            n += review_plan.table_pending(project, text, led)
    return n


def _texts(paths: list[Path]) -> list[str]:
    out = []
    for f in paths:
        try:
            out.append(f.read_text(encoding="utf-8"))
        except (OSError, UnicodeDecodeError):
            pass
    return out


def _has_references(p: Path, led) -> bool:
    """同じ業務区分の参考報告書（projects/_参考報告書/<業務区分>/）があるか。"""
    from . import references
    kind = str(led.get("業務区分") or "")
    return any(k == kind for k, _ in references.ref_dirs(p.parent))


def _files(d: Path, pattern: str) -> list[Path]:
    return sorted(f for f in d.glob(pattern) if f.is_file() and not f.name.startswith((".", "~$"))) if d.is_dir() else []


def _newest(paths: list[Path]) -> float:
    return max((p.stat().st_mtime for p in paths), default=0.0)


def _made(outs: list[Path], sources: list[Path], label: str, action: str, what: str = "") -> Step:
    """成果 outs と元データ sources の新旧で状態を決める。"""
    if not outs:
        return Step(label, TODO, what or "まだ作っていません", action)
    if sources and _newest(sources) > min(o.stat().st_mtime for o in outs) + 1:
        return Step(label, CHECK, "元のデータが成果より新しくなっています。作り直してください", action)
    return Step(label, DONE, "、".join(o.name for o in outs[:3]) + (" ほか" if len(outs) > 3 else ""), action)


def _if_blank(st: Step, blank: bool, status: str, detail: str) -> Step:
    """成果のファイルがあっても、もとの記録がひな形のまま（blank）なら済にしない。"""
    if st.status == DONE and blank:
        st.status, st.detail = status, detail
    return st


def _sensitive_step(p: Path) -> Step:
    label = "重要種の位置の確認（公開版）"
    if not (p / "env" / "observations.csv").exists():
        return Step(label, TODO, "確認記録（env/observations.csv）がありません", "sensitive")
    if env.is_empty(p / "env" / "observations.csv"):
        return Step(label, TODO, "確認記録（env/observations.csv）にまだ記録がありません", "sensitive")
    docs = [f for f in sensitive.target_files(p) if f.name != "確認種リスト.xlsx"]
    st = _made(_files(p / "output", sensitive.OUT_NAME), docs + [p / "env" / "observations.csv"], label, "sensitive",
               "報告書の公開版を作る前に確かめる")
    if st.status == DONE:
        try:
            res = sensitive.scan(p)
        except (OSError, ValueError):
            return st
        if res.public_hits:
            st.status, st.detail = CHECK, f"公開版に重要種の位置の手がかり {len(res.public_hits)}箇所（位置を伏せる）"
        elif not res.public_files and res.species:
            st.detail = "公開版（ファイル名に「公開」）はまだありません"
    return st


_CHANGE_COLUMNS = ("変更数量", "変更理由", "根拠（打合せ簿）")


def _undated(p: Path, led) -> int:
    """工程データの作業のうち、開始か終了が書いていないものの件数。"""
    from . import schedule
    try:
        return sum(1 for t in schedule.load(p, led).tasks if not t.start or not t.end)
    except (OSError, ValueError):
        return 0


def _bridgestatus_step(p: Path) -> Step:
    label = "橋ごとの点検の進み具合"
    res = bridgestatus.build(p)
    if not res.rows:
        return Step(label, TODO, "bridge/ に点検データも橋梁一覧もありません", "bridgestatus")
    n, ok = len(res.rows), res.count(bridgestatus.CONFIRMED)
    site = sum(1 for r in res.rows if r.done_on_site)
    detail = f"全{n}橋のうち現地点検済み {site}橋、区分確定 {ok}橋"
    if res.late:
        return Step(label, CHECK, f"{detail}。点検予定日を過ぎた橋 {len(res.late)}橋（{'、'.join(r.name for r in res.late[:3])}）", "bridgestatus")
    return Step(label, DONE if ok == n else CHECK, detail if ok == n else f"{detail}（区分の確定は技術者）", "bridgestatus")


def _thirdparty_step(p: Path) -> Step:
    label = "第三者被害・応急措置の記録（様式3 特記事項）"
    n = thirdparty.open_count(p)
    if n is None:
        iv = thirdparty.iv_drafts(p)
        if iv:
            return Step(label, CHECK, f"区分（案）IV の橋があります（{'、'.join(iv[:3])}）。監督職員への報告の要否を記録する", "thirdparty")
        return Step(label, NA, "第三者被害のおそれ（うき・剥離、腐食片など）があったら記録する", "thirdparty")
    st = _made(_files(p / "output", thirdparty.OUT_NAME), _files(p / "drafts", thirdparty.LIST_NAME) + _files(p / "bridge", "*.yaml"),
               label, "thirdparty")
    if st.status == DONE and n:
        st.status, st.detail = CHECK, f"対応が残っている記録 {n}件（措置なし・未報告、または措置の要否が空欄）"
    elif (st.status == DONE and not thirdparty.read_list(p / "drafts" / thirdparty.LIST_NAME)
          and not any(r.done_on_site for r in bridgestatus.build(p).rows)):
        st.status, st.detail = TODO, "現地点検をした橋（定期点検実施年月日のある点検データ）がまだありません"
    return st


def _planchange_step(p: Path, led) -> Step:
    label = "業務計画書の変更（変更業務計画書。第1112条第3項）"
    try:
        found = planchange.latest_diffs(p, led)
    except ValueError:
        return Step(label, CHECK, f"drafts/{planchange.SNAP_NAME} を読めません", "planchange")
    if found is None:
        submitted = any(x.name == submittals.PLAN and x.submitted for x in submittals.items(p, led))
        return Step(label, TODO if submitted else NA,
                    "提出した業務計画書の時点の台帳を記録していません" if submitted
                    else "業務計画書の提出日を記録すると、提出後の台帳の変更を知らせる", "planchange")
    base, diffs = found
    if diffs:
        return Step(label, CHECK, f"{base['区分']}（{base['日付']}）のあとに台帳の {len(diffs)}項目が変わった（"
                    + "、".join(d.item for d in diffs[:4]) + (" ほか" if len(diffs) > 4 else "")
                    + "）。重要な変更なら変更業務計画書を提出する", "planchange")
    return Step(label, DONE, f"{base['区分']}（{base['日付']}）から台帳は変わっていません", "planchange")


def _edelivery_ng(path: Path) -> int | None:
    """電子納品_事前確認.xlsx の「要修正」の件数（結果は D 列、5行目から）。読めなければ None。"""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        try:
            return sum(1 for (v,) in wb.worksheets[0].iter_rows(min_row=5, min_col=4, max_col=4, values_only=True) if v == "要修正")
        finally:
            wb.close()
    except Exception:  # noqa: BLE001 - 進み具合の表示は止めない
        return None


_BLANK = re.compile(r"^===== (?P<name>.+\.pdf) p\.(?P<no>\d+) =====\n(?=\s*(?:=====|\Z))", re.M | re.I)


def _scans(p: Path) -> int:
    """取り出した文字のファイルで、文字がなく、機械での読み取りもまだのページの数。"""
    n = 0
    for f in _files(p / "input" / "_text", "*.txt"):
        nos = {int(m["no"]) for m in _BLANK.finditer(f.read_text(encoding="utf-8", errors="replace"))}
        src = next((x for x in pdftext.sources(p / "input") if pdftext.text_stem(x) == f.stem), None) if nos else None
        if src:
            n += len(nos - set(ocr.load(p, src).pages))
    return n


def _envplan_step(p: Path, led) -> Step:
    out = p / "output"
    ep = envplan.load(p, led)
    if ep is None:
        return (Step("調査計画と実施状況", TODO, "調査計画（分類群・調査時期・予定期間・地点・手法）がまだありません", "envplan"))
    else:
        st = _made(_files(out, envplan.OUT_NAME), [ep.path] + _files(p / "env", "*"), "調査計画と実施状況", "envplan")
        if ep.late:
            st.status, st.detail = CHECK, (f"予定期間を過ぎて記録がない調査 {len(ep.late)}件（"
                                           + "、".join(f"{x.group}・{x.season}" for x in ep.late[:3]) + "）")
        undated = sum(1 for x in ep.plans if not x.start_day or not x.end_day)
        return (_if_blank(st, bool(undated) or not ep.plans, CHECK, f"開始・終了が書いていない調査 {undated}件" if undated else "調査計画がまだ1件も書いてありません"))


def _guard(make, p: Path, label: str, action: str) -> Step:
    """記録のファイルがこわれていて読めなくても、業務の画面は開けるようにする。"""
    try:
        return make(p)
    except (ValueError, csv.Error, OSError):
        return Step(label, CHECK, "記録のファイルを読めません（文字コードか書き方がこわれています）。開いて直すか、「変更の履歴」で前の内容に戻してください", action)


def steps(project: Path, led) -> list[Step]:
    p = Path(project)
    out, kind = p / "output", str(led.get("業務区分") or "")
    errs = [i for i in led.issues if i.level == "エラー"]
    s: list[Step] = [Step("業務台帳", CHECK if errs else DONE, f"エラー {len(errs)}件" if errs else "エラーなし", "ledger")]

    pdfs = _files(p / "input", "*.pdf")
    if not pdfs:
        s.append(Step("発注者資料の文字の取り出し", NA, "input/ に PDF がありません", "extract"))
    else:
        s.append(_made(_files(p / "input" / "_text", "*"), pdfs, "発注者資料の文字の取り出し", "extract"))
        if scans := _scans(p):
            s.append(Step("スキャンのページの文字の読み取り", TODO, f"文字のないページが{scans}ページある", "ocr") if ocr.program() else
                     Step("スキャンのページの文字の読み取り", NA, f"文字のないページが{scans}ページある。読み取りソフトが入っていないので、ページの絵を見て書く", "ocr"))

    plan_md = [f for f in _files(p / "drafts", "*計画書*.md") if not meeting_items.is_report_chapter(f.name)]
    plan_doc = _files(out, "*計画書*.docx")
    refs = _has_references(p, led)
    if plan_doc:
        from . import review_plan
        st = _made(plan_doc, plan_md + review_plan.table_sources(p, _texts(plan_md)), "業務計画書（Word）", "docx")
        pend = _pending(plan_md, p, led)
        if st.status == DONE and pend:
            st.status, st.detail = CHECK, f"下書きに [要確認] が {pend}件 残っています"
        s.append(st)
    elif plan_md:
        pend = _pending(plan_md, p, led)
        s.append(Step("業務計画書（Word）", CHECK, f"下書きはあるが Word にしていません（[要確認] {pend}件）" if pend
                      else "下書きはあるが Word にしていません", "docx"))
    else:
        s.append(Step("業務計画書（Word）", TODO, "契約締結後14日以内に提出（共通仕様書 第1112条）"
                      + ("。参考報告書の章立てからひな形を作れます" if refs else ""), "outline_plan" if refs else "docx"))

    if plan_md:
        from .plancheck import OUT_NAME as _PC
        s.append(_made(_files(out, _PC), plan_md + [p / "ledger.json"], "業務計画書の記載事項（第1112条）", "plancheck",
                       "下書きの記載事項をまだ確かめていません"))

    sched = _files(p / "schedule", "*.yaml")
    st = _made(_files(out, "業務工程表.xlsx"), sched, "業務工程表", "schedule")
    undated = _undated(p, led)
    s.append(_if_blank(st, bool(undated), CHECK, f"開始・終了が書いていない作業 {undated}件（工程表に [要確認] と出る）"))

    meetings = meeting_items.minutes(p)
    planned = (led.get("打合せ") or {}).get("回数")
    s.append(Step("打合せ記録簿", DONE if meetings else TODO,
                  f"下書き {len(meetings)}件" + (f"（台帳の打合せ回数 {planned}回）" if planned else ""), "form"))

    mins = meeting_items.minutes(p)
    if not mins:
        s.append(Step("協議・指示事項の処理", NA, "打合せ記録簿の下書きがありません", "meetings"))
    else:
        st = _made(_files(out, meeting_items.OUT_NAME), mins + _files(p / "drafts", meeting_items.LIST_NAME),
                   "協議・指示事項の処理", "meetings")
        n = meeting_items.open_count(p)
        if st.status == DONE and n:
            st.status, st.detail = CHECK, f"未処理（未・対応中）{n}件。対応状況・対応内容は技術者が書く"
        s.append(st)

    if handover.recorded(p):
        st = _made(_files(out, handover.OUT_NAME), _files(p / "drafts", handover.LIST_NAME), "申し送り事項", "handover")
        left = handover.check(handover.load(p), handover.candidates(p, led))
        if left:
            st.status, st.detail = CHECK, left[0]
        s.append(st)
    if kind == "設計":
        survey = [f for f in _files(p / "drafts", "*踏査*.md") + _files(out, "*踏査*.docx") if not meeting_items.is_report_chapter(f.name)]
        s.append(Step("現地踏査報告書", DONE if survey else TODO, "、".join(f.name for f in survey[:2]) or ("記録はあるが、報告書を作っていません" if _survey.recorded(p) else "まだ作っていません（現地踏査の記録に書く）"), "survey"))
        if estimate.priced(p):       # 概算工事費は、算定する業務だけ
            from . import quantity
            s.append(_made(_files(out, estimate.OUT_NAME), _files(p / "drafts", estimate.LIST_NAME) + quantity.data_files(p), "概算工事費", "estimate"))
        if construction.recorded(p):
            from . import quantity
            made = [f for f in _files(out, "*施工計画書*.docx")]
            s.append(_made(made, _files(p / "drafts", construction.LIST_NAME) + _files(p / "drafts", construction.STEP_NAME) + quantity.data_files(p),
                           "施工計画書", "construction"))
        if siteinfo.recorded(p):
            st = _made(_files(out, siteinfo.OUT_NAME), _files(p / "drafts", siteinfo.LIST_NAME), "現況・法規制の整理", "siteinfo")
            left = siteinfo.check(p, siteinfo.load(p))
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        if specs.recorded(p):
            st = _made(_files(out, specs.OUT_NAME), _files(p / "drafts", specs.LIST_NAME), "設計諸元の一覧", "specs")
            left = specs.check(specs.load(p))
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        if calcs.recorded(p):
            st = _made(_files(out, calcs.OUT_NAME), _files(p / "drafts", calcs.LIST_NAME), "計算結果の一覧", "calcs")
            left = calcs.check(calcs.load(p))
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        if improve.recorded(p):
            st = _made(_files(out, improve.OUT_NAME), _files(p / "drafts", improve.LIST_NAME), "コスト縮減・新技術などの検討", "improve")
            left = improve.check(p, improve.load(p), led)
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        if recycling.recorded(p):
            s.append(_made(_files(out, recycling.OUT_NAME), _files(p / "drafts", recycling.MATERIAL_NAME) + _files(p / "drafts", recycling.WASTE_NAME),
                           "リサイクル計画書", "recycling"))
        if obstacles.recorded(p):
            st = _made(_files(out, obstacles.OUT_NAME), _files(p / "drafts", obstacles.LIST_NAME), "支障物件・埋設物の一覧", "obstacles")
            left = obstacles.check(obstacles.load(p))
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        if compare.recorded(p):      # 比較検討は、する業務だけ
            st = _made(_files(out, compare.OUT_NAME), _files(p / "drafts", compare.LIST_NAME), "比較検討", "compare")
            left = compare.check(p, *compare.load(p))
            if st.status == DONE and left:
                st.status, st.detail = CHECK, f"確認事項 {len(left)}件：{left[0]}"
            s.append(st)
        smd = [f for f in _files(p / "drafts", "*概要書*.md") if not meeting_items.is_report_chapter(f.name)]   # 報告書の章「設計概要書」は除く
        sdoc = _files(out, "*概要書*.docx")
        if sdoc:
            s.append(_made(sdoc, smd, "設計業務成果概要書", "docx"))
        else:
            s.append(Step("設計業務成果概要書", CHECK if smd else TODO,
                          "下書きはあるが Word にしていません" if smd else "第1211条の成果の1つ（光AIの「設計業務成果概要書」で下書き）", "docx"))
        c_open = conditions.open_count(p)
        if c_open is None:
            s.append(Step("設計条件の承諾（第1209条）", TODO, "設計条件の一覧がまだありません（着手にあたり設計条件を設定し、監督職員の承諾を得る）", "conditions"))
        else:
            st = _made(_files(out, conditions.OUT_NAME), _files(p / "drafts", conditions.LIST_NAME), "設計条件の承諾（第1209条）", "conditions")
            blank = conditions.is_blank(p / "drafts" / conditions.LIST_NAME)
            if st.status == DONE and c_open and not blank:
                st.status, st.detail = CHECK, f"承諾・協議の記録がない {c_open}件"
            s.append(_if_blank(st, blank, TODO, "一覧に設計条件がまだ1件も書いてありません"))
        e_open = ecodesign.open_count(p)
        label = "環境配慮・維持管理への配慮の検討（第1212条・第1213条）"
        if e_open is None:
            s.append(Step(label, TODO, "検討一覧がまだありません（エコマテリアル・グリーン購入・建設リサイクル・建設汚泥・維持管理）", "eco"))
        else:
            st = _made(_files(out, ecodesign.OUT_NAME), _files(p / "drafts", ecodesign.LIST_NAME), label, "eco")
            if st.status == DONE and e_open:
                st.status, st.detail = CHECK, f"未検討・協議待ち {e_open}件"
            s.append(st)
        r_miss = roadwork.missing_count(p, led)
        if r_miss is not None:
            label = "設計種別の業務内容と貸与資料（道路編・河川編）"
            st = _made(_files(out, roadwork.OUT_NAME), [p / "ledger.json"] + _files(p / "drafts", "*.md") + _files(p / "drafts", "貸与資料管理簿.csv"),
                       label, "roadwork")
            if st.status == DONE and r_miss:
                st.status, st.detail = CHECK, f"下書き・記録に見当たらない業務内容・設計概要書の項目 {r_miss}件（言葉の有無だけを見る目安）"
            elif st.status == TODO:
                st.detail = "設計種別ごとの業務内容・設計概要書の項目・標準の貸与資料を一覧にする"
            s.append(st)
        d_miss = deliverables.missing_count(p, led)
        if d_miss is not None:
            label = "設計種別の成果品一覧表との照合（道路編・河川編）"
            st = _made(_files(out, deliverables.OUT_NAME), [p / "ledger.json"] + _files(p / "delivery", "成果品.yaml"), label, "deliverables")
            if st.status == DONE and d_miss:
                st.status, st.detail = CHECK, f"名前が見当たらない成果品 {d_miss}件（名前だけを見る目安）"
            elif st.status == TODO:
                st.detail = "業務内容の設計種別の成果品（図面・計算書）と縮尺を一覧にする"
            s.append(st)
        from . import quantity
        yamls = quantity.data_files(p)
        if yamls:
            s.append(_made(_files(out, "数量計算書_*.xlsx") + _files(out, "数量集計表.xlsx"), yamls, "数量計算書・数量集計表", "quantity"))
        else:
            s.append(Step("数量計算書・数量集計表", TODO, "quantities/ に数量計算データがありません（記入前のひな形は数えない）", "quantity"))
    if kind == "橋梁点検":
        from .bridge import SUMMARY_NAME, filled_files
        data = filled_files(p)
        st = _made(_files(out, "点検記録様式_*.xlsx") + _files(out, SUMMARY_NAME), data + _files(p / "photos", "*"),
                   "点検調書・国交省様式・点検結果総括表", "bridge", "" if data else "bridge/ に点検データ（*.yaml）がありません（記入前のひな形は数えない）")
        if not data:
            st.status, st.detail = TODO, "bridge/ に点検データ（*.yaml）がありません（記入前のひな形は数えない）"
        made = len(_files(out, "点検記録様式_*.xlsx"))
        if st.status == DONE:
            st.detail = f"{len(data)}橋（国交省様式 {made}件、{SUMMARY_NAME}）"
            if not _files(out, SUMMARY_NAME) or made < len(data):
                st.status, st.detail = CHECK, f"点検データ {len(data)}橋のうち国交省様式 {made}件。作り直してください"
        s.append(st)
        s.append(_guard(_bridgestatus_step, p, "橋ごとの点検の進み具合", "bridgestatus"))
        s.append(_guard(_thirdparty_step, p, "第三者被害の記録", "thirdparty"))
    if kind == "環境調査":
        s.append(_guard(lambda p: _envplan_step(p, led), p, "調査計画と実施状況", "envplan"))
        st = _made(_files(out, "確認種リスト*.xlsx"), _files(p / "env", "*"), "確認種リスト・重要種の照合", "env")
        if (p / "env" / "observations.csv").exists() and env.is_empty(p / "env" / "observations.csv"):
            st.status, st.detail = TODO, "確認記録（env/observations.csv）にまだ記録がありません"
        s.append(st)
        s.append(_sensitive_step(p))

    chs = report.chapters(p)
    name = report.default_title(led)
    if chs:
        from . import review_plan
        texts = _texts([c.path for c in chs])
        st = _made(_files(out, f"{name}.docx"), [c.path for c in chs] + review_plan.table_sources(p, texts), f"{name}（Word）", "report")
        tables = [review_plan.table_pending(p, t, led) for t in texts]
        each = [c.pending + k for c, k in zip(chs, tables)]
        pend = sum(each)
        if pend:
            most = sorted((x for x in zip(chs, each) if x[1]), key=lambda x: -x[1])[:3]
            left = "、".join(f"第{c.no}章 {k}件" for c, k in most)
            done_ch = sum(1 for k in each if not k)
            msg = (f"章の下書き {len(chs)}章のうち {done_ch}章は書き終わり、[要確認] が {pend}件 残っています（多い章：{left}"
                   + (f"。うち表の差し込みから {sum(tables)}件：もとの記録を書くと消える" if sum(tables) else "") + "）")
            if st.status == DONE:
                st.status, st.detail = CHECK, msg
            elif st.status == TODO:
                st.detail = msg
        s.append(st)
    else:
        s.append(Step(f"{name}（Word）", TODO, "章の下書き（drafts/報告書_第1章.md など）がありません"
                      + ("。参考報告書の章立てからひな形を作れます" if refs else ""), "outline" if refs else "report"))

    photos = [f for f in _files(p / "photos", "*") if f.suffix.lower() in (".jpg", ".jpeg", ".png")]
    if photos:
        s.append(_made(_files(out, "写真台帳.xlsx"), photos + _files(p / "photos", "写真台帳.csv"), "写真台帳", "photos"))
    else:
        s.append(Step("写真台帳", NA, "photos/ に写真がありません", "photos"))

    checklist = _files(out, "照査チェックリスト.xlsx")
    reviewed = _files(p / "review", "*.xlsx")
    if not checklist:
        s.append(Step("整合チェック・照査チェックリスト", TODO, "まだ作っていません", "check"))
    elif not reviewed:
        s.append(Step("整合チェック・照査チェックリスト", CHECK, "照査技術者の記入待ち（記入したものを「照査」にアップロードする）"))
    else:
        s.append(Step("整合チェック・照査チェックリスト", DONE, f"記入済み：{reviewed[-1].name}", "check"))
    s.append(_if_blank(_made(_files(out, "照査報告書*.docx"), reviewed, "照査報告書", "review"), not reviewed, CHECK,
                       "照査結果が未記入のチェックリストから作ったもの。記入済みのチェックリストを「照査」に入れて作り直す"))

    if kind == "設計":
        ed = _made(_files(out, "電子納品_事前確認.xlsx"), _files(p / "delivery", "*"), "電子納品の事前確認", "edelivery")
        ng = _edelivery_ng(out / "電子納品_事前確認.xlsx") if ed.status == DONE else None
        if ng:
            ed.status, ed.detail = CHECK, f"要修正 {ng}件（電子納品_事前確認.xlsx）"
        s.append(ed)
    reports = _files(out, "履行状況報告書_*.xlsx")
    if not (p / "schedule" / "工程表.yaml").exists() and not reports:
        s.append(Step("履行状況報告（毎月）", TODO, "先に業務工程表（工程データ）を作ります", "monthly"))
    else:
        st = _made(sorted(reports, key=lambda f: f.stat().st_mtime)[-1:], _files(p / "drafts", "履行状況.csv"),
                   "履行状況報告（毎月）", "monthly", "まだ作っていません（第1134条）")
        if reports and st.status == DONE:
            st.detail = f"{len(reports)}か月分（最新 {sorted(reports, key=lambda f: f.stat().st_mtime)[-1].name}）"
        s.append(_if_blank(st, records.is_blank(p / "drafts" / "履行状況.csv", "実績進捗率（%）", "実施内容"), CHECK,
                           "実績の進捗率・実施内容がまだ書いてありません（技術者が drafts/履行状況.csv に書く）"))

    if (p / "drafts" / "業務内容の変更.csv").exists():
        st = _made(_files(out, "業務内容変更対比表.xlsx"), [p / "drafts" / "業務内容の変更.csv", p / "ledger.json"],
                   "業務内容の変更対比表", "changes")
        s.append(_if_blank(st, records.is_blank(p / "drafts" / "業務内容の変更.csv", *_CHANGE_COLUMNS), NA,
                           "変更数量・変更理由の記入はありません（変更契約の協議があったら書く）"))
    else:
        s.append(Step("業務内容の変更対比表", NA, "業務内容の変更がなければ不要です（変更契約の協議に使う）", "changes"))

    sub = p / "drafts" / submittals.LIST_NAME
    if sub.exists():
        st = _made(_files(out, submittals.OUT_NAME), [sub, p / "ledger.json"], "提出書類の管理（期限と提出日）", "submittals")
        late = [x.name for x in submittals.items(p, led) if not x.submitted and x.due and x.due < date.today()]
        if st.status == DONE and late:
            st.status, st.detail = CHECK, f"期限を過ぎた未提出 {len(late)}件（{'、'.join(late[:2])}{' ほか' if len(late) > 2 else ''}）"
        s.append(st)
    else:
        s.append(Step("提出書類の管理（期限と提出日）", TODO, "管理簿がまだありません", "submittals"))

    site = [p / "drafts" / sitework.WORK_NAME, p / "drafts" / sitework.ID_NAME]
    if any(f.exists() for f in site):
        st = _made(_files(out, sitework.OUT_NAME), [f for f in site if f.exists()], "現地作業の管理（休日・夜間、身分証明書）", "sitework")
        s.append(_if_blank(st, all(records.is_blank(f) for f in site if f.exists()), TODO, "現地作業の記録がまだありません"))
    else:
        s.append(Step("現地作業の管理（休日・夜間、身分証明書）", TODO, "現地作業の記録がまだありません", "sitework"))

    ext = p / "drafts" / "履行期間の変更.yaml"
    if ext.exists():
        from . import extension
        st = _made(_files(out, "履行期間変更理由書.xlsx"), [ext, p / "ledger.json"] + _files(p / "schedule", "工程表.yaml"),
                   "履行期間の変更（延長理由書・変更工程表）", "extension")
        s.append(_if_blank(st, extension.is_blank(p), NA, "変更後の完了・延長の理由の記入はありません（履行期間を変更するときに書く）"))
    else:
        s.append(Step("履行期間の変更（延長理由書・変更工程表）", NA, "履行期間を変更しなければ不要です（第1123条）", "extension"))

    s.append(_planchange_step(p, led))

    q_open = inquiries.open_items(p)
    if q_open is None:
        s.append(Step("質疑応答（ワンデーレスポンス。第1111条）", NA, "質問・問合せがあったら記録する", "inquiries"))
    else:
        st = _made(_files(out, inquiries.OUT_NAME), _files(p / "drafts", inquiries.LIST_NAME), "質疑応答（ワンデーレスポンス。第1111条）", "inquiries")
        if st.status == DONE and q_open:
            asked = sum(1 for x in q_open if x.kind == inquiries.ASKED)
            ask = sum(1 for x in q_open if x.kind == inquiries.ASK)
            doubt = sum(1 for x in q_open if x.kind == inquiries.DOUBT)
            st.status, st.detail = CHECK, f"発注者からの問合せで未回答 {asked}件、受注者からの質問で回答待ち {ask}件" \
                + (f"、設計図書の疑義で指示待ち {doubt}件" if doubt else "")
        s.append(_if_blank(st, records.is_blank(p / "drafts" / inquiries.LIST_NAME), NA, "質問・問合せの記録はありません（あったら記録する）"))
    label = "設計図書の点検（疑義は監督職員に報告。第1105条第2項）"
    ds = inquiries.doc_status(p)
    if not ds or not ds[0]:
        s.append(Step(label, TODO, f"点検の記録がまだありません（質疑応答の記録に区分「{inquiries.DOUBT}」か「{inquiries.CHECKED}」で書く）",
                      "inquiries"))
    elif ds[1]:
        s.append(Step(label, CHECK, f"指示を受けていない疑義 {ds[1]}件", "inquiries"))
    else:
        s.append(Step(label, DONE, "点検の記録あり（疑義はすべて指示を受けた）", "inquiries"))

    b_open = basis.open_count(p)
    if b_open is None:
        s.append(Step("使用する技術基準の承諾（第1201条）", TODO if basis.ledger_names(led) else NA,
                      "一覧がまだありません（使用の前に監督職員の承諾を得る）" if basis.ledger_names(led)
                      else "業務台帳に適用基準がありません", "basis"))
    else:
        st = _made(_files(out, basis.OUT_NAME), _files(p / "drafts", basis.LIST_NAME) + [p / "ledger.json"],
                   "使用する技術基準の承諾（第1201条）", "basis")
        if st.status == DONE and b_open:
            st.status, st.detail = CHECK, f"承諾の記録なし {b_open}件（使用の前に監督職員の承諾を得る）"
        s.append(st)

    names = loans.ledger_names(led)
    n_open = loans.open_count(p)
    if n_open is None:
        s.append(Step("貸与資料の管理（受領・返却）", TODO if names else NA,
                      "管理簿がまだありません" if names else "業務台帳に貸与資料がありません", "loans"))
    else:
        st = _made(_files(out, loans.OUT_NAME), _files(p / "drafts", loans.LIST_NAME) + [p / "ledger.json"],
                   "貸与資料の管理（受領・返却）", "loans")
        if st.status == DONE and n_open:
            st.status, st.detail = TODO, f"返却・消去の記録なし {n_open}件（業務完了時に返却・消去・破棄。第1130条）"
        s.append(st)

    from .completion import OUT_NAME as _CP
    s.append(_made(_files(out, _CP), _files(p / "drafts", "*") + _files(p / "review", "*") + _files(p / "delivery", "*")
                   + _files(out, "成果品_*.zip") + _files(out, "履行状況報告書_*.xlsx"),
                   "完了検査の準備（成果品と管理状況の記録）", "completion",
                   "業務の終わりに作る（第1117条・第1119条。検査の前に記録がそろっているか）"))

    pv = privacy.open_count(p, led)
    if pv is None:
        s.append(Step("個人情報の管理（複製・返却等・周知）", NA, "個人情報を含む資料を扱うときに使う（第1131条）", "privacy"))
    else:
        st = _made(_files(out, privacy.OUT_NAME), _files(p / "drafts", "個人情報*.csv") + [p / "ledger.json"],
                   "個人情報の管理（複製・返却等・周知）", "privacy")
        recs, untold, has_manager = pv
        why = [x for x in ("管理の責任者が未定" if not has_manager else "",
                           f"周知していない従事者 {untold}人" if untold else "") if x]
        if st.status == DONE and why:
            st.status, st.detail = CHECK, "、".join(why) + "（第1131条）"
        elif st.status == DONE and recs:
            st.detail = f"返却等・承諾の記録がない資料 {recs}件（契約の終了後速やかに返却等）"
        if not privacy.has_records(p) and not has_manager:
            st.status, st.detail = NA, "個人情報を含む資料の記録はありません（扱うときに書く。第1131条）"
        s.append(st)

    label = "行政情報の流出防止対策（第1136条）"
    io = infosec.open_count(p, led)
    if io is None:
        s.append(Step(label, TODO, "使うパソコン・記録媒体と社員等への周知の記録がまだありません（情報管理責任者が使用を認める）", "infosec"))
    else:
        st = _made(_files(out, infosec.OUT_NAME), _files(p / "drafts", "情報管理_*.csv") + [p / "ledger.json"], label, "infosec")
        if st.status == DONE and io:
            st.status, st.detail = CHECK, f"確認事項 {io}件（使用の許可・対策・移送の許可・周知の記録）"
        s.append(st)

    if kind in ("環境調査", "橋梁点検"):
        label = "調査条件の確認と承諾（第1207条）"
        c_open = conditions.open_count(p, led)
        if c_open is None:
            s.append(Step(label, TODO, "調査条件の一覧がまだありません（着手にあたり調査条件を確認し、図書等にない条件は承諾を得る）", "conditions"))
        else:
            st = _made(_files(out, conditions.SURVEY_OUT_NAME), _files(p / "drafts", conditions.SURVEY_LIST_NAME), label, "conditions")
            if st.status == DONE and c_open:
                st.status, st.detail = CHECK, f"承諾・協議の記録がない {c_open}件"
            s.append(_if_blank(st, records.is_blank(p / "drafts" / conditions.SURVEY_LIST_NAME), TODO, "一覧に調査条件がまだ1件も書いてありません"))
        label = "調査業務の成果の確認（第1210条）"
        chs = _files(p / "drafts", "報告書_第*章*.md")
        if not chs:
            s.append(Step(label, TODO, "報告書の章の下書きができたら、調査項目・写真・文献・成果品の構成を確かめる", "results"))
        else:
            st = _made(_files(out, studyresults.OUT_NAME), chs + [p / "ledger.json"], label, "results")
            miss = studyresults.missing_count(p, led) if st.status == DONE else None
            if miss:
                st.status, st.detail = CHECK, f"見当たらない {miss}件（言葉とファイルの有無だけを見る目安）"
            s.append(st)
        r_miss = roadwork.missing_count(p, led) if led.get("業務区分") == roadwork.ENV else None
        if r_miss is not None:
            label = "調査種別の業務内容（環境影響評価・河川水辺環境調査）"
            st = _made(_files(out, roadwork.ENV_OUT_NAME), [p / "ledger.json"] + _files(p / "drafts", "*.md") + _files(p / "drafts", "調査計画.csv")
                       + _files(p / "env", "observations.csv"), label, "roadwork")
            if st.status == DONE and r_miss:
                st.status, st.detail = CHECK, f"下書き・記録に見当たらない業務内容・条文が求めること {r_miss}件（言葉の有無だけを見る目安）"
            elif st.status == TODO:
                st.detail = "調査種別ごとの業務内容（道路編 第6102条〜・河川編 第2103条〜第2120条）と条文が求めることを一覧にする"
            s.append(st)

    ic = p / "drafts" / incidents.LIST_NAME
    if ic.exists():
        st = _made(_files(out, incidents.OUT_NAME), [ic], "事故・臨機の措置・一時中止・不当介入", "incidents")
        left = incidents.open_items(p) or []
        if st.status == DONE and left:
            st.status, st.detail = CHECK, f"報告・通報・事故報告書の記録が足りないもの、中止中のもの {len(left)}件"
        s.append(_if_blank(st, records.is_blank(ic), NA, "事故・中止などの記録はありません（起きたときに書く）"))
    else:
        s.append(Step("事故・臨機の措置・一時中止・不当介入", NA, "起きたときに記録する（第1124条・第1132条・第1133条・第1137条）", "incidents"))

    li = p / "drafts" / liaison.LIST_NAME
    if li.exists():
        st = _made(_files(out, liaison.OUT_NAME), [li], "関係官公庁・地元関係者との協議", "liaison")
        left = liaison.open_items(p) or []
        if st.status == DONE and left:
            st.status, st.detail = CHECK, f"監督職員への報告・承諾の記録が足りないもの {len(left)}件（第1114条・第1115条）"
        s.append(_if_blank(st, records.is_blank(li), NA, "協議の記録はありません（交渉・説明・地元協議があったときに書く）"))
    else:
        s.append(Step("関係官公庁・地元関係者との協議", NA, "交渉・説明・地元協議があったときに記録する（第1114条・第1115条）", "liaison"))

    sc = p / "drafts" / subcontract.LIST_NAME
    if sc.exists():
        st = _made(_files(out, subcontract.OUT_NAME), [sc, p / "ledger.json"], "再委託（承諾・書面の契約）", "subcontract")
        left = subcontract.open_items(p) or []
        if st.status == DONE and left:
            st.status, st.detail = CHECK, f"承諾日・書面の契約日の記録が足りないもの {len(left)}件（第1128条）"
        s.append(_if_blank(st, records.is_blank(sc), NA, "再委託の記録はありません（再委託するときに書く）"))
    else:
        s.append(Step("再委託（承諾・書面の契約）", NA, "再委託しなければ不要です（第1128条）", "subcontract"))

    rep = p / "drafts" / repairs.LIST_NAME
    if rep.exists():
        st = _made(_files(out, repairs.OUT_NAME), [rep], "修補（検査職員の指示）", "repairs")
        left = repairs.open_items(p) or []
        if st.status == DONE and left:
            st.status, st.detail = CHECK, f"未完了・確認待ち {len(left)}件（完了の確認は検査職員の指示に従う。第1120条）"
        s.append(_if_blank(st, records.is_blank(rep), NA, "修補の指示の記録はありません（検査で指示されたときに書く）"))
    else:
        s.append(Step("修補（検査職員の指示）", NA, "検査で修補を指示されたときに使う（第1120条）", "repairs"))

    zips = _files(out, "成果品_*.zip")
    if zips:
        s.append(_made(zips, _files(out, "*.docx") + _files(out, "*.xlsx") + _files(p / "delivery", "*"), "成果品のまとめ（ZIP）", "delivery"))
    else:
        listed = _files(out, "成果品一覧.xlsx")
        s.append(Step("成果品のまとめ（ZIP）", CHECK if listed else TODO,
                      "成果品一覧.xlsx の指摘を直す（下書き表示・[要確認] の残りなど）" if listed else "まだ作っていません", "delivery"))
    return s


def now(items: list[Step]) -> list[Step]:
    """いま行うこと：要確認のものと、まだのものが残っているいちばん早い時期の「未」（時期は目安。順番は手順の並びのまま）。"""
    todo = [s for s in items if s.status == TODO]
    early = next((ph for ph in PHASES if any(s.phase == ph for s in todo)), "")
    return ([s for s in items if s.status == CHECK] + [s for s in todo if s.phase == early])[:NOW_MAX]


def summary(items: list[Step]) -> dict[str, int]:
    return {k: sum(1 for i in items if i.status == k) for k in (DONE, CHECK, TODO, NA)}


@dataclass
class Deadline:
    label: str
    day: date
    left: int          # 今日からの日数（過ぎていれば負）。日数はプログラムで数える
    done: bool = False
    note: str = ""

    @property
    def level(self) -> str:
        """画面の色分け：ok（済）／err（過ぎた）／warn（SOON_DAYS 日以内）／空"""
        if self.done:
            return "ok"
        return "err" if self.left < 0 else "warn" if self.left <= SOON_DAYS else ""

    @property
    def text(self) -> str:
        if self.done:
            return "済"
        return f"{-self.left}日過ぎています" if self.left < 0 else "今日" if self.left == 0 else f"あと{self.left}日"


def deadlines(project: Path, led, today: date | None = None) -> list[Deadline]:
    """期限の一覧（日付の早い順）。台帳・工程データにない期限は出さない。"""
    from . import schedule
    p, today = Path(project), today or date.today()
    out = p / "output"
    start, end = led.period
    items: list[Deadline] = []

    raw = led.get("契約日")
    signed = date.fromisoformat(raw) if isinstance(raw, str) and _is_date(raw) else None
    for it in submittals.items(p, led):
        if it.due is None or it.name == submittals.PRODUCTS:  # 成果品は下の「履行期限」で示す
            continue
        if it.optional and not it.submitted:
            items.append(Deadline(it.name, it.due, (it.due - today).days, True, "省略できる（業務完了まで15日に満たない）"))
            continue
        done, note = bool(it.submitted), ""
        if it.submitted:
            note = f"{it.submitted.isoformat()} に提出（提出書類管理簿）"
            if it.source:
                note = f"{it.submitted.isoformat()}（{it.source}）"
        if it.name == submittals.PLAN:
            label = f"業務計画書の提出（契約締結後{PLAN_DAYS}日以内）"
            if not signed:
                note = note or "契約日が台帳にないため、着手日から数えた目安"
            if not done and _files(out, "*計画書*.docx"):
                done, note = True, "Word を作成済み（提出したかは技術者が確かめる）"
        elif it.name == submittals.START:
            label = "業務の着手（契約締結後15日以内・休日等を除く）"
            note = note or "着手時の打合せ。第1104条"
        else:
            label = it.name + ("" if it.standard else "の提出")
            note = note or it.basis
        items.append(Deadline(label, it.due, (it.due - today).days, done, note))

    if str(led.get("業務区分") or "") == "橋梁点検":
        upcoming = bridgestatus.build(p, today).upcoming
        if upcoming:
            r, more = upcoming[0], len(upcoming) - 1
            items.append(Deadline(f"橋梁点検の予定：{r.name}" + (f" ほか（予定あり {more}橋）" if more else ""), r.planned,
                                  (r.planned - today).days, note="橋梁一覧の点検予定日（定期点検実施年月日を書くと済）"))

    if (p / schedule.FILE).exists() and start and end:
        try:
            sch = schedule.load(p, led.data)
            upcoming = sorted((m for m in sch.meetings if m.day and m.day >= today), key=lambda m: m.day)
            if upcoming:
                m = upcoming[0]
                items.append(Deadline(f"打合せ（{m.name}）", m.day, (m.day - today).days, note="業務工程表の予定"))
            nxt = sorted((r for r in sch.reviews if r.day and r.day >= today), key=lambda r: r.day)
            if nxt:
                r = nxt[0]
                items.append(Deadline(f"照査（{r.name}）", r.day, (r.day - today).days, note="照査計画の予定（工程データ）"))
        except (ValueError, OSError):
            pass  # 工程データの誤りは「業務工程表を作る」で知らせる

    n_open = loans.open_count(p)
    if end and (n_open or (n_open is None and loans.ledger_names(led))):
        items.append(Deadline("貸与資料の返却・消去（業務完了時）", end, (end - today).days,
                              note=f"記録なし {n_open}件" if n_open else "管理簿がまだありません"))
    elif end and n_open == 0:
        items.append(Deadline("貸与資料の返却・消去（業務完了時）", end, (end - today).days, True, "すべて記録済み"))

    for name, due in sitework.id_deadlines(p, today):
        items.append(Deadline(f"身分証明書の返却（{name}）", due, (due - today).days,
                              note="立入作業の完了後10日以内（休日等を除く）。第1116条第4項"))

    pv = privacy.open_count(p, led)
    if end and pv and pv[0]:
        items.append(Deadline("個人情報の資料の返却等（契約の終了後速やかに）", end, (end - today).days,
                              note=f"返却等・承諾の記録なし {pv[0]}件。第1131条第8項"))

    if led.get("業務区分") == "環境調査":
        ep = envplan.load(p, led, today)
        for x in ep.plans if ep else []:
            if x.state == envplan.LATE and x.end_day:
                items.append(Deadline(f"調査：{x.group}・{x.season}（予定期間の終わり）", x.end_day,
                                      (x.end_day - today).days, note="実施日も確認記録もありません（調査計画）"))
            elif x.state in (envplan.LATER, envplan.NOW) and (x.start_day or x.end_day):
                day = x.start_day if x.state == envplan.LATER and x.start_day else x.end_day
                what = "開始" if day == x.start_day and x.state == envplan.LATER else "予定期間の終わり"
                items.append(Deadline(f"調査：{x.group}・{x.season}（{what}）", day, (day - today).days,
                                      note=f"{x.method or '手法は計画に記入'}。{x.sites or ''}".rstrip("。")))

    for x in inquiries.open_items(p) or []:
        due = inquiries._day(x.due)
        if due:
            mine = x.kind == inquiries.ASKED
            head = "問合せへの回答：" if mine else ("設計図書の疑義の指示：" if x.kind == inquiries.DOUBT else "質問の回答期限：")
            items.append(Deadline(head + x.text[:20], due, (due - today).days,
                                  note="発注者からの問合せ（ワンデーレスポンス）" if mine
                                  else ("監督職員の指示を受ける（第1105条第2項）" if x.kind == inquiries.DOUBT else "受注者からの質問（回答待ち）")))

    for r in repairs.open_items(p) or []:
        if r.due and not r.finished:
            items.append(Deadline(f"修補の期限：{r.label}", r.due, (r.due - today).days,
                                  note="検査職員の指示。第1120条第2項"))

    if end:
        zips = _files(out, "成果品_*.zip")
        items.append(Deadline("履行期限（成果品の納入）", end, (end - today).days, bool(zips),
                              "成果品のZIPを作成済み（納入したかは技術者が確かめる）" if zips else ""))
    return sorted(items, key=lambda d: d.day)


def next_deadline(items: list[Deadline]) -> Deadline | None:
    """済でない期限のうち、いちばん早いもの（過ぎたものを含む）。"""
    return next((d for d in items if not d.done), None)


def _is_date(text: str) -> bool:
    try:
        date.fromisoformat(text)
        return True
    except ValueError:
        return False


# ---- 業務一覧・期限の一覧で使うまとめ（業務のファイルが変わるまで覚えておく） ----

@dataclass
class Overview:
    data: dict                    # 業務台帳
    errors: int                   # 業務台帳のエラーの数
    steps: list[Step]
    deadlines: list[Deadline]


_overviews = keep.Keep(64 * 1024 * 1024)


def overview(project: Path, today: date | None = None) -> Overview:
    p, today = Path(project), today or date.today()

    def make() -> Overview:
        led = ledger.load(p)
        return Overview(led.data, sum(1 for i in led.issues if i.level == "エラー"), steps(p, led), deadlines(p, led, today))
    from . import references
    refs = tuple(sorted({k for k, _ in references.ref_dirs(p.parent)}))
    return _overviews.get(str(p), (today, bool(ocr.program()), refs, keep.state(p)), make)
