"""設計条件の一覧と承諾（python -m kenkon conditions、画面の「設計条件の一覧を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1209条（設計業務の条件。原本 p.3-1-25〜26）：
- 第1項：業務の着手にあたり、貸与資料・技術基準等・設計図書を基に設計条件を設定し、監督職員の承諾を得る。
  これらの図書等に示されていない設計条件を設定する必要がある場合は、事前に監督職員の指示または承諾を受ける。
- 第2項：現地踏査・資料収集を実施する場合は、貸与資料等・設計図書に示す設計事項と照合して、現地踏査による
  調査対象項目・資料収集対象項目を整理し、監督職員の承諾を得る。
- 第3項：第2項で貸与資料と相違する事項が生じた場合は、調査対象項目・資料収集対象項目を監督職員と協議する。
- 第4項：設計図書・技術基準等に示された以外の解析方法等を用いる場合は、理論・公式等について理由を付して承諾を得る。
- 第5項：特許工法等特殊な工法を使用する場合は、監督職員の承諾を得る。
- 第9項：建設副産物の検討成果として、リサイクル計画書を作成する。
- 第10項：電子計算機で設計計算を行う場合は、プログラムと使用機種について、必要に応じて事前に監督職員と協議する。
- 第11項：概略設計又は予備設計では、最適案について後設計時に検討すべき生産性向上の提案を行う。
- 第12項：比較案の検討や工法の選定では、NETIS 等を利用して新技術・新工法の活用を検討し、詳細設計では
  監督職員と協議のうえ採用する工法等を決定する。

第1207条（調査業務の条件。原本 p.3-1-24〜25。環境調査・橋梁点検はこちらで扱う。業務の種類は特記仕様書で確かめる）：
- 第1項：業務の着手にあたり、貸与資料・技術基準等・設計図書を基に調査条件を確認する。これらの図書等に
  示されていない調査条件を設定する必要がある場合は、事前に監督職員の指示または承諾を受ける。
- 第2項・第3項・第4項：第1209条第2項〜第4項と同じ（調査事項と照合）。
第1139条：NETIS・栃木県県土整備部新技術活用制度等により、活用が有用と思われる新技術は監督職員と協議する。

設計条件などを1件1行で drafts/設計条件.csv（調査業務は drafts/調査条件.csv）に書き（画面の「編集」）、承諾の記録の抜けを知らせる。
設計条件の値を決めるのは技術者。AI が資料から書き写すときは、根拠（資料名とページ）を書き、承諾日は書かない。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "設計条件.csv"     # drafts/ に置く
OUT_NAME = "設計条件の一覧.xlsx"
COLUMNS = ("区分", "項目", "設定値", "根拠", "図書等に", "承諾の申請日", "承諾日", "承諾の記録", "備考")
SPEC = "栃木県 業務委託共通仕様書（令和2年度版）"
BASIS = SPEC + "第1209条"
CONDITION, METHOD, SPECIAL, PROGRAM, NEWTECH, OTHER = ("設計条件", "解析方法（基準外）", "特殊な工法（特許工法等）",
                                                         "計算プログラム", "新技術・新工法", "その他")
SURVEY, DIFF = "調査対象項目（現地踏査・資料収集）", "貸与資料との相違"
KINDS = {
    CONDITION: "第1209条第1項：設計条件を設定し、監督職員の承諾を得る",
    SURVEY: "第1209条第2項：貸与資料等・設計図書の設計事項と照合して整理し、監督職員の承諾を得る",
    DIFF: "第1209条第3項：調査対象項目・資料収集対象項目を監督職員と協議する",
    METHOD: "第1209条第4項：理論・公式等について理由を付して承諾を得る",
    SPECIAL: "第1209条第5項：監督職員の承諾を得る",
    PROGRAM: "第1209条第10項：プログラムと使用機種について、必要に応じて事前に協議する",
    NEWTECH: "第1209条第12項：監督職員と協議のうえ採用する工法等を決定する",
    OTHER: "",
}

# 調査業務（環境調査・橋梁点検）：第1207条
SURVEY_LIST_NAME = "調査条件.csv"
SURVEY_OUT_NAME = "調査条件の一覧.xlsx"
COND_SURVEY = "調査条件"
SURVEY_KINDS = {
    COND_SURVEY: "第1207条第1項：調査条件を確認する。図書等に示されていない調査条件は、事前に監督職員の指示または承諾を受ける",
    SURVEY: "第1207条第2項：貸与資料等・設計図書の調査事項と照合して整理し、監督職員の承諾を得る",
    DIFF: "第1207条第3項：調査対象項目・資料収集対象項目を監督職員と協議する",
    METHOD: "第1207条第4項：理論・公式等について理由を付して承諾を得る",
    NEWTECH: "第1139条：活用が有用と思われる場合は、監督職員と協議する",
    OTHER: "",
}


@dataclass(frozen=True)
class Mode:
    """設計業務（第1209条）と調査業務（第1207条）の違い。"""
    work: str            # 設計／調査
    article: str         # 第1209条／第1207条
    cond: str            # 設計条件／調査条件
    kinds: dict
    list_name: str
    out_name: str
    approve_shown: bool  # 図書等に示されている条件も承諾を得るか（設計：得る。調査：確認だけ）
    page: str


DESIGN = Mode("設計", "第1209条", CONDITION, KINDS, LIST_NAME, OUT_NAME, True, "原本 p.3-1-25〜26")
STUDY = Mode("調査", "第1207条", COND_SURVEY, SURVEY_KINDS, SURVEY_LIST_NAME, SURVEY_OUT_NAME, False, "原本 p.3-1-24〜25")


def mode_for(led) -> Mode:
    """業務区分が設計なら第1209条、環境調査・橋梁点検なら調査業務として第1207条。"""
    kind = (led.get("業務区分") if hasattr(led, "get") else "") or ""
    return DESIGN if kind in ("設計", "") else STUDY
SHOWN, NOT_SHOWN = "示されている", "示されていない"
NOT_NEEDED = "不要"   # 計算プログラム・新技術で協議が要らないと技術者が判断したとき「承諾の記録」に書く
ROUGH = re.compile(r"概略設計|予備設計")


class ConditionsError(ValueError):
    pass


@dataclass
class Condition:
    kind: str
    item: str = ""
    value: str = ""
    basis: str = ""
    shown: str = ""
    applied: str = ""
    approved: str = ""
    record: str = ""
    note: str = ""
    mode: Mode = field(default=None, repr=False, compare=False)  # type: ignore[assignment]

    def row(self) -> list[str]:
        return [self.kind, self.item, self.value, self.basis, self.shown, self.applied, self.approved, self.record, self.note]

    @property
    def confirm_only(self) -> bool:
        """調査業務で、図書等に示されている調査条件（確認するだけで承諾は要らない）。"""
        m = self.mode or DESIGN
        return not m.approve_shown and self.kind == m.cond and self.shown == SHOWN

    @property
    def open(self) -> bool:
        if self.approved or self.confirm_only:
            return False
        return not (self.kind in (PROGRAM, NEWTECH) and self.record == NOT_NEEDED)

    def state(self) -> str:
        if self.approved:
            return "承諾済み" if self.kind not in (PROGRAM, NEWTECH, DIFF) else "協議済み"
        if self.confirm_only:
            return "確認（図書等に示されている）"
        if self.kind in (PROGRAM, NEWTECH) and self.record == NOT_NEEDED:
            return "協議不要（技術者の判断）"
        return "申請中" if self.applied else "承諾の記録なし"


@dataclass
class Deliverable:
    name: str
    basis: str
    needed: bool
    found: list[str]
    note: str = ""


@dataclass
class Result:
    path: Path
    items: list[Condition]
    created: bool
    rough: bool
    deliverables: list[Deliverable] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)
    mode: Mode = DESIGN

    @property
    def open_items(self) -> list[Condition]:
        return [x for x in self.items if x.open]


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_list(path: Path, mode: Mode | None = None) -> list[Condition]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("項目") or r.get("設定値"):
            out.append(Condition(*(r.get(c, "") for c in COLUMNS), mode=mode or DESIGN))
    return out


def write_list(path: Path, items: list[Condition]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in items:
            w.writerow(x.row())


def is_rough(led) -> bool:
    """概略設計・予備設計の業務か（業務名・業務内容の言葉で見る目安）。"""
    words = [str(led.get("業務名") or "")] + [str(x.get("項目") or "") for x in (led.get("業務内容") or []) if isinstance(x, dict)]
    return any(ROUGH.search(w) for w in words)


def check(items: list[Condition], mode: Mode = DESIGN) -> list[str]:
    notes, bare = [], []
    kinds, basis = mode.kinds, SPEC + mode.article
    for x in items:
        where = f"{x.kind or '（区分なし）'}「{x.item or x.value[:16]}」"
        if x.kind not in kinds:
            notes.append(f"{where}: 区分は {'／'.join(kinds)} のいずれかにしてください（{x.kind}）")
            continue
        if not x.item:
            notes.append(f"{where}: 項目が空欄です")
        if x.kind == mode.cond and x.item and _unset(x):      # 項目の名前だけの行は、列ごとに並べず1つにまとめる
            bare.append(x.item)
            continue
        applied, approved = _day(x.applied), _day(x.approved)
        for label, text, d in (("承諾の申請日", x.applied, applied), ("承諾日", x.approved, approved)):
            if text and d is None:
                notes.append(f"{where}: {label}は YYYY-MM-DD で書いてください（{text}）")
        if applied and approved and approved < applied:
            notes.append(f"{where}: 承諾日が申請日より前です")
        if x.approved and not x.record:
            notes.append(f"{where}: 承諾の記録（打合せ記録簿の回、承諾書など）が空欄です")
        if not x.basis:
            what = {METHOD: "理由（使用する理論・公式と、基準に示された方法によらない理由）",
                    SURVEY: f"照合した{mode.work}事項（貸与資料・設計図書の名前とページ）",
                    DIFF: "相違の内容（貸与資料の名前とページと、現地踏査・資料収集で分かったこと）"}.get(
                x.kind, "根拠（特記仕様書・貸与資料・技術基準の名前とページや条項）")
            notes.append(f"{where}: {what}が空欄です")
        if x.kind == mode.cond:
            if x.shown not in (SHOWN, NOT_SHOWN):
                notes.append(f"{where}: 「図書等に」は {SHOWN}／{NOT_SHOWN} のどちらかを書く（貸与資料・技術基準等・設計図書に示されているか）")
            elif x.shown == NOT_SHOWN and x.open:
                notes.append(f"{where}: 図書等に示されていない{mode.cond}です。設定する前に監督職員の指示または承諾を受ける（{basis}第1項）")
        if x.open and not (x.kind == mode.cond and x.shown in (NOT_SHOWN, "")):
            need = {PROGRAM: "必要なら事前に協議し協議日を書く（協議が要らないと判断したら承諾の記録に「不要」）",
                    NEWTECH: "監督職員と協議して採用する工法等を決め、協議日を書く（協議が要らないと判断したら承諾の記録に「不要」）",
                    DIFF: "貸与資料と相違する事項は、調査対象項目・資料収集対象項目を監督職員と協議し、協議日を「承諾日」の列に書く",
                    SURVEY: "現地踏査・資料収集の前に、調査対象項目・資料収集対象項目について監督職員の承諾を得て、承諾日を書く"}
            if x.kind in need:
                notes.append(f"{where}: {need[x.kind]}（{SPEC}{kinds[x.kind].split('：')[0]}）")
            elif x.kind != OTHER:
                notes.append(f"{where}: 承諾日がありません（{SPEC}{kinds[x.kind]}）")
    if bare:
        notes.append(f"設定値・根拠がまだ書いてない{mode.cond}が {len(bare)}件 あります（技術者が決めて書く）：" + "、".join(bare))
    return notes


def _texts(project: Path) -> list[tuple[str, str]]:
    out = []
    d = project / "drafts"
    if d.is_dir():
        for f in sorted(d.glob("*.md")):
            try:
                from .report import without_method, written   # ひな形の [要確認：…] の言葉（手がかりの「NETIS」など）は書いたものに数えない
                text = written(without_method(f.read_text(encoding="utf-8-sig", errors="replace")))
                out.append((f"drafts/{f.name}", re.sub(r"〔[^〔〕\n]*〕", "", text)))      # 表の差し込みの印の名前は、書いたことにしない
            except OSError:
                pass
    return out


def _named(project: Path, word: str) -> list[str]:
    found = []
    for d in ("drafts", "output", "delivery"):
        base = project / d
        if base.is_dir():
            found += [f"{d}/{f.name}" for f in sorted(base.iterdir()) if f.is_file() and word in f.name and not f.name.startswith("~$")]
    return found


def _surveyed(project: Path) -> list[str]:
    """現地踏査・資料収集をしている（する）手がかり：下書き・写真台帳・現地作業の記録の名前と言葉。"""
    found = [n for n in _named(project, "踏査") + _named(project, "資料収集")]
    for name in ("現地作業.csv",):
        f = project / "drafts" / name
        if f.is_file():
            try:
                text = f.read_text(encoding="utf-8-sig", errors="replace")
            except OSError:
                text = ""
            if "踏査" in text or "資料収集" in text:
                found.append(f"drafts/{name}")
    from . import survey
    if not survey.recorded(project):        # 見出しだけの記録の表は、踏査をした手がかりにしない
        found = [n for n in found if n != f"drafts/{survey.LIST_NAME}"]
    return sorted(set(found))


def deliverables(project: Path, led) -> list[Deliverable]:
    """第1209条であわせて作るもの・検討すること（ファイル名と下書きの言葉で見る目安）。"""
    from . import improve
    rough = is_rough(led)
    texts = _texts(project)
    noted = lambda kind: [f"drafts/{improve.LIST_NAME}"] if improve.recorded(project, kind) else []  # noqa: E731
    mention = lambda *words: [n for n, t in texts if any(w in t for w in words)]  # noqa: E731
    out = [Deliverable("リサイクル計画書", "第9項", True,
                       [n for n in _named(project, "リサイクル") if not n.endswith(".csv")],      # 記録の表は計画書そのものではない
                       "建設副産物の発生抑制・再利用の促進の検討成果として作る")]
    out.append(Deliverable("生産性向上の提案", "第11項", rough, noted(improve.WORK) + mention("生産性向上"),
                           "最適案の1ケースについて、後設計時に検討すべき事項を引き継ぐ" if rough else "概略設計・予備設計のときに行う"))
    out.append(Deliverable("新技術・新工法の活用の検討（NETIS 等）", "第12項", True, noted(improve.NEW) + mention("NETIS", "新技術"),
                           "比較案の検討" if rough else "工法等の選定（監督職員と協議のうえ決定）"))
    return out


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_OK = PatternFill("solid", fgColor="E2F0D9")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def _heads(ws, row: int, heads) -> None:
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[row].height = 30


def _page(ws) -> None:
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def _extra(ws2, res: Result) -> None:
    ws2["A1"] = f"設計業務であわせて作るもの・検討すること（{BASIS}）"
    ws2["A1"].font = Font(name="游ゴシック", bold=True, size=12)
    ws2["A2"] = (f"この業務は{'概略設計・予備設計' if res.rough else '詳細設計など（概略設計・予備設計の言葉がない）'}として見た"
                 "（業務名・業務内容の言葉による目安）。ファイル名と下書きの言葉で探すだけなので、内容は技術者が確かめる。")
    ws2["A2"].font = _F
    _heads(ws2, 4, [("No.", 5), ("内容", 30), ("条項", 8), ("この業務", 10), ("見つかったファイル", 44), ("説明", 44)])
    for n, d in enumerate(res.deliverables, 1):
        vals = [n, d.name, d.basis, "必要" if d.needed else "対象外", "\n".join(d.found) or ("（見つからない）" if d.needed else ""), d.note]
        for c, v in enumerate(vals, 1):
            cell = ws2.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if d.needed:
            ws2.cell(row=4 + n, column=5).fill = _OK if d.found else _OPEN
    _page(ws2)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    m = res.mode
    ws.title = f"{m.cond}の一覧"
    ws["A1"] = f"{led.get('業務名') or ''}　{m.cond}の一覧と承諾"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{wareki(res.today)}現在　全{len(res.items)}件"
                f"（承諾・協議の記録がない {len(res.open_items)}件）。業務の着手にあたり、貸与資料・技術基準等・設計図書を基に"
                + (f"設計条件を設定し、監督職員の承諾を得る（{BASIS}第1項）。設計条件の値は技術者が決める" if m is DESIGN else
                   f"調査条件を確認し、図書等に示されていない調査条件は事前に監督職員の指示または承諾を受ける（{SPEC}第1207条第1項）。"
                   "調査条件は技術者が決める"))
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:L2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    _heads(ws, 4, [("No.", 5), ("区分", 16), ("項目", 20), ("設定値", 22), ("根拠・理由", 30), ("図書等に", 14),
                   ("承諾の申請日", 15), ("承諾日・協議日", 15), ("承諾の記録", 18), ("状態", 14), ("根拠の条項", 26), ("備考", 16)])
    for n, x in enumerate(res.items, 1):
        st = x.state()
        vals = [n, x.kind, x.item, x.value, x.basis, x.shown, _w(x.applied), _w(x.approved), x.record, st, m.kinds.get(x.kind, ""), x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if x.open:
            ws.cell(row=4 + n, column=10).fill = _NG if (x.shown == NOT_SHOWN or not x.applied) else _OPEN
    ws.freeze_panes = "A5"
    _page(ws)

    if m is DESIGN:
        _extra(wb.create_sheet("あわせて作るもの"), res)

    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for r, t in enumerate(res.notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def open_count(project: Path, led=None) -> int | None:
    """承諾・協議の記録がない件数。一覧がなければ None（進み具合・完了検査準備表で使う）。"""
    mode = mode_for(led) if led is not None else DESIGN
    path = Path(project) / "drafts" / mode.list_name
    if not path.exists():
        return None
    try:
        return sum(1 for x in read_list(path, mode) if x.open)
    except (OSError, UnicodeDecodeError, csv.Error):
        return None


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    mode = mode_for(led)
    basis = SPEC + mode.article
    path = project / "drafts" / mode.list_name
    created = not path.exists()
    if created:
        write_list(path, [])
    items = read_list(path, mode)
    added = missing_rows(project, items) if mode is DESIGN else []
    if added:       # いまある行はそのまま残し、うしろに足す
        items += added
        write_list(path, items)
    res = Result(path, items, created, is_rough(led) if mode is DESIGN else False,
                 deliverables(project, led) if mode is DESIGN else [], check(items, mode), today or date.today(), mode)
    if not items:
        res.notes.insert(0, f"{mode.cond}がまだありません。業務の着手にあたり" + ("設計条件を設定し" if mode is DESIGN else "調査条件を確認し")
                         + f"、drafts/{mode.list_name} に書く（{basis}第1項）")
    if added:
        res.notes.insert(0, "報告書の下書きの節で使う設計条件のうち、一覧にない項目の行を足しました（設定値・根拠は空欄。技術者が書く。使わない項目は行を消し、下書きの印も消す）："
                         + "、".join(x.item for x in added))
    surveyed = _surveyed(project)
    if surveyed and not any(x.kind == SURVEY for x in items):
        res.notes.append(f"現地踏査・資料収集の記録（{'、'.join(surveyed[:3])}）がありますが、区分「{SURVEY}」の行がありません。"
                         f"貸与資料等・設計図書の{mode.work}事項と照合して調査対象項目・資料収集対象項目を整理し、監督職員の承諾を得る（{basis}第2項）")
    for d in res.deliverables:
        if d.needed and not d.found:
            res.notes.append(f"{d.name}（{BASIS}{d.basis}）が見つかりません（{d.note}）。ファイル名・下書きに「"
                             + ("リサイクル" if d.basis == "第9項" else "生産性向上" if d.basis == "第11項" else "NETIS／新技術")
                             + "」の言葉がない。特記仕様書の定めとあわせて技術者が確かめる")
    res.path = write_excel(res, led, project / "output" / mode.out_name, draft)
    return res


# ---- 報告書の節の題名と、設計条件の項目 ----

_HINT = "手がかり："      # 備考に入れる資料の手がかり（言葉で絞るときは見ない）
# 節の題名 → 〔設計条件：…〕 の言葉（項目の名前）。題名のすべてが当たるときだけ使う（「幅員構成の検討」は検討の本文を書く節なので当てない）
_SECTIONS = (
    (r"(?:設計の?)?(?:基本|前提)条件|設計の?前提条件|設計条件(?:等|一覧表)", ()),
    (r"道路条件|道路の?(?:区分|規格|級別)(?:(?:及び|および|・|と)設計速度)?", ("道路の区分", "設計速度")),
    (r"設計速度", ("設計速度",)),
    (r"(?:計画)?交通量(?:の設定)?|計画交通量", ("計画交通量",)),
    (r"車線数", ("車線数",)),
    (r"車線の?幅員", ("車線幅員",)),
    (r"路肩の?幅員", ("路肩幅員",)),
    (r"歩道(?:等の?|の)?幅員", ("歩道幅員",)),
    (r"(?:道路の?|標準)?幅員(?:構成)?", ("幅員",)),
    (r"(?:幾何構造|線形)(?:条件|基準)", ("曲線半径", "縦断勾配", "視距")),
    (r"(?:最小)?曲線半径", ("曲線半径",)),
    (r"(?:最急)?縦断勾配", ("縦断勾配",)),
    (r"曲線部の?拡幅", ("曲線部の拡幅",)),
    (r"交差条件", ("交差条件",)),
    (r"(?:設計)?荷重(?:条件)?", ("設計荷重",)),
    (r"(?:使用)?材料(?:条件)?", ("使用材料",)),
    (r"(?:地形)?(?:地盤|地質|土質)(?:条件|定数)", ("土質定数",)),
    (r"(?:計画|設計|設計対象)流量(?:[（(]取水量[）)])?", ("計画流量",)),
    (r"水位条件|設計(?:対象)?水位|計画高水位", ("計画高水位",)),
    (r"許容放流量", ("許容放流量",)),
    (r"(?:河床材料及び)?粗度係数", ("粗度係数",)),
)
_NAMES = {"幅員": "幅員構成"}       # 一覧に足すときの項目の名前
_KNOWN = tuple(dict.fromkeys(w for _, ws in _SECTIONS for w in ws))


def section_words(title: str) -> tuple[str, ...] | None:
    """報告書の節の題名が設計条件を示すものなら、一覧を絞る言葉（空なら絞らない）。当たらなければ None。"""
    t = re.sub(r"[\s　]+", "", title)
    return next((words for pat, words in _SECTIONS if re.fullmatch(pat, t)), None)


def _words(word: str) -> list[str]:
    return [w for w in re.split(r"[、,，]", word) if w.strip()]


def _hits(x: Condition, words: list[str]) -> bool:
    note = "" if x.note.startswith(_HINT) else x.note
    return any(w.strip() in v for w in words for v in (x.kind, x.item, x.basis, note))


def _unset(x: Condition) -> bool:
    return not any((x.value, x.basis, x.shown, x.applied, x.approved, x.record))


def is_blank(path: Path) -> bool:
    """一覧に技術者がまだ何も書いていないか（報告書の節から足した、項目の名前だけの行は数えない）。"""
    from . import records
    if records.is_blank(path):
        return True
    try:
        return all(_unset(x) for x in read_list(path))
    except (OSError, UnicodeDecodeError, csv.Error):
        return False


def missing_rows(project: Path, items: list[Condition]) -> list[Condition]:
    """報告書の下書きの 〔設計条件：設計速度〕 などで使っているのに一覧にない項目の行（値は空欄。資料に言葉があればその場所を備考に入れる）。"""
    from . import outline
    out: list[Condition] = []
    for f in sorted((Path(project) / "drafts").glob("*.md")):
        try:
            text = f.read_text(encoding="utf-8-sig", errors="replace")
        except OSError:
            continue
        for m in TOKEN_RE.finditer(re.sub(r"\[要確認[^\]]*\]", "", text)):
            if m.group(1) != "設計条件":
                continue
            for w in _words(m.group(2) or ""):
                if w in _KNOWN and not any(_hits(x, [w]) for x in [*items, *out] if x.kind == CONDITION or not x.kind):
                    found = outline.hints(w, Path(project))
                    out.append(Condition(CONDITION, _NAMES.get(w, w), note=_HINT + "／".join(found) if found else "", mode=DESIGN))
    return out


# ---- 報告書の 〔設計条件〕〔調査条件〕 ----

TOKEN_RE = re.compile(r"〔(設計条件|調査条件)(?:[：:]([^〕]+))?〕")


def _day_text(text: str) -> str:
    try:
        return wareki(date.fromisoformat(str(text).strip().replace("/", "-")))
    except ValueError:
        return str(text or "")


def markdown(project: Path, which: str = "設計条件", word: str = "") -> str:
    """設計条件（調査条件）の一覧の表。word があれば区分・項目・根拠・備考にその言葉がある行だけ。値・承諾は記録のまま写す。"""
    mode = DESIGN if which == "設計条件" else STUDY
    path = Path(project) / "drafts" / mode.list_name
    if not path.is_file():
        return f"[要確認：{which}の一覧（drafts/{mode.list_name}）がない。「{which}の一覧を作る」で作り、技術者が{which}を書く]"
    items = [x for x in read_list(path, mode) if x.kind == mode.cond or not x.kind]   # 区分が空欄の行を黙って落とさない
    if word:
        items = [x for x in items if _hits(x, _words(word))]     # 「、」で区切ると、どれかの言葉がある行
    if not items:
        return f"[要確認：drafts/{mode.list_name} に{which}" + (f"（「{word}」を含むもの）" if word else "") + "の記録がない]"
    lines = [f"| No. | 項目 | 設定値 | 根拠 | 監督職員の{'承諾' if mode is DESIGN else '承諾・確認'} |", "|---|---|---|---|---|"]
    for n, x in enumerate(items, 1):
        if x.approved:
            ok = f"承諾 {_day_text(x.approved)}"
        elif x.confirm_only:
            ok = "図書等に示されている（確認）"
        else:
            ok = f"[要確認：承諾（{mode.article}第1項）]"
        cells = (n, x.item or "[要確認：項目]", x.value or "[要確認：設定値（技術者が決める）]", x.basis or "[要確認：根拠]", ok)
        lines.append("| " + " | ".join(str(c).replace("|", "／").replace("\n", " ") for c in cells) + " |")
    lines += ["", f"（drafts/{mode.list_name} の{which}。{SPEC}{mode.article}）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path) -> str:
    """下書きの 〔設計条件〕〔設計条件：樋管〕〔調査条件〕 を表に置き換える。"""
    if "〔" not in text:
        return text
    return TOKEN_RE.sub(lambda m: markdown(Path(project), m.group(1), (m.group(2) or "").strip()).rstrip("\n"), text)
