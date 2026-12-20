"""関係官公庁・地元関係者との協議の記録（python -m kenkon liaison、画面の「関係者との協議記録を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）
- 第1114条第2項：関係官公庁等から交渉を受けたときは、遅滞なくその旨を監督職員に報告し協議する
- 第1115条第2項：地元関係者から質問・疑義に関する説明等を求められた場合は、監督職員の承諾を得てから行う
- 第1115条第3項：受注者が行うべき地元関係者への説明・交渉等は、内容を随時、監督職員に報告し、指示に従う
- 第1115条第4項：発注者が行う地元協議等に立会し、説明資料及び記録を作成する（設計図書に定めるところにより）
- 第1115条第5項：地元協議により成果の内容を変更する必要が生じたときは、監督職員の指示に基づいて変更する

- 記録は drafts/関係者との協議.csv（画面の「編集」で書く）。なければ見出しだけの表を作る。記録は技術者が書く。
- 報告までの日数はプログラムが数える（休日等を含む暦日）。「遅滞なく」に当たるかは技術者が判断する。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "関係者との協議.csv"     # drafts/ に置く
OUT_NAME = "関係者協議記録.xlsx"
COLUMNS = ("日付", "相手", "種類", "内容", "監督職員への報告日", "監督職員の承諾日", "監督職員の指示", "成果への影響", "備考")
RECEIVED = "交渉を受けた"           # 関係官公庁等から（第1114条第2項）
ASKED = "説明を求められた"          # 地元関係者から（第1115条第2項）
OURS = "説明・交渉"                 # 設計図書・監督職員の指示により受注者が行う（第1115条第3項）
ATTEND = "地元協議の立会"           # 発注者が行う地元協議（第1115条第4項）
KINDS = (RECEIVED, ASKED, OURS, ATTEND)
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1114条・第1115条"


@dataclass
class Talk:
    no: int
    day: date | None
    party: str
    kind: str
    what: str
    reported: date | None
    approved: date | None
    order: str
    impact: str
    note: str

    @property
    def days_to_report(self) -> int | None:
        return (self.reported - self.day).days if self.day and self.reported else None

    @property
    def changes_result(self) -> bool:
        return self.impact in ("有", "あり", "○")

    @property
    def open(self) -> bool:
        """監督職員への報告（説明を求められたときは事前の承諾）の記録が足りない。"""
        if self.kind == ASKED:
            return not self.approved
        return self.kind in (RECEIVED, OURS) and not self.reported


@dataclass
class Result:
    path: Path
    talks: list[Talk]
    created: bool
    notes: list[str] = field(default_factory=list)

    @property
    def open(self) -> list[Talk]:
        return [t for t in self.talks if t.open]


def _read(path: Path) -> list[dict]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    rows = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if any(r.values()):
            rows.append(r)
    return rows


def _day(text: str, where: str, notes: list[str]) -> date | None:
    if not text:
        return None
    try:
        y, m, d = text.replace("/", "-").split("-")  # Excel の 2026/6/23 も読む
        return date(int(y), int(m), int(d))
    except ValueError:
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{text}）")
        return None


def load(path: Path, notes: list[str]) -> list[Talk]:
    out = []
    for n, r in enumerate(_read(path), 1):
        w = f"協議{n}"
        out.append(Talk(n, _day(r.get("日付", ""), w + "の日付", notes), r.get("相手", ""), r.get("種類", ""),
                        r.get("内容", ""), _day(r.get("監督職員への報告日", ""), w + "の報告日", notes),
                        _day(r.get("監督職員の承諾日", ""), w + "の承諾日", notes), r.get("監督職員の指示", ""),
                        r.get("成果への影響", ""), r.get("備考", "")))
    return out


def check(talks: list[Talk]) -> list[str]:
    notes = []
    for t in talks:
        w = f"協議{t.no}（{t.party or '相手 空欄'}）"
        if not t.day:
            notes.append(f"{w}：日付が空欄です")
        if not t.what:
            notes.append(f"{w}：内容が空欄です")
        if t.kind not in KINDS:
            notes.append(f"{w}：種類は {'／'.join(KINDS)} のいずれかを書いてください")
        if t.kind == RECEIVED and not t.reported:
            notes.append(f"{w}：関係官公庁等から交渉を受けたときは、遅滞なく監督職員に報告し協議する（第1114条第2項）。報告日を書いてください")
        if t.kind == ASKED:
            if not t.approved:
                notes.append(f"{w}：地元関係者への説明は、監督職員の承諾を得てから行う（第1115条第2項）。承諾日を書いてください")
            elif t.day and t.approved > t.day:
                notes.append(f"{w}：監督職員の承諾日（{t.approved.isoformat()}）が日付より後です。説明は承諾を得てから行う（第1115条第2項）")
        if t.kind == OURS and not t.reported:
            notes.append(f"{w}：受注者が行った説明・交渉の内容は、随時、監督職員に報告する（第1115条第3項）。報告日を書いてください")
        if t.kind == ATTEND and "記録" not in t.note and "資料" not in t.note:
            notes.append(f"{w}：地元協議の立会では、設計図書の定めにより説明資料及び記録を作成する（第1115条第4項）。備考に作成した資料・記録を書いてください")
        if t.day and t.reported and t.reported < t.day:
            notes.append(f"{w}：監督職員への報告日が日付より前です")
        if t.changes_result and not t.order:
            notes.append(f"{w}：成果の内容の変更が必要なときは、監督職員の指示に基づいて変更する（第1115条第5項）。指示を書いてください")
        if t.changes_result:
            notes.append(f"{w}：成果への影響があります。変更の期間と経費は発注者と協議して定める（第1115条第5項）。"
                         "業務内容の変更対比表・履行期間の変更も確かめてください")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_WARN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "関係者協議記録"
    ws["A1"] = f"{led.get('業務名') or ''}　関係官公庁・地元関係者との協議記録"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{BASIS}。" \
        f"全{len(res.talks)}件（報告・承諾の記録が足りないもの {len(res.open)}件）。報告までの日数は暦日で数えた"
    ws["A2"].font = _RED if draft else _F
    heads = [("No.", 5), ("日付", 15), ("相手", 18), ("種類", 17), ("内容", 34), ("報告日", 15), ("報告まで", 9),
             ("承諾日", 15), ("監督職員の指示", 28), ("成果への影響", 9), ("備考", 22)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    d = lambda x: wareki(x) if x else ""  # noqa: E731
    for i, t in enumerate(res.talks, 5):
        days = t.days_to_report
        vals = [t.no, d(t.day), t.party, t.kind or "[要確認：種類]", t.what, d(t.reported),
                f"{days}日" if days is not None else "", d(t.approved) if t.kind == ASKED else "", t.order, t.impact, t.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if t.kind in (RECEIVED, OURS) and not t.reported:
            ws.cell(row=i, column=6).fill = _NG
        if t.kind == ASKED and (not t.approved or (t.day and t.approved > t.day)):
            ws.cell(row=i, column=8).fill = _NG
        if t.kind not in KINDS:
            ws.cell(row=i, column=4).font = _RED
        if t.changes_result:
            ws.cell(row=i, column=10).fill = _WARN
    if not res.talks:
        ws.cell(row=5, column=1, value="協議・交渉の記録はありません（drafts/関係者との協議.csv に書く）").font = _F
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for k, t in enumerate(res.notes, 2):
            ns.cell(row=k, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
            csv.writer(f).writerow(COLUMNS)
    notes: list[str] = []
    talks = load(path, notes)
    notes += check(talks)
    res = Result(Path(), talks, created, notes)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def open_items(project: Path) -> list[Talk] | None:
    """報告・承諾の記録が足りない協議。記録がなければ None（進み具合・完了検査準備表に使う）。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return [t for t in load(path, []) if t.open]
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
