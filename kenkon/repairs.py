"""修補の記録（python -m kenkon repairs、画面の「修補の管理表を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1120条 修補
- 1 受注者は、修補は速やかに行わなければならない
- 2 検査職員は、修補の必要があると認めた場合には、期限を定めて修補を指示することができる
- 3 修補の完了の確認は検査職員の指示に従う
- 4 指示した期間内に修補が完了しなかった場合は、発注者は検査の結果を受注者に通知する

- 記録は drafts/修補の記録.csv（画面の「編集」で書く）。なければ見出しだけの表を作る。
  指示の内容・期限・修補の内容・完了日・確認日は技術者が書く。プログラムは記録の抜けと期限を知らせるだけ。
- 期限の過ぎた未完了の修補は、進み具合の「期限」と期限の一覧に出る。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "修補の記録.csv"      # drafts/ に置く
OUT_NAME = "修補管理表.xlsx"
COLUMNS = ("指示日", "指示者", "指示の内容", "対象の成果品", "修補期限", "修補の内容", "修補の完了日", "完了の確認日", "備考")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1120条"


@dataclass
class Repair:
    no: int
    ordered: date | None
    by: str
    what: str
    target: str
    due: date | None
    done_what: str
    finished: date | None
    confirmed: date | None
    note: str

    @property
    def label(self) -> str:
        w = self.what.replace("\n", " ")
        return f"修補{self.no}（{w[:20]}{'…' if len(w) > 20 else ''}）"

    def state(self, today: date) -> str:
        if self.finished and self.confirmed:
            return "完了（確認済み）"
        if self.finished:
            return "完了（確認待ち）"
        if self.due and today > self.due:
            return "期限を過ぎている"
        return "修補中"


@dataclass
class Result:
    path: Path
    repairs: list[Repair]
    created: bool
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def open(self) -> list[Repair]:
        return [r for r in self.repairs if not (r.finished and r.confirmed)]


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
    except ValueError:  # 区切りの数が違うときもここ
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{text}）")
        return None


def load(path: Path, notes: list[str]) -> list[Repair]:
    out = []
    for n, r in enumerate(_read(path), 1):
        where = f"修補{n}"
        out.append(Repair(n, _day(r.get("指示日", ""), where + "の指示日", notes), r.get("指示者", ""),
                          r.get("指示の内容", ""), r.get("対象の成果品", ""),
                          _day(r.get("修補期限", ""), where + "の修補期限", notes), r.get("修補の内容", ""),
                          _day(r.get("修補の完了日", ""), where + "の完了日", notes),
                          _day(r.get("完了の確認日", ""), where + "の確認日", notes), r.get("備考", "")))
    return out


def check(repairs: list[Repair], today: date) -> list[str]:
    notes = []
    for r in repairs:
        w = f"修補{r.no}"
        if not r.what:
            notes.append(f"{w}：指示の内容が空欄です")
        if not r.ordered:
            notes.append(f"{w}：指示日が空欄です")
        if not r.due:
            notes.append(f"{w}：修補期限が空欄です（検査職員が定めた期限を書く。第1120条第2項）")
        if r.ordered and r.due and r.due < r.ordered:
            notes.append(f"{w}：修補期限が指示日より前です")
        if r.finished and not r.done_what:
            notes.append(f"{w}：修補の内容が空欄です（何をどう直したかを書く）")
        if r.finished and r.ordered and r.finished < r.ordered:
            notes.append(f"{w}：修補の完了日が指示日より前です")
        if r.finished and r.due and r.finished > r.due:
            notes.append(f"{w}：修補期限（{r.due.isoformat()}）より後に完了しています（{r.finished.isoformat()}）")
        if r.finished and not r.confirmed:
            notes.append(f"{w}：完了の確認日が空欄です（完了の確認は検査職員の指示に従う。第1120条第3項）")
        if r.confirmed and not r.finished:
            notes.append(f"{w}：完了の確認日があるのに修補の完了日が空欄です")
        if not r.finished and r.due and today > r.due:
            notes.append(f"{w}：修補期限（{r.due.isoformat()}）を過ぎています。速やかに修補する（第1120条第1項・第4項）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_LATE = PatternFill("solid", fgColor="FDE2E2")
_WAIT = PatternFill("solid", fgColor="FFF4E0")
_DONE = PatternFill("solid", fgColor="E8F3EA")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "修補管理表"
    ws["A1"] = f"{led.get('業務名') or ''}　修補管理表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{BASIS}。" \
        f"全{len(res.repairs)}件（未完了・確認待ち {len(res.open)}件）。修補の完了の確認は検査職員の指示に従う"
    ws["A2"].font = _RED if draft else _F
    heads = [("No.", 5), ("指示日", 15), ("指示者", 12), ("指示の内容", 34), ("対象の成果品", 18), ("修補期限", 19),
             ("修補の内容", 34), ("完了日", 15), ("確認日", 15), ("状態", 16), ("備考", 20)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    d = lambda x: wareki(x) if x else ""  # noqa: E731
    for i, r in enumerate(res.repairs, 5):
        st = r.state(res.today)
        vals = [r.no, d(r.ordered), r.by, r.what, r.target, d(r.due) or "[要確認：修補期限]", r.done_what,
                d(r.finished), d(r.confirmed), st, r.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        cell = ws.cell(row=i, column=10)
        if st == "期限を過ぎている":
            cell.font, cell.fill = _RED, _LATE
        elif st == "完了（確認待ち）":
            cell.fill = _WAIT
        elif st.startswith("完了"):
            cell.fill = _DONE
        if not r.due:
            ws.cell(row=i, column=6).font = _RED
    if not res.repairs:
        ws.cell(row=5, column=1, value="修補の指示の記録はありません（drafts/修補の記録.csv に書く）").font = _F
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
        ns.column_dimensions["A"].width = 110
        for k, t in enumerate(res.notes, 2):
            ns.cell(row=k, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
            csv.writer(f).writerow(COLUMNS)
    notes: list[str] = []
    reps = load(path, notes)
    notes += check(reps, today)
    res = Result(Path(), reps, created, notes, today)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def open_items(project: Path) -> list[Repair] | None:
    """未完了（確認待ちを含む）の修補。記録がなければ None。進み具合・期限・完了検査準備表に使う。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        reps = load(path, [])
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
    return [r for r in reps if not (r.finished and r.confirmed)]
