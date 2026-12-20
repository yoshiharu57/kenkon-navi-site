"""履行状況報告（python -m kenkon monthly、画面の「履行状況報告を作る」）。

栃木県 業務委託共通仕様書 第1134条：受注者は、契約書第16条の規定に基づき、履行状況報告を作成し、
監督職員に提出する。月ごとに、工程表の予定と実績を並べた報告書（Excel）の下書きを作る。

- 予定の進捗率は工程データ（schedule/工程表.yaml）の作業の開始日・終了日から、報告月の末日時点の割合を
  日数で按分して計算する。全体は作業の日数で重み付けした平均（社内の目安）。
- 実績の進捗率と実施内容は技術者が drafts/履行状況.csv に書く。なければ作業の一覧から行を作り、
  記入済みの行は書き換えない。空欄は [要確認] と出る。
- 発注者の様式が指定されているときは、様式の差し込み（python -m kenkon form）を使う。
"""

from __future__ import annotations

import calendar
import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import schedule
from .forms import wareki

LIST_NAME = "履行状況.csv"       # drafts/ に置く
COLUMNS = ("報告月", "作業", "実績進捗率（%）", "実施内容", "備考")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1134条"


class MonthlyError(ValueError):
    pass


@dataclass
class Row:
    month: str
    task: str
    actual: str = ""
    done: str = ""
    note: str = ""

    def values(self) -> list[str]:
        return [self.month, self.task, self.actual, self.done, self.note]


@dataclass
class Line:
    task: schedule.Task
    plan: int | None          # 予定進捗率（%）。日付が未記入なら None
    actual: int | None        # 実績進捗率（%）。未記入・誤りなら None
    done: str
    note: str
    prev: int = 0             # 前の月までの実績（%）


@dataclass
class Result:
    path: Path
    month: str
    lines: list[Line]
    plan_total: int | None
    actual_total: int | None
    added: int
    notes: list[str] = field(default_factory=list)


def wareki_month(y: int, m: int) -> str:
    return wareki(date(y, m, 1)).rsplit("月", 1)[0] + "月"


def _parse_month(text: str) -> tuple[int, int]:
    m = re.fullmatch(r"\s*(\d{4})[-/年](\d{1,2})月?\s*", text or "")
    if not m or not 1 <= int(m.group(2)) <= 12:
        raise MonthlyError(f"報告月は YYYY-MM で書いてください（{text}）")
    return int(m.group(1)), int(m.group(2))


def month_end(y: int, m: int) -> date:
    return date(y, m, calendar.monthrange(y, m)[1])


def planned(task: schedule.Task, ref: date) -> int | None:
    """ref の日（その日を含む）までに予定される進捗率。作業の期間を日数で按分する。"""
    if not task.start or not task.end:
        return None
    if ref >= task.end:
        return 100
    if ref < task.start:
        return 0
    total = (task.end - task.start).days + 1
    return int(((ref - task.start).days + 1) * 100 / total + 0.5)


def _weighted(lines: list[Line], attr: str) -> int | None:
    """作業の日数で重み付けした平均。値のない作業があれば None。"""
    num = den = 0
    for x in lines:
        v = getattr(x, attr)
        if v is None or not x.task.start or not x.task.end:
            return None
        days = (x.task.end - x.task.start).days + 1
        num += v * days
        den += days
    return int(num / den + 0.5) if den else None


def read_list(path: Path) -> list[Row]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("報告月") and r.get("作業"):
            out.append(Row(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, rows: list[Row]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in rows:
            w.writerow(x.values())


def _key(text: str) -> str:
    try:
        y, m = _parse_month(text)
    except MonthlyError:
        return text.strip()
    return f"{y:04d}-{m:02d}"


def _percent(text: str) -> int | None:
    t = text.replace("%", "").replace("％", "").strip()
    try:
        v = float(t)
    except ValueError:
        return None
    return int(v + 0.5) if 0 <= v <= 100 else None


def default_month(begin: date, finish: date, today: date) -> str:
    d = min(max(today, begin), finish)
    return f"{d.year:04d}-{d.month:02d}"


_HEAD = PatternFill("solid", fgColor="14305A")
_SUB = PatternFill("solid", fgColor="EAF1F9")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")
_WRAP = Alignment(wrap_text=True, vertical="top")


def _span(t: schedule.Task) -> str:
    if not t.start or not t.end:
        return "[要確認：開始・終了]"
    return f"{wareki(t.start)}〜{wareki(t.end)}"


def write_excel(res: Result, sch: schedule.Schedule, led, company: dict, out: Path, draft: bool) -> Path:
    y, m = _parse_month(res.month)
    ref = min(month_end(y, m), sch.finish)
    wb = Workbook()
    ws = wb.active
    ws.title = "履行状況報告"
    ws["A1"] = "履行状況報告書"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】技術者が実績を確認してから提出する。" if draft else "") + f"{BASIS}"
    ws["A2"].font = _RED if draft else _F
    period = led.get("履行期間") or {}
    head = [("業務番号", led.get("業務番号") or ""), ("業務名", led.get("業務名") or ""),
            ("発注者", led.get("発注者") or ""),
            ("履行期間", f"{wareki(sch.begin)}〜{wareki(sch.finish)}" if period else ""),
            ("受注者", company.get("会社名") or ""),
            ("報告月", f"{wareki_month(y, m)}分（{wareki(ref)}時点）")]
    for r, (k, v) in enumerate(head, 4):
        ws.cell(row=r, column=1, value=k).font = _B
        ws.cell(row=r, column=1).fill = _SUB
        ws.cell(row=r, column=1).border = _BOX
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        c = ws.cell(row=r, column=2, value=v)
        c.font, c.alignment = _F, _WRAP
        for col in range(2, 8):
            ws.cell(row=r, column=col).border = _BOX
    top = 4 + len(head) + 1
    heads = [("作業", 20), ("予定期間", 34), ("予定進捗率", 10), ("実績進捗率", 10), ("差（実績−予定）", 13),
             ("当月の実施内容", 40), ("備考", 22)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=top, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = max(w, ws.column_dimensions[cell.column_letter].width or 0)
    ws.column_dimensions["A"].width = 20
    ws.row_dimensions[top].height = 30
    r = top
    for x in res.lines:
        r += 1
        diff = x.actual - x.plan if x.actual is not None and x.plan is not None else None
        vals = [x.task.name, _span(x.task), x.plan, x.actual if x.actual is not None else "[要確認]",
                diff, x.done or ("[要確認：実施内容]" if x.actual is not None and x.actual > x.prev else ""), x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, _WRAP
            if c in (3, 4, 5) and isinstance(v, int):
                cell.number_format = '0"%"' if c != 5 else '+0"%";-0"%";0"%"'
        if x.actual is None:
            ws.cell(row=r, column=4).font = _RED
        if diff is not None and diff < 0:
            ws.cell(row=r, column=5).font = _RED
    r += 1
    total = [("全体（作業の日数で重み付け）", ""), res.plan_total,
             res.actual_total if res.actual_total is not None else "[要確認]"]
    ws.cell(row=r, column=1, value=total[0][0]).font = _B
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    for c, v in ((3, res.plan_total), (4, total[2])):
        cell = ws.cell(row=r, column=c, value=v)
        cell.font = _B
        if isinstance(v, int):
            cell.number_format = '0"%"'
    if res.plan_total is not None and res.actual_total is not None:
        cell = ws.cell(row=r, column=5, value=res.actual_total - res.plan_total)
        cell.number_format, cell.font = '+0"%";-0"%";0"%"', _RED if res.actual_total < res.plan_total else _B
    for c in range(1, 8):
        ws.cell(row=r, column=c).border = _BOX
        ws.cell(row=r, column=c).fill = _SUB
    # 当月の打合せ・照査、翌月の予定（工程データから）
    first, last = date(y, m, 1), month_end(y, m)
    ny, nm = (y + 1, 1) if m == 12 else (y, m + 1)
    nfirst, nlast = date(ny, nm, 1), month_end(ny, nm)
    events = [f"打合せ（{x.name}）　{wareki(x.day)}" for x in sch.meetings if x.day and first <= x.day <= last]
    events += [f"照査（{x.name}）　{wareki(x.day)}" for x in sch.reviews if x.day and first <= x.day <= last]
    nexts = [x.name for x in sch.tasks if x.start and x.end and x.start <= nlast and x.end >= nfirst] if nfirst <= sch.finish else []
    nexts += [f"打合せ（{x.name}）　{wareki(x.day)}" for x in sch.meetings if x.day and nfirst <= x.day <= nlast]
    for title, items in (("当月の打合せ・照査", events), (f"翌月（{wareki_month(ny, nm)}）の予定", nexts)):
        r += 2
        ws.cell(row=r, column=1, value=title).font = _B
        for t in items or ["なし"]:
            r += 1
            ws.cell(row=r, column=1, value=f"・{t}").font = _F
    r += 2
    ws.cell(row=r, column=1, value="予定進捗率は工程表の作業の期間を日数で按分した値。全体は作業の日数で重み付けした平均（社内の目安）。"
            "実績進捗率・実施内容は技術者が記入する。").font = Font(name="游ゴシック", size=9)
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


def run(project_dir: str | Path, month: str | None = None, draft: bool = True, today: date | None = None) -> Result:
    import json
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    if not (project / schedule.FILE).exists():
        raise MonthlyError("工程データ（schedule/工程表.yaml）がありません。先に「業務工程表を作る」で工程を書いてください")
    sch = schedule.load(project, led)
    key = _key(month) if month else default_month(sch.begin, sch.finish, today or date.today())
    y, m = _parse_month(key)
    if month_end(y, m) < sch.begin or date(y, m, 1) > sch.finish:
        raise MonthlyError(f"報告月 {key} は履行期間（{sch.begin.isoformat()}〜{sch.finish.isoformat()}）の外です")
    ref = min(month_end(y, m), sch.finish)

    path = project / "drafts" / LIST_NAME
    rows = read_list(path) if path.exists() else []
    have = {(_key(x.month), x.task) for x in rows}
    added = [Row(key, t.name) for t in sch.tasks if (key, t.name) not in have]
    rows += added
    if added or not path.exists():
        write_list(path, rows)

    notes = list(sch.notes)
    names = {t.name for t in sch.tasks}
    mine = {x.task: x for x in rows if _key(x.month) == key}
    unknown = sorted(x for x in mine if x not in names)
    if unknown:
        notes.append(f"{LIST_NAME}：工程表にない作業 {'、'.join(unknown)}（工程表か一覧の作業名を確かめてください）")
    # 前の月の実績（下がっていないか）
    prev: dict[str, int] = {}
    for x in rows:
        k = _key(x.month)
        v = _percent(x.actual)
        if k < key and v is not None and x.task in names:
            prev[x.task] = max(prev.get(x.task, 0), v)
    lines = []
    for t in sch.tasks:
        row = mine.get(t.name) or Row(key, t.name)
        act = _percent(row.actual) if row.actual else None
        if row.actual and act is None:
            notes.append(f"{t.name}：実績進捗率「{row.actual}」は 0〜100 の数で書いてください")
        elif act is None:
            notes.append(f"{t.name}：実績進捗率が空欄です（技術者が記入）")
        if act is not None and t.name in prev and act < prev[t.name]:
            notes.append(f"{t.name}：実績進捗率 {act}% が前の月までの {prev[t.name]}% より小さくなっています")
        plan = planned(t, ref)
        if act is not None and plan is not None and act < plan:
            notes.append(f"{t.name}：実績 {act}% が予定 {plan}% を下回っています。遅れの理由と対策を備考に書いてください")
        if act is not None and act > prev.get(t.name, 0) and not row.done:
            notes.append(f"{t.name}：当月に進んだ作業の実施内容が空欄です")
        lines.append(Line(t, plan, act, row.done, row.note, prev.get(t.name, 0)))
    res = Result(Path(), key, lines, _weighted(lines, "plan"), _weighted(lines, "actual"), len(added), notes)
    company_file = Path(__file__).resolve().parent.parent / "standards" / "company" / "company.json"
    company = json.loads(company_file.read_text(encoding="utf-8")) if company_file.exists() else {}
    out = project / "output" / f"履行状況報告書_{wareki_month(y, m)}分.xlsx"
    res.path = write_excel(res, sch, led, company, out, draft)
    return res
