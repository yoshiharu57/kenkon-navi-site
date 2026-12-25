"""業務をまたいだ期限の一覧（python -m kenkon deadlines、画面の「期限の一覧」）。

業務ごとの期限（progress.deadlines：業務計画書・着手・テクリス登録・打合せ・照査・身分証明書の返却・
貸与資料の返却・履行期限など）を集め、済でないものを日付の順に並べる。
- 過ぎた期限は、日数にかかわらずすべて載せる
- これからの期限は、今日から days 日以内のものを載せる
Excel（期限一覧.xlsx）と、予定表に取り込めるカレンダー（期限一覧.ics。終日の予定）にもできる。
日数はプログラムで数える。期限の中身（提出したか等）は各業務の記録による。
"""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import ledger, progress
from .forms import wareki

DAYS = 30
XLSX_NAME = "期限一覧.xlsx"
ICS_NAME = "期限一覧.ics"


@dataclass
class Row:
    folder: str
    number: str
    name: str
    deadline: progress.Deadline


@dataclass
class Result:
    rows: list[Row]
    skipped: list[str]      # 台帳を読めなかった業務フォルダ
    today: date
    days: int

    @property
    def overdue(self) -> list[Row]:
        return [r for r in self.rows if r.deadline.left < 0]


def project_dirs(root: Path) -> list[Path]:
    """業務フォルダ（練習用の業務は除く）。"""
    from .practice import is_practice
    root = Path(root)
    return sorted(p for p in root.iterdir() if p.is_dir() and not p.name.startswith(".") and (p / ledger.LEDGER_FILE).exists() and not is_practice(p)) if root.is_dir() else []


def collect(dirs: list[Path], today: date | None = None, days: int = DAYS) -> Result:
    today = today or date.today()
    rows, skipped = [], []
    for p in dirs:
        try:
            got = progress.overview(p, today)
            led, items = got.data, got.deadlines
        except Exception:  # noqa: BLE001 - 1つの業務のファイルがこわれていても、ほかの業務の期限は出す
            skipped.append(p.name)
            continue
        for d in items:
            if not d.done and d.left <= days:
                rows.append(Row(p.name, str(led.get("業務番号") or ""), str(led.get("業務名") or p.name), d))
    rows.sort(key=lambda r: (r.deadline.day, r.number, r.deadline.label))
    return Result(rows, skipped, today, days)


# ---- Excel ----

_HEAD = PatternFill("solid", fgColor="14305A")
_LATE = PatternFill("solid", fgColor="FDE2E2")
_SOON = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, out: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "期限一覧"
    ws["A1"] = "期限一覧"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (f"{wareki(res.today)}現在。済でない期限のうち、過ぎたもの（{len(res.overdue)}件）と"
                f"{res.days}日以内のもの（{len(res.rows) - len(res.overdue)}件）。期限は各業務の台帳・工程データ・管理簿から計算した")
    ws["A2"].font = _F
    heads = [("No.", 5), ("期限", 18), ("残り", 14), ("業務番号", 14), ("業務名", 34), ("期限の項目", 36), ("メモ", 44)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, r in enumerate(res.rows, 1):
        d = r.deadline
        vals = [n, wareki(d.day), d.text, r.number, r.name, d.label, d.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if d.level == "err":
            ws.cell(row=4 + n, column=3).font = _RED
            ws.cell(row=4 + n, column=3).fill = _LATE
        elif d.level == "warn":
            ws.cell(row=4 + n, column=3).fill = _SOON
    if not res.rows:
        ws.cell(row=5, column=1, value="該当する期限はありません").font = _F
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


# ---- カレンダー（iCalendar, RFC 5545） ----

def _esc(text: str) -> str:
    return text.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> list[str]:
    """75オクテットを超える行は折り返す（RFC 5545 3.1）。"""
    out, cur = [], ""
    for ch in line:
        limit = 75 if not out else 74
        if len((cur + ch).encode("utf-8")) > limit:
            out.append(cur)
            cur = ch
        else:
            cur += ch
    out.append(cur)
    return [out[0]] + [" " + x for x in out[1:]]


def ics_text(res: Result, now: datetime | None = None) -> str:
    stamp = (now or datetime.now(timezone.utc)).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//kenkon-navi//deadlines//JA", "CALSCALE:GREGORIAN",
             "X-WR-CALNAME:建コンナビ 期限"]
    for r in res.rows:
        d = r.deadline
        # 同じ業務・同じ項目は同じ UID にする（取り込み直すと予定が重ならず、日付が変わっても上書きされる）
        uid = hashlib.sha1(f"{r.folder}\n{d.label}".encode("utf-8")).hexdigest()[:20] + "@kenkon-navi"
        lines += ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}",
                  f"DTSTART;VALUE=DATE:{d.day.strftime('%Y%m%d')}",
                  f"DTEND;VALUE=DATE:{(d.day + timedelta(days=1)).strftime('%Y%m%d')}",
                  f"SUMMARY:{_esc(f'【{r.number}】{d.label}')}",
                  f"DESCRIPTION:{_esc(f'{r.name}' + (f'。{d.note}' if d.note else ''))}",
                  "TRANSP:TRANSPARENT", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    return "\r\n".join(x for line in lines for x in _fold(line)) + "\r\n"


def write_ics(res: Result, out: Path) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(ics_text(res).encode("utf-8"))
    return out
