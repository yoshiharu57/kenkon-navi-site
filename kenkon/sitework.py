"""現地作業の管理表（python -m kenkon sitework、画面の「現地作業の管理表を作る」）。

栃木県 業務委託共通仕様書
- 第1135条第2項：設計図書に屋外作業の期日・時間の定めがない場合で、休日等又は夜間に作業を行うときは、
  事前に理由を監督職員に提出する。
- 第1116条第4項：第三者の土地への立ち入りは、あらかじめ身分証明書交付願を提出して身分証明書の交付を受け、
  常に携帯する。立ち入り作業完了後10日以内（休日等を除く）に身分証明書を返却する。

- 記録は drafts/現地作業.csv（作業日ごと）と drafts/身分証明書.csv（人ごと）。なければ見出しだけの表を作る。
  記録は技術者が書く。プログラムは休日等・夜間の判定、返却期限の計算、記録の抜けの指摘をする。
- 休日等は土曜・日曜・祝日・年末年始（kenkon/holidays.py）。夜間は NIGHT_FROM〜NIGHT_TO（社内の目安。
  特記仕様書に定めがあればそれに従う）。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date, time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki
from .holidays import add_business_days, closed_reason

WORK_NAME = "現地作業.csv"          # drafts/ に置く
ID_NAME = "身分証明書.csv"          # drafts/ に置く
OUT_NAME = "現地作業管理表.xlsx"
WORK_COLUMNS = ("作業日", "開始", "終了", "場所", "作業内容", "作業者", "第三者の土地への立入", "休日夜間の理由の提出日", "備考")
ID_COLUMNS = ("氏名", "交付願の提出日", "交付日", "立入作業の完了日", "返却日", "備考")
NIGHT_FROM, NIGHT_TO = time(20, 0), time(5, 0)    # 夜間（社内の目安）
RETURN_DAYS = 10
BASIS_NIGHT = "共通仕様書 第1135条第2項"
BASIS_ID = "共通仕様書 第1116条第4項"


class SiteworkError(ValueError):
    pass


@dataclass
class Work:
    day: date | None
    start: time | None
    end: time | None
    place: str
    content: str
    workers: list[str]
    entry: bool
    notice: date | None
    note: str
    raw: dict
    closed: str | None = None   # 休日等の理由
    night: bool = False


@dataclass
class IdCard:
    name: str
    applied: date | None
    issued: date | None
    finished: date | None        # 立入作業の完了日（空欄なら現地作業の記録から）
    returned: date | None
    note: str
    derived: bool = False        # 完了日を現地作業の記録から求めた
    due: date | None = None      # 返却期限


@dataclass
class Result:
    path: Path
    works: list[Work]
    cards: list[IdCard]
    created: list[str]
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def off_hours(self) -> list[Work]:
        return [w for w in self.works if w.closed or w.night]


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


def _header_only(path: Path, columns) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerow(columns)


def _day(text: str, where: str, notes: list[str]) -> date | None:
    if not text:
        return None
    t = text.strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{text}）")
        return None


def _time(text: str, where: str, notes: list[str]) -> time | None:
    if not text:
        return None
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", text.strip())
    if not m or int(m.group(1)) > 24 or int(m.group(2)) > 59:
        notes.append(f"{where}：時刻は 9:00 のように書いてください（{text}）")
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    return time(23, 59) if h == 24 else time(h, mi)


def is_night(start: time | None, end: time | None) -> bool:
    """作業時間が夜間（NIGHT_FROM〜翌 NIGHT_TO）にかかるか。終了が開始より前なら日をまたぐ作業。"""
    if start is None and end is None:
        return False
    if start and start < NIGHT_TO:
        return True
    if end and (end > NIGHT_FROM or (start and end < start)):
        return True
    return bool(start and start >= NIGHT_FROM)


def _workers(text: str) -> list[str]:
    return [x.strip() for x in re.split(r"[、,，/／\n]+", text) if x.strip()]


def load_works(path: Path, notes: list[str]) -> list[Work]:
    works = []
    for i, r in enumerate(_read(path), 2):
        where = f"{WORK_NAME} {i}行目"
        d = _day(r.get("作業日", ""), where, notes)
        if not r.get("作業日"):
            notes.append(f"{where}：作業日が空欄です")
        entry_text = r.get("第三者の土地への立入", "")
        if entry_text not in ("", "有", "無"):
            notes.append(f"{where}：第三者の土地への立入は 有／無 で書いてください（{entry_text}）")
        w = Work(d, _time(r.get("開始", ""), where, notes), _time(r.get("終了", ""), where, notes),
                 r.get("場所", ""), r.get("作業内容", ""), _workers(r.get("作業者", "")), entry_text == "有",
                 _day(r.get("休日夜間の理由の提出日", ""), where, notes), r.get("備考", ""), r)
        if d:
            w.closed = closed_reason(d)
        w.night = is_night(w.start, w.end)
        works.append(w)
    return sorted(works, key=lambda w: (w.day or date.max, w.start or time.min))


def load_cards(path: Path, notes: list[str]) -> list[IdCard]:
    cards = []
    for i, r in enumerate(_read(path), 2):
        where = f"{ID_NAME} {i}行目"
        if not r.get("氏名"):
            notes.append(f"{where}：氏名が空欄です")
            continue
        cards.append(IdCard(r["氏名"], _day(r.get("交付願の提出日", ""), where, notes), _day(r.get("交付日", ""), where, notes),
                            _day(r.get("立入作業の完了日", ""), where, notes), _day(r.get("返却日", ""), where, notes),
                            r.get("備考", "")))
    return cards


def check(works: list[Work], cards: list[IdCard], period: tuple[date | None, date | None], today: date) -> list[str]:
    notes = []
    begin, finish = period
    for w in works:
        if not w.day:
            continue
        label = f"{w.day.isoformat()}（{w.place or w.content or '現地作業'}）"
        if (begin and w.day < begin) or (finish and w.day > finish):
            notes.append(f"{label}：履行期間の外の作業日です")
        if not w.workers:
            notes.append(f"{label}：作業者が空欄です")
        if w.closed or w.night:
            why = "・".join(x for x in (w.closed, "夜間" if w.night else None) if x)
            if not w.notice:
                notes.append(f"{label}：{why}の作業です。事前に理由を監督職員に提出し、提出日を書いてください（{BASIS_NIGHT}。"
                             "設計図書に作業の期日・時間の定めがある場合は、変更の協議を行う）")
            elif w.notice > w.day:
                notes.append(f"{label}：{why}の作業の理由の提出日（{w.notice.isoformat()}）が作業日より後です（事前に提出する）")
    by_name = {c.name: c for c in cards}
    for w in works:
        if not (w.entry and w.day):
            continue
        for p in w.workers:
            c = by_name.get(p)
            label = f"{w.day.isoformat()} {p}"
            if c is None:
                notes.append(f"{label}：第三者の土地に立ち入る作業者の身分証明書の記録がありません（{BASIS_ID}）")
            elif not c.issued:
                notes.append(f"{label}：身分証明書の交付日が空欄です（立ち入りの前に交付を受け、携帯する）")
            elif c.issued > w.day:
                notes.append(f"{label}：身分証明書の交付日（{c.issued.isoformat()}）が立ち入りの日より後です")
    for c in cards:
        last = max((w.day for w in works if w.entry and w.day and c.name in w.workers), default=None)
        if c.finished is None and last:
            c.finished, c.derived = last, True
        elif c.finished and last and last > c.finished:
            notes.append(f"{c.name}：立入作業の完了日（{c.finished.isoformat()}）より後に立ち入りの記録（{last.isoformat()}）があります")
        if c.applied and c.issued and c.issued < c.applied:
            notes.append(f"{c.name}：交付日が交付願の提出日より前です")
        if c.finished:
            c.due = add_business_days(c.finished, RETURN_DAYS)
        if c.returned and c.due and c.returned > c.due:
            notes.append(f"{c.name}：身分証明書の返却日（{c.returned.isoformat()}）が返却期限（{c.due.isoformat()}）を過ぎています")
        if not c.returned and c.due and today > c.due:
            notes.append(f"{c.name}：身分証明書の返却期限（{c.due.isoformat()}）を過ぎています。返却して返却日を書いてください")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_OFF = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def _t(v: time | None) -> str:
    return f"{v.hour}:{v.minute:02d}" if v else ""


def _sheet(wb, title: str, heading: str, sub: str, heads, rows, red_cols=(), fills=None):
    ws = wb.create_sheet(title) if wb.worksheets[0].title != "Sheet" else wb.worksheets[0]
    ws.title = title
    ws["A1"] = heading
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = sub
    ws["A2"].font = _RED if sub.startswith("【下書き】") else _F
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[4].height = 30
    for n, vals in enumerate(rows, 1):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
            if c in red_cols and isinstance(v, str) and v.startswith("[要確認"):
                cell.font = _RED
        if fills and fills[n - 1]:
            for c in range(1, len(heads) + 1):
                ws.cell(row=4 + n, column=c).fill = _OFF
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"
    return ws


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    head = f"{led.get('業務名') or ''}"
    mark = "【下書き】" if draft else ""
    rows, fills = [], []
    for n, w in enumerate(res.works, 1):
        off = "・".join(x for x in (w.closed, "夜間" if w.night else None) if x)
        notice = wareki(w.notice) if w.notice else ("[要確認：理由の提出日]" if off else "")
        rows.append([n, wareki(w.day) if w.day else w.raw.get("作業日", ""), f"{_t(w.start)}〜{_t(w.end)}" if w.start or w.end else "",
                     off, w.place, w.content, "、".join(w.workers), "有" if w.entry else (w.raw.get("第三者の土地への立入") or ""),
                     notice, w.note])
        fills.append(bool(off))
    _sheet(wb, "現地作業記録", f"{head}　現地作業記録",
           f"{mark}現地作業 {len(res.works)}日（休日等・夜間 {len(res.off_hours)}日）。休日等・夜間の作業は事前に理由を監督職員に提出する"
           f"（{BASIS_NIGHT}）。夜間は {_t(NIGHT_FROM)}〜翌{_t(NIGHT_TO)}（社内の目安。特記仕様書に定めがあれば従う）",
           [("No.", 5), ("作業日", 16), ("時間", 12), ("休日等・夜間", 14), ("場所", 20), ("作業内容", 26), ("作業者", 18),
            ("第三者の土地への立入", 10), ("理由の提出日", 16), ("備考", 20)], rows, red_cols=(9,), fills=fills)
    rows = []
    for n, c in enumerate(res.cards, 1):
        fin = (wareki(c.finished) + ("（記録から）" if c.derived else "")) if c.finished else ""
        state = "返却済み" if c.returned else ("返却期限を過ぎている" if c.due and res.today > c.due else ("携帯中" if c.issued else "未交付"))
        rows.append([n, c.name, wareki(c.applied) if c.applied else "", wareki(c.issued) if c.issued else "[要確認：交付日]",
                     fin, wareki(c.due) if c.due else "", wareki(c.returned) if c.returned else "", state, c.note])
    ws = _sheet(wb, "身分証明書", f"{head}　身分証明書の管理",
                f"{mark}第三者の土地への立ち入りは身分証明書を携帯し、立入作業の完了後{RETURN_DAYS}日以内（休日等を除く）に返却する"
                f"（{BASIS_ID}）。返却期限は休日等（土日・祝日・年末年始）を除いて数えた日",
                [("No.", 5), ("氏名", 16), ("交付願の提出日", 16), ("交付日", 16), ("立入作業の完了日", 26), ("返却期限", 16),
                 ("返却日", 16), ("状態", 20), ("備考", 22)], rows, red_cols=(4,))
    for r in range(5, 5 + len(res.cards)):
        if ws.cell(row=r, column=8).value == "返却期限を過ぎている":
            ws.cell(row=r, column=8).font = _RED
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
    created = []
    for name, cols in ((WORK_NAME, WORK_COLUMNS), (ID_NAME, ID_COLUMNS)):
        path = project / "drafts" / name
        if not path.exists():
            _header_only(path, cols)
            created.append(name)
    notes: list[str] = []
    works = load_works(project / "drafts" / WORK_NAME, notes)
    cards = load_cards(project / "drafts" / ID_NAME, notes)
    notes += check(works, cards, led.period, today or date.today())
    res = Result(Path(), works, cards, created, notes, today or date.today())
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def id_deadlines(project: Path, today: date | None = None) -> list[tuple[str, date]]:
    """返却していない身分証明書の返却期限（進み具合の期限に使う）。記録がなければ空。"""
    project = Path(project)
    if not (project / "drafts" / ID_NAME).exists():
        return []
    notes: list[str] = []
    try:
        works = load_works(project / "drafts" / WORK_NAME, notes) if (project / "drafts" / WORK_NAME).exists() else []
        cards = load_cards(project / "drafts" / ID_NAME, notes)
    except (OSError, UnicodeDecodeError, csv.Error):
        return []
    check(works, cards, (None, None), today or date.today())
    return [(c.name, c.due) for c in cards if c.due and not c.returned]
