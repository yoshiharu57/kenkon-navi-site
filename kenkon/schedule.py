"""業務工程表（Excel の旬単位の工程表と、業務計画書に入れる月単位の表）。

工程データ schedule/工程表.yaml に作業ごとの開始日・終了日と打合せの日を書く。
- ファイルがなければ、業務台帳（業務内容・打合せの時期・履行期間）からひな形を作る。日付は空欄のまま
  （推測で埋めない）で、工程表には [要確認] と出る。
- output/業務工程表.xlsx：旬（上旬・中旬・下旬）ごとの棒と打合せの◆。
- output/業務工程表.md：月単位の表。下書きに 〔業務工程表〕 と書くと、Word にするときにこの表に置き換わる。
"""

from __future__ import annotations

import calendar
import json
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .forms import wareki

FILE = Path("schedule") / "工程表.yaml"
XLSX_NAME = "業務工程表.xlsx"
MD_NAME = "業務工程表.md"
TOKEN = "〔業務工程表〕"
STANDARD_TASKS = ("計画準備", "照査", "報告書作成", "成果品納入")

_FONT = Font(name="游ゴシック", size=10)
_BOLD = Font(name="游ゴシック", size=10, bold=True)
_HEAD = PatternFill("solid", fgColor="EAF1F9")
_BAR = PatternFill("solid", fgColor="14305A")
_THIN = Side(style="thin", color="7F8C9D")
_HAIR = Side(style="hair", color="BFC7D1")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


class ScheduleError(ValueError):
    pass


@dataclass
class Task:
    name: str
    start: date | None
    end: date | None
    note: str = ""


@dataclass
class Meeting:
    name: str
    day: date | None


@dataclass
class Schedule:
    title: str
    begin: date
    finish: date
    tasks: list[Task]
    meetings: list[Meeting]
    notes: list[str] = field(default_factory=list)
    reviews: list[Meeting] = field(default_factory=list)   # 照査の予定日（名称は照査チェックリストの段階）


def _date(v, where: str) -> date | None:
    if v in (None, ""):
        return None
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v).strip())
    except ValueError:
        raise ScheduleError(f"{where}: 日付は YYYY-MM-DD で書いてください（{v}）") from None


def scalar(v) -> str:
    """YAML の {名称: …, 日: …} の中に書く値。「,」「:」「[」などを含む名前も、そのままの文字として読めるようにする。"""
    s = str(v if v is not None else "").strip()
    try:
        same = s and yaml.safe_load(f"{{a: {s}, b: 1}}") == {"a": s, "b": 1}
    except yaml.YAMLError:
        same = False
    return s if same or not s else json.dumps(s, ensure_ascii=False)


def _period(led: dict) -> tuple[date, date]:
    p = led.get("履行期間") or {}
    try:
        return date.fromisoformat(str(p.get("着手"))), date.fromisoformat(str(p.get("完了")))
    except ValueError:
        raise ScheduleError("業務台帳の履行期間（着手・完了）を YYYY-MM-DD で入れてください") from None


def template(led: dict, stages: list[str] | None = None) -> str:
    """業務台帳から工程データのひな形を作る。日付は空欄（技術者が決める）。
    stages（照査チェックリストの段階）を渡すと、照査の予定日の欄も作る（照査技術者がいる業務）。"""
    begin, finish = _period(led)
    names = ["計画準備"] + [str(i.get("項目")).strip() for i in led.get("業務内容") or []
                            if isinstance(i, dict) and str(i.get("項目") or "").strip()]
    names += [n for n in STANDARD_TASKS[1:] if n not in names]
    meetings = [str(t).strip() for t in (led.get("打合せ") or {}).get("時期") or [] if str(t).strip()]
    lines = [
        "# 業務工程表の工程データ。開始・終了・日は YYYY-MM-DD で書く（空欄は工程表に [要確認] と出る）",
        f"# 履行期間: {begin.isoformat()} 〜 {finish.isoformat()}（業務台帳）",
        "作業:",
    ]
    for n in names:
        lines.append(f"  - {{名称: {scalar(n)}, 開始: , 終了: }}")
    lines.append("打合せ:")
    for m in meetings or ["[要確認：打合せの時期]"]:
        lines.append(f"  - {{名称: {scalar(m)}, 日: }}")
    if stages:
        lines.append("# 照査の予定日（段階ごと。照査計画に使う。照査技術者が決める）")
        lines.append("照査:")
        for st in stages:
            lines.append(f"  - {{名称: {scalar(st)}, 日: }}")
    return "\n".join(lines) + "\n"


def new_text(project: Path, led: dict) -> str:
    """まだ工程データがない業務のひな形（照査技術者がいれば、照査チェックリストの段階も入れる）。"""
    from . import ledger
    stages = None
    if ((led.get("体制") or {}).get("照査技術者")):
        from . import checklist
        try:
            stages = checklist.stages(project, ledger.load(project))
        except (ValueError, OSError):
            stages = None
    return template(led, stages)


def load(project: Path, led: dict, file: Path | None = None) -> Schedule:
    begin, finish = _period(led)
    path = file or project / FILE      # file：保存する前に確かめるとき
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as e:
        raise ScheduleError(f"{FILE.as_posix()} を読み込めません: {e}") from None
    if not isinstance(raw, dict):
        raise ScheduleError(f"{FILE.as_posix()}: 「作業」「打合せ」の一覧を書いてください")
    sch = Schedule(str(led.get("業務名") or project.name), begin, finish, [], [])
    for i, t in enumerate(raw.get("作業") or [], 1):
        if not isinstance(t, dict) or not str(t.get("名称") or "").strip():
            raise ScheduleError(f"作業{i}: 名称がありません")
        where = f"作業{i}（{t['名称']}）"
        task = Task(str(t["名称"]).strip(), _date(t.get("開始"), where), _date(t.get("終了"), where), str(t.get("備考") or ""))
        if task.start and task.end and task.end < task.start:
            raise ScheduleError(f"{where}: 終了が開始より前です")
        if task.start is None or task.end is None:
            sch.notes.append(f"{where}: 開始・終了が未記入です")
        for d in (task.start, task.end):
            if d and not begin <= d <= finish:
                sch.notes.append(f"{where}: {d.isoformat()} が履行期間（{begin.isoformat()}〜{finish.isoformat()}）の外です")
                break
        sch.tasks.append(task)
    for i, m in enumerate(raw.get("打合せ") or [], 1):
        if not isinstance(m, dict) or not str(m.get("名称") or "").strip():
            raise ScheduleError(f"打合せ{i}: 名称がありません")
        where = f"打合せ{i}（{m['名称']}）"
        mt = Meeting(str(m["名称"]).strip(), _date(m.get("日"), where))
        if mt.day is None:
            sch.notes.append(f"{where}: 日が未記入です")
        elif not begin <= mt.day <= finish:
            sch.notes.append(f"{where}: {mt.day.isoformat()} が履行期間の外です")
        sch.meetings.append(mt)
    for i, m in enumerate(raw.get("照査") or [], 1):
        if not isinstance(m, dict) or not str(m.get("名称") or "").strip():
            raise ScheduleError(f"照査{i}: 名称（照査の段階）がありません")
        where = f"照査{i}（{m['名称']}）"
        rv = Meeting(str(m["名称"]).strip(), _date(m.get("日"), where))
        if rv.day is None:
            sch.notes.append(f"{where}: 日が未記入です")
        elif not begin <= rv.day <= finish:
            sch.notes.append(f"{where}: {rv.day.isoformat()} が履行期間の外です")
        sch.reviews.append(rv)
    count = (led.get("打合せ") or {}).get("回数")
    if isinstance(count, int) and count != len(sch.meetings):
        sch.notes.append(f"打合せが{len(sch.meetings)}回です（業務台帳の打合せ回数は{count}回）")
    if not sch.tasks:
        sch.notes.append("作業が1件もありません")
    return sch


# ---- 期間の区切り ----

def months(begin: date, finish: date) -> list[tuple[int, int]]:
    out, y, m = [], begin.year, begin.month
    while (y, m) <= (finish.year, finish.month):
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def dekads(begin: date, finish: date) -> list[tuple[date, date, str]]:
    """旬の一覧（初日、末日、上・中・下）。"""
    out = []
    for y, m in months(begin, finish):
        last = calendar.monthrange(y, m)[1]
        for a, b, label in ((1, 10, "上"), (11, 20, "中"), (21, last, "下")):
            out.append((date(y, m, a), date(y, m, b), label))
    return out


def _overlap(a1: date, a2: date, b1: date, b2: date) -> bool:
    return a1 <= b2 and b1 <= a2


# ---- 出力 ----

def write_excel(sch: Schedule, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "業務工程表"
    ds = dekads(sch.begin, sch.finish)
    first = 5  # 旬の最初の列（E）
    ws["A1"] = f"{sch.title}　業務工程表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = f"履行期間：{wareki(sch.begin)} 〜 {wareki(sch.finish)}（業務台帳）"
    ws["A2"].font = _FONT
    if draft:
        ws["A3"] = "【下書き】作業の期間は技術者が決める。■は作業期間、◆は打合せ" + ("、●は照査。" if sch.reviews else "。")
        ws["A3"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    for c, (label, w) in enumerate((("No.", 5), ("作業", 22), ("開始", 15.5), ("終了", 15.5)), 1):
        ws.merge_cells(start_row=4, start_column=c, end_row=5, end_column=c)
        cell = ws.cell(row=4, column=c, value=label)
        cell.font, cell.fill, cell.alignment = _BOLD, _HEAD, Alignment(horizontal="center", vertical="center")
        ws.cell(row=4, column=c).border = ws.cell(row=5, column=c).border = _BOX
        ws.column_dimensions[get_column_letter(c)].width = w
    col = first
    for y, m in months(sch.begin, sch.finish):
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 2)
        head = ws.cell(row=4, column=col, value=wareki(date(y, m, 1)).rsplit("月", 1)[0] + "月" if m == 1 or col == first else f"{m}月")
        head.font, head.fill, head.alignment = _BOLD, _HEAD, Alignment(horizontal="center")
        for k in range(3):
            ws.cell(row=4, column=col + k).border = _BOX
        col += 3
    for k, (_, _, label) in enumerate(ds):
        c = ws.cell(row=5, column=first + k, value=label)
        c.font, c.fill, c.border, c.alignment = _FONT, _HEAD, _BOX, Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(first + k)].width = 4

    def grid(r: int) -> None:
        for k in range(len(ds)):
            ws.cell(row=r, column=first + k).border = Border(left=_THIN if k % 3 == 0 else _HAIR, right=_HAIR,
                                                             top=_THIN, bottom=_THIN)

    r = 6
    for i, t in enumerate(sch.tasks, 1):
        vals = [i, t.name, wareki(t.start) if t.start else "[要確認]", wareki(t.end) if t.end else "[要確認]"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = _BOX
            cell.font = Font(name="游ゴシック", size=10, color="C00000") if str(v).startswith("[要確認") else _FONT
        grid(r)
        if t.start and t.end:
            for k, (a, b, _) in enumerate(ds):
                if _overlap(t.start, t.end, a, b):
                    ws.cell(row=r, column=first + k).fill = _BAR
        r += 1
    ws.cell(row=r, column=1, value=len(sch.tasks) + 1).font = _FONT
    ws.cell(row=r, column=2, value="打合せ").font = _BOLD
    names = "、".join(f"{m.name}（{wareki(m.day) if m.day else '[要確認]'}）" for m in sch.meetings)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    ws.cell(row=r, column=3, value=f"{len(sch.meetings)}回").font = _FONT
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = _BOX
    grid(r)
    for m in sch.meetings:
        if m.day:
            for k, (a, b, _) in enumerate(ds):
                if a <= m.day <= b:
                    cell = ws.cell(row=r, column=first + k)
                    cell.value = "◆"
                    cell.font, cell.alignment = Font(name="游ゴシック", size=10, color="C00000"), Alignment(horizontal="center")
    if sch.reviews:
        r += 1
        ws.cell(row=r, column=1, value=len(sch.tasks) + 2).font = _FONT
        ws.cell(row=r, column=2, value="照査").font = _BOLD
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        ws.cell(row=r, column=3, value=f"{len(sch.reviews)}回").font = _FONT
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = _BOX
        grid(r)
        for m in sch.reviews:
            if m.day:
                for k, (a, b, _) in enumerate(ds):
                    if a <= m.day <= b:
                        cell = ws.cell(row=r, column=first + k)
                        cell.value = "●"
                        cell.font, cell.alignment = Font(name="游ゴシック", size=10, color="14305A"), Alignment(horizontal="center")
    ws.cell(row=r + 2, column=2, value="打合せ：" + (names or "なし")).font = _FONT
    if sch.reviews:
        r += 1
        ws.cell(row=r + 2, column=2, value="照査：" + "、".join(
            f"{m.name}（{wareki(m.day) if m.day else '[要確認]'}）" for m in sch.reviews)).font = _FONT
    for k, n in enumerate(sch.notes, r + 4):
        ws.cell(row=k, column=2, value=f"確認：{n}").font = Font(name="游ゴシック", size=10, color="C00000")
    ws.freeze_panes = "E6"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def markdown(sch: Schedule) -> str:
    """業務計画書に入れる月単位の表（■：作業期間、◆：打合せ）。"""
    ms = months(sch.begin, sch.finish)
    heads = [f"{m}月" for _, m in ms]
    lines = [f"履行期間：{wareki(sch.begin)} 〜 {wareki(sch.finish)}", "",
             "| 作業 | " + " | ".join(heads) + " |", "|---|" + "---|" * len(ms)]

    def month_range(y: int, m: int) -> tuple[date, date]:
        return date(y, m, 1), date(y, m, calendar.monthrange(y, m)[1])

    for t in sch.tasks:
        if t.start and t.end:
            cells = ["■" if _overlap(t.start, t.end, *month_range(y, m)) else "" for y, m in ms]
        else:
            cells = ["[要確認]"] + [""] * (len(ms) - 1)
        lines.append(f"| {t.name} | " + " | ".join(cells) + " |")
    cells = []
    for y, m in ms:
        a, b = month_range(y, m)
        cells.append("◆" * sum(1 for mt in sch.meetings if mt.day and a <= mt.day <= b))
    lines.append("| 打合せ | " + " | ".join(cells) + " |")
    if sch.reviews:
        cells = []
        for y, m in ms:
            a, b = month_range(y, m)
            cells.append("●" * sum(1 for rv in sch.reviews if rv.day and a <= rv.day <= b))
        lines.append("| 照査 | " + " | ".join(cells) + " |")
    lines.append("")
    lines.append("■：作業期間　◆：打合せ（" + "、".join(
        f"{m.name} {wareki(m.day) if m.day else '[要確認]'}" for m in sch.meetings) + "）"
        + ("　●：照査（段階ごと。照査計画による）" if sch.reviews else ""))
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path) -> str:
    """下書きの 〔業務工程表〕 を工程表（月単位の表）に置き換える。工程データがなければそのまま。"""
    if TOKEN not in text:
        return text
    from . import ledger
    if not (project / FILE).exists():
        return text.replace(TOKEN, f"[要確認：業務工程表（{FILE.as_posix()}）が未作成]")
    sch = load(project, ledger.load(project).data)
    return text.replace(TOKEN, markdown(sch).rstrip("\n"))


@dataclass
class Result:
    xlsx: Path
    md: Path
    created: bool
    notes: list[str]


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project).data
    path = project / FILE
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(new_text(project, led), encoding="utf-8")
    sch = load(project, led)
    xlsx = write_excel(sch, project / "output" / XLSX_NAME, draft)
    md = project / "output" / MD_NAME
    md.write_text(markdown(sch), encoding="utf-8")
    return Result(xlsx, md, created, sch.notes)


# ---- 業務計画書の 〔打合せ計画〕 ----

MEETINGS_TOKEN = "〔打合せ計画〕"


def meetings_markdown(project: Path, led=None) -> str:
    """打合せ計画の表（回・時期・予定日）。予定日は工程データの打合せ、なければ業務台帳の打合せの時期だけ。"""
    from . import ledger
    project = Path(project)
    led = led if led is not None else ledger.load(project)
    data = led.data if hasattr(led, "data") else led
    plan = data.get("打合せ") or {}
    count = plan.get("回数")
    rows: list[tuple[str, str]] = []
    src = "業務台帳の打合せ"
    if (project / FILE).exists():
        try:
            sch = load(project, data)
            rows = [(m.name, wareki(m.day) if m.day else "") for m in sch.meetings]
            src = f"工程データ（{FILE.as_posix()}）の打合せ"
        except (ScheduleError, ValueError):
            rows = []
    if not rows:
        rows = [(str(t).strip(), "") for t in plan.get("時期") or [] if str(t).strip()]
        src = "業務台帳の打合せ"
    if not rows:
        return "[要確認：打合せの回数・時期（特記仕様書）]"
    lines = ["| 回 | 時期 | 予定日 |", "|---|---|---|"]
    lines += [f"| 第{n}回 | {name} | {day} |" for n, (name, day) in enumerate(rows, 1)]
    lines.append("")
    if isinstance(count, int) and count != len(rows):
        lines += [f"[要確認：打合せが{len(rows)}回の表ですが、業務台帳の打合せ回数は{count}回です]", ""]
    lines.append(f"打合せ協議は計{count if isinstance(count, int) else len(rows)}回とし、協議・指示事項は打合せ記録簿に記録する。"
                 "予定日は工程に合わせて監督職員と調整する。")
    lines += ["", f"（{src}から。業務台帳・工程データを直せば表も変わる）"]
    return "\n".join(lines) + "\n"


def expand_meetings(text: str, project: Path, led=None) -> str:
    if MEETINGS_TOKEN not in text:
        return text
    return text.replace(MEETINGS_TOKEN, meetings_markdown(Path(project), led).rstrip("\n"))
