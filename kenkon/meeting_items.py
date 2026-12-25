"""打合せの協議・指示事項の処理一覧（python -m kenkon meetings、画面の「協議・指示事項の処理一覧を作る」）。

栃木県 業務委託共通仕様書 第1111条：打合せの内容は受注者が打合せ記録簿に記録し、相互に確認する。
記録した協議・指示事項が成果に反映されたかを追えるよう、打合せ記録簿の下書き（drafts/*打合せ*.md）の
「## 内容」の表から事項を拾い、一覧（drafts/協議事項一覧.csv）にまとめる。

- 一覧がなければ作り、新しい事項は末尾に足す。技術者が書いた対応状況・対応内容は書き換えない。
- 対応状況（未／対応中／済／対象外）は技術者が書く。AIや本プログラムは「済」にしない。
- 下書きから消えた事項は一覧に残し、確認事項として知らせる。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

LIST_NAME = "協議事項一覧.csv"          # drafts/ に置く（画面の「編集」で直せる）
OUT_NAME = "協議事項処理一覧.xlsx"
COLUMNS = ("打合せ", "No.", "打合年月日", "区分", "協議・指示事項", "回答", "対応状況", "対応内容・反映先", "確認日")
STATES = ("未", "対応中", "済", "対象外")
OPEN = ("未", "対応中")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1111条 打合せ等"


class MeetingItemsError(ValueError):
    pass


@dataclass
class Item:
    meeting: str
    no: str
    day: str = ""
    kind: str = ""
    text: str = ""
    answer: str = ""
    state: str = ""
    action: str = ""
    checked: str = ""

    @property
    def key(self) -> tuple[str, str]:
        return self.meeting, self.no

    @property
    def status(self) -> str:
        return self.state or "未"

    def row(self) -> list[str]:
        return [self.meeting, self.no, self.day, self.kind, self.text, self.answer, self.state, self.action, self.checked]


@dataclass
class Result:
    path: Path
    items: list[Item]
    added: int
    notes: list[str] = field(default_factory=list)

    @property
    def open_items(self) -> list[Item]:
        return [i for i in self.items if i.status in OPEN]


def is_report_chapter(name: str) -> bool:
    """報告書の章の下書き・Word（「報告書_第5章_打合せ記録簿.md」。打合せ記録簿を綴じる章）。打合せ記録簿そのものではない。"""
    return re.match(r"^報告書_第\s*\d+\s*章", Path(name).name) is not None


def minutes(project: Path) -> list[Path]:
    """打合せ記録簿の下書き（drafts/*打合せ*.md。報告書の章の下書きは除く）。"""
    d = Path(project) / "drafts"
    return sorted(f for f in d.glob("*打合せ*.md")
                  if f.is_file() and not f.name.startswith((".", "~$")) and not is_report_chapter(f.name)) if d.is_dir() else []


def _cells(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def _col(head: list[str], *words: str) -> int | None:
    return next((i for i, h in enumerate(head) if any(w in h for w in words)), None)


def parse(path: Path) -> tuple[str, list[Item], list[str]]:
    """打合せ記録簿の下書きから（打合年月日, 事項, 確認事項）を返す。表の見出しに「事項」の列がある表だけを読む。"""
    text = path.read_text(encoding="utf-8")
    m = re.search(r"^\s*打合年月日\s*[：:]\s*(.+?)\s*$", text, re.M)
    day = m.group(1) if m else ""
    lines = text.splitlines()
    start = next((i for i, l in enumerate(lines) if re.match(r"^#{1,6}\s*内容\s*$", l.strip())), None)
    notes: list[str] = []
    if start is None:
        return day, [], [f"{path.name}: 「## 内容」の見出しがありません"]
    items: list[Item] = []
    i = start + 1
    while i < len(lines):
        if not lines[i].strip().startswith("|"):
            i += 1
            continue
        block = []
        while i < len(lines) and lines[i].strip().startswith("|"):
            block.append(lines[i])
            i += 1
        head = _cells(block[0])
        c_text = _col(head, "事項")
        if c_text is None:
            continue
        c_no, c_kind, c_ans = _col(head, "No", "番号", "№"), _col(head, "区分"), _col(head, "回答", "対応")
        for r in block[1:]:
            cells = _cells(r)
            if all(re.fullmatch(r":?-{2,}:?", c or "--") for c in cells):
                continue
            get = lambda c: cells[c] if c is not None and c < len(cells) else ""  # noqa: E731
            if not get(c_text):
                continue
            no = get(c_no) or str(len(items) + 1)
            items.append(Item(path.stem, no, day, get(c_kind), get(c_text), get(c_ans)))
    if not items:
        notes.append(f"{path.name}: 「## 内容」に協議・指示事項の表（見出しに「事項」を含む列）がありません")
    seen: set[str] = set()
    for it in items:
        if it.no in seen:
            notes.append(f"{path.name}: No.{it.no} が重複しています（一覧では同じ事項として扱います）")
        seen.add(it.no)
    return day, items, notes


def read_list(path: Path) -> list[Item]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if not r.get("打合せ") and not r.get("協議・指示事項"):
            continue
        out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for it in items:
            w.writerow(it.row())


def sync(project: Path) -> tuple[list[Item], int, list[str]]:
    """一覧を読み、打合せ記録簿の下書きにあって一覧にない事項を末尾に足して保存する。"""
    project = Path(project)
    path = project / "drafts" / LIST_NAME
    items = read_list(path) if path.exists() else []
    have = {it.key for it in items}
    found: set[tuple[str, str]] = set()
    notes: list[str] = []
    added = 0
    for md in minutes(project):
        _, got, n = parse(md)
        notes += n
        for it in got:
            found.add(it.key)
            if it.key not in have:
                items.append(it)
                have.add(it.key)
                added += 1
    for it in items:
        if it.key not in found and (project / "drafts" / f"{it.meeting}.md").exists():
            notes.append(f"{it.meeting} No.{it.no}: 打合せ記録簿の下書きにありません（一覧には残しています）")
        elif not (project / "drafts" / f"{it.meeting}.md").exists():
            notes.append(f"{it.meeting} No.{it.no}: 打合せ記録簿の下書き（drafts/{it.meeting}.md）がありません")
        if it.state and it.state not in STATES:
            notes.append(f"{it.meeting} No.{it.no}: 対応状況「{it.state}」は {'／'.join(STATES)} のいずれかにしてください")
        if it.state == "済" and not it.action:
            notes.append(f"{it.meeting} No.{it.no}: 「済」ですが対応内容・反映先が空欄です")
    if added or not path.exists():
        write_list(path, items)
    return items, added, notes


_HEAD = PatternFill("solid", fgColor="14305A")
_FILL = {"未": PatternFill("solid", fgColor="FDECEA"), "対応中": PatternFill("solid", fgColor="FFF4E0")}
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(items: list[Item], notes: list[str], title: str, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "協議事項処理一覧"
    ws["A1"] = f"{title}　打合せの協議・指示事項の処理一覧"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    counts = {s: sum(1 for i in items if i.status == s) for s in STATES}
    ws["A2"] = ("【下書き】" if draft else "") + f"全{len(items)}件：" + "／".join(f"{k} {v}件" for k, v in counts.items()) + \
        f"。対応状況は技術者が記入する（{BASIS}）"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    heads = [("打合せ", 18), ("No.", 5), ("打合年月日", 14), ("区分", 7), ("協議・指示事項", 46), ("回答", 36),
             ("対応状況", 8), ("対応内容・反映先", 36), ("確認日", 12)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, it in enumerate(items, 5):
        row = it.row()
        row[6] = it.status
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if it.status in _FILL:
            ws.cell(row=n, column=7).fill = _FILL[it.status]
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"
    if notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 110
        for r, t in enumerate(notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
        ns.page_setup.fitToWidth, ns.page_setup.fitToHeight = 1, 0
        ns.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    if not minutes(project) and not (project / "drafts" / LIST_NAME).exists():
        raise MeetingItemsError("打合せ記録簿の下書き（drafts/ のファイル名に「打合せ」を含む .md）がありません")
    items, added, notes = sync(project)
    led = ledger.load(project)
    out = write_excel(items, notes, str(led.get("業務名") or project.name), project / "output" / OUT_NAME, draft)
    return Result(out, items, added, notes)


def open_count(project: Path) -> int | None:
    """一覧の未処理（未・対応中）の件数。一覧がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return sum(1 for i in read_list(path) if i.status in OPEN)
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
