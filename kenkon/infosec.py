"""行政情報の流出防止対策の記録（python -m kenkon infosec、画面の「行政情報の流出防止対策の記録を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1136条 行政情報流出防止対策の強化（原本 p.3-1-21〜22）：
- 第1項 全ての行政情報について適切な流出防止対策をとり、業務計画書に流出防止策を記載する。
- 第2項 （社員等に対する指導）社員等に流出防止対策を周知徹底する。再委託先にも本規定に準じた確認・指導を行う。
  （契約終了時等における行政情報の返却）提供を受けた行政情報（許可を得て複製したものを含む）と、付加・変更・作成
  した行政情報は、業務の完了後速やかに直接発注者に返却する。
  （電子情報の管理体制の確保）情報管理責任者を選任・配置し、業務計画書に記載する。パソコン等のハード・ソフト、
  電子情報の保存、移送のセキュリティ対策の管理体制を確保する。
  （電子情報の取り扱いに関するセキュリティの確保）情報管理責任者が使用を認めたパソコン以外の使用、セキュリティ対策の
  ないパソコンの使用、対策を施さない形式での重要情報の保存、セキュリティ機能のない記録媒体による重要情報の移送、
  情報管理責任者の許可を得ない重要情報の移送をしない。
  （事故の発生時の措置）情報流出事故にあったら速やかに発注者に届け出る。
- 第3項 発注者は管理体制等の報告を求め、検査確認を行う場合がある。

記録は技術者が書く（プログラムは記録の抜けを知らせるだけ）。
- drafts/情報管理_機器.csv：業務で使うパソコン・記録媒体などと、情報管理責任者が使用を認めた日、対策、業務完了後の消去日
- drafts/情報管理_移送.csv：重要情報を移送した記録（方法・対策・許可した人）
- drafts/情報管理_周知.csv：社員等への周知（業務台帳の体制と再委託先から作る）
- 情報管理責任者は業務台帳の「体制」の「情報管理責任者」に書く。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

DEVICE_NAME = "情報管理_機器.csv"     # drafts/ に置く
MOVE_NAME = "情報管理_移送.csv"
STAFF_NAME = "情報管理_周知.csv"
OUT_NAME = "行政情報の流出防止対策.xlsx"
DEVICE_COLUMNS = ("機器・媒体", "種類", "使用者", "セキュリティ対策", "使用を認めた日", "業務完了後の消去日", "備考")
MOVE_COLUMNS = ("日付", "情報の内容", "移送の方法", "セキュリティ対策", "移送先", "許可した人", "備考")
STAFF_COLUMNS = ("氏名", "役割", "周知日", "備考")
KINDS = ("パソコン", "記録媒体", "その他")
SUB_ROLE = "再委託先（確認・指導）"
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1136条"


@dataclass
class Device:
    name: str
    kind: str = ""
    user: str = ""
    measure: str = ""
    allowed: str = ""
    erased: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.kind, self.user, self.measure, self.allowed, self.erased, self.note]


@dataclass
class Move:
    day: str
    what: str = ""
    how: str = ""
    measure: str = ""
    to: str = ""
    allowed_by: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.day, self.what, self.how, self.measure, self.to, self.allowed_by, self.note]


@dataclass
class Staff:
    name: str
    role: str = ""
    told: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.role, self.told, self.note]


@dataclass
class Result:
    path: Path
    manager: str
    devices: list[Device]
    moves: list[Move]
    staff: list[Staff]
    created: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def open_count(self) -> int:
        return len(self.notes)


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def _read(path: Path) -> list[dict]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    return [{(k or "").strip(): (v or "").strip() for k, v in r.items() if k} for r in csv.DictReader(text.splitlines())]


def _write(path: Path, columns, rows) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(columns)
        w.writerows(rows)


def load_devices(path: Path) -> list[Device]:
    return [Device(*(r.get(c, "") for c in DEVICE_COLUMNS)) for r in _read(path) if r.get("機器・媒体")]


def load_moves(path: Path) -> list[Move]:
    return [Move(*(r.get(c, "") for c in MOVE_COLUMNS)) for r in _read(path) if r.get("日付") or r.get("情報の内容")]


def load_staff(path: Path) -> list[Staff]:
    return [Staff(*(r.get(c, "") for c in STAFF_COLUMNS)) for r in _read(path) if r.get("氏名")]


def manager_of(led) -> str:
    return str((led.get("体制") or {}).get("情報管理責任者") or "").strip()


def people(project: Path, led) -> list[tuple[str, str]]:
    """周知の対象：業務台帳の体制と、再委託先（確認・指導）。"""
    from . import privacy, subcontract
    out = list(privacy.team(led))
    spath = Path(project) / "drafts" / subcontract.LIST_NAME
    if spath.exists():
        try:
            out += [(s.partner, SUB_ROLE) for s in subcontract.load(spath, []) if s.partner]
        except (OSError, UnicodeDecodeError, csv.Error, ValueError):
            pass
    seen, uniq = set(), []
    for name, role in out:
        if name not in seen:
            seen.add(name)
            uniq.append((name, role))
    return uniq


def _plan_text(project: Path) -> str:
    d = Path(project) / "drafts"
    from .report import written
    return "\n".join(written(f.read_text(encoding="utf-8-sig", errors="replace")) for f in sorted(d.glob("*計画書*.md")) if not _is_chapter(f.name)) if d.is_dir() else ""


def check(project: Path, led, devices: list[Device], moves: list[Move], staff: list[Staff], today: date) -> list[str]:
    notes = []
    manager = manager_of(led)
    if not manager:
        notes.append("情報管理責任者が業務台帳（体制の「情報管理責任者」）にありません。選任・配置し、業務計画書に記載する（第2項）")
    else:
        plan = _plan_text(project)
        if plan and manager not in plan:
            notes.append(f"業務計画書の下書きに情報管理責任者「{manager}」の名前が見当たりません（第2項）")
        if plan and "流出" not in plan:
            notes.append("業務計画書の下書きに流出防止策（「流出」の言葉）が見当たりません（第1項）")
    _, end = led.period
    if not devices:
        notes.append(f"業務で使うパソコン・記録媒体の記録がありません（drafts/{DEVICE_NAME}。情報管理責任者が使用を認めたもの以外は使わない）")
    for d in devices:
        where = f"機器・媒体「{d.name}」"
        if d.kind not in KINDS:
            notes.append(f"{where}: 種類は {'／'.join(KINDS)} のいずれかにしてください（{d.kind}）")
        for label, text in (("使用を認めた日", d.allowed), ("業務完了後の消去日", d.erased)):
            if text and _day(text) is None:
                notes.append(f"{where}: {label}は YYYY-MM-DD で書いてください（{text}）")
        if not d.allowed:
            notes.append(f"{where}: 情報管理責任者が使用を認めた日が空欄です（認めたもの以外は使わない）")
        if not d.measure:
            what = "セキュリティ機能（暗号化・パスワード等）" if d.kind == "記録媒体" else "セキュリティ対策（ウイルス対策・暗号化・アクセス制限等）"
            notes.append(f"{where}: {what}が空欄です（対策のないものは使わない）")
        if end and today > end and not d.erased:
            notes.append(f"{where}: 業務が完了しています。業務の情報の消去日を書く（提供を受けた行政情報は発注者に返却する）")
    for m in moves:
        where = f"移送 {m.day or '（日付なし）'}「{m.what[:16]}」"
        if not m.day:
            notes.append(f"{where}: 日付が空欄です")
        elif _day(m.day) is None:
            notes.append(f"{where}: 日付は YYYY-MM-DD で書いてください（{m.day}）")
        if not m.allowed_by:
            notes.append(f"{where}: 許可した人が空欄です（情報管理責任者の許可を得ない重要情報の移送はしない）")
        elif manager and m.allowed_by != manager:
            notes.append(f"{where}: 許可した人「{m.allowed_by}」が情報管理責任者「{manager}」と違います")
        if not m.measure:
            notes.append(f"{where}: 移送のセキュリティ対策（暗号化・パスワード・セキュリティ機能のある媒体等）が空欄です")
    for s in staff:
        if not s.told:
            what = "流出防止対策に関する確認・指導をした日" if s.role == SUB_ROLE else "流出防止対策を周知した日"
            notes.append(f"{s.name}（{s.role}）: {what}が空欄です（第2項 社員等に対する指導）")
        elif _day(s.told) is None:
            notes.append(f"{s.name}: 周知日は YYYY-MM-DD で書いてください（{s.told}）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def _sheet(ws, title: str, sub: str, draft: bool, heads) -> None:
    ws["A1"] = title
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=13)
    ws["A2"] = ("【下書き】" if draft else "") + sub
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(heads))
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def _rows(ws, rows: list[list], blank_cols: tuple[int, ...]) -> None:
    for n, vals in enumerate(rows, 1):
        for c, v in enumerate([n, *vals], 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        for c in blank_cols:
            if not vals[c - 2]:
                ws.cell(row=4 + n, column=c).fill = _NG


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    head = f"{led.get('業務名') or ''}　"
    mgr = res.manager or "[要確認：情報管理責任者]"
    ws = wb.active
    ws.title = "機器・媒体"
    _sheet(ws, head + "行政情報の流出防止対策（使用するパソコン・記録媒体）",
           f"業務番号 {led.get('業務番号') or ''}　{BASIS}。情報管理責任者：{mgr}。情報管理責任者が使用を認めたパソコン以外、"
           "セキュリティ対策のないパソコン、セキュリティ機能のない記録媒体（重要情報の移送）は使わない", draft,
           [("No.", 5), ("機器・媒体", 22), ("種類", 10), ("使用者", 14), ("セキュリティ対策", 34), ("使用を認めた日", 15),
            ("業務完了後の消去日", 15), ("備考", 22)])
    _rows(ws, [[d.name, d.kind, d.user, d.measure, _w(d.allowed), _w(d.erased), d.note] for d in res.devices], (5, 6))
    ws2 = wb.create_sheet("重要情報の移送")
    _sheet(ws2, head + "重要情報の移送の記録", "情報管理責任者の許可を得ない重要情報の移送、セキュリティ機能のない記録媒体を使った移送はしない",
           draft, [("No.", 5), ("日付", 15), ("情報の内容", 26), ("移送の方法", 18), ("セキュリティ対策", 26), ("移送先", 16),
                   ("許可した人", 14), ("備考", 18)])
    _rows(ws2, [[_w(m.day), m.what, m.how, m.measure, m.to, m.allowed_by, m.note] for m in res.moves], (5, 7))
    ws3 = wb.create_sheet("社員等への周知")
    _sheet(ws3, head + "社員等への周知・再委託先への確認と指導", "社員等に流出防止対策を周知徹底し、退職後も徹底させる。"
           "再委託する場合は、再委託先に本規定に準じた流出防止対策の確認・指導を行う", draft,
           [("No.", 5), ("氏名・協力者", 22), ("役割", 20), ("周知日・指導日", 16), ("備考", 36)])
    _rows(ws3, [[s.name, s.role, _w(s.told), s.note] for s in res.staff], (4,))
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


def load_all(project: Path) -> tuple[list[Device], list[Move], list[Staff]] | None:
    d = Path(project) / "drafts"
    if not (d / DEVICE_NAME).exists():
        return None
    return (load_devices(d / DEVICE_NAME), load_moves(d / MOVE_NAME) if (d / MOVE_NAME).exists() else [],
            load_staff(d / STAFF_NAME) if (d / STAFF_NAME).exists() else [])


def open_count(project: Path, led, today: date | None = None) -> int | None:
    """確認事項の件数。記録がなければ None（進み具合・完了検査準備表で使う）。"""
    try:
        got = load_all(project)
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
    if got is None:
        return None
    return len(check(Path(project), led, *got, today or date.today()))


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    d = project / "drafts"
    created = []
    for name, cols in ((DEVICE_NAME, DEVICE_COLUMNS), (MOVE_NAME, MOVE_COLUMNS)):
        if not (d / name).exists():
            _write(d / name, cols, [])
            created.append(name)
    spath = d / STAFF_NAME
    staff = load_staff(spath) if spath.exists() else []
    have = {s.name for s in staff}
    add = [(n, r) for n, r in people(project, led) if n not in have]
    if add or not spath.exists():   # 体制・再委託先に増えた人を足す。書いた周知日は書き換えない
        if not spath.exists():
            created.append(STAFF_NAME)
        _write(spath, STAFF_COLUMNS, [s.row() for s in staff] + [[n, r, "", ""] for n, r in add])
        staff = load_staff(spath)
    devices, moves = load_devices(d / DEVICE_NAME), load_moves(d / MOVE_NAME)
    res = Result(Path(), manager_of(led), devices, moves, staff, created,
                 check(project, led, devices, moves, staff, today), today)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def _is_chapter(name: str) -> bool:
    from .meeting_items import is_report_chapter
    return is_report_chapter(name)
