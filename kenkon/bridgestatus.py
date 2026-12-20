"""橋ごとの点検の進み具合（python -m kenkon bridgestatus、画面の「橋ごとの点検の進み具合」）。

複数の橋を点検する業務で、橋ごとに次を一覧にする（ファイルの中身と日付を見る目安。判断は技術者）。
- 点検予定日（bridge/橋梁一覧.csv の「点検予定日」。任意）と定期点検実施年月日（状態把握を行った末日）
- 状態の記録（様式2）の件数、記録の写真のうち photos/ にないもの
- 健全性の診断の区分（案）と、技術者の確定（「診断（技術者記入）」の区分と確定者）
- 点検調書・国交省の点検記録様式を作ったか（点検データより新しいか）
- 前回点検から5年を超えるか（道路橋定期点検要領 令和6年3月 1.：5年に1回の頻度を基本とする）

点検予定日を過ぎて実施年月日のない橋、前回点検から5年を超える橋を知らせる。区分は技術者が決める。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import bridge
from .forms import wareki

OUT_NAME = "橋ごとの点検の進み具合.xlsx"
PLAN_COLUMN = "点検予定日"
INTERVAL_YEARS = 5
GUIDELINE = "道路橋定期点検要領（令和6年3月 国土交通省道路局）"

# 状態（進みの順）
NO_DATA, ERROR, NOT_YET, SITE, DRAFT, CONFIRMED = ("点検データなし", "点検データの誤り", "未着手", "現地点検済み（記録の整理中）",
                                                   "区分（案）あり・未確定", "区分確定")
ORDER = (NO_DATA, ERROR, NOT_YET, SITE, DRAFT, CONFIRMED)


@dataclass
class BridgeRow:
    name: str
    file: str = ""
    planned: date | None = None
    inspected: date | None = None
    previous: date | None = None
    records: int = 0
    photos: int = 0
    missing_photos: list[str] = field(default_factory=list)
    draft: str = ""
    confirmed: str = ""
    confirmed_by: str = ""
    sheets: str = ""          # 点検調書・国交省様式：作成済み／作り直す／未作成
    state: str = NOT_YET
    notes: list[str] = field(default_factory=list)

    @property
    def done_on_site(self) -> bool:
        return self.inspected is not None


@dataclass
class Result:
    path: Path | None
    rows: list[BridgeRow]
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    def count(self, state: str) -> int:
        return sum(1 for r in self.rows if r.state == state)

    @property
    def late(self) -> list[BridgeRow]:
        return [r for r in self.rows if r.planned and r.planned < self.today and not r.done_on_site]

    @property
    def upcoming(self) -> list[BridgeRow]:
        return sorted((r for r in self.rows if r.planned and not r.done_on_site), key=lambda r: r.planned)


def _day(value) -> date | None:
    if isinstance(value, date):
        return value
    t = str(value or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def add_years(d: date, years: int) -> date:
    try:
        return d.replace(year=d.year + years)
    except ValueError:  # 2月29日
        return d.replace(year=d.year + years, day=28)


def _newer(out: Path, src: Path) -> bool:
    return out.is_file() and out.stat().st_mtime >= src.stat().st_mtime


def _photo_names(insp) -> list[str]:
    names = [p for c in insp.components for r in c.records for p in r.photos]
    if insp.bridge.get("全景写真"):
        names.append(str(insp.bridge["全景写真"]))
    return list(dict.fromkeys(n for n in names if n))


def build(project: Path, today: date | None = None) -> Result:
    project = Path(project)
    today = today or date.today()
    listing = project / "bridge" / bridge.LIST_NAME
    listed = bridge.read_list(listing) if listing.is_file() else []
    plan = {r.get("橋梁名", ""): r for r in listed if r.get("橋梁名")}
    notes: list[str] = []
    rows: list[BridgeRow] = []
    seen: set[str] = set()
    photos_dir = project / "photos"
    present = {f.name for f in photos_dir.iterdir()} if photos_dir.is_dir() else set()
    for f in bridge.data_files(project):
        name = bridge._bridge_name_of(f) or f.stem
        if name == bridge.PLACEHOLDER and (len(bridge.data_files(project)) > 1 or plan):
            continue  # 記入前のひな形
        row = BridgeRow(name, f.name)
        seen.add(name)
        src = plan.get(name, {})
        row.planned = _day(src.get(PLAN_COLUMN))
        try:
            insp = bridge.load(f)
        except Exception as e:  # 点検データの誤りは「点検調書」の作成で直す
            row.state = ERROR
            row.notes.append(f"点検データを読めません（{e}）")
            row.previous = _day(src.get("前回点検年月日"))
            rows.append(row)
            continue
        row.inspected = _day(insp.bridge.get("定期点検実施年月日"))
        row.previous = _day(insp.previous.get("実施年月日")) or _day(src.get("前回点検年月日"))
        # ひな形の空の記録（部材番号・変状の種類・写真・備考がない）は数えない
        row.records = sum(1 for c in insp.components for r in c.records if r.member_no or r.deformation or r.photos or r.note)
        names = _photo_names(insp)
        row.photos = len(names)
        row.missing_photos = [n for n in names if n not in present]
        row.draft = insp.soundness_draft or ""
        fin = bridge.normalize_soundness(insp.final.get("健全性の診断の区分")) if insp.final.get("確定者") else None
        row.confirmed, row.confirmed_by = fin or "", str(insp.final.get("確定者") or "") if fin else ""
        out = project / "output"
        made = [out / f"点検調書_{name}.xlsx", out / f"点検記録様式_{name}.xlsx"]
        if all(_newer(m, f) for m in made):
            row.sheets = "作成済み"
        elif any(m.is_file() for m in made):
            row.sheets = "作り直す（点検データが新しい）"
        else:
            row.sheets = "未作成"
        if fin:
            row.state = CONFIRMED
        elif row.draft:
            row.state = DRAFT
        elif row.inspected or row.records:
            row.state = SITE
        else:
            row.state = NOT_YET
        if row.records and not row.inspected:
            row.notes.append("状態の記録がありますが、定期点検実施年月日（状態把握を行った末日）が空欄です")
        if row.inspected and row.inspected > today:
            row.notes.append("定期点検実施年月日が今日より後です")
        if row.missing_photos:
            row.notes.append(f"記録の写真が photos/ にありません：{'、'.join(row.missing_photos[:3])}"
                             + (f" ほか{len(row.missing_photos) - 3}枚" if len(row.missing_photos) > 3 else ""))
        if row.state == CONFIRMED and row.sheets != "作成済み":
            row.notes.append("区分が確定しています。点検調書・国交省様式を作り直す")
        rows.append(row)
    for name, src in plan.items():
        if name not in seen:
            rows.append(BridgeRow(name, planned=_day(src.get(PLAN_COLUMN)), previous=_day(src.get("前回点検年月日")), state=NO_DATA,
                                  notes=["点検データがありません（「点検調書と国交省の点検記録様式1〜3を作る」を押すと、橋梁一覧から作る）"]))
    for i, src in enumerate(listed, 1):
        if src.get(PLAN_COLUMN) and _day(src.get(PLAN_COLUMN)) is None:
            notes.append(f"{bridge.LIST_NAME} {i}行目（{src.get('橋梁名', '')}）: 点検予定日は YYYY-MM-DD で書いてください（{src.get(PLAN_COLUMN)}）")
    for r in rows:
        if r.planned and r.planned < today and not r.done_on_site:
            r.notes.insert(0, f"点検予定日（{r.planned.isoformat()}）を過ぎていますが、定期点検実施年月日がありません")
        if r.previous:
            limit = add_years(r.previous, INTERVAL_YEARS)
            when = r.inspected or r.planned
            if (when and when > limit) or (not r.inspected and today > limit):
                what = f"今回の{'実施' if r.inspected else '予定'}（{when.isoformat()}）" if when else "今日"
                r.notes.append(f"前回点検（{r.previous.isoformat()}）から{INTERVAL_YEARS}年を超えます（{what}。{GUIDELINE} 1.：5年に1回を基本）")
    order = {name: i for i, name in enumerate(plan)}
    rows.sort(key=lambda r: (order.get(r.name, len(order)), r.file))
    for r in rows:
        notes += [f"{r.name}: {t}" for t in r.notes]
    return Result(None, rows, notes, today)


_HEAD = PatternFill("solid", fgColor="14305A")
_FILL = {NO_DATA: "FDE2E2", ERROR: "FDE2E2", NOT_YET: "F2F2F2", SITE: "FFF4E0", DRAFT: "FFF4E0", CONFIRMED: "E2F0D9"}
_LATE = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "橋ごとの進み具合"
    ws["A1"] = f"{led.get('業務名') or ''}　橋ごとの点検の進み具合"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    counts = "、".join(f"{s} {res.count(s)}橋" for s in ORDER if res.count(s))
    ws["A2"] = (("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{wareki(res.today)}現在　全{len(res.rows)}橋（{counts}）。"
                f"点検予定日を過ぎて実施年月日のない橋 {len(res.late)}橋。区分（確定）は「診断（技術者記入）」の区分と確定者があるものだけ。"
                f"点検の頻度は5年に1回を基本とする（{GUIDELINE} 1.）")
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:N2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    heads = [("No.", 5), ("橋梁名", 26), ("点検予定日", 15), ("定期点検実施年月日", 15), ("前回点検年月日", 15),
             ("状態の記録", 10), ("写真", 10), ("区分（案）", 10), ("区分（確定）", 10), ("確定者", 12),
             ("点検調書・国交省様式", 16), ("状態", 18), ("確認事項", 44), ("点検データ", 18)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[4].height = 30
    w = lambda d: wareki(d) if d else ""  # noqa: E731
    for n, r in enumerate(res.rows, 1):
        photo = f"{r.photos}枚" + (f"（なし {len(r.missing_photos)}）" if r.missing_photos else "") if r.photos else ""
        vals = [n, r.name, w(r.planned), w(r.inspected), w(r.previous), r.records or "", photo, r.draft, r.confirmed,
                r.confirmed_by, r.sheets, r.state, "\n".join(r.notes), r.file]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=4 + n, column=12).fill = PatternFill("solid", fgColor=_FILL[r.state])
        if r.planned and r.planned < res.today and not r.done_on_site:
            ws.cell(row=4 + n, column=3).fill = _LATE
    r0 = 6 + len(res.rows)
    ws.cell(row=r0, column=2, value="状態ごとの橋数").font = Font(name="游ゴシック", size=10, bold=True)
    for k, s in enumerate(ORDER, 1):
        ws.cell(row=r0 + k, column=2, value=s).font = _F
        cell = ws.cell(row=r0 + k, column=3, value=res.count(s))
        cell.number_format, cell.font = '0"橋"', _F
        for c in (2, 3):
            ws.cell(row=r0 + k, column=c).border = _BOX
    ws.freeze_panes = "C5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for i, t in enumerate(res.notes, 2):
            ns.cell(row=i, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    res = build(project, today)
    if not res.rows:
        raise FileNotFoundError("bridge/ に点検データ（*.yaml）も橋梁一覧（橋梁一覧.csv）もありません")
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
