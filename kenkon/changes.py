"""業務内容の変更対比表（python -m kenkon changes、画面の「業務内容の変更対比表を作る」）。

栃木県 業務委託共通仕様書 第1121条（設計図書の変更・訂正の指示は打合せ簿による）、第1122条（契約変更）。
変更契約の協議に使う、当初と変更の業務内容（数量）の対比表の下書きを作る。

- 元データは drafts/業務内容の変更.csv。なければ業務台帳の業務内容から作る（当初数量は台帳からそのまま写す）。
  台帳に増えた項目は末尾に足し、書いた行は書き換えない。
- 変更数量・変更理由・根拠（打合せ簿）は技術者が書く。変更数量が空欄の項目は「変更なし」。
- 増減はプログラムで計算する（小数は10進数で計算し、丸めない）。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

LIST_NAME = "業務内容の変更.csv"     # drafts/ に置く
OUT_NAME = "業務内容変更対比表.xlsx"
COLUMNS = ("項目", "単位", "当初数量", "変更数量", "変更理由", "根拠（打合せ簿）", "備考")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1121条・第1122条"
KINDS = ("増", "減", "追加", "削除", "変更なし")


class ChangesError(ValueError):
    pass


@dataclass
class Item:
    name: str
    unit: str = ""
    before: str = ""
    after: str = ""
    reason: str = ""
    basis: str = ""
    note: str = ""

    def values(self) -> list[str]:
        return [self.name, self.unit, self.before, self.after, self.reason, self.basis, self.note]


@dataclass
class Line:
    item: Item
    before: Decimal | None
    after: Decimal | None     # 変更後の数量（変更なしは当初と同じ）
    diff: Decimal | None
    kind: str


@dataclass
class Result:
    path: Path
    lines: list[Line]
    added: int
    notes: list[str] = field(default_factory=list)

    @property
    def changed(self) -> list[Line]:
        return [x for x in self.lines if x.kind != "変更なし"]


def num(text) -> Decimal | None:
    if text is None:
        return None
    t = str(text).replace(",", "").replace("，", "").strip()
    if not t:
        return None
    try:
        v = Decimal(t)
    except InvalidOperation:
        return None
    return v if v.is_finite() else None


def text_of(v) -> str:
    """台帳の数値を、そのままの表記で文字にする（0.8 → "0.8"、2 → "2"）。"""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v)


def fmt(v: Decimal | None) -> str | None:
    if v is None:
        return None
    s = format(v.normalize(), "f")
    return s


def read_list(path: Path) -> list[Item]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("項目"):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in items:
            w.writerow(x.values())


def ledger_items(led) -> list[Item]:
    out = []
    for row in led.get("業務内容") or []:
        if isinstance(row, dict) and str(row.get("項目") or "").strip():
            out.append(Item(str(row["項目"]).strip(), str(row.get("単位") or "").strip(), text_of(row.get("数量"))))
    return out


def classify(item: Item) -> tuple[Line, list[str]]:
    notes = []
    where = item.name
    before = num(item.before) if item.before else Decimal(0)
    if item.before and before is None:
        notes.append(f"{where}：当初数量「{item.before}」が数ではありません")
    after = num(item.after) if item.after else None
    if item.after and after is None:
        notes.append(f"{where}：変更数量「{item.after}」が数ではありません")
    if after is not None and after < 0 or before is not None and before < 0:
        notes.append(f"{where}：数量がマイナスです")
    if before is None or (item.after and after is None):
        return Line(item, before, after, None, "変更なし"), notes
    if after is None or after == before:
        kind = "変更なし"
        after = before
    elif before == 0:
        kind = "追加"
    elif after == 0:
        kind = "削除"
    else:
        kind = "増" if after > before else "減"
    diff = after - before
    if kind != "変更なし":
        if not item.reason:
            notes.append(f"{where}：変更理由が空欄です")
        if not item.basis:
            notes.append(f"{where}：根拠（変更を指示・協議した打合せ簿）が空欄です（第1121条第2項：変更の指示は打合せ簿による）")
    elif item.reason and item.after and after == before:
        notes.append(f"{where}：変更理由があるのに数量が当初と同じです")
    return Line(item, before, after, diff, kind), notes


def check_ledger(items: list[Item], led) -> list[str]:
    """業務台帳との突き合わせ。台帳の数量が当初・変更のどちらとも合わなければ知らせる。"""
    notes = []
    led_items = {x.name: x for x in ledger_items(led)}
    for x in items:
        lx = led_items.get(x.name)
        if lx is None:
            if num(x.before):
                notes.append(f"{x.name}：業務台帳の業務内容にない項目に当初数量があります（項目名を台帳と合わせてください）")
            continue
        if lx.unit and x.unit and lx.unit != x.unit:
            notes.append(f"{x.name}：単位「{x.unit}」が業務台帳（{lx.unit}）と違います")
        led_q = num(lx.before)
        if led_q is not None and led_q not in {num(x.before), num(x.after)}:
            notes.append(f"{x.name}：業務台帳の数量 {lx.before} が当初数量（{x.before}）とも変更数量（{x.after or '空欄'}）とも違います")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_SUB = PatternFill("solid", fgColor="EAF1F9")
_CHG = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def _cell_num(ws, r, c, v: Decimal | None, signed: bool = False):
    cell = ws.cell(row=r, column=c)
    if v is None:
        return cell
    cell.value = int(v) if v == v.to_integral_value() else float(v)
    places = max(0, -v.normalize().as_tuple().exponent)
    base = "0" + ("." + "0" * places if places else "")
    cell.number_format = f'+{base};-{base};0' if signed else base
    return cell


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "変更対比表"
    ws["A1"] = f"{led.get('業務名') or ''}　業務内容変更対比表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】変更の内容は発注者との協議で決まる。" if draft else "") + \
        f"業務番号 {led.get('業務番号') or ''}　変更 {len(res.changed)}項目（{BASIS}）"
    ws["A2"].font = _RED if draft else _F
    heads = [("No.", 5), ("項目", 26), ("単位", 7), ("当初数量", 10), ("変更数量", 10), ("増減", 10), ("区分", 9),
             ("変更理由", 36), ("根拠（打合せ簿）", 24), ("備考", 18)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    for n, x in enumerate(res.lines, 1):
        r = 4 + n
        changed = x.kind != "変更なし"
        reason = x.item.reason or ("[要確認：変更理由]" if changed else "")
        basis = x.item.basis or ("[要確認：根拠の打合せ簿]" if changed else "")
        for c, v in ((1, n), (2, x.item.name), (3, x.item.unit), (7, x.kind), (8, reason), (9, basis), (10, x.item.note)):
            ws.cell(row=r, column=c, value=v)
        _cell_num(ws, r, 4, x.before)
        _cell_num(ws, r, 5, x.after)
        _cell_num(ws, r, 6, x.diff if changed else None, signed=True)
        for c in range(1, 11):
            cell = ws.cell(row=r, column=c)
            cell.font, cell.border = _F, _BOX
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if changed and c in (5, 6, 7):
                cell.fill = _CHG
        for c, v in ((8, x.item.reason), (9, x.item.basis)):
            if changed and not v:
                ws.cell(row=r, column=c).font = _RED
    r = 6 + len(res.lines)
    ws.cell(row=r, column=2, value="区分ごとの項目数").font = _B
    for k, kind in enumerate(KINDS, 1):
        ws.cell(row=r + k, column=2, value=kind).border = _BOX
        cell = ws.cell(row=r + k, column=3, value=sum(1 for x in res.lines if x.kind == kind))
        cell.border, cell.number_format = _BOX, '0"項目"'
    ws.cell(row=r + 7, column=2, value="増減は変更数量−当初数量。単位の違う項目は足し合わせない。業務委託料の変更は発注者が積算する。").font = Font(name="游ゴシック", size=9)
    ws.freeze_panes = "A5"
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
        ns.column_dimensions["A"].width = 110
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
    items = read_list(path) if path.exists() else []
    seeds = ledger_items(led)
    if not items and not seeds:
        raise ChangesError("業務台帳に業務内容がありません（先に業務台帳の業務内容を入れてください）")
    have = {x.name for x in items}
    added = [x for x in seeds if x.name not in have]
    items += added
    if added or not path.exists():
        write_list(path, items)
    notes, lines, seen = [], [], set()
    for x in items:
        if x.name in seen:
            notes.append(f"{x.name}：同じ項目が2行あります")
        seen.add(x.name)
        line, n = classify(x)
        lines.append(line)
        notes += n
    notes += check_ledger(items, led)
    res = Result(Path(), lines, len(added), notes)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
