"""使用する技術基準の一覧と承諾の記録（python -m kenkon basis、画面の「使用する技術基準の一覧を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）設計業務等 共通編 第1201条：業務は最新の技術基準及び参考図書並びに
特記仕様書に基づいて行い、使用にあたっては事前に監督職員の承諾を得なければならない（原本 p.3-1-24）。

- 元データは drafts/使用する技術基準.csv（画面の「編集」で直す）。なければ業務台帳の「適用基準」から作り、
  台帳に増えた基準は末尾に足す。書いた記録は書き換えない。
- 承諾を得たか（承諾日・記録した打合せ記録簿など）は技術者が書く。プログラムは版の書き漏れ、承諾の記録の抜け、
  業務計画書の下書きに名前があるかを知らせるだけ。どの基準を使うか、最新かどうかの判断は技術者が行う。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "使用する技術基準.csv"     # drafts/ に置く
OUT_NAME = "使用する技術基準一覧.xlsx"
COLUMNS = ("基準名・版", "発行者", "使う作業", "承諾の申請日", "承諾日", "承諾の記録", "備考")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1201条"
APPROVED, ASKED, NOT_YET = "承諾済み", "承諾待ち", "未申請"
# 版：年号つきの年（令和2年度・平成29年11月・R6.3）、西暦、「第11版」のような版数。「架空版」の「版」だけでは版と見ない
VERSION = re.compile(r"(令和|平成|昭和)\s*(\d+|元)|(?<![A-Za-z])[RH]\s*\d+|\d{4}|\d+\s*版")


class BasisError(ValueError):
    pass


@dataclass
class Standard:
    name: str
    issuer: str = ""
    use: str = ""
    asked: str = ""
    approved: str = ""
    record: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.issuer, self.use, self.asked, self.approved, self.record, self.note]

    @property
    def state(self) -> str:
        if self.approved:
            return APPROVED
        return ASKED if self.asked else NOT_YET


@dataclass
class Result:
    path: Path
    items: list[Standard]
    added: int
    notes: list[str] = field(default_factory=list)
    plan: Path | None = None

    @property
    def open_items(self) -> list[Standard]:
        return [x for x in self.items if x.state != APPROVED]


def _day(text: str) -> date | None:
    t = text.strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_list(path: Path) -> list[Standard]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get(COLUMNS[0]):
            out.append(Standard(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Standard]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in items:
            w.writerow(x.row())


def ledger_names(led) -> list[str]:
    return [str(x).strip() for x in led.get("適用基準") or [] if str(x).strip()]


def core_name(name: str) -> str:
    """業務計画書で探す名前：括弧・版・発行者を除いた先頭の部分（空白は除く）。"""
    head = re.split(r"[（(［\[]", name, maxsplit=1)[0]
    head = re.split(r"\s|　|(?:令和|平成|昭和)\s*\d|(?:令和|平成)元年", head, maxsplit=1)[0]
    return re.sub(r"\s", "", head)


def in_plan(name: str, plan_text: str) -> bool:
    key = core_name(name)
    return bool(key) and key in re.sub(r"\s", "", plan_text)


def check(items: list[Standard], names: list[str], plan_text: str | None) -> list[str]:
    notes = []
    for x in items:
        where = x.name
        if not VERSION.search(x.name):
            notes.append(f"{where}: 版（発行年月・年度）が書かれていません。最新の版を確かめて書いてください")
        if "要確認" in x.name:
            notes.append(f"{where}: [要確認] が残っています")
        asked, got = (_day(x.asked) if x.asked else None), (_day(x.approved) if x.approved else None)
        if x.asked and asked is None:
            notes.append(f"{where}: 承諾の申請日は YYYY-MM-DD で書いてください（{x.asked}）")
        if x.approved and got is None:
            notes.append(f"{where}: 承諾日は YYYY-MM-DD で書いてください（{x.approved}）")
        if asked and got and got < asked:
            notes.append(f"{where}: 承諾日が申請日より前です")
        if x.approved and not x.record:
            notes.append(f"{where}: 承諾の記録（打合せ記録簿の回・協議書など）が空欄です")
    gone = [x.name for x in items if x.name not in names]
    if gone:
        notes.append("業務台帳の適用基準にない基準：" + "、".join(gone) + "（台帳に足すか、一覧の基準名を台帳と同じにしてください）")
    if plan_text is not None:
        miss = [x.name for x in items if not in_plan(x.name, plan_text)]
        if miss:
            notes.append("業務計画書の下書きに名前が見当たらない基準（「使用する主な図書及び基準」に書く）：" + "、".join(miss))
    left = [x for x in items if x.state != APPROVED]
    if left:
        notes.append(f"監督職員の承諾の記録がない基準が {len(left)}件 あります。使用の前に承諾を得てください（{BASIS}）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text) if text else None
    return wareki(d) if d else text


def write_excel(items: list[Standard], notes: list[str], led, out: Path, draft: bool = True,
                plan_text: str | None = None) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "使用する技術基準"
    ws["A1"] = f"{led.get('業務名') or ''}　使用する技術基準等の一覧"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    left = sum(1 for x in items if x.state != APPROVED)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　全{len(items)}件（承諾の記録なし {left}件）。" \
        f"使用にあたっては事前に監督職員の承諾を得る（{BASIS}）"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    heads = [("No.", 5), ("基準名・版", 46), ("発行者", 16), ("使う作業", 18), ("申請日", 15), ("承諾日", 15),
             ("状態", 9), ("承諾の記録", 20), ("計画書", 7), ("備考", 24)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, x in enumerate(items, 1):
        mark = "" if plan_text is None else ("あり" if in_plan(x.name, plan_text) else "なし")
        vals = [n, x.name, x.issuer, x.use, _w(x.asked), _w(x.approved), x.state, x.record, mark, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if x.state != APPROVED:
            ws.cell(row=4 + n, column=7).fill = _OPEN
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
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger, plancheck
    project = Path(project_dir)
    led = ledger.load(project)
    path = project / "drafts" / LIST_NAME
    items = read_list(path) if path.exists() else []
    names = ledger_names(led)
    if not items and not names:
        raise BasisError("業務台帳に適用基準がありません（業務台帳の「適用基準」に、特記仕様書にある基準を版とあわせて書いてください）")
    have = {x.name for x in items}
    added = [Standard(n) for n in names if n not in have]
    items += added
    if added or not path.exists():
        write_list(path, items)
    plan = plancheck.find_plan(project)
    plan_text = plan.read_text(encoding="utf-8", errors="replace") if plan else None
    if plan_text and TOKEN in plan_text:   # 〔使用する技術基準〕 は Word にするとき一覧の表になる
        plan_text = plan_text.replace(TOKEN, "\n".join(x.name for x in items))
    notes = check(items, names, plan_text)
    out = write_excel(items, notes, led, project / "output" / OUT_NAME, draft, plan_text)
    return Result(out, items, len(added), notes, plan)


def open_count(project: Path) -> int | None:
    """承諾の記録がない基準の件数。一覧がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return sum(1 for x in read_list(path) if x.state != APPROVED)
    except (OSError, UnicodeDecodeError, csv.Error, ValueError):
        return None


# ---- 業務計画書・報告書の 〔使用する技術基準〕 ----

TOKEN = "〔使用する技術基準〕"


def markdown(project: Path, led=None) -> str:
    """使用する技術基準の表（基準名・版・発行者・使う作業）。一覧がなければ業務台帳の適用基準から。承諾は一覧で管理する。"""
    from . import ledger
    project = Path(project)
    path = project / "drafts" / LIST_NAME
    items = read_list(path) if path.is_file() else []
    src = f"drafts/{LIST_NAME}"
    if not items:
        led = led if led is not None else ledger.load(project)
        items = [Standard(n) for n in ledger_names(led)]
        src = "業務台帳の適用基準"
    if not items:
        return "[要確認：使用する技術基準（業務台帳の適用基準・特記仕様書）]"
    lines = ["| No. | 基準名・版 | 発行者 | 使う作業 |", "|---|---|---|---|"]
    for n, x in enumerate(items, 1):
        cells = (n, x.name, x.issuer, x.use)
        lines.append("| " + " | ".join(str(c).replace("|", "／").replace("\n", " ") for c in cells) + " |")
    lines += ["", f"（使用にあたっては事前に監督職員の承諾を得る（{BASIS}））", "", f"（{src}から。承諾は「使用する技術基準の一覧を作る」で記録する）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if TOKEN not in text:
        return text
    return text.replace(TOKEN, markdown(Path(project), led).rstrip("\n"))
