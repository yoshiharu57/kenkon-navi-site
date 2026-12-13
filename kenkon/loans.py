"""貸与資料の管理簿（python -m kenkon loans、画面の「貸与資料の管理簿を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）
- 第1113条（資料の貸与及び返却。原本 p.3-1-10）：貸与資料は業務着手時の貸与が原則で、これによらない場合は業務着手時に
  貸与時期を受発注者間で協議する（第1項）。必要がなくなったら直ちに監督職員に返却する（第2項）。丁寧に扱い損傷しない。
  損傷した場合は受注者の責任と費用負担で修復する（第3項）。守秘義務が求められる資料は複写しない（第4項）。
- 第1130条：貸与情報は業務組織計画に記載された者以外には秘密とし、業務完了時に貸与資料を返却・消去・破棄する。
受領から返却・消去までを1件ずつ記録する。

- 管理簿の元データは drafts/貸与資料管理簿.csv（画面の「編集」で直す）。なければ業務台帳の「貸与資料」から作り、
  台帳に増えた資料は末尾に足す。書いた記録は書き換えない。
- 日付は台帳と同じ西暦（YYYY-MM-DD）で書き、Excel の管理簿では和暦で表示する。
- 返却・消去を済ませたかは技術者が記録する。プログラムは記録の抜けを知らせるだけ。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "貸与資料管理簿.csv"     # drafts/ に置く
OUT_NAME = "貸与資料管理簿.xlsx"
COLUMNS = ("資料名", "受領日", "形態", "保管場所", "返却等の日", "返却等の方法", "確認者", "守秘義務", "複写", "損傷・修復", "備考")
NEW_COLUMNS = ("守秘義務", "複写", "損傷・修復")   # 第1113条で足した列（前の版の管理簿には run が足す）
YES = ("○", "◯", "要", "あり", "有")
NONE = ("", "なし", "無", "-", "－", "ー")
LATE_DAYS = 7   # 着手からこの日数（暦日）を過ぎて受領した資料を「着手時の貸与」でないものとして知らせる（目安）
FORMS = ("紙", "電子", "紙・電子")
METHODS = ("返却", "消去", "破棄")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1113条・第1130条"


class LoansError(ValueError):
    pass


@dataclass
class Loan:
    name: str
    received: str = ""
    form: str = ""
    place: str = ""
    returned: str = ""
    method: str = ""
    checker: str = ""
    secret: str = ""
    copied: str = ""
    damage: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.received, self.form, self.place, self.returned, self.method, self.checker,
                self.secret, self.copied, self.damage, self.note]

    @property
    def done(self) -> bool:
        return bool(self.returned)


@dataclass
class Result:
    path: Path
    loans: list[Loan]
    added: int
    notes: list[str] = field(default_factory=list)

    @property
    def open_loans(self) -> list[Loan]:
        return [x for x in self.loans if not x.done]


def _day(text: str) -> date | None:
    try:
        return date.fromisoformat(text.strip())
    except ValueError:
        return None


def read_list(path: Path) -> list[Loan]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("資料名"):
            out.append(Loan(*(r.get(c, "") for c in COLUMNS)))
    return out


def _header(path: Path) -> list[str]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    return [h.strip() for h in next(csv.reader(text.splitlines()), [])]


def write_list(path: Path, loans: list[Loan]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in loans:
            w.writerow(x.row())


def ledger_names(led) -> list[str]:
    return [str(x).strip() for x in led.get("貸与資料") or [] if str(x).strip()]


def check(loans: list[Loan], names: list[str], end: date | None, today: date | None = None,
          start: date | None = None) -> list[str]:
    notes = []
    for x in loans:
        where = f"{x.name}"
        got, back = _day(x.received) if x.received else None, _day(x.returned) if x.returned else None
        if not x.received:
            notes.append(f"{where}: 受領日が空欄です")
        elif got is None:
            notes.append(f"{where}: 受領日は YYYY-MM-DD で書いてください（{x.received}）")
        if x.form and x.form not in FORMS:
            notes.append(f"{where}: 形態「{x.form}」は {'／'.join(FORMS)} のいずれかにしてください")
        if x.returned and back is None:
            notes.append(f"{where}: 返却等の日は YYYY-MM-DD で書いてください（{x.returned}）")
        if got and back and back < got:
            notes.append(f"{where}: 返却等の日が受領日より前です")
        if x.returned and x.method not in METHODS:
            notes.append(f"{where}: 返却等の方法を {'／'.join(METHODS)} のいずれかで書いてください")
        if x.returned and not x.checker:
            notes.append(f"{where}: 返却・消去を確かめた人（確認者）が空欄です")
        if not x.returned and x.method:
            notes.append(f"{where}: 返却等の方法があるのに返却等の日が空欄です")
        if x.form in ("電子", "紙・電子") and x.returned and x.method == "返却":
            notes.append(f"{where}: 電子データは返却のほか、受注者側の複製の消去も記録してください（備考など）")
        if got and start and (got - start).days > LATE_DAYS and "協議" not in x.note:
            notes.append(f"{where}: 業務着手（{wareki(start)}）から{LATE_DAYS}日を過ぎて受領しています。貸与資料は着手時の貸与が原則で、"
                         "これによらない場合は着手時に貸与時期を受発注者間で協議する（第1113条第1項）。協議したら備考に「協議」と書く")
        if x.secret in YES and x.copied not in NONE:
            notes.append(f"{where}: 守秘義務が求められる資料は複写してはならない（第1113条第4項）。複写「{x.copied}」を確かめてください")
        elif x.secret and x.secret not in YES and x.secret not in NONE:
            notes.append(f"{where}: 守秘義務は「○」（求められる）か空欄で書いてください（{x.secret}）")
        if x.damage not in NONE and "修復" not in x.damage:
            notes.append(f"{where}: 貸与資料を損傷した場合は、受注者の責任と費用負担で修復する（第1113条第3項）。"
                         "修復の内容と監督職員への報告を「損傷・修復」に書いてください")
    gone = [x.name for x in loans if x.name not in names]
    if gone:
        notes.append("業務台帳の貸与資料にない資料：" + "、".join(gone) + "（台帳か管理簿の資料名を確かめてください）")
    left = [x for x in loans if not x.done]
    if left and end and (today or date.today()) > end:
        notes.append(f"履行期限（{end.isoformat()}）を過ぎて、返却・消去の記録がない資料が {len(left)}件 あります")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_NG = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text) if text else None
    return wareki(d) if d else text


def write_excel(loans: list[Loan], notes: list[str], led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "貸与資料管理簿"
    ws["A1"] = f"{led.get('業務名') or ''}　貸与資料管理簿"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    left = sum(1 for x in loans if not x.done)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　全{len(loans)}件（返却・消去の記録なし {left}件）。" \
        "必要がなくなったら直ちに返却し、業務完了時には返却・消去・破棄する。丁寧に扱い、守秘義務が求められる資料は複写しない" \
        f"（{BASIS}）"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    heads = [("No.", 5), ("資料名", 36), ("受領日", 16), ("形態", 8), ("保管場所", 20), ("返却等の日", 16),
             ("方法", 7), ("確認者", 12), ("守秘義務", 8), ("複写", 10), ("損傷・修復", 20), ("備考", 26)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, x in enumerate(loans, 1):
        vals = [n, x.name, _w(x.received), x.form, x.place, _w(x.returned), x.method, x.checker,
                x.secret, x.copied, x.damage, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if not x.done:
            ws.cell(row=4 + n, column=6).fill = _OPEN
        if x.secret in YES and x.copied not in NONE:
            ws.cell(row=4 + n, column=10).fill = _NG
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


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    path = project / "drafts" / LIST_NAME
    loans = read_list(path) if path.exists() else []
    names = ledger_names(led)
    if not loans and not names:
        raise LoansError("業務台帳に貸与資料がありません（貸与資料がない業務では管理簿は不要です）")
    have = {x.name for x in loans}
    added = [Loan(n) for n in names if n not in have]
    loans += added
    old = path.exists() and not all(c in _header(path) for c in NEW_COLUMNS)
    if added or not path.exists() or old:
        write_list(path, loans)
    notes = check(loans, names, led.period[1], today, led.period[0])
    if old:
        notes.insert(0, "管理簿に「" + "」「".join(NEW_COLUMNS) + "」の列を足しました（第1113条。書いた記録はそのまま）")
    out = write_excel(loans, notes, led, project / "output" / OUT_NAME, draft)
    return Result(out, loans, len(added), notes)


def open_count(project: Path) -> int | None:
    """返却・消去の記録がない資料の件数。管理簿がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return sum(1 for x in read_list(path) if not x.done)
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
