"""再委託の管理表（python -m kenkon subcontract、画面の「再委託の管理表を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1128条 再委託
- 1 主たる部分（総合的企画、業務遂行管理、手法の決定及び技術的判断等。解析業務の手法の決定・技術的判断）は再委託できない
- 2 軽微な部分（コピー、ワープロ、印刷、製本、速記録の作成、翻訳、トレース、模型製作、計算処理（単純な電算処理に限る）、
    データ入力、アンケート票の配布、資料の収集・単純な集計、電子納品の作成補助、その他特記仕様書に定める事項）
- 3 それ以外の再委託は、発注者の承諾を得なければならない
- 4 随意契約の業務では、承諾は原則として業務委託料の3分の1以内
- 5 書面で協力者との契約関係を明確にする。入札参加資格の認定を受けた協力者は、指名停止期間中でないこと

- 記録は drafts/再委託.csv（画面の「編集」で書く）。なければ見出しだけの表を作る。区分（軽微／承諾）・承諾日などは技術者が書く。
- 内容の言葉から、主たる部分・軽微な部分に当たりそうなものを「区分の目安」として示す。当たるかどうかは技術者が判断する。
- 再委託の金額の合計と業務委託料（業務台帳の契約金額）に対する割合はプログラムで計算する。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "再委託.csv"          # drafts/ に置く
OUT_NAME = "再委託管理表.xlsx"
COLUMNS = ("協力者", "再委託の内容", "区分", "金額（円）", "承諾の申請日", "承諾日", "書面の契約日",
           "入札参加資格", "指名停止の確認日", "備考")
KINDS = ("軽微", "承諾")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1128条"
MAIN_WORDS = ("総合的企画", "業務遂行管理", "遂行管理", "手法の決定", "技術的判断")
LIGHT_WORDS = ("コピー", "ワープロ", "印刷", "製本", "速記録", "翻訳", "トレース", "模型", "計算処理", "電算処理",
               "データ入力", "アンケート", "資料の収集", "資料収集", "集計", "電子納品")


@dataclass
class Sub:
    no: int
    partner: str
    what: str
    kind: str
    amount: Decimal | None
    applied: date | None
    approved: date | None
    contract: date | None
    qualified: str
    checked: date | None
    note: str

    @property
    def hint(self) -> str:
        """内容の言葉から見た区分の目安（判断は技術者）。"""
        if any(w in self.what for w in MAIN_WORDS):
            return "主たる部分に当たるおそれ（再委託できない）"
        if any(w in self.what for w in LIGHT_WORDS):
            return "軽微な部分の例に近い"
        return "承諾が必要な部分の可能性"

    @property
    def open(self) -> bool:
        """承諾が必要なのに承諾日がない、または書面の契約日がない。"""
        return (self.kind != "軽微" and not self.approved) or not self.contract


@dataclass
class Result:
    path: Path
    subs: list[Sub]
    created: bool
    total: Decimal              # 再委託の金額の合計
    approved_total: Decimal     # うち承諾が必要なもの
    ratio: Decimal | None       # 承諾が必要なものの業務委託料に対する割合（%）
    notes: list[str] = field(default_factory=list)

    @property
    def open(self) -> list[Sub]:
        return [s for s in self.subs if s.open]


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


def _day(text: str, where: str, notes: list[str]) -> date | None:
    if not text:
        return None
    try:
        y, m, d = text.replace("/", "-").split("-")  # Excel の 2026/6/23 も読む
        return date(int(y), int(m), int(d))
    except ValueError:
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{text}）")
        return None


def _money(text: str, where: str, notes: list[str]) -> Decimal | None:
    t = text.replace(",", "").replace("，", "").replace("円", "").strip()
    if not t:
        return None
    try:
        v = Decimal(t)
    except InvalidOperation:
        notes.append(f"{where}：金額は数字で書いてください（{text}）")
        return None
    if v < 0:
        notes.append(f"{where}：金額が負の値です")
        return None
    return v


def load(path: Path, notes: list[str]) -> list[Sub]:
    out = []
    for n, r in enumerate(_read(path), 1):
        w = f"再委託{n}"
        out.append(Sub(n, r.get("協力者", ""), r.get("再委託の内容", ""), r.get("区分", ""),
                       _money(r.get("金額（円）", ""), w + "の金額", notes),
                       _day(r.get("承諾の申請日", ""), w + "の承諾の申請日", notes),
                       _day(r.get("承諾日", ""), w + "の承諾日", notes),
                       _day(r.get("書面の契約日", ""), w + "の書面の契約日", notes),
                       r.get("入札参加資格", ""), _day(r.get("指名停止の確認日", ""), w + "の指名停止の確認日", notes),
                       r.get("備考", "")))
    return out


def check(subs: list[Sub], amount: Decimal | None) -> list[str]:
    notes = []
    for s in subs:
        w = f"再委託{s.no}（{s.partner or '協力者 空欄'}）"
        if not s.partner:
            notes.append(f"{w}：協力者が空欄です")
        if not s.what:
            notes.append(f"{w}：再委託の内容が空欄です")
        if s.what and any(x in s.what for x in MAIN_WORDS):
            notes.append(f"{w}：内容が主たる部分（総合的企画、業務遂行管理、手法の決定及び技術的判断等）に当たるおそれがあります。"
                         "主たる部分は再委託できません（第1128条第1項）。技術者が確かめてください")
        if s.kind not in KINDS:
            notes.append(f"{w}：区分は「軽微」（第1128条第2項の軽微な部分）か「承諾」（発注者の承諾が必要）のどちらかを書いてください")
        elif s.kind == "軽微" and s.what and not any(x in s.what for x in LIGHT_WORDS):
            notes.append(f"{w}：区分が「軽微」ですが、内容が第1128条第2項の軽微な部分の例にありません。"
                         "特記仕様書に定めがなければ承諾が必要です。技術者が確かめてください")
        if s.kind == "承諾" and not s.approved:
            notes.append(f"{w}：発注者の承諾日が空欄です。承諾を得てから再委託する（第1128条第3項）")
        if s.applied and s.approved and s.approved < s.applied:
            notes.append(f"{w}：承諾日が承諾の申請日より前です")
        if s.kind == "承諾" and s.approved and s.contract and s.contract < s.approved:
            notes.append(f"{w}：書面の契約日（{s.contract.isoformat()}）が承諾日（{s.approved.isoformat()}）より前です")
        if not s.contract:
            notes.append(f"{w}：書面の契約日が空欄です。書面で協力者との契約関係を明確にする（第1128条第5項）")
        if s.qualified in ("有", "あり", "○") and not s.checked:
            notes.append(f"{w}：入札参加資格がある協力者です。栃木県の指名停止期間中でないことを確かめた日を書いてください（第1128条第5項）")
        if s.amount is None and s.kind == "承諾":
            notes.append(f"{w}：金額が空欄です（承諾の申請や業務委託料に対する割合の確認に使う）")
    if subs and amount is None:
        notes.append("業務台帳に契約金額がないため、業務委託料に対する再委託の割合を計算していません")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, amount: Decimal | None, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "再委託管理表"
    ws["A1"] = f"{led.get('業務名') or ''}　再委託管理表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{BASIS}。" \
        "主たる部分は再委託できない。軽微な部分以外は発注者の承諾を得る。区分の目安は内容の言葉から見たもので、判断は技術者が行う"
    ws["A2"].font = _RED if draft else _F
    heads = [("No.", 5), ("協力者", 18), ("再委託の内容", 30), ("区分", 8), ("区分の目安", 24), ("金額（円）", 14),
             ("承諾の申請日", 15), ("承諾日", 15), ("書面の契約日", 15), ("入札参加資格", 10), ("指名停止の確認日", 15), ("備考", 20)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    d = lambda x: wareki(x) if x else ""  # noqa: E731
    r = 5
    for s in res.subs:
        vals = [s.no, s.partner, s.what, s.kind or "[要確認：区分]", s.hint, int(s.amount) if s.amount is not None else "",
                d(s.applied), d(s.approved) if s.kind != "軽微" else "（不要）", d(s.contract), s.qualified, d(s.checked), s.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=r, column=6).number_format = "#,##0"
        if s.hint.startswith("主たる"):
            ws.cell(row=r, column=5).font, ws.cell(row=r, column=5).fill = _RED, _NG
        if s.kind not in KINDS:
            ws.cell(row=r, column=4).font = _RED
        if s.kind == "承諾" and not s.approved:
            ws.cell(row=r, column=8).fill = _NG
        if not s.contract:
            ws.cell(row=r, column=9).fill = _NG
        r += 1
    if not res.subs:
        ws.cell(row=r, column=1, value="再委託の記録はありません（drafts/再委託.csv に書く）").font = _F
        r += 1
    r += 1
    ws.cell(row=r, column=2, value="再委託の金額の合計").font = _B
    ws.cell(row=r, column=6, value=int(res.total)).number_format = "#,##0"
    ws.cell(row=r + 1, column=2, value="うち承諾が必要なもの").font = _B
    ws.cell(row=r + 1, column=6, value=int(res.approved_total)).number_format = "#,##0"
    ws.cell(row=r + 2, column=2, value="業務委託料（業務台帳の契約金額）").font = _B
    ws.cell(row=r + 2, column=6, value=int(amount) if amount is not None else "[要確認：契約金額]")
    ws.cell(row=r + 2, column=6).number_format = "#,##0"
    ws.cell(row=r + 3, column=2, value="承諾が必要なものの業務委託料に対する割合").font = _B
    ws.cell(row=r + 3, column=6, value=f"{res.ratio}%" if res.ratio is not None else "")
    ws.cell(row=r + 3, column=7, value="随意契約の業務では、承諾は原則として業務委託料の3分の1以内（第1128条第4項）").font = _F
    for k in range(4):
        ws.cell(row=r + k, column=6).font = _F
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for k, t in enumerate(res.notes, 2):
            ns.cell(row=k, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def contract_amount(led) -> Decimal | None:
    v = led.get("契約金額")
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return Decimal(str(v))


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
            csv.writer(f).writerow(COLUMNS)
    notes: list[str] = []
    subs = load(path, notes)
    amount = contract_amount(led)
    notes += check(subs, amount)
    total = sum((s.amount for s in subs if s.amount is not None), Decimal(0))
    approved_total = sum((s.amount for s in subs if s.amount is not None and s.kind == "承諾"), Decimal(0))
    ratio = None
    if amount:
        ratio = (approved_total * 100 / amount).quantize(Decimal("0.1"))
        if approved_total * 3 > amount:
            notes.append(f"承諾が必要な再委託の金額の合計が業務委託料の {ratio}% で、3分の1を超えています。"
                         "随意契約の業務では、承諾は原則として3分の1以内です（第1128条第4項）")
    res = Result(Path(), subs, created, total, approved_total, ratio, notes)
    res.path = write_excel(res, led, amount, project / "output" / OUT_NAME, draft)
    return res


def open_items(project: Path) -> list[Sub] | None:
    """承諾日・書面の契約日が足りない再委託。記録がなければ None（進み具合・完了検査準備表に使う）。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return [s for s in load(path, []) if s.open]
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
