"""個人情報の管理台帳（python -m kenkon privacy、画面の「個人情報の管理台帳を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1131条 個人情報の取扱い
- 第3項 取得するときは、あらかじめ本人に利用目的を明示する
- 第5項 発注者から提供を受けた個人情報の資料は、発注者の指示又は承諾があるときを除き複写・複製しない
- 第6項 発注者の指示又は承諾があるときを除き、個人情報の取扱いを伴う事務を再委託しない
- 第7項 漏えい等の事案が発生し、又はおそれがあるときは、速やかに発注者に報告する
- 第8項 貸与・収集・作成した個人情報の資料は、契約の終了後速やかに返却し、又は引き渡す（廃棄・消去の指示があれば従う）
- 第9項 管理の状況を年1回以上発注者に報告する
- 第10項 管理の責任者を定めるなど管理体制を定め、業務計画書に記載する
- 第11項 従事者に、個人情報の保護に関して必要な事項を周知する

- 記録は drafts/個人情報管理台帳.csv（資料ごと）と drafts/個人情報_周知.csv（従事者ごと。業務台帳の体制から作る）。
  記録は技術者が書く。プログラムは記録の抜けを知らせるだけ。
- 管理の責任者は業務台帳の「体制」の「個人情報管理責任者」に書く。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "個人情報管理台帳.csv"       # drafts/ に置く
STAFF_NAME = "個人情報_周知.csv"         # drafts/ に置く
OUT_NAME = "個人情報管理台帳.xlsx"
COLUMNS = ("資料名", "入手の区分", "入手日", "含まれる個人情報", "保管場所", "複製", "再委託先での取扱い",
           "発注者の承諾日", "返却等の日", "返却等の方法", "備考")
STAFF_COLUMNS = ("氏名", "役割", "周知日", "備考")
SOURCES = ("貸与", "収集", "作成")
METHODS = ("返却", "引渡し", "廃棄", "消去")
YES = ("有", "あり", "○")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1131条"


@dataclass
class Record:
    no: int
    name: str
    source: str
    got: date | None
    items: str
    place: str
    copied: str
    subcontracted: str
    approved: date | None
    returned: date | None
    method: str
    note: str

    @property
    def needs_approval(self) -> bool:
        return self.copied in YES or self.subcontracted in YES

    @property
    def open(self) -> bool:
        return not self.returned or (self.needs_approval and not self.approved)


@dataclass
class Staff:
    name: str
    role: str
    told: date | None
    note: str


@dataclass
class Result:
    path: Path
    records: list[Record]
    staff: list[Staff]
    manager: str
    created: list[str]
    notes: list[str] = field(default_factory=list)

    @property
    def open(self) -> list[Record]:
        return [r for r in self.records if r.open]

    @property
    def untold(self) -> list[Staff]:
        return [s for s in self.staff if not s.told]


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


def _write(path: Path, columns, rows) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(columns)
        w.writerows(rows)


def _day(text: str, where: str, notes: list[str]) -> date | None:
    if not text:
        return None
    try:
        y, m, d = text.replace("/", "-").split("-")  # Excel の 2026/6/23 も読む
        return date(int(y), int(m), int(d))
    except ValueError:
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{text}）")
        return None


def load(path: Path, notes: list[str]) -> list[Record]:
    out = []
    for n, r in enumerate(_read(path), 1):
        w = r.get("資料名") or f"{n}行目"
        out.append(Record(n, r.get("資料名", ""), r.get("入手の区分", ""), _day(r.get("入手日", ""), w + "の入手日", notes),
                          r.get("含まれる個人情報", ""), r.get("保管場所", ""), r.get("複製", ""),
                          r.get("再委託先での取扱い", ""), _day(r.get("発注者の承諾日", ""), w + "の承諾日", notes),
                          _day(r.get("返却等の日", ""), w + "の返却等の日", notes), r.get("返却等の方法", ""), r.get("備考", "")))
    return out


def load_staff(path: Path, notes: list[str]) -> list[Staff]:
    return [Staff(r.get("氏名", ""), r.get("役割", ""), _day(r.get("周知日", ""), (r.get("氏名") or "従事者") + "の周知日", notes),
                  r.get("備考", "")) for r in _read(path) if r.get("氏名")]


def team(led) -> list[tuple[str, str]]:
    """業務台帳の体制から従事者（氏名, 役割）。"""
    t = led.get("体制") or {}
    out = []
    for role in ("主任技術者", "照査技術者"):
        if str(t.get(role) or "").strip():
            out.append((str(t[role]).strip(), role))
    out += [(str(x).strip(), "担当技術者") for x in t.get("担当技術者") or [] if str(x).strip()]
    seen, uniq = set(), []
    for name, role in out:
        if name not in seen:
            seen.add(name)
            uniq.append((name, role))
    return uniq


def check(records: list[Record], staff: list[Staff], manager: str, period: tuple[date | None, date | None],
          today: date) -> list[str]:
    notes = []
    begin, end = period
    if not manager:
        notes.append("個人情報の管理の責任者が業務台帳（体制の「個人情報管理責任者」）にありません。"
                     "管理体制を定め、業務計画書に記載する（第1131条第10項）")
    for r in records:
        w = r.name or f"{r.no}行目"
        if not r.name:
            notes.append(f"{w}：資料名が空欄です")
        if r.source not in SOURCES:
            notes.append(f"{w}：入手の区分は {'／'.join(SOURCES)} のいずれかを書いてください")
        if r.source == "収集" and "目的" not in r.note:
            notes.append(f"{w}：個人情報を取得するときは、あらかじめ本人に利用目的を明示する（第1131条第3項）。備考に明示の方法を書いてください")
        if not r.place:
            notes.append(f"{w}：保管場所が空欄です（漏えい・滅失を防ぐ管理のため）")
        if r.copied in YES and not r.approved:
            notes.append(f"{w}：発注者から提供を受けた個人情報の資料は、発注者の指示又は承諾がなければ複写・複製しない（第1131条第5項）。承諾日を書いてください")
        if r.subcontracted in YES and not r.approved:
            notes.append(f"{w}：個人情報の取扱いを伴う事務は、発注者の指示又は承諾がなければ再委託しない（第1131条第6項）。承諾日を書いてください")
        if r.returned and r.method not in METHODS:
            notes.append(f"{w}：返却等の方法は {'／'.join(METHODS)} のいずれかを書いてください（廃棄・消去は発注者の指示があるとき。第1131条第8項）")
        if r.method in ("廃棄", "消去") and "指示" not in r.note:
            notes.append(f"{w}：廃棄・消去は発注者の指示によるものです（第1131条第8項）。備考に指示を書いてください")
        if r.got and r.returned and r.returned < r.got:
            notes.append(f"{w}：返却等の日が入手日より前です")
        if not r.returned and end and today > end:
            notes.append(f"{w}：契約の終了後は速やかに返却し、又は引き渡す（第1131条第8項）。返却等の日を書いてください")
    for s in staff:
        if not s.told:
            notes.append(f"{s.name}：個人情報の保護に関して必要な事項を周知した日が空欄です（第1131条第11項）")
    if records and begin and end and (end - begin).days >= 365:
        notes.append("履行期間が1年以上です。個人情報の管理の状況を年1回以上発注者に報告する（第1131条第9項）。"
                     "提出書類管理簿に行を足して期限と提出日を記録してください")
    elif records:
        notes.append("個人情報の管理の状況は、年1回以上発注者に報告する（第1131条第9項）。報告の時期は特記仕様書・監督職員の指示で確かめてください")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def _sheet(ws, title: str, sub: str, draft: bool, heads) -> None:
    ws["A1"] = title
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + sub
    ws["A2"].font = _RED if draft else _F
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


def _cells(ws, row: int, vals) -> None:
    for c, v in enumerate(vals, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "個人情報管理台帳"
    _sheet(ws, f"{led.get('業務名') or ''}　個人情報管理台帳",
           f"業務番号 {led.get('業務番号') or ''}　{BASIS}。管理の責任者：{res.manager or '[要確認：個人情報管理責任者]'}。"
           f"全{len(res.records)}件（返却等・承諾の記録が足りないもの {len(res.open)}件）。漏えい等のおそれを知ったときは速やかに発注者に報告する（第7項）",
           draft, [("No.", 5), ("資料名", 24), ("入手の区分", 8), ("入手日", 15), ("含まれる個人情報", 22), ("保管場所", 16),
                   ("複製", 6), ("再委託先での取扱い", 9), ("発注者の承諾日", 15), ("返却等の日", 15), ("方法", 8), ("備考", 22)])
    d = lambda x: wareki(x) if x else ""  # noqa: E731
    for i, r in enumerate(res.records, 5):
        _cells(ws, i, [r.no, r.name, r.source or "[要確認：区分]", d(r.got), r.items, r.place, r.copied, r.subcontracted,
                       d(r.approved) if r.needs_approval else "（不要）", d(r.returned), r.method, r.note])
        if r.needs_approval and not r.approved:
            ws.cell(row=i, column=9).fill = _NG
        if not r.returned:
            ws.cell(row=i, column=10).fill = _NG
    if not res.records:
        ws.cell(row=5, column=1, value="個人情報を含む資料の記録はありません（drafts/個人情報管理台帳.csv に書く）").font = _F

    st = wb.create_sheet("従事者への周知")
    _sheet(st, f"{led.get('業務名') or ''}　従事者への周知（第1131条第11項）",
           "在職中及び退職後も、業務で知り得た個人情報をみだりに第三者に知らせず、不当な目的に使用しないことなどを周知する",
           draft, [("No.", 5), ("氏名", 20), ("役割", 16), ("周知日", 16), ("備考", 40)])
    for i, s in enumerate(res.staff, 5):
        _cells(st, i, [i - 4, s.name, s.role, d(s.told), s.note])
        if not s.told:
            st.cell(row=i, column=4).fill = _NG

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


def manager_of(led) -> str:
    return str((led.get("体制") or {}).get("個人情報管理責任者") or "").strip()


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    created = []
    path, spath = project / "drafts" / LIST_NAME, project / "drafts" / STAFF_NAME
    if not path.exists():
        _write(path, COLUMNS, [])
        created.append(LIST_NAME)
    notes: list[str] = []
    staff = load_staff(spath, notes) if spath.exists() else []
    have = {s.name for s in staff}
    add = [(n, r) for n, r in team(led) if n not in have]
    if add or not spath.exists():   # 台帳の体制に増えた人を足す。書いた周知日は書き換えない
        if not spath.exists():
            created.append(STAFF_NAME)
        rows = [[s.name, s.role, s.told.isoformat() if s.told else "", s.note] for s in staff] + [[n, r, "", ""] for n, r in add]
        _write(spath, STAFF_COLUMNS, rows)
        staff = load_staff(spath, notes)
    records = load(path, notes)
    manager = manager_of(led)
    notes += check(records, staff, manager, led.period, today)
    res = Result(Path(), records, staff, manager, created, notes)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def has_records(project: str | Path) -> bool:
    """個人情報管理台帳に資料が1件でも書いてあるか（見出しだけのひな形は「個人情報を扱う」とみなさない）。"""
    path = Path(project) / "drafts" / LIST_NAME
    try:
        return path.is_file() and bool(load(path, []))
    except (OSError, UnicodeDecodeError, csv.Error):
        return path.is_file()


def open_count(project: Path, led) -> tuple[int, int, bool] | None:
    """(返却等・承諾の記録が足りない資料, 周知していない従事者, 管理の責任者がいる)。台帳がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        recs = load(path, [])
        spath = Path(project) / "drafts" / STAFF_NAME
        staff = load_staff(spath, []) if spath.exists() else []
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
    return sum(1 for r in recs if r.open), sum(1 for s in staff if not s.told), bool(manager_of(led))
