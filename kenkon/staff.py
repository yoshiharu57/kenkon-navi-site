"""技術者の配置と資格（python -m kenkon staff、画面の「技術者の配置」）。

栃木県 業務委託共通仕様書（令和2年度版）第1107条〜第1109条：
- 主任技術者（第1107条第3項）・照査技術者（第1108条第2項(2)）は、技術士（総合技術監理部門（業務に該当する選択科目）
  又は業務に該当する部門）、国土交通省登録技術者資格、ＲＣＣＭ、土木学会認定土木技術者（特別上級・上級・１級）等の
  業務内容に応じた資格保有者又はこれと同等の能力と経験を有する技術者とする。
- 主任技術者・照査技術者は原則として変更できない（やむをえず変更するときは同等以上の技術者とし、発注者の承諾を得る）。
- 担当技術者は8名まで、照査技術者を兼ねることはできない（第1109条。業務台帳の検証でも確かめる）。

会社の技術者名簿（業務フォルダの置き場所の 技術者名簿.csv。1行に1つの資格）と、各業務の業務台帳の体制を突き合わせ、
- 技術者ごとの配置（実施中・これからの業務の件数を役割別に）
- 資格の有効期限（過ぎたもの・近いもの。履行期間の途中で切れるもの）
- 主任技術者・照査技術者に、第1107条に挙げる資格が名簿にあるか
を一覧にする。資格が業務内容に応じたものか、同等の能力と経験があるかは技術者が判断する。件数や日数はプログラムで数える。

橋梁点検の業務（実施中・これから）では、点検データ（bridge/*.yaml）の「定期点検者」を集め、道路橋定期点検要領
（令和6年3月 国土交通省道路局）3. 定期点検の体制（健全性の診断の区分を適切に行うために必要な知識と技能を有する者による
体制で行う。評価の観点：道路橋に関する相応の資格または相当の実務経験、道路橋の設計・施工・管理に関する相当の専門知識、
道路橋の定期点検に関する相当の技術と実務経験）に照らして、名簿に道路橋に関する資格（橋・鋼構造・コンクリートの言葉を含む
資格や部門）があるかを示す。資格がない人は「実務経験等を確かめる」とし、知識と技能を有するかは技術者が判断する。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import ledger
from .forms import wareki

ROSTER_NAME = "技術者名簿.csv"     # 業務フォルダの置き場所（projects/）に置く
OUT_NAME = "技術者配置表.xlsx"
COLUMNS = ("氏名", "資格", "部門・区分", "登録番号", "有効期限", "備考")
DAYS = 90
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1107条〜第1109条"
ROLES = ("主任技術者", "照査技術者", "担当技術者")
ACTIVE, COMING, ENDED, UNKNOWN = "実施中", "これから", "完了", "期間不明"
INSPECTOR = "定期点検者"
GUIDE = "道路橋定期点検要領（令和6年3月）3. 定期点検の体制"
# 道路橋に関する資格の目安（道路橋点検士・橋梁点検の登録技術者資格・技術士／RCCM の鋼構造及びコンクリート・
# コンクリート診断士・土木鋼構造診断士など）
BRIDGE_QUAL = re.compile(r"橋|鋼構造|コンクリート")
HAS_QUAL, NOT_LISTED, NO_QUAL = "道路橋に関する資格あり", "名簿にない", "実務経験等を確かめる"

# 第1107条第3項・第1108条第2項(2) に挙げる資格（名前の言葉で見分ける目安）
LISTED = (
    ("技術士", re.compile(r"技術士(?!補)")),
    ("国土交通省登録技術者資格", re.compile(r"登録技術者|点検士|診断士|診断技術者|登録資格")),
    ("RCCM", re.compile(r"RCCM|ＲＣＣＭ|シビルコンサルティングマネージャ")),
    ("土木学会認定土木技術者", re.compile(r"(特別上級|上級|1級|１級)土木技術者")),
)


class StaffError(ValueError):
    pass


@dataclass
class Qual:
    name: str
    qual: str
    field: str = ""
    number: str = ""
    expires: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.qual, self.field, self.number, self.expires, self.note]

    @property
    def kind(self) -> str | None:
        """第1107条に挙げる資格の種類。挙げられていない資格（技術士補・２級土木技術者など）は None。"""
        text = f"{self.qual} {self.field}"
        return next((k for k, pat in LISTED if pat.search(text)), None)

    @property
    def expiry(self) -> date | None:
        return _day(self.expires) if self.expires else None


@dataclass
class Assignment:
    person: str
    role: str
    folder: str
    number: str
    title: str
    begin: date | None
    end: date | None
    state: str


@dataclass
class Inspector:
    person: str
    folder: str
    number: str
    title: str
    bridges: list[str]
    quals: list[Qual]
    status: str


@dataclass
class Count:
    person: str
    chief: int = 0       # 実施中・これからの業務で主任技術者
    checker: int = 0     # 〃 照査技術者
    staff: int = 0       # 〃 担当技術者

    @property
    def total(self) -> int:
        return self.chief + self.checker + self.staff


@dataclass
class Result:
    roster: Path
    quals: list[Qual]
    assignments: list[Assignment]
    counts: list[Count]
    expiring: list[Qual]          # 有効期限が過ぎた・days 日以内のもの（期限の順）
    notes: list[str] = field(default_factory=list)
    skipped: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)
    days: int = DAYS
    inspectors: list[Inspector] = field(default_factory=list)

    @property
    def people(self) -> list[str]:
        return sorted({q.name for q in self.quals} | {a.person for a in self.assignments})


def _day(text: str) -> date | None:
    t = text.strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def _key(name: str) -> str:
    """名簿と台帳の氏名を突き合わせるときの形（空白を除く）。"""
    return re.sub(r"\s", "", name)


def roster_path(root: Path) -> Path:
    return Path(root) / ROSTER_NAME


def read_roster(path: Path) -> list[Qual]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("氏名"):
            out.append(Qual(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_roster(path: Path, quals: list[Qual]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for q in quals:
            w.writerow(q.row())


def team(led) -> list[tuple[str, str]]:
    """業務台帳の体制の（役割、氏名）。"""
    body = led.get("体制") or {}
    out = []
    for role in ROLES:
        v = body.get(role)
        names = v if isinstance(v, list) else [v]
        out += [(role, str(n).strip()) for n in names if n and str(n).strip() and "要確認" not in str(n)]
    return out


def inspectors_of(project: Path) -> dict[str, list[str]]:
    """点検データ（bridge/*.yaml）の定期点検者 → 橋梁名。「、」「・」「,」で区切った複数の氏名も分ける。"""
    import yaml
    from . import bridge
    out: dict[str, list[str]] = {}
    for f in bridge.data_files(project):
        try:
            doc = yaml.safe_load(f.read_text(encoding="utf-8")) or {}
        except (OSError, UnicodeDecodeError, yaml.YAMLError):
            continue
        b = doc.get("橋梁") or {} if isinstance(doc, dict) else {}
        raw = b.get("定期点検者") if isinstance(b, dict) else None
        names = raw if isinstance(raw, list) else re.split(r"[、,，・/／]", str(raw or ""))
        for n in names:
            n = str(n).strip()
            if n and "要確認" not in n:
                out.setdefault(n, []).append(str(b.get("橋梁名") or f.stem))
    return out


def _state(begin: date | None, end: date | None, today: date) -> str:
    if not begin or not end:
        return UNKNOWN
    if end < today:
        return ENDED
    return ACTIVE if begin <= today else COMING


def collect(dirs: list[Path], roster: Path, today: date | None = None, days: int = DAYS) -> Result:
    today = today or date.today()
    quals = read_roster(roster) if roster.exists() else []
    by_person: dict[str, list[Qual]] = {}
    for q in quals:
        by_person.setdefault(_key(q.name), []).append(q)
    notes, skipped, assigns = [], [], []
    if not quals:
        notes.append(f"技術者名簿（{roster.name}）に資格がありません。氏名・資格・有効期限を1行に1つの資格で書いてください"
                     "（名簿を書くまで、主任技術者・照査技術者の資格は確かめません）")
    for q in quals:
        if q.expires and q.expiry is None:
            notes.append(f"名簿 {q.name}（{q.qual}）: 有効期限は YYYY-MM-DD で書いてください（{q.expires}）")
    for p in dirs:
        try:
            led = ledger.load(p)
        except Exception:
            skipped.append(p.name)
            continue
        begin, end = led.period
        state = _state(begin, end, today)
        number, title = str(led.get("業務番号") or ""), str(led.get("業務名") or p.name)
        where = f"[{number}] {title}"
        for role, person in team(led):
            assigns.append(Assignment(person, role, p.name, number, title, begin, end, state))
            if state == ENDED or role == "担当技術者":
                continue
            mine = by_person.get(_key(person), [])
            listed = [q for q in mine if q.kind]
            if quals and not mine:
                notes.append(f"{where} {role} {person}: 技術者名簿にありません（氏名の書き方を台帳とそろえてください）")
            elif quals and not listed:
                notes.append(f"{where} {role} {person}: 第1107条に挙げる資格（技術士・登録技術者資格・RCCM・"
                             f"土木学会認定土木技術者（特別上級・上級・１級））が名簿にありません。"
                             f"同等の能力と経験があるかは技術者が判断する")
            elif listed and end:
                live = [q for q in listed if not q.expiry or q.expiry >= end]
                if not live:
                    first = min(q.expiry for q in listed if q.expiry)
                    notes.append(f"{where} {role} {person}: 名簿の資格の有効期限（{first.isoformat()}）が"
                                 f"履行期限（{end.isoformat()}）より前に切れます。更新の予定を確かめてください")
    inspectors = []
    for p in dirs:
        try:
            led = ledger.load(p)
        except Exception:
            continue
        if led.get("業務区分") != "橋梁点検" or _state(*led.period, today) == ENDED:
            continue
        number, title = str(led.get("業務番号") or ""), str(led.get("業務名") or p.name)
        for person, bridges in inspectors_of(p).items():
            mine = by_person.get(_key(person), [])
            bq = [q for q in mine if BRIDGE_QUAL.search(f"{q.qual} {q.field}")]
            status = HAS_QUAL if bq else (NOT_LISTED if quals and not mine else NO_QUAL)
            inspectors.append(Inspector(person, p.name, number, title, bridges, bq, status))
            if not quals:
                continue
            where = f"[{number}] {title} {INSPECTOR} {person}（{'、'.join(bridges[:3])}{' ほか' if len(bridges) > 3 else ''}）"
            if status == NOT_LISTED:
                notes.append(f"{where}: 技術者名簿にありません（氏名の書き方を点検データとそろえてください）")
            elif status == NO_QUAL:
                notes.append(f"{where}: 道路橋に関する資格（橋梁点検・鋼構造・コンクリートなど）が名簿にありません。"
                             f"{GUIDE}：知識と技能を有する者による体制で行う。相当の実務経験・専門知識があるかは技術者が判断する")
            elif bq and all(q.expiry and q.expiry < today for q in bq):
                notes.append(f"{where}: 名簿の道路橋に関する資格の有効期限が過ぎています")
    inspectors.sort(key=lambda i: (i.folder, _key(i.person)))
    counts: dict[str, Count] = {}
    for a in assigns:
        if a.state in (ACTIVE, COMING):
            c = counts.setdefault(_key(a.person), Count(a.person))
            if a.role == "主任技術者":
                c.chief += 1
            elif a.role == "照査技術者":
                c.checker += 1
            else:
                c.staff += 1
    expiring = sorted((q for q in quals if q.expiry and (q.expiry - today).days <= days), key=lambda q: q.expiry)
    for q in expiring:
        left = (q.expiry - today).days
        notes.append(f"名簿 {q.name}（{q.qual}{'・' + q.field if q.field else ''}）: 有効期限 {q.expiry.isoformat()}"
                     + (f"（{-left}日過ぎています）" if left < 0 else f"（あと{left}日）"))
    assigns.sort(key=lambda a: (_key(a.person), ROLES.index(a.role), a.begin or date.min))
    return Result(roster, quals, assigns, sorted(counts.values(), key=lambda c: (-c.total, _key(c.person))),
                  expiring, notes, skipped, today, days, inspectors)


_HEAD = PatternFill("solid", fgColor="14305A")
_WARN = PatternFill("solid", fgColor="FFF4E0")
_GONE = PatternFill("solid", fgColor="F8D7DA")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _sheet(ws, title: str, sub: str, heads: list[tuple[str, int]], rows: list[list], fills: dict[int, PatternFill] | None = None):
    ws["A1"] = title
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = sub
    ws["A2"].font = Font(name="游ゴシック", size=10)
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, vals in enumerate(rows, 1):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
            if fills and n in fills:
                cell.fill = fills[n]
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def _w(d: date | None) -> str:
    return wareki(d) if d else ""


def write_excel(res: Result, out: Path) -> Path:
    wb = Workbook()
    stamp = f"{wareki(res.today)}現在。{BASIS}。資格が業務内容に応じたものかは技術者が判断する"
    ws = wb.active
    ws.title = "技術者ごとの件数"
    _sheet(ws, "技術者ごとの配置の件数（実施中・これからの業務）", stamp,
           [("氏名", 16), ("主任技術者", 11), ("照査技術者", 11), ("担当技術者", 11), ("計", 8), ("第1107条に挙げる資格（名簿）", 60)],
           [[c.person, c.chief, c.checker, c.staff, c.total,
             "、".join(f"{q.qual}{'（' + q.field + '）' if q.field else ''}" for q in res.quals
                      if _key(q.name) == _key(c.person) and q.kind)] for c in res.counts])
    ws = wb.create_sheet("配置")
    fills = {n: _WARN for n, a in enumerate(res.assignments, 1) if a.state == ACTIVE}
    _sheet(ws, "技術者の配置（業務台帳の体制）", stamp,
           [("氏名", 16), ("役割", 12), ("業務番号", 16), ("業務名", 44), ("着手", 16), ("完了", 16), ("状態", 10)],
           [[a.person, a.role, a.number, a.title, _w(a.begin), _w(a.end), a.state] for a in res.assignments], fills)
    ws = wb.create_sheet("資格")
    fills = {}
    for n, q in enumerate(res.quals, 1):
        if q.expiry and q.expiry < res.today:
            fills[n] = _GONE
        elif q in res.expiring:
            fills[n] = _WARN
    _sheet(ws, "技術者の資格（技術者名簿）", f"有効期限が過ぎたものは赤、{res.days}日以内のものは黄。{stamp}",
           [("氏名", 16), ("資格", 30), ("部門・区分", 26), ("登録番号", 16), ("有効期限", 16), ("第1107条", 20), ("備考", 24)],
           [[q.name, q.qual, q.field, q.number, _w(q.expiry) or q.expires, q.kind or "（挙げられていない）", q.note]
            for q in res.quals], fills)
    if res.inspectors:
        ws = wb.create_sheet("定期点検の体制")
        fills = {n: _WARN for n, i in enumerate(res.inspectors, 1) if i.status != HAS_QUAL}
        _sheet(ws, "橋梁点検の定期点検者と道路橋に関する資格", f"{GUIDE}。点検データの定期点検者と技術者名簿の資格（橋・鋼構造・コンクリートの言葉で見る目安）。"
               f"資格がない人は相当の実務経験・専門知識があるかを技術者が確かめる。{stamp}",
               [("氏名", 16), ("業務番号", 16), ("業務名", 36), ("橋梁", 30), ("道路橋に関する資格（名簿）", 44), ("状態", 20)],
               [[i.person, i.number, i.title, "、".join(i.bridges),
                 "、".join(f"{q.qual}{'（' + q.field + '）' if q.field else ''}" for q in i.quals), i.status]
                for i in res.inspectors], fills)
    if res.notes or res.skipped:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for r, t in enumerate(res.notes + [f"{s} の業務台帳を読めません" for s in res.skipped], 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def ensure_roster(root: Path) -> bool:
    """名簿がなければ見出しだけの名簿を作る。作ったら True。"""
    path = roster_path(root)
    if path.exists():
        return False
    write_roster(path, [])
    return True


# ---- 業務計画書の 〔業務組織計画〕 ----

TOKEN = "〔業務組織計画〕"


def quals_of(project: Path, today: date | None = None) -> dict[str, list[Qual]]:
    """技術者名簿（業務フォルダの置き場所の 技術者名簿.csv）の氏名ごとの、有効期限内の資格。"""
    path = roster_path(Path(project).parent)
    if not path.is_file():
        return {}
    today = today or date.today()
    out: dict[str, list[Qual]] = {}
    for q in read_roster(path):
        if q.expiry and q.expiry < today:
            continue
        out.setdefault(_key(q.name), []).append(q)
    return out


def _qual_text(q: Qual) -> str:
    return q.qual + (f"（{q.field}）" if q.field and q.field not in q.qual else "")


def markdown(project: Path, led=None, today: date | None = None) -> str:
    """業務組織計画の表（役割・氏名・資格）。氏名は業務台帳の体制、資格は技術者名簿（有効期限内）から写す。"""
    from . import ledger
    project = Path(project)
    led = led if led is not None else ledger.load(project)
    quals = quals_of(project, today)
    rows = team(led)
    have = {r for r, _ in rows}
    lines = ["| 役割 | 氏名 | 資格 |", "|---|---|---|"]
    for role in ROLES:
        if role not in have:
            lines.append(f"| {role} | [要確認：{role}（業務台帳の体制）] |  |")
    for role, name in rows:
        qs = quals.get(_key(name), [])
        if role in ("主任技術者", "照査技術者"):   # 第1107条に挙げる資格を先に
            qs = sorted(qs, key=lambda q: q.kind is None)
        text = "、".join(dict.fromkeys(_qual_text(q) for q in qs)) or "[要確認：資格（技術者名簿にない）]"
        lines.append(f"| {role} | {name} | {text} |")
    order = {r: i for i, r in enumerate(ROLES)}
    head, body = lines[:2], lines[2:]
    body.sort(key=lambda l: order.get(l.split(" | ")[0].lstrip("| ").strip(), 9))
    team_ = led.get("体制") or {}
    for role, basis in (("情報管理責任者", "行政情報流出防止対策の責任者（第1136条）"),
                        ("個人情報管理責任者", "個人情報の管理の責任者（第1131条第10項）")):
        name = str(team_.get(role) or "").strip()
        if name and not name.startswith("["):
            body.append(f"| {role} | {name} | {basis} |")
    return "\n".join(head + body + ["", f"（氏名は業務台帳の体制、資格は技術者名簿（{ROSTER_NAME}。有効期限内のもの）から写した。"
                                           "資格が業務内容に応じたものかは技術者が判断する（共通仕様書 第1107条〜第1109条））"]) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if TOKEN not in text:
        return text
    return text.replace(TOKEN, markdown(Path(project), led).rstrip("\n"))
