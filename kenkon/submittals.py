"""提出書類の管理簿（python -m kenkon submittals、画面の「提出書類の管理簿を作る」）。

栃木県 業務委託共通仕様書の提出期限を、業務台帳の契約日・履行期間から計算して一覧にし、提出日を記録する。

| 書類 | 期限 | 根拠 |
|---|---|---|
| 業務計画書 | 契約締結後14日（休日等を含む）以内 | 第1112条第1項 |
| 業務の着手（着手時の打合せ） | 契約締結後15日（休日等を除く）以内 | 第1104条 |
| テクリス登録（受注時） | 契約締結後15日（休日等を除く）以内 | 第1110条第3項（契約金額100万円以上） |
| 成果品・業務完了報告書 | 履行期限 | 第1117条 |
| テクリス登録（完了時） | 業務完了後15日（休日等を除く）以内 | 第1110条第3項（契約金額100万円以上）。業務完了は成果品・業務完了報告書の提出日（記録がなければ履行期限で目安） |

着手の提出日が書かれていなければ、打合せ記録簿の下書き（drafts/*打合せ*.md）の
いちばん早い打合年月日を着手の日とする（どの記録簿から求めたかを表に出す）。

- 記録は drafts/提出書類管理簿.csv。なければ上の書類で作り、記入済みの行は書き換えない。
  提出日は技術者が書く。特記仕様書で期限が違うときは「期限」の欄に書くと、計算した期限より優先する。
  ほかの書類（事故報告書など）は行を足し、期限を書く。
- テクリスの登録内容（技術者・履行期間・契約金額など）が変わったときは「テクリス登録（変更時）」で始まる行を足し、
  「起算日」に変更があった日を書くと、15日（休日等を除く）以内の期限を計算する（第1110条第3項）。
  業務完了（成果品・業務完了報告書の提出日、記録がなければ履行期限）までが15日（休日等を除く）に満たなければ、
  変更時の登録申請は省略できる（状態は「省略できる」）。
- 起きたときに足す書類（行の書類名はこの言葉で始める。根拠は空欄でよい）：
  - 「部分使用同意書」：発注者から部分使用（契約書第34条）を請求され、同意したときに提出する（第1127条第2項）。
    期限は共通仕様書にないので、監督職員と確かめて「期限」に書く。
  - 「成果品の公表の承諾」：成果品を公表する（論文・講演・社外への事例紹介など）ときは、発注者の承諾を得る
    （第1129条第1項、契約書第7条第4項）。「起算日」に公表の予定日を書くと、その日を承諾を得る期限にする。
  - 「第三者の権利の補償交渉の承諾」：特許権等の第三者の権利の対象になっている設計方法等を使い、設計図書に明示が
    なくその費用負担を発注者に求めるときは、第三者と補償条件の交渉を行う前に発注者の承諾を受ける（第1129条第2項）。
    「起算日」に交渉の予定日を書くと、その日を承諾を受ける期限にする。
  公表するか・費用負担を求めるかは技術者・会社が判断する。提出日（承諾の申請日）・承諾の記録は技術者が書く。
- 休日等は土曜・日曜・祝日・年末年始（kenkon/holidays.py）。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki
from .holidays import add_business_days

LIST_NAME = "提出書類管理簿.csv"     # drafts/ に置く
OUT_NAME = "提出書類管理簿.xlsx"
COLUMNS = ("書類", "根拠", "起算日", "期限", "提出日", "提出先", "備考")
TECRIS_MIN = 1_000_000
PLAN = "業務計画書"
START = "業務の着手（着手時の打合せ）"
TECRIS_ORDER = "テクリス登録（受注時）"
PRODUCTS = "成果品・業務完了報告書"
TECRIS_DONE = "テクリス登録（完了時）"
TECRIS_CHANGE = "テクリス登録（変更時）"   # 行の書類名はこの言葉で始める（「テクリス登録（変更時）：照査技術者の変更」など）
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）"
PARTIAL = "部分使用同意書"
PUBLISH = "成果品の公表の承諾"
RIGHTS = "第三者の権利の補償交渉の承諾"
# 起きたときに足す書類：(書類名の始まり, 根拠, 起算日の意味（なければ None）, 期限の数え方)
EVENTS = (
    (PARTIAL, "第1127条第2項", None, "部分使用（契約書第34条）に同意したときに提出。期限は監督職員と確かめて書く"),
    (PUBLISH, "第1129条第1項", "公表の予定日", "公表の前に発注者の承諾を得る（起算日＝公表の予定日）"),
    (RIGHTS, "第1129条第2項", "補償条件の交渉の予定日", "第三者と補償条件の交渉を行う前に発注者の承諾を受ける（起算日＝交渉の予定日）"),
)


@dataclass
class Item:
    name: str
    basis: str
    due: date | None
    how: str            # 期限の数え方（計算の説明、または「記入」）
    submitted: date | None = None
    to: str = ""
    note: str = ""
    standard: bool = False
    source: str = ""     # 提出日を記録以外から求めたとき、その出どころ
    optional: str = ""   # 提出を省略できるとき、その理由

    def state(self, today: date) -> str:
        if self.submitted:
            return "提出済み" + ("（期限後）" if self.due and self.submitted > self.due else "")
        if self.optional:
            return "省略できる"
        if self.due is None:
            return "期限未定"
        return "期限を過ぎている" if today > self.due else "未提出"


@dataclass
class Result:
    path: Path
    items: list[Item]
    added: int
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)


def _day(text) -> date | None:
    if isinstance(text, date):
        return text
    try:  # 2026-07-03 のほか、2026/7/3 も読む
        y, m, d = (int(x) for x in str(text or "").strip().replace("/", "-").split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def standard(led) -> list[Item]:
    """業務台帳から計算した、共通仕様書の提出期限。"""
    signed = _day(led.get("契約日"))
    start, end = led.period
    amount = led.get("契約金額")
    tecris = amount is None or amount == "" or (isinstance(amount, (int, float)) and amount >= TECRIS_MIN)
    t_note = "" if isinstance(amount, (int, float)) else "契約金額が台帳にない。100万円以上の業務のとき登録する"
    items = []
    base = signed or start
    items.append(Item(PLAN, "第1112条第1項", base + timedelta(days=14) if base else None,
                      "契約締結後14日（休日等を含む）以内" + ("" if signed else "。契約日が台帳にないため着手日から数えた目安"),
                      standard=True))
    items.append(Item(START, "第1104条", add_business_days(signed, 15) if signed else None,
                      "契約締結後15日（休日等を除く）以内。着手は主任技術者が監督職員と打合せを行うこと"
                      + ("" if signed else "。契約日を台帳に入れると計算する"), standard=True))
    if tecris:
        items.append(Item(TECRIS_ORDER, "第1110条第3項", add_business_days(signed, 15) if signed else None,
                          "契約締結後15日（休日等を除く）以内" + ("" if signed else "。契約日を台帳に入れると計算する"),
                          note=t_note, standard=True))
    items.append(Item(PRODUCTS, "第1117条", end, "履行期限（照査報告書を含む）", standard=True))
    if tecris:
        items.append(Item(TECRIS_DONE, "第1110条第3項", add_business_days(end, 15) if end else None,
                          "業務完了後15日（休日等を除く）以内。成果品・業務完了報告書の提出日を書くまでは履行期限から数えた目安", note=t_note, standard=True))
    return items


def read_list(path: Path) -> list[dict]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    rows = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("書類"):
            rows.append(r)
    return rows


def write_list(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for r in rows:
            w.writerow([r.get(c, "") for c in COLUMNS])


def merge(std: list[Item], rows: list[dict], notes: list[str] | None = None) -> list[Item]:
    """計算した期限と、管理簿の記録（提出日・期限の上書き・足した行）を合わせる。"""
    notes = notes if notes is not None else []
    by_name = {r["書類"]: r for r in rows}
    out = []
    done_day = _day((by_name.get(PRODUCTS) or {}).get("提出日"))
    for it in std:
        if it.name == TECRIS_DONE and done_day:  # 業務完了（成果品・業務完了報告書の提出日）から数える
            it.due = add_business_days(done_day, 15)
            it.how = "業務完了後15日（休日等を除く）以内。成果品・業務完了報告書の提出日から数えた"
        r = by_name.get(it.name)
        if r:
            _apply(it, r, notes)
        out.append(it)
    names = {it.name for it in std}
    prod = next((x for x in out if x.name == PRODUCTS), None)
    finish = (prod.submitted or prod.due) if prod else None
    for r in rows:
        if r["書類"] in names:
            continue
        it = Item(r["書類"], r.get("根拠", ""), None, "記入")
        _apply(it, r, notes)
        event = next((e for e in EVENTS if it.name.startswith(e[0])), None)
        if it.name.startswith(TECRIS_CHANGE):
            _tecris_change(it, r, finish, notes)
        elif event:
            _event(it, r, event, notes)
        elif it.due is None and not it.submitted:
            notes.append(f"{it.name}：期限が空欄です")
        out.append(it)
    return out


def _tecris_change(it: Item, r: dict, finish: date | None, notes: list[str]) -> None:
    """テクリス登録（変更時）：変更があった日（起算日）から15日（休日等を除く）以内。完了まで15日に満たなければ省略できる。"""
    it.basis = it.basis or "第1110条第3項"
    base = _day(r.get("起算日"))
    if r.get("起算日") and base is None:
        notes.append(f"{it.name}：起算日は YYYY-MM-DD で書いてください（{r['起算日']}）")
    if base is None:
        if it.due is None and not it.submitted:
            notes.append(f"{it.name}：起算日（登録内容の変更があった日）を書いてください。15日（休日等を除く）以内の期限を計算する")
        return
    calc = add_business_days(base, 15)
    if it.due is None:
        it.due, it.how = calc, f"変更があった日（{base.isoformat()}）から15日（休日等を除く）以内"
    if finish and finish < calc:
        it.optional = (f"業務完了（{finish.isoformat()}）まで15日（休日等を除く）に満たないため、"
                       "変更時の登録申請は省略できる（第1110条第3項）")
        it.note = "；".join(x for x in (it.note, it.optional) if x)


def _event(it: Item, r: dict, event: tuple, notes: list[str]) -> None:
    """起きたときに足す書類（部分使用同意書・成果品の公表の承諾・第三者の権利の補償交渉の承諾）。"""
    _, basis, base_name, how = event
    it.basis = it.basis or basis
    if it.how == "記入" and it.due is None:
        it.how = how
    base = _day(r.get("起算日"))
    if r.get("起算日") and base is None:
        notes.append(f"{it.name}：起算日は YYYY-MM-DD で書いてください（{r['起算日']}）")
    if base_name is None:
        if it.due is None and not it.submitted:
            notes.append(f"{it.name}：期限が空欄です。部分使用に同意したら、提出の期限を監督職員と確かめて書いてください（{BASIS} {basis}）")
        return
    if base and it.due is None:
        it.due, it.how = base, f"{how}"
    if base is None and it.due is None and not it.submitted:
        notes.append(f"{it.name}：起算日（{base_name}）を書いてください。その日までに承諾を得る（{BASIS} {basis}）")
    if base and it.submitted and it.submitted > base:
        notes.append(f"{it.name}：承諾の申請（提出日 {it.submitted.isoformat()}）が{base_name}（{base.isoformat()}）より後です。"
                     f"{'公表' if it.name.startswith(PUBLISH) else '交渉'}の前に承諾を得てください（{basis}）")
    if it.submitted and "承諾" not in (r.get("備考") or ""):
        notes.append(f"{it.name}：承諾を得たこと（承諾の日・文書）を備考に書いてください")


def _apply(it: Item, r: dict, notes: list[str]) -> None:
    if r.get("期限"):
        d = _day(r["期限"])
        if d is None:
            notes.append(f"{it.name}：期限は YYYY-MM-DD で書いてください（{r['期限']}）")
        else:
            if it.standard and it.due and d != it.due:
                it.how = f"記入（特記仕様書等。共通仕様書による計算は {it.due.isoformat()}）"
            elif not it.standard:
                it.how = "記入"
            it.due = d
    if r.get("提出日"):
        d = _day(r["提出日"])
        if d is None:
            notes.append(f"{it.name}：提出日は YYYY-MM-DD で書いてください（{r['提出日']}）")
        it.submitted = d
    it.to = r.get("提出先", "")
    if r.get("備考"):
        it.note = r["備考"]
    if r.get("根拠") and not it.standard:
        it.basis = r["根拠"]


_ERAS = {"令和": 2018, "平成": 1988}


def wareki_day(text: str) -> date | None:
    """「令和8年6月3日」「2026-06-03」などを日付にする。読めなければ None。"""
    import re
    import unicodedata
    t = unicodedata.normalize("NFKC", text or "").replace(" ", "")
    m = re.search(r"(令和|平成)(元|\d+)年(\d+)月(\d+)日", t)
    try:
        if m:
            y = _ERAS[m.group(1)] + (1 if m.group(2) == "元" else int(m.group(2)))
            return date(y, int(m.group(3)), int(m.group(4)))
        m = re.search(r"(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})", t)
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None
    except ValueError:
        return None


def first_meeting(project: Path) -> tuple[date, str] | None:
    """打合せ記録簿の下書き（drafts/*打合せ*.md）のうち、いちばん早い打合年月日。"""
    from . import meeting_items
    found = []
    for f in meeting_items.minutes(project):
        try:
            day = wareki_day(meeting_items.parse(f)[0])
        except (OSError, UnicodeDecodeError):
            continue
        if day:
            found.append((day, f.name))
    return min(found) if found else None


def _start_from_minutes(project: Path, its: list[Item]) -> None:
    """着手（主任技術者と監督職員の打合せ）の日は、記録がなければ打合せ記録簿の下書きから求める。"""
    it = next((x for x in its if x.name == START), None)
    if it is None or it.submitted:
        return
    first = first_meeting(project)
    if first:
        it.submitted, it.source = first[0], f"打合せ記録簿（drafts/{first[1]}）の打合年月日"


def items(project: Path, led) -> list[Item]:
    """進み具合の期限に使う一覧（管理簿がなければ計算した期限だけ）。"""
    path = Path(project) / "drafts" / LIST_NAME
    rows = []
    if path.exists():
        try:
            rows = read_list(path)
        except (OSError, UnicodeDecodeError, csv.Error):
            rows = []
    its = merge(standard(led), rows)
    _start_from_minutes(Path(project), its)
    return its


_HEAD = PatternFill("solid", fgColor="14305A")
_LATE = PatternFill("solid", fgColor="FDE2E2")
_DONE = PatternFill("solid", fgColor="E8F3EA")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "提出書類管理簿"
    ws["A1"] = f"{led.get('業務名') or ''}　提出書類管理簿"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    left = sum(1 for x in res.items if not x.submitted)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　全{len(res.items)}件（未提出 {left}件）。" \
        f"期限は{BASIS}による（休日等は土日・祝日・年末年始）。特記仕様書に定めがあればそれに従う"
    ws["A2"].font = _RED if draft else _F
    heads = [("No.", 5), ("書類", 28), ("根拠", 14), ("期限", 16), ("期限の数え方", 40), ("提出日", 16), ("状態", 16),
             ("提出先", 14), ("備考", 30)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, x in enumerate(sorted(res.items, key=lambda i: (i.due or date.max)), 1):
        state = x.state(res.today)
        vals = [n, x.name, x.basis, wareki(x.due) if x.due else "[要確認：期限]", x.how,
                (wareki(x.submitted) + ("（" + x.source + "）" if x.source else "")) if x.submitted else "",
                state, x.to, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if state.startswith("期限を過ぎ") or "期限後" in state:
            ws.cell(row=4 + n, column=7).font = _RED
            ws.cell(row=4 + n, column=7).fill = _LATE
        elif state.startswith("提出済み") or state == "省略できる":
            ws.cell(row=4 + n, column=7).fill = _DONE
        if not x.due:
            ws.cell(row=4 + n, column=4).font = _RED
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    es = wb.create_sheet("起きたときに足す書類")
    es["A1"] = "起きたときに足す書類（管理簿 drafts/提出書類管理簿.csv に、書類名をこの言葉で始めた行を足す）"
    es["A1"].font = Font(name="游ゴシック", bold=True, size=12)
    for c, (h, w) in enumerate((("書類名の始まり", 30), ("根拠", 16), ("起算日に書くこと", 26), ("期限の数え方", 70)), 1):
        cell = es.cell(row=3, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        es.column_dimensions[cell.column_letter].width = w
    events = [(TECRIS_CHANGE, "第1110条第3項", "登録内容の変更があった日", "変更があった日から15日（休日等を除く）以内。業務完了まで15日に満たなければ省略できる")]
    events += [(name, basis, base or "（書かない。期限を書く）", how) for name, basis, base, how in EVENTS]
    for k, row in enumerate(events, 4):
        for c, v in enumerate(row, 1):
            cell = es.cell(row=k, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
    es.page_setup.paperSize = es.PAPERSIZE_A4
    es.page_setup.orientation = "landscape"
    es.page_setup.fitToWidth, es.page_setup.fitToHeight = 1, 0
    es.sheet_properties.pageSetUpPr.fitToPage = True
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


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    rows = read_list(path) if path.exists() else []
    std = standard(led)
    have = {r["書類"] for r in rows}
    added = [{"書類": it.name, "根拠": it.basis} for it in std if it.name not in have]
    if added or not path.exists():
        # 標準の書類は期限の順に、足した行は後ろに
        order = [it.name for it in std]
        rows = sorted(rows + added, key=lambda r: order.index(r["書類"]) if r["書類"] in order else len(order))
        write_list(path, rows)
    notes: list[str] = []
    its = merge(std, rows, notes)
    _start_from_minutes(project, its)
    for x in its:
        if x.submitted and x.due and x.submitted > x.due:
            notes.append(f"{x.name}：期限（{x.due.isoformat()}）より後に提出しています（{x.submitted.isoformat()}）")
        elif not x.submitted and not x.optional and x.due and today > x.due:
            notes.append(f"{x.name}：期限（{x.due.isoformat()}）を過ぎています。提出したら提出日を書いてください")
    if not _day(led.get("契約日")):
        notes.append("業務台帳に契約日がないため、着手・テクリス登録（受注時）の期限を計算していません")
    from . import planchange
    hint = planchange.tecris_hint(project, led)
    if hint:
        notes.append(hint)
    res = Result(Path(), its, len(added), notes, today)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
