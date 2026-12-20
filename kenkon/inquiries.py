"""質疑応答の記録（python -m kenkon inquiries、画面の「質疑応答の記録を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）第1111条：
- 仕様書に定めのない事項について疑義が生じた場合は、主任技術者は速やかに監督職員と協議する（第3項）。
- 監督職員及び受注者は「ワンデーレスポンス」に努める（第5項）。ワンデーレスポンスとは、問合せ等に対して
  1日あるいは適切な期限までに対応すること。1日での対応が困難な場合は、いつまでに対応するかを連絡するなど、
  速やかに何らかの対応をすること。
- 連絡は電子メール等を活用し、確認した内容は必要に応じて打合せ記録簿を作成する（第1項）。

受注者からの質問と、発注者からの問合せを1件ずつ記録し、回答までの日数（休日等を除く）を数える。
- 記録は drafts/質疑応答.csv（画面の「編集」で直す）。なければ見出しだけの表を作る。記録は技術者が書く。
- 発注者からの問合せで、回答がなく回答期限も書いていないものは、1日（休日等を除く）を過ぎたら知らせる
  （いつまでに対応するかを連絡し、回答期限に書く）。回答期限を過ぎたものも知らせる。
- 受注者からの質問で回答がないものは、回答待ちとして日数を数える（回答期限を過ぎたら知らせる）。
  回答が業務の工程に響くか、協議・変更が要るかは技術者が判断する。

第1105条第2項（原本 p.3-1-5）：受注者は、設計図書の内容を十分点検し、疑義のある場合は監督職員に報告し、
その指示を受けなければならない。
- 疑義は区分「設計図書の疑義」で書き、指示を受けた日を「回答日」、指示の内容を「回答の内容」に書く。
- 点検して疑義がなかったときは、区分「設計図書の点検（疑義なし）」の行に点検した日と点検した図書を書く。
- どちらの行もなければ、設計図書を点検した記録がないことを知らせる。疑義かどうか、点検が十分かは技術者が判断する。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki
from .holidays import closed_reason

LIST_NAME = "質疑応答.csv"     # drafts/ に置く
OUT_NAME = "質疑応答記録.xlsx"
COLUMNS = ("日付", "区分", "相手", "内容", "回答期限", "回答日", "回答の内容", "打合せ記録簿", "備考")
ASK, ASKED = "受注者から質問", "発注者から問合せ"
DOUBT, CHECKED = "設計図書の疑義", "設計図書の点検（疑義なし）"
KINDS = (ASK, ASKED, DOUBT, CHECKED)
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1111条"
DOC_BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1105条第2項"
WAIT_DAYS = 5  # 質問・疑義の回答・指示をこの日数（休日等を除く）より長く待っていたら知らせる


class InquiriesError(ValueError):
    pass


@dataclass
class Inquiry:
    day: str
    kind: str = ""
    who: str = ""
    text: str = ""
    due: str = ""
    answered: str = ""
    answer: str = ""
    minutes: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.day, self.kind, self.who, self.text, self.due, self.answered, self.answer, self.minutes, self.note]

    @property
    def label(self) -> str:
        return f"{self.day} {self.text[:20]}"

    @property
    def closed(self) -> bool:
        """回答（疑義は指示）の記録がある、または点検して疑義がなかった記録。"""
        return bool(self.answered) or self.kind == CHECKED

    def state(self, today: date) -> str:
        if self.kind == CHECKED:
            return "点検済み（疑義なし）"
        if self.answered:
            return "指示を受けた" if self.kind == DOUBT else "回答済み"
        d = _day(self.due)
        if d and today > d:
            return "回答期限を過ぎている"
        if self.kind == ASKED:
            return "対応中（回答期限あり）" if d else "未対応"
        return "指示待ち" if self.kind == DOUBT else "回答待ち"


@dataclass
class Result:
    path: Path
    items: list[Inquiry]
    created: bool
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def open_items(self) -> list[Inquiry]:
        return [x for x in self.items if not x.closed]


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def business_days(start: date, end: date) -> int:
    """start の翌日から end までの日数（休日等を除く）。end が start 以前なら 0。"""
    n, d = 0, start
    while d < end:
        d += timedelta(days=1)
        if not closed_reason(d):
            n += 1
    return n


def read_list(path: Path) -> list[Inquiry]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("日付") or r.get("内容"):
            out.append(Inquiry(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Inquiry]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in items:
            w.writerow(x.row())


def days_to_answer(x: Inquiry, today: date) -> int | None:
    """回答までの日数（休日等を除く）。回答がなければ今日までの日数。"""
    start = _day(x.day)
    if not start or x.kind == CHECKED:
        return None
    end = _day(x.answered) if x.answered else today
    return business_days(start, end) if end else None


def check(items: list[Inquiry], today: date) -> list[str]:
    notes = []
    for x in items:
        where = f"{x.day or '（日付なし）'} {x.text[:24]}"
        start, due, ans = _day(x.day), _day(x.due), _day(x.answered)
        for label, text, d in (("日付", x.day, start), ("回答期限", x.due, due), ("回答日", x.answered, ans)):
            if text and d is None:
                notes.append(f"{where}: {label}は YYYY-MM-DD で書いてください（{text}）")
        if not x.day:
            notes.append(f"{where}: 日付が空欄です")
        if x.kind not in KINDS:
            notes.append(f"{where}: 区分は {'／'.join(KINDS)} のどれかにしてください（{x.kind}）")
            continue
        if start and ans and ans < start:
            notes.append(f"{where}: 回答日が日付より前です")
        if x.kind == CHECKED:
            if not x.text:
                notes.append(f"{where}: 点検した設計図書（特記仕様書・設計書・図面など）を内容に書いてください")
            if x.answered or x.due:
                notes.append(f"{where}: 疑義がなかった行には回答期限・回答日を書きません。疑義があれば区分を「{DOUBT}」にしてください")
            continue
        if x.answered and not x.answer:
            notes.append(f"{where}: {'指示' if x.kind == DOUBT else '回答'}の内容が空欄です")
        if start and due and due < start:
            notes.append(f"{where}: 回答期限が日付より前です")
        if x.answered:
            continue
        n = business_days(start, today) if start else None
        if due and today > due:
            notes.append(f"{where}: 回答期限（{due.isoformat()}）を過ぎています（{x.kind}）")
        elif x.kind == ASKED and not due and n is not None and n > 1:
            notes.append(f"{where}: 発注者からの問合せに{n}日（休日等を除く）回答していません。1日で対応できないときは、"
                         "いつまでに対応するかを連絡し、回答期限に書く（ワンデーレスポンス。第1111条第5項）")
        elif x.kind == ASK and n is not None and n > WAIT_DAYS and not due:
            notes.append(f"{where}: 質問の回答を{n}日（休日等を除く）待っています。回答の見込みを監督職員に確かめる"
                         "（工程に響くかは技術者が判断する）")
        elif x.kind == DOUBT and n is not None and n > WAIT_DAYS and not due:
            notes.append(f"{where}: 設計図書の疑義を報告して{n}日（休日等を除く）指示を受けていません。指示の見込みを監督職員に確かめる"
                         f"（疑義のある部分は指示を受けてから進める。{DOC_BASIS}）")
    if not any(x.kind in (DOUBT, CHECKED) for x in items):
        notes.append(f"設計図書（特記仕様書・設計書・図面など）を点検した記録がありません。疑義があれば区分「{DOUBT}」で監督職員への報告を、"
                     f"なければ区分「{CHECKED}」で点検した日と図書を書いてください（{DOC_BASIS}）")
    return notes


def doc_check(items: list[Inquiry]) -> tuple[bool, int]:
    """(設計図書を点検した記録があるか, 指示を受けていない疑義の件数)"""
    done = any(x.kind in (DOUBT, CHECKED) for x in items)
    return done, sum(1 for x in items if x.kind == DOUBT and not x.answered)


_HEAD = PatternFill("solid", fgColor="14305A")
_LATE = PatternFill("solid", fgColor="FDE2E2")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "質疑応答の記録"
    ws["A1"] = f"{led.get('業務名') or ''}　質疑応答の記録"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    asked = [x for x in res.open_items if x.kind == ASKED]
    ask = [x for x in res.open_items if x.kind == ASK]
    doubt = [x for x in res.open_items if x.kind == DOUBT]
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{wareki(res.today)}現在　全{len(res.items)}件" \
        f"（発注者からの問合せで未回答 {len(asked)}件、受注者からの質問で回答待ち {len(ask)}件、設計図書の疑義で指示待ち {len(doubt)}件）。" \
        f"日数は休日等（土日・祝日・年末年始）を除く。問合せ等には1日あるいは適切な期限までに対応する（ワンデーレスポンス。{BASIS}第5項）。" \
        f"設計図書の疑義は監督職員に報告し、その指示を受ける（{DOC_BASIS}）"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:L2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 45
    heads = [("No.", 5), ("日付", 15), ("区分", 22), ("相手", 12), ("内容", 36), ("回答期限", 15), ("回答日", 15),
             ("日数", 6), ("状態", 19), ("回答の内容", 32), ("打合せ記録簿", 14), ("備考", 18)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, x in enumerate(res.items, 1):
        st = x.state(res.today)
        vals = [n, _w(x.day), x.kind, x.who, x.text, _w(x.due), _w(x.answered), days_to_answer(x, res.today), st,
                x.answer, x.minutes, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if not x.closed:
            ws.cell(row=4 + n, column=9).fill = _LATE if st.startswith("回答期限を過ぎ") or st == "未対応" else _OPEN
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
        ns.column_dimensions["A"].width = 120
        for r, t in enumerate(res.notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def open_items(project: Path) -> list[Inquiry] | None:
    """回答のない記録。記録の表がなければ None（進み具合・期限・完了検査準備表で使う）。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return [x for x in read_list(path) if not x.closed]
    except (OSError, UnicodeDecodeError, csv.Error):
        return None


def doc_status(project: Path) -> tuple[bool, int] | None:
    """設計図書の点検の記録（doc_check）。記録の表がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return doc_check(read_list(path))
    except (OSError, UnicodeDecodeError, csv.Error):
        return None


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        write_list(path, [])
    items = read_list(path)
    items.sort(key=lambda x: (_day(x.day) or date.max))
    res = Result(path, items, created, check(items, today), today)
    out = write_excel(res, led, project / "output" / OUT_NAME, draft)
    res.path = out
    return res
