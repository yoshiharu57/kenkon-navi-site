"""事故・臨機の措置・一時中止・不当介入の記録と安全確認表（python -m kenkon incidents、画面の「事故・一時中止等の記録を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）
- 第1132条第8項：屋外の作業中に事故等が発生した場合は、直ちに監督職員に報告し、監督職員が指示する様式で
  事故報告書を速やかに提出する。指示があれば従う
- 第1133条第1項：災害防止等のため必要なときは臨機の措置をとり、その内容をすみやかに監督職員に報告する
- 第1124条：発注者は業務の全部又は一部を一時中止させることができる。屋外の現場の保全は監督職員の指示に従う（第3項）
- 第1132条第1項〜第7項：屋外で作業するときの安全の確保（安全確認表のシートにする）
- 第1137条（原本 p.3-1-23）：暴力団員等による不当介入を受けた場合は断固として拒否し、受けた時点で速やかに警察に
  通報し、捜査上必要な協力を行う（下請負人等が受けたことを認知した場合も同様。第1項）。通報・協力を行った場合は
  速やかにその内容を発注者に報告する（第2項）。工程に遅れが生じる等の被害が生じた場合は発注者と協議する（第4項）

- 記録は drafts/事故・中止等の記録.csv（画面の「編集」で書く）。なければ見出しだけの表を作る。記録は技術者が書く。
- 報告までの日数・一時中止の日数はプログラムが数える（暦日）。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "事故・中止等の記録.csv"     # drafts/ に置く
OUT_NAME = "事故・中止等の記録.xlsx"
POLICE = "警察への通報日"
COLUMNS = ("日付", "種類", "場所", "内容", POLICE, "監督職員への報告日", "報告書の提出日", "監督職員の指示", "再開日", "備考")
ACCIDENT, MEASURE, SUSPEND, INTERFERENCE = "事故", "臨機の措置", "一時中止", "不当介入"
KINDS = (ACCIDENT, MEASURE, SUSPEND, INTERFERENCE)
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1124条・第1132条・第1133条・第1137条"

# 第1132条から：屋外で作業する前に確かめること（安全確認表）
SAFETY = (
    ("第1132条第1項第1号", "「土木工事安全施工技術指針」（国土交通省 平成29年3月）を参考に現場管理を行い、災害の防止を図る"),
    ("第1132条第1項第2号", "同じ現場で別の業務・工事が行われる場合は、相互に協調して業務を行う"),
    ("第1132条第1項第3号", "施設等の管理者の許可なく、流水・水陸交通の妨害や公衆の迷惑となる行為・作業をしない"),
    ("第1132条第2項", "特記仕様書に定めがある場合は、所轄警察署・道路管理者・鉄道事業者・河川管理者・労働基準監督署等と緊密に連絡を取る"),
    ("第1132条第3項", "使用人等に安全教育を徹底し、指導・監督する"),
    ("第1132条第4項", "労働安全衛生法等の関係法令に基づく措置を講じておく"),
    ("第1132条第5項第1号", "建設工事公衆災害防止対策要綱（令和元年9月2日 国土交通省告示第496号）を守り、災害の防止に努める"),
    ("第1132条第5項第2号", "伐採した立木等を野焼きしない（処分は関係法令・関係官公署の指導に従う）"),
    ("第1132条第5項第3号", "喫煙等の場所を指定し、指定場所以外での火気の使用を禁止する"),
    ("第1132条第5項第4号", "ガソリン・塗料等の可燃物を使う場合は、火気使用禁止の標示を行い、周辺を整理する"),
    ("第1132条第5項第5号", "関係者以外の立ち入りを禁止する場合は、仮囲い・ロープ等で囲い、立入禁止の標示をする"),
    ("第1132条第6項", "爆発物等の危険物を使う場合は、関係法令を守り、関係官公署の指導に従って防止の措置を講じる"),
    ("第1132条第7項", "豪雨・豪雪・出水・地震・落雷等に備えて防災体制を確立する。災害時は第三者と使用人等の安全を確保する"),
    ("第1132条第8項", "事故等が起きたときの連絡先（監督職員）と連絡の手順を作業者が知っている"),
)


@dataclass
class Event:
    no: int
    day: date | None
    kind: str
    place: str
    what: str
    police: date | None
    reported: date | None
    report_doc: date | None
    order: str
    resumed: date | None
    note: str

    @property
    def days_to_report(self) -> int | None:
        return (self.reported - self.day).days if self.day and self.reported else None

    def stopped_days(self, today: date) -> int | None:
        """一時中止の日数（中止の日から再開の前日まで。再開していなければ今日まで）。"""
        if self.kind != SUSPEND or not self.day:
            return None
        return ((self.resumed or today) - self.day).days

    @property
    def open(self) -> bool:
        """報告・報告書の記録が足りない（一時中止は再開していない）。"""
        if self.kind == ACCIDENT:
            return not (self.reported and self.report_doc)
        if self.kind == MEASURE:
            return not self.reported
        if self.kind == SUSPEND:
            return not self.resumed
        if self.kind == INTERFERENCE:
            return not (self.police and self.reported)
        return True


@dataclass
class Result:
    path: Path
    events: list[Event]
    created: bool
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def open(self) -> list[Event]:
        return [e for e in self.events if e.open]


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


def load(path: Path, notes: list[str]) -> list[Event]:
    out = []
    for n, r in enumerate(_read(path), 1):
        w = f"記録{n}"
        out.append(Event(n, _day(r.get("日付", ""), w + "の日付", notes), r.get("種類", ""), r.get("場所", ""),
                         r.get("内容", ""), _day(r.get(POLICE, ""), w + "の" + POLICE, notes),
                         _day(r.get("監督職員への報告日", ""), w + "の報告日", notes),
                         _day(r.get("報告書の提出日", ""), w + "の報告書の提出日", notes), r.get("監督職員の指示", ""),
                         _day(r.get("再開日", ""), w + "の再開日", notes), r.get("備考", "")))
    return out


def check(events: list[Event], today: date) -> list[str]:
    notes = []
    for e in events:
        w = f"記録{e.no}（{e.kind or '種類 空欄'}{'・' + wareki(e.day) if e.day else ''}）"
        if not e.day:
            notes.append(f"{w}：日付が空欄です")
        if not e.what:
            notes.append(f"{w}：内容が空欄です")
        if e.kind not in KINDS:
            notes.append(f"{w}：種類は {'／'.join(KINDS)} のいずれかを書いてください")
        if e.day and e.reported and e.reported < e.day:
            notes.append(f"{w}：監督職員への報告日が日付より前です")
        if e.kind == ACCIDENT:
            if not e.reported:
                notes.append(f"{w}：事故等が発生した場合は、直ちに監督職員に報告する（第1132条第8項）。報告日を書いてください")
            if not e.report_doc:
                notes.append(f"{w}：監督職員が指示する様式で事故報告書を速やかに提出する（第1132条第8項）。提出日を書いてください")
            elif e.day and e.report_doc < e.day:
                notes.append(f"{w}：事故報告書の提出日が日付より前です")
        if e.kind == INTERFERENCE:
            if not e.police:
                notes.append(f"{w}：暴力団員等による不当介入は断固として拒否し、受けた時点で速やかに警察に通報する"
                             "（下請負人等が受けたことを知った場合も同じ。第1137条第1項）。警察への通報日を書いてください")
            elif e.day and e.police < e.day:
                notes.append(f"{w}：警察への通報日が日付より前です")
            if not e.reported:
                notes.append(f"{w}：警察への通報・捜査への協力を行ったときは、速やかにその内容を発注者に報告する"
                             "（第1137条第2項）。監督職員への報告日を書いてください")
            notes.append(f"{w}：不当介入で工程に遅れが生じる等の被害が生じたときは、発注者と協議する（第1137条第4項）。"
                         "協議したら「打合せ記録簿」に残し、履行期間の変更が必要か確かめてください（「履行期間の変更を整理する」）")
        if e.kind == MEASURE and not e.reported:
            notes.append(f"{w}：臨機の措置をとったときは、その内容をすみやかに監督職員に報告する（第1133条第1項）。報告日を書いてください")
        if e.kind == SUSPEND:
            if not e.order:
                notes.append(f"{w}：一時中止の間の屋外の現場の保全は、監督職員の指示に従う（第1124条第3項）。指示を書いてください")
            if e.day and e.resumed and e.resumed < e.day:
                notes.append(f"{w}：再開日が中止の日より前です")
            days = e.stopped_days(today)
            if days is not None:
                notes.append(f"{w}：一時中止 {days}日" + ("（再開済み）" if e.resumed else "（中止中）")
                             + "。履行期間の変更が必要か確かめてください（第1123条。「履行期間の変更を整理する」）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_WARN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def _head(ws, row: int, heads) -> None:
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w


def _print(ws, title_rows: str) -> None:
    ws.print_title_rows = title_rows
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "事故・中止等の記録"
    ws["A1"] = f"{led.get('業務名') or ''}　事故・臨機の措置・一時中止・不当介入の記録"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{BASIS}。" \
        f"全{len(res.events)}件（報告・通報・報告書の記録が足りないもの、中止中のもの {len(res.open)}件）。日数は暦日で数えた"
    ws["A2"].font = _RED if draft else _F
    _head(ws, 4, [("No.", 5), ("日付", 15), ("種類", 11), ("場所", 16), ("内容", 34), ("警察への通報日", 15), ("報告日", 15), ("報告まで", 9),
                  ("報告書の提出日", 15), ("監督職員の指示", 26), ("再開日", 15), ("中止の日数", 10), ("備考", 18)])
    d = lambda x: wareki(x) if x else ""  # noqa: E731
    for i, e in enumerate(res.events, 5):
        days, stop = e.days_to_report, e.stopped_days(res.today)
        vals = [e.no, d(e.day), e.kind or "[要確認：種類]", e.place, e.what,
                d(e.police) if e.kind == INTERFERENCE else "", d(e.reported),
                f"{days}日" if days is not None else "", d(e.report_doc) if e.kind == ACCIDENT else "", e.order,
                d(e.resumed) if e.kind == SUSPEND else "",
                (f"{stop}日" + ("" if e.resumed else "（中止中）")) if stop is not None else "", e.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if e.kind in (ACCIDENT, MEASURE, INTERFERENCE) and not e.reported:
            ws.cell(row=i, column=7).fill = _NG
        if e.kind == INTERFERENCE and not e.police:
            ws.cell(row=i, column=6).fill = _NG
        if e.kind == ACCIDENT and not e.report_doc:
            ws.cell(row=i, column=9).fill = _NG
        if e.kind == SUSPEND and not e.resumed:
            ws.cell(row=i, column=12).fill = _WARN
        if e.kind not in KINDS:
            ws.cell(row=i, column=3).font = _RED
    if not res.events:
        ws.cell(row=5, column=1, value="事故・臨機の措置・一時中止・不当介入の記録はありません（drafts/事故・中止等の記録.csv に書く）").font = _F
    ws.freeze_panes = "A5"
    _print(ws, "4:4")

    sc = wb.create_sheet("安全確認表")
    sc["A1"] = f"{led.get('業務名') or ''}　屋外作業の安全確認表"
    sc["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    sc["A2"] = "屋外で作業する前に、主任技術者・現場の責任者が確かめて「確認」欄に記入する（栃木県 業務委託共通仕様書 第1132条から。" \
               "特記仕様書に定めがあればそれも加える）"
    sc["A2"].font = _F
    _head(sc, 4, [("No.", 5), ("根拠", 20), ("確かめること", 90), ("確認", 10), ("確認日・確認者", 22)])
    for i, (basis, text) in enumerate(SAFETY, 5):
        for c, v in enumerate([i - 4, basis, text, "", ""], 1):
            cell = sc.cell(row=i, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
    _print(sc, "4:4")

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


def _add_columns(path: Path) -> bool:
    """前の版で作った表に新しい列（警察への通報日）を足す（書いた記録はそのまま）。足したら True。"""
    try:
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp932")
        head = next(csv.reader(text.splitlines()), [])
        if not head or POLICE in [h.strip() for h in head]:
            return False
        rows = _read(path)
    except (OSError, UnicodeDecodeError, csv.Error):
        return False
    extra = [h.strip() for h in head if h.strip() and h.strip() not in COLUMNS]  # 技術者が足した列も残す
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(COLUMNS) + extra, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return True


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
            csv.writer(f).writerow(COLUMNS)
    notes: list[str] = []
    if not created and _add_columns(path):
        notes.append(f"記録の表に「{POLICE}」の列を足しました（不当介入を記録するため。第1137条）")
    events = load(path, notes)
    notes += check(events, today)
    res = Result(Path(), events, created, notes, today)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res


def open_items(project: Path) -> list[Event] | None:
    """報告・報告書の記録が足りない事故・臨機の措置、通報・報告の記録が足りない不当介入と、再開していない一時中止。記録がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return [e for e in load(path, []) if e.open]
    except (OSError, UnicodeDecodeError, csv.Error):
        return None
