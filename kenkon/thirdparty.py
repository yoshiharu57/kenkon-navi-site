"""第三者被害のおそれと応急措置の記録（python -m kenkon thirdparty、画面の「第三者被害・応急措置の記録を作る」）。

道路橋定期点検要領（令和6年3月 国土交通省道路局）：
- 道路利用者への影響や第三者被害予防等の観点から、点検時点で応急措置を行った場合には、その措置後の状態に
  対して技術的な評価を行い区分すればよい。うき・剥離や腐食片・塗膜片等に対して定期点検の際に応急的に措置を
  実施することが望ましいこともある（5. 健全性の診断の区分の決定）。
- 腐食片やコンクリート片の落下、付属物等の脱落などで第三者被害が生じる恐れがある場合は、速やかに応急措置等が
  行われることが一般的であり、ABC の評価には考慮されない（同 解説）。
- 様式3の特記事項には、応急措置の実施の有無を記載し、応急措置の実施の有無も考慮した上で、次回定期点検までの
  第三者被害の発生の可能性について、措置が必要であるかどうかをあわせて記録する（付録 記録様式の記入要領）。

橋ごとに、第三者被害のおそれのある箇所と応急措置・監督職員への報告を1件ずつ記録する。
- 記録は drafts/第三者被害の記録.csv（画面の「編集」で直す）。なければ見出しだけの表を作る。記録は技術者が書く。
- 応急措置をしていない箇所で監督職員への報告日がないもの、措置日の抜け、措置の要否の抜け、点検データにない
  橋梁名、記録のある橋で様式3の特記事項が空欄のものを知らせる。
- 区分（案）が IV の橋と、技術的な評価（案）に C がある橋を「報告の要否を確かめる橋」に並べる。区分も、
  報告の要否も技術者が決める（AI は決めない）。
"""

from __future__ import annotations

import csv
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki
from .inquiries import business_days

LIST_NAME = "第三者被害の記録.csv"   # drafts/ に置く
OUT_NAME = "第三者被害・応急措置の記録.xlsx"
COLUMNS = ("橋梁名", "発見日", "部位・部材番号", "状態", "応急措置", "措置日", "措置後の状態",
           "監督職員への報告日", "次回点検までの措置の要否", "備考")
NOT_DONE = ("", "なし", "無", "未実施", "未", "できなかった", "実施できず")
BASIS = "道路橋定期点検要領（令和6年3月 国土交通省道路局）"


@dataclass
class Record:
    bridge: str
    found: str = ""
    part: str = ""
    state: str = ""
    measure: str = ""
    measured: str = ""
    after: str = ""
    reported: str = ""
    need: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.bridge, self.found, self.part, self.state, self.measure, self.measured, self.after,
                self.reported, self.need, self.note]

    @property
    def done(self) -> bool:
        """応急措置をしたか（「なし」「未実施」などは、していない）。"""
        return self.measure.strip() not in NOT_DONE

    @property
    def open(self) -> bool:
        """技術者の対応が残っているか：応急措置をしておらず報告もない、または措置の要否が空欄。"""
        return (not self.done and not self.reported) or not self.need

    def status(self) -> str:
        if self.done:
            return "応急措置済み" if self.measured else "応急措置済み（措置日なし）"
        return "措置なし・報告済み" if self.reported else "措置なし・未報告"


@dataclass
class Watch:
    """報告の要否を確かめる橋（区分（案）IV、または技術的な評価（案）に C）。"""
    bridge: str
    draft: str
    c_parts: list[str]
    confirmed: str
    reported: str


@dataclass
class Result:
    path: Path
    records: list[Record]
    created: bool
    watch: list[Watch] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    @property
    def open_records(self) -> list[Record]:
        return [r for r in self.records if r.open]


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_list(path: Path) -> list[Record]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("橋梁名") or r.get("部位・部材番号") or r.get("状態"):
            out.append(Record(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, records: list[Record]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in records:
            w.writerow(x.row())


def _inspections(project: Path) -> tuple[dict[str, object], list[str]]:
    """点検データ（橋梁名 → Inspection）。読めないファイルは確認事項にする。"""
    from . import bridge
    out, notes = {}, []
    for f in bridge.data_files(project):
        try:
            insp = bridge.load(f)
        except Exception as e:  # 点検データの誤りは「点検調書」の作成で直す
            notes.append(f"bridge/{f.name} を読めませんでした（{e}）。点検データを直してください")
            continue
        name = str(insp.bridge.get("橋梁名") or "").strip()
        if name and name != bridge.PLACEHOLDER:
            out[name] = insp
    return out, notes


def _has_special_notes(insp) -> bool:
    return bool(str(insp.special_notes or "").strip() or any(str(c.special_notes or "").strip() for c in insp.components))


def watch_list(insps: dict[str, object], records: list[Record]) -> list[Watch]:
    from .bridge import normalize_soundness
    out = []
    for name, insp in insps.items():
        c_parts = [c.name for c in insp.components if "C" in c.evaluation.values()]
        if insp.soundness_draft != "IV" and not c_parts:
            continue
        fin = normalize_soundness(insp.final.get("健全性の診断の区分")) if insp.final.get("確定者") else None
        days = sorted(d for d in (_day(r.reported) for r in records if r.bridge == name) if d)
        out.append(Watch(name, insp.soundness_draft or "", c_parts, fin or "未確定", days[-1].isoformat() if days else ""))
    return out


def check(records: list[Record], insps: dict[str, object], watch: list[Watch], today: date) -> list[str]:
    notes = []
    for x in records:
        where = f"{x.bridge or '（橋梁名なし）'} {x.part or x.state[:16]}"
        found, measured, reported = _day(x.found), _day(x.measured), _day(x.reported)
        for label, text, d in (("発見日", x.found, found), ("措置日", x.measured, measured), ("監督職員への報告日", x.reported, reported)):
            if text and d is None:
                notes.append(f"{where}: {label}は YYYY-MM-DD で書いてください（{text}）")
        if not x.bridge:
            notes.append(f"{where}: 橋梁名が空欄です")
        elif insps and x.bridge not in insps:
            notes.append(f"{where}: 橋梁名「{x.bridge}」の点検データ（bridge/*.yaml）がありません（橋梁名を点検データとそろえる）")
        if not x.found:
            notes.append(f"{where}: 発見日が空欄です")
        if not x.state:
            notes.append(f"{where}: 状態（うき・剥離、腐食片、付属物のゆるみなど、第三者被害のおそれの内容）が空欄です")
        if found and measured and measured < found:
            notes.append(f"{where}: 措置日が発見日より前です")
        if found and reported and reported < found:
            notes.append(f"{where}: 監督職員への報告日が発見日より前です")
        if x.done and not x.measured:
            notes.append(f"{where}: 応急措置（{x.measure}）の措置日が空欄です")
        if x.done and not x.after:
            notes.append(f"{where}: 措置後の状態が空欄です（区分は措置後の状態に対して決める。{BASIS} 5.）")
        if not x.done and not x.reported:
            n = business_days(found, today) if found else None
            since = f"発見から{n}日（休日等を除く）。" if n else ""
            notes.append(f"{where}: 第三者被害のおそれがあり、応急措置をしていません。{since}速やかに監督職員に報告し、"
                         "報告日を書いてください（道路管理者の措置が必要か）")
        if not x.need:
            notes.append(f"{where}: 次回定期点検までの措置の要否が空欄です（応急措置の有無も考慮して技術者が書く。様式3 特記事項）")
    for name in sorted({x.bridge for x in records if x.bridge in insps}):
        if not _has_special_notes(insps[name]):
            notes.append(f"{name}: 第三者被害の記録がありますが、点検データの特記事項（様式3：第三者被害の可能性に対する"
                         "応急措置の実施の有無等）が空欄です")
    for w in watch:
        if w.draft == "IV" and not w.reported:
            notes.append(f"{w.bridge}: 区分（案）が IV です。直ちに主任技術者に伝え、監督職員への報告の要否を確かめてください"
                         "（報告したらこの記録に1行足して報告日を書く。区分は技術者が決める）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_LATE = PatternFill("solid", fgColor="FDE2E2")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def _heads(ws, row: int, heads) -> None:
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[row].height = 30


def _page(ws, title_rows: str) -> None:
    ws.print_title_rows = title_rows
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "第三者被害・応急措置"
    ws["A1"] = f"{led.get('業務名') or ''}　第三者被害のおそれと応急措置の記録"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    unreported = [x for x in res.records if not x.done and not x.reported]
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{wareki(res.today)}現在　全{len(res.records)}件" \
        f"（応急措置済み {sum(1 for x in res.records if x.done)}件、措置なし・未報告 {len(unreported)}件）。" \
        f"第三者被害の可能性のあるうき・剥離部や腐食片などの除去、付属物等の取付状態の改善などの応急措置の実施の有無と、" \
        f"次回定期点検までの措置の要否を記録する（{BASIS} 5.・様式3 特記事項）。措置の要否は技術者が書く"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:L2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 42
    _heads(ws, 4, [("No.", 5), ("橋梁名", 16), ("発見日", 15), ("部位・部材番号", 16), ("状態", 28), ("応急措置", 24),
                   ("措置日", 15), ("措置後の状態", 22), ("監督職員への報告日", 17), ("記録の状態", 16),
                   ("次回点検までの措置の要否", 24), ("備考", 16)])
    for n, x in enumerate(res.records, 1):
        st = x.status()
        vals = [n, x.bridge, _w(x.found), x.part, x.state, x.measure, _w(x.measured), x.after, _w(x.reported), st,
                x.need, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if st == "措置なし・未報告":
            ws.cell(row=4 + n, column=10).fill = _LATE
        elif "措置日なし" in st:
            ws.cell(row=4 + n, column=10).fill = _OPEN
        if not x.need:
            ws.cell(row=4 + n, column=11).fill = _OPEN
    ws.freeze_panes = "A5"
    _page(ws, "4:4")

    ws2 = wb.create_sheet("報告の要否を確かめる橋")
    ws2["A1"] = "報告の要否を確かめる橋（区分（案）IV、または技術的な評価（案）に C）"
    ws2["A1"].font = Font(name="游ゴシック", bold=True, size=12)
    ws2["A2"] = "区分（案）と評価（案）は点検データの値。区分の確定と、監督職員・道路管理者への報告の要否は技術者が決める。"
    ws2["A2"].font = _F
    _heads(ws2, 4, [("No.", 5), ("橋梁名", 18), ("区分（案）", 10), ("技術的な評価（案）に C", 30),
                    ("区分（確定）", 12), ("監督職員への報告日（記録）", 18)])
    for n, w in enumerate(res.watch, 1):
        vals = [n, w.bridge, w.draft, "、".join(w.c_parts), w.confirmed, _w(w.reported)]
        for c, v in enumerate(vals, 1):
            cell = ws2.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if w.draft == "IV" and not w.reported:
            ws2.cell(row=4 + n, column=6).fill = _LATE
    if not res.watch:
        ws2.cell(row=5, column=2, value="該当する橋はありません").font = _F
    _page(ws2, "4:4")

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


def open_count(project: Path) -> int | None:
    """対応が残っている記録の件数。記録の表がなければ None（進み具合・完了検査準備表で使う）。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return sum(1 for x in read_list(path) if x.open)
    except (OSError, UnicodeDecodeError, csv.Error):
        return None


def iv_drafts(project: Path) -> list[str]:
    """区分（案）が IV の橋（記録の表がないときの進み具合で使う）。"""
    insps, _ = _inspections(Path(project))
    return [name for name, insp in insps.items() if insp.soundness_draft == "IV"]


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    if created:
        write_list(path, [])
    records = read_list(path)
    records.sort(key=lambda x: (x.bridge, _day(x.found) or date.max))
    insps, notes = _inspections(project)
    watch = watch_list(insps, records)
    res = Result(path, records, created, watch, notes + check(records, insps, watch, today), today)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
