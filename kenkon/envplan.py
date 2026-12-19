"""環境調査の調査計画と実施状況（python -m kenkon envplan、画面の「調査計画と実施状況を作る」）。

調査項目（分類群）ごとに、調査時期（季節）・予定期間・地点・手法・調査努力量を表にし（standards/environment の
「1. 調査計画」）、確認記録（env/observations.csv）と突き合わせて実施状況を一覧にする。

- 計画は drafts/調査計画.csv（画面の「編集」で直す）。なければ、確認記録の分類群×調査時期、
  それもなければ業務台帳の業務内容の季節（備考の「春夏秋冬」など）からひな形を作る。書いた計画は書き換えない。
- 実施したかは、技術者が書いた「実施日」か、確認記録にその調査時期・分類群の記録があるかで見る。
  計画の地点のうち記録がない地点は知らせる（確認種がなかった地点もあるので、技術者が確かめる）。
- 予定期間を過ぎても実施の記録がない調査、計画にない調査時期・分類群の記録を知らせる。
  次の調査の開始日は、進み具合の期限に出る。調査時期・手法・地点は特記仕様書に従い、技術者が決める。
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

LIST_NAME = "調査計画.csv"     # drafts/ に置く
OUT_NAME = "調査計画と実施状況.xlsx"
OBS_FILE = Path("env") / "observations.csv"
COLUMNS = ("分類群", "調査時期", "開始", "終了", "地点", "手法", "調査努力量", "実施日", "備考")
SEASONS = (("春", "春季"), ("夏", "夏季"), ("秋", "秋季"), ("冬", "冬季"))
DONE, LATE, NOW, LATER, UNKNOWN = "実施済み", "予定期間を過ぎた（記録なし）", "予定期間中", "これから", "期間未定"


class EnvPlanError(ValueError):
    pass


@dataclass
class Plan:
    group: str
    season: str
    begin: str = ""
    end: str = ""
    sites: str = ""
    method: str = ""
    effort: str = ""
    done: str = ""
    note: str = ""
    # 突き合わせの結果
    state: str = ""
    found_sites: list[str] = field(default_factory=list)
    missing_sites: list[str] = field(default_factory=list)
    records: int = 0

    def row(self) -> list[str]:
        return [self.group, self.season, self.begin, self.end, self.sites, self.method, self.effort, self.done, self.note]

    @property
    def site_list(self) -> list[str]:
        return [s for s in re.split(r"[、,，・\s]+", self.sites) if s and s != "全地点"]

    @property
    def start_day(self) -> date | None:
        return _day(self.begin)

    @property
    def end_day(self) -> date | None:
        return _day(self.end)


@dataclass
class Result:
    path: Path
    plans: list[Plan]
    created: bool
    notes: list[str] = field(default_factory=list)
    extra: list[tuple[str, str, int]] = field(default_factory=list)   # 計画にない（調査時期, 分類群, 記録数）

    @property
    def late(self) -> list[Plan]:
        return [p for p in self.plans if p.state == LATE]


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_plan(path: Path) -> list[Plan]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("分類群") or r.get("調査時期"):
            out.append(Plan(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_plan(path: Path, plans: list[Plan]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for p in plans:
            w.writerow(p.row())


def read_observations(project: Path) -> list[dict]:
    path = Path(project) / OBS_FILE
    if not path.exists():
        return []
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    rows = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get("和名") or r.get("分類群"):
            rows.append(r)
    return rows


def _season_order(s: str) -> int:
    return next((i for i, (c, _) in enumerate(SEASONS) if c in s), 9)


def seed(led, obs: list[dict]) -> list[Plan]:
    """計画のひな形：確認記録の分類群×調査時期（地点は記録のある地点）、なければ業務台帳の季節。"""
    if obs:
        combos: dict[tuple[str, str], set[str]] = {}
        for r in obs:
            combos.setdefault((r.get("分類群", ""), r.get("調査時期", "")), set()).add(r.get("地点", ""))
        keys = sorted(combos, key=lambda k: (k[0], _season_order(k[1]), k[1]))
        return [Plan(g, s, sites="、".join(sorted(x for x in combos[(g, s)] if x))) for g, s in keys]
    out = []
    for w in led.get("業務内容") or []:
        if not isinstance(w, dict) or not w.get("項目"):
            continue
        text = f"{w.get('備考') or ''}{w.get('単位') or ''}"
        seasons = [name for c, name in SEASONS if c in text]
        for s in seasons or [""]:
            out.append(Plan(str(w["項目"]), s))
    return out


def evaluate(plans: list[Plan], obs: list[dict], today: date) -> tuple[list[str], list[tuple[str, str, int]]]:
    notes = []
    for p in plans:
        where = f"{p.group}・{p.season or '（調査時期なし）'}"
        recs = [r for r in obs if r.get("分類群") == p.group and r.get("調査時期") == p.season]
        p.records = len(recs)
        have = sorted({r.get("地点", "") for r in recs if r.get("地点")})
        p.found_sites = have
        p.missing_sites = [s for s in p.site_list if s not in have]
        b, e = p.start_day, p.end_day
        for label, text, d in (("開始", p.begin, b), ("終了", p.end, e), ("実施日", p.done, _day(p.done))):
            if text and d is None:
                notes.append(f"{where}: {label}は YYYY-MM-DD で書いてください（{text}）")
        if b and e and e < b:
            notes.append(f"{where}: 終了が開始より前です")
        if p.done or recs:
            p.state = DONE
            if recs and p.missing_sites:
                notes.append(f"{where}: 計画の地点のうち確認記録がない地点：{'、'.join(p.missing_sites)}"
                             "（調査をしたか、確認種がなかったかを技術者が確かめる）")
            dd = _day(p.done)
            if dd and (b and dd < b or e and dd > e):
                notes.append(f"{where}: 実施日（{p.done}）が予定期間（{p.begin}〜{p.end}）の外です")
        elif e and today > e:
            p.state = LATE
            notes.append(f"{where}: 予定期間（{p.end}まで）を過ぎましたが、実施日も確認記録もありません")
        elif b and e and b <= today <= e:
            p.state = NOW
        elif b or e:
            p.state = LATER
        else:
            p.state = UNKNOWN
        if not (p.begin and p.end):
            notes.append(f"{where}: 予定期間（開始・終了）が空欄です")
        if not p.method:
            notes.append(f"{where}: 手法が空欄です")
        if not p.group or not p.season:
            notes.append(f"{where}: 分類群・調査時期のどちらかが空欄です")
    planned = {(p.season, p.group) for p in plans}
    extra: dict[tuple[str, str], int] = {}
    for r in obs:
        k = (r.get("調査時期", ""), r.get("分類群", ""))
        if k not in planned:
            extra[k] = extra.get(k, 0) + 1
    for (s, g), n in sorted(extra.items()):
        notes.append(f"計画にない調査時期・分類群の確認記録：{g}・{s}（{n}件）。計画に足すか、記録の調査時期・分類群の書き方を計画とそろえる")
    return notes, [(s, g, n) for (s, g), n in sorted(extra.items())]


_HEAD = PatternFill("solid", fgColor="14305A")
_FILL = {DONE: PatternFill("solid", fgColor="E8F3EA"), LATE: PatternFill("solid", fgColor="FDE2E2"),
         NOW: PatternFill("solid", fgColor="FFF4E0")}
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def _head(ws, row: int, heads: list[tuple[str, int]]) -> None:
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w


def _page(ws) -> None:
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def write_excel(res: Result, led, out: Path, draft: bool = True, today: date | None = None) -> Path:
    today = today or date.today()
    wb = Workbook()
    ws = wb.active
    ws.title = "調査計画と実施状況"
    ws["A1"] = f"{led.get('業務名') or ''}　調査計画と実施状況"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    done = sum(1 for p in res.plans if p.state == DONE)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{wareki(today)}現在　" \
        f"計画 {len(res.plans)}件（実施済み {done}件、予定期間を過ぎた（記録なし） {len(res.late)}件）。" \
        "実施済みは実施日か確認記録（env/observations.csv）の有無で判定。調査時期・手法・地点は特記仕様書に従い技術者が決める"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:L2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    heads = [("No.", 5), ("分類群", 12), ("調査時期", 9), ("予定期間", 31), ("地点", 18), ("手法", 22), ("調査努力量", 16),
             ("実施日", 15), ("状態", 17), ("記録", 6), ("記録がない地点", 16), ("備考", 22)]
    _head(ws, 4, heads)
    for n, p in enumerate(res.plans, 1):
        span = f"{_w(p.begin)}〜{_w(p.end)}" if (p.begin or p.end) else ""
        vals = [n, p.group, p.season, span, p.sites, p.method, p.effort, _w(p.done), p.state, p.records,
                "、".join(p.missing_sites) if p.state == DONE else "", p.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if p.state in _FILL:
            ws.cell(row=4 + n, column=9).fill = _FILL[p.state]
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    _page(ws)

    # 分類群×調査時期の早見表
    ms = wb.create_sheet("早見表")
    ms["A1"] = "分類群×調査時期（○ 実施済み、× 予定期間を過ぎた、△ 予定期間中、－ これから・期間未定、空欄は計画なし）"
    ms["A1"].font = Font(name="游ゴシック", bold=True, size=11)
    groups = sorted({p.group for p in res.plans})
    seasons = sorted({p.season for p in res.plans}, key=lambda s: (_season_order(s), s))
    _head(ms, 3, [("分類群", 14)] + [(s or "（なし）", 10) for s in seasons])
    mark = {DONE: "○", LATE: "×", NOW: "△", LATER: "－", UNKNOWN: "－"}
    for r, g in enumerate(groups, 4):
        ms.cell(row=r, column=1, value=g).border = _BOX
        for c, s in enumerate(seasons, 2):
            p = next((x for x in res.plans if x.group == g and x.season == s), None)
            cell = ms.cell(row=r, column=c, value=mark.get(p.state, "") if p else "")
            cell.border, cell.alignment = _BOX, Alignment(horizontal="center")
            if p and p.state in _FILL:
                cell.fill = _FILL[p.state]
    _page(ms)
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


def load(project: Path, led, today: date | None = None) -> Result | None:
    """計画があれば突き合わせた結果（進み具合・期限・完了検査準備表で使う）。計画がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    plans = read_plan(path)
    notes, extra = evaluate(plans, read_observations(project), today or date.today())
    return Result(path, plans, False, notes, extra)


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    path = project / "drafts" / LIST_NAME
    obs = read_observations(project)
    created = False
    if path.exists():
        plans = read_plan(path)
    else:
        plans = seed(led, obs)
        if not plans:
            raise EnvPlanError("業務台帳の業務内容も確認記録もないため、調査計画のひな形を作れません。"
                               f"drafts/{LIST_NAME} を作り、{'・'.join(COLUMNS)} を書いてください")
        write_plan(path, plans)
        created = True
    notes, extra = evaluate(plans, obs, today)
    res = Result(path, plans, created, notes, extra)
    out = project / "output" / OUT_NAME
    write_excel(res, led, out, draft, today)
    res.path = out
    return res
