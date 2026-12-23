"""業務計画書の記載事項チェック（python -m kenkon plancheck、画面の「業務計画書の記載事項を確かめる」）。

栃木県 業務委託共通仕様書（令和2年度版）第1112条の記載事項（11項目）と、あわせて書くことになっている内容
（個人情報の取扱い・安全等の確保・行政情報流出防止対策、照査技術者と照査計画、個人情報の管理体制、
地元関係者からの質疑への対応と連絡体制など）が、業務計画書の下書きにあるかを機械的に調べる。

- 見出しと言葉があるかを見るだけで、内容が足りているかは判断しない（判断は主任技術者が行う）。
- 業務名・体制の氏名・打合せ回数は業務台帳と照らし合わせる。
- 業務台帳の業務内容が道路編・河川編の設計種別や環境調査の調査種別（環境影響評価・河川水辺環境調査）に当たるときは、
  その条の業務内容（各条の第2項）の項目と条の番号が業務計画書にあるかを種別ごとに見る（業務内容の確認 roadwork と同じ写し）。
  条件つきの項目は抜けに数えず、行うかを確かめるよう示す。業務内容は特記仕様書による。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT_NAME = "業務計画書_記載事項チェック.xlsx"
FOUND, MISSING, NA = "あり", "見当たらない", "対象外"
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1112条"
_PENDING = re.compile(r"\[要確認[^\]]*\]")

# 第1112条の記載事項：（名称, 見出しに含む言葉, 見出しに含まない言葉）
ITEMS = (
    ("業務概要", ("概要",), ()),
    ("実施方針", ("方針",), ()),
    ("業務工程", ("工程",), ()),
    ("業務組織計画", ("組織", "実施体制"), ()),
    ("打合せ計画", ("打合せ", "打ち合わせ"), ()),
    ("成果品の品質を確保するための計画", ("品質",), ()),
    ("成果品の内容、部数", ("成果品", "部数"), ("品質",)),
    ("使用する主な図書及び基準", ("図書", "基準"), ()),
    ("連絡体制（緊急時含む）", ("連絡体制", "連絡"), ()),
    ("使用する主な機器", ("機器",), ()),
    ("その他", ("その他",), ()),
)


@dataclass
class Row:
    group: str
    name: str
    basis: str
    state: str
    detail: str


@dataclass
class Result:
    path: Path
    plan: Path | None
    rows: list[Row]
    pending: int
    notes: list[str] = field(default_factory=list)

    def count(self, state: str) -> int:
        return sum(1 for r in self.rows if r.state == state)


def find_plan(project: Path) -> Path | None:
    """業務計画書の下書き（drafts/*計画書*.md）。照査計画・変更業務計画書の下書きより業務計画書を優先する。"""
    from .meeting_items import is_report_chapter
    # 報告書の章の下書き（「報告書_第2章_電線共同溝整備計画書.md」）は業務計画書ではない
    mds = sorted(p for p in (project / "drafts").glob("*計画書*.md") if not p.name.startswith((".", "~$")) and not is_report_chapter(p.name))
    if not mds:
        return None
    for want in ("業務計画書", "点検計画書", "調査計画書"):
        hit = [p for p in mds if want in p.stem and "変更" not in p.stem]
        if hit:
            return hit[0]
    return mds[0]


def headings(text: str) -> list[str]:
    return [re.sub(r"^#+\s*", "", line).strip() for line in text.splitlines() if re.match(r"^#{1,4}\s", line)]


def _match(heads: list[str], words, nots) -> str | None:
    return next((h for h in heads if any(w in h for w in words) and not any(n in h for n in nots)), None)


def check(text: str, led, project: Path) -> list[Row]:
    from . import privacy, sitework
    heads = headings(text)
    rows = []
    for name, words, nots in ITEMS:
        h = _match(heads, words, nots)
        rows.append(Row("記載事項（第1112条）", name, "第1112条", FOUND if h else MISSING,
                        f"見出し「{h}」" if h else "この項目の見出しが見当たらない"))

    def has(*words) -> bool:
        return any(w in text for w in words)

    C = "あわせて書く内容"
    rows.append(Row(C, "個人情報の取扱い", "第1112条・第1131条", FOUND if has("個人情報") else MISSING,
                    "「個人情報」の記載あり" if has("個人情報") else "実施方針又はその他に書く"))
    rows.append(Row(C, "安全等の確保", "第1112条・第1132条", FOUND if has("安全") else MISSING,
                    "「安全」の記載あり" if has("安全") else "実施方針又はその他に書く"))
    rows.append(Row(C, "行政情報流出防止対策", "第1112条・第1136条", FOUND if has("流出") else MISSING,
                    "「流出」の記載あり" if has("流出") else "実施方針又はその他に流出防止策を書く"))

    team = led.get("体制") or {}
    chief, checker = str(team.get("主任技術者") or "").strip(), str(team.get("照査技術者") or "").strip()
    staff = [str(x).strip() for x in team.get("担当技術者") or [] if str(x).strip()]
    names = [n for n in [chief, checker, *staff] if n]
    if names:
        miss = [n for n in names if n not in text]
        rows.append(Row(C, "業務組織計画の氏名（業務台帳の体制と同じか）", "第1112条・第1107条〜第1109条",
                        MISSING if miss else FOUND,
                        ("業務台帳の体制にあるが見当たらない氏名：" + "、".join(miss)) if miss else f"{len(names)}名すべてあり"))
    if checker:
        plan = has("照査計画", "〔照査計画〕")
        rows.append(Row(C, "照査技術者及び照査計画", "第1112条・第1108条", FOUND if checker in text and plan else MISSING,
                        "照査技術者の氏名と照査計画あり" if checker in text and plan
                        else "照査技術者の氏名と照査計画（〔照査計画〕と書くと表が入る）を書く"))
    else:
        rows.append(Row(C, "照査技術者及び照査計画", "第1112条・第1108条", NA, "業務台帳に照査技術者がいない"))

    mgr = privacy.manager_of(led)
    has_pv = privacy.has_records(project)
    if mgr:
        rows.append(Row(C, "個人情報の管理体制（管理の責任者）", "第1131条第10項", FOUND if mgr in text else MISSING,
                        f"管理の責任者「{mgr}」あり" if mgr in text else f"業務台帳の管理の責任者「{mgr}」が見当たらない"))
    elif has_pv:
        rows.append(Row(C, "個人情報の管理体制（管理の責任者）", "第1131条第10項", MISSING,
                        "個人情報管理台帳があるが、業務台帳に管理の責任者がない"))
    else:
        rows.append(Row(C, "個人情報の管理体制（管理の責任者）", "第1131条第10項", NA,
                        "業務台帳に管理の責任者がなく、個人情報管理台帳もない（個人情報を扱うなら書く）"))

    imgr = str((led.get("体制") or {}).get("情報管理責任者") or "").strip()
    if imgr:
        rows.append(Row(C, "情報管理責任者（行政情報流出防止対策）", "第1136条", FOUND if imgr in text else MISSING,
                        f"情報管理責任者「{imgr}」あり" if imgr in text else f"業務台帳の情報管理責任者「{imgr}」が見当たらない"))
    else:
        rows.append(Row(C, "情報管理責任者（行政情報流出防止対策）", "第1136条", MISSING,
                        "業務台帳（体制の「情報管理責任者」）に書き、業務計画書に記載する"))

    rows.append(Row(C, "緊急時の連絡体制", "第1112条", FOUND if has("緊急") else MISSING,
                    "「緊急」の記載あり" if has("緊急") else "連絡体制に緊急時を含める"))

    entry = False
    wpath = project / "drafts" / sitework.WORK_NAME
    if wpath.exists():
        try:
            entry = any(w.entry for w in sitework.load_works(wpath, []))
        except (OSError, UnicodeDecodeError, ValueError):
            entry = False
    entry = entry or any("立入" in str(x) or "立ち入" in str(x) for x in led.get("特記事項") or [])
    if entry:
        ok = has("地元")
        rows.append(Row(C, "地元関係者からの質疑への対応と連絡体制", "第1112条・第1115条", FOUND if ok else MISSING,
                        "「地元」の記載あり" if ok else "土地への立ち入り等を行う業務。地元関係者等からの質疑への対応と連絡体制を書く"))
    else:
        rows.append(Row(C, "地元関係者からの質疑への対応と連絡体制", "第1112条・第1115条", NA,
                        "現地作業の記録・特記事項に土地への立ち入りが見当たらない（立ち入るなら書く）"))

    n = (led.get("打合せ") or {}).get("回数")
    if isinstance(n, int):
        ok = bool(re.search(rf"(?<!\d){n}\s*回", text))
        rows.append(Row(C, "打合せの回数（業務台帳と同じか）", "第1111条", FOUND if ok else MISSING,
                        f"「{n}回」の記載あり" if ok else f"業務台帳の打合せ回数 {n}回 が見当たらない"))
    from .report import written
    name = written(str(led.get("業務名") or "")).strip()   # 台帳の業務名についた [要確認：…] は外して比べる（本文も外して見る）
    if name:
        rows.append(Row(C, "業務名（業務台帳と同じか）", "社内ルール", FOUND if name in text else MISSING,
                        "業務台帳の業務名のとおり" if name in text else f"業務台帳の業務名「{name}」がそのままの形で見当たらない"))
    return rows + kind_rows(text, led)


KIND_GROUP = "業務内容の条（設計種別・調査種別）"
_SELF = ("設計計画", "計画準備")   # 業務計画書そのもの


def kind_rows(text: str, led) -> list[Row]:
    """業務台帳の業務内容に当たる設計種別・調査種別ごとに、条の業務内容の項目と条の番号が業務計画書にあるか。"""
    from . import roadwork
    mode = roadwork.mode_of(led)
    if mode is None:
        return []
    try:
        _, kinds = roadwork.load(mode=mode.kind)
    except roadwork.RoadworkError:
        return []
    matched, _ = roadwork.match(roadwork._works(led), roadwork.pick(kinds, led))
    plan = [("業務計画書", roadwork._norm(text))]
    rows = []
    for work, k, _ in matched:
        miss, opt = [], []
        for it in k.works:
            if it in _SELF or roadwork._find(it, plan):
                continue
            (opt if it in k.conditional else miss).append(it)
        cited = k.article in plan[0][1] or k.article.strip("第条") in plan[0][1]
        parts = []
        if miss:
            parts.append("見当たらない業務内容：" + "、".join(miss))
        if not cited:
            parts.append(f"条（{k.part} {k.article}）の記載がない")
        if opt:
            parts.append("条件つき（行うかを確かめる）：" + "、".join(opt))
        detail = "；".join(parts) or f"{len(k.works)}項目と条の記載あり"
        rows.append(Row(KIND_GROUP, f"{work}（{k.name}）", f"{k.part} {k.article} 第2項", MISSING if miss or not cited else FOUND,
                        detail))
    return rows


_HEAD = PatternFill("solid", fgColor="14305A")
_GROUP = PatternFill("solid", fgColor="EAF1F9")
_NG = PatternFill("solid", fgColor="FDE2E2")
_OK = PatternFill("solid", fgColor="E8F3EA")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, out: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "記載事項チェック"
    ws["A1"] = f"{led.get('業務名') or ''}　業務計画書の記載事項チェック"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (f"対象：{('drafts/' + res.plan.name) if res.plan else '業務計画書の下書きがない'}。{BASIS}。"
                f"見出しと言葉があるかを機械的に見たもので、内容が足りているかは主任技術者が判断する。"
                f"見当たらない {res.count(MISSING)}件、[要確認] の残り {res.pending}件")
    ws["A2"].font = _F
    ws.merge_cells("A2:F2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    heads = [("No.", 5), ("項目", 34), ("根拠", 22), ("結果", 12), ("見つけた見出し・内容", 56), ("確認（技術者）", 16)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    r, n, group = 5, 0, None
    for row in res.rows:
        if row.group != group:
            group = row.group
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(heads))
            ws.cell(row=r, column=1, value=group).font = _B
            for c in range(1, len(heads) + 1):
                ws.cell(row=r, column=c).fill, ws.cell(row=r, column=c).border = _GROUP, _BOX
            r += 1
        n += 1
        for c, v in enumerate([n, row.name, row.basis, row.state, row.detail, ""], 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if row.state == MISSING:
            ws.cell(row=r, column=4).font, ws.cell(row=r, column=4).fill = _RED, _NG
        elif row.state == FOUND:
            ws.cell(row=r, column=4).fill = _OK
        r += 1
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


class PlanCheckError(ValueError):
    pass


def run(project_dir: str | Path) -> Result:
    from . import ledger, submittals
    from .hikari import fill_tokens
    from .review_plan import clean      # ひな形の案内文（Word に入らない）の言葉は、書いたものに数えない
    project = Path(project_dir)
    led = ledger.load(project)
    plan = find_plan(project)
    if plan is None:
        raise PlanCheckError("業務計画書の下書き（drafts/ のファイル名に「計画書」を含む .md）がありません。"
                             "先に plan-writer（光AIの「業務計画書」）で下書きを作ってください")
    from . import schedule, staff
    # 〔業務組織計画〕〔打合せ計画〕 は業務台帳（体制・打合せ）から作る表になるので、表を入れて見る
    from . import roadwork
    text = schedule.expand_meetings(staff.expand(fill_tokens(clean(plan.read_text(encoding="utf-8-sig")), led), project, led), project, led)
    text = roadwork.expand(text, project, led)   # 〔業務内容の条〕 は業務台帳の業務内容に当たる条の項目の表になる
    from . import plantables
    text = plantables.expand(text, project, led)   # 〔業務概要〕〔連絡体制〕 なども業務台帳から作る表になる
    from .report import written
    rows = check(written(text), led, project)   # ひな形の [要確認：…] の案内の言葉（「緊急時の連絡…」など）は書いたものに数えない
    pending = _PENDING.findall(text)
    notes = [f"[要確認] が {len(pending)}件 残っています（例：{pending[0][:40]}）"] if pending else []
    x = next((i for i in submittals.items(project, led) if i.name == submittals.PLAN), None)
    if x and x.due and not x.submitted:
        notes.append(f"業務計画書の提出期限は {x.due.isoformat()}（契約締結後14日以内・休日等を含む。第1112条）")
    res = Result(Path(), plan, rows, len(pending), notes)
    res.path = write_excel(res, led, project / "output" / OUT_NAME)
    return res
