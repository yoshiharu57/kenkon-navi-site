"""支障物件・埋設物の一覧と、報告書の 〔支障物件〕（〔支障物件：地下埋設物〕〔支障物件：支障あり〕）。

- drafts/支障物件一覧.csv に、地下埋設物（水道・下水道・ガス・通信・電力など）と地上物件（電柱・標識・樹木など）を1件1行で書く。
- 支障になるか・どう対応するか（移設・防護・迂回など）は技術者が決める。プログラムは、抜けと、管理者との協議の記録がないものを知らせる。
- 共通仕様書の各条の照査は、支障物件（地下埋設物等）が設計に反映されているかの確認を求める（道路編・河川編）。
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .estimate import _flat, _more, number
from .survey import _date

LIST_NAME = "支障物件一覧.csv"          # drafts/ に置く
OUT_NAME = "支障物件一覧.xlsx"
COLUMNS = ("位置", "区分", "種類", "管理者", "規格・寸法", "土被り（m）", "延長・数量", "占用の位置", "確認の方法", "確認した資料・日",
           "支障", "対応", "対応の内容", "協議日", "協議の結果", "備考")
UNDER, ABOVE = "地下埋設物", "地上物件"
KINDS = (UNDER, ABOVE)
DRAWING = "台帳・占用図"
WAYS = (DRAWING, "現地踏査", "マンホール等の調査", "地下埋設物の探査", "試掘", "管理者への聞き取り")
HIT, CLEAR, OPEN = "支障あり", "支障なし", "確認中"
STATES = (HIT, CLEAR, OPEN)
KEEP = "現状のまま"
ACTIONS = ("移設", "防護", "迂回", "撤去", KEEP, "検討中")
NONE = ("なし", "無し", "特になし")
TOKEN = "〔支障物件〕"
TOKEN_RE = re.compile(r"〔支障物件(?:[：:]([^〔〕\n]+))?〕")


class ObstacleError(ValueError):
    pass


@dataclass
class Item:
    place: str = ""
    kind: str = ""
    name: str = ""
    owner: str = ""
    spec: str = ""
    depth: str = ""
    length: str = ""
    lane: str = ""
    way: str = ""
    source: str = ""
    state: str = ""
    action: str = ""
    plan: str = ""
    talked: str = ""
    result: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.place, self.kind, self.name, self.owner, self.spec, self.depth, self.length, self.lane, self.way, self.source,
                self.state, self.action, self.plan, self.talked, self.result, self.note]

    @property
    def none(self) -> bool:
        """「この区分の物件はない」と確かめた行。"""
        return self.name in NONE

    @property
    def undecided(self) -> bool:
        return not self.none and self.state not in (HIT, CLEAR)

    @property
    def untalked(self) -> bool:
        return self.state == HIT and _date(self.talked) is None


@dataclass
class Result:
    path: Path | None              # できた Excel（一覧がまだなければ None）
    items: list[Item]
    created: bool = False
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise ObstacleError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "種類" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise ObstacleError(f"{Path(path).name} の1行目に「種類」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in COLUMNS):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(x.row() for x in items)


def load(project: Path) -> list[Item]:
    f = Path(project) / "drafts" / LIST_NAME
    return read_list(f) if f.is_file() else []


def recorded(project: Path) -> bool:
    try:
        return bool(load(project))
    except (ObstacleError, OSError, csv.Error):
        return False


def _grid(heads: list[tuple], mine: list[tuple[int, Item]]) -> list[str]:
    """どの行にも書いていない列は出さない（(題, 値, 必ず出すか)）。"""
    heads = [(h, get) for h, get, must in heads if must or any(get(x) for _, x in mine)]
    return ["| No. | " + " | ".join(h for h, _ in heads) + " |", "|" + "---|" * (len(heads) + 1),
            *(f"| {n} | " + " | ".join(get(x) for _, get in heads) + " |" for n, x in mine)]


def _found(mine: list[tuple[int, Item]]) -> list[str]:
    from .plantables import _cell
    return _grid([("位置", lambda x: _cell(x.place), False), ("種類", lambda x: _cell(x.name) or "[要確認：種類]", True),
                  ("管理者", lambda x: _cell(x.owner) or "[要確認：管理者]", True), ("規格・寸法", lambda x: _cell(x.spec), False),
                  ("土被り（m）", lambda x: _cell(x.depth), False), ("延長・数量", lambda x: _cell(x.length), False),
                  ("占用の位置", lambda x: _cell(x.lane), False), ("確認の方法", lambda x: _cell("　".join(v for v in (x.way, x.source) if v)), False),
                  ("支障", lambda x: x.state if x.state in (HIT, CLEAR) else "[要確認：支障の有無]", True), ("備考", lambda x: _cell(x.note), False)], mine)


def _hits(mine: list[tuple[int, Item]]) -> list[str]:
    from .forms import wareki
    from .plantables import _cell

    def talk(x: Item) -> str:
        d = _date(x.talked)
        if d is None:
            return "[要確認：管理者との協議の日と結果]"
        return f"{wareki(d)}　{_cell(x.result) or '[要確認：協議の結果]'}"
    return _grid([("位置", lambda x: _cell(x.place), False), ("種類", lambda x: _cell(x.name) or "[要確認：種類]", True),
                  ("管理者", lambda x: _cell(x.owner) or "[要確認：管理者]", True), ("規格・寸法", lambda x: _cell(x.spec), False),
                  ("延長・数量", lambda x: _cell(x.length), False),
                  ("対応", lambda x: _cell(x.action) if x.action in ACTIONS[:-1] else "[要確認：対応]", True),
                  ("対応の内容", lambda x: _cell(x.plan), False), ("管理者との協議", talk, True)], mine)


def markdown(project: Path, word: str = "") -> str:
    try:
        items = load(project)
    except (ObstacleError, OSError, csv.Error) as e:
        return f"[要確認：支障物件（{e}）]"
    if not items:
        return "[要確認：支障物件・埋設物の一覧（画面の「記録の表に書く」の「支障物件・埋設物」に技術者が書く。ないときは、種類に「なし」と書く）]"
    rows = [(n, x) for n, x in enumerate(items, 1)]
    only_hits = _flat(word) == _flat(HIT)
    if word and not only_hits:
        kind = next((k for k in KINDS if _flat(k) == _flat(word)), "")
        rows = [(n, x) for n, x in rows if (x.kind == kind if kind else any(_flat(word) in _flat(v) for v in (x.place, x.name, x.owner)))]
        if not rows:
            return f"[要確認：支障物件の一覧に「{word}」に当たる行がない（{'・'.join((*KINDS, HIT))}、または位置・種類・管理者の言葉で絞る）]"
    real = [(n, x) for n, x in rows if not x.none]
    if not real:
        return f"{word if word in KINDS else '支障となる物件'}は確認されなかった。\n"
    out = [] if only_hits else [*_found(real), ""]
    hits = [(n, x) for n, x in real if x.state == HIT]
    wait = [str(n) for n, x in real if x.undecided]
    if hits:
        out += ([] if only_hits else ["このうち支障となる物件と、その対応は次のとおりである。", ""]) + _hits(hits)
    elif not wait:
        out.append("確認した物件のうち、計画の支障となるものはない。")
    if only_hits and wait:
        out += ["", f"[要確認：支障の有無が決まっていない物件（No.{'、'.join(wait)}）]"]
    return "\n".join(out).strip() + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔支障物件" in text else text


def token(title: str) -> str:
    """報告書の節の題名 → 入れる印（当たらなければ空文字列）。"""
    t = re.sub(r"[\s　]+", "", title)
    if re.fullmatch(r"(?:現況の?|既設の?)?(?:地下)?埋設物件?(?:の?(?:占用位置|位置|状況|調査|調査結果|一覧|整理))?", t):
        return f"〔支障物件：{UNDER}〕"
    if re.fullmatch(r"支障(?:となる)?(?:構造物|物件|埋設物件?)(?:の?(?:整理|一覧|対応|移設計画))?|支障移設(?:計画)?", t):
        return f"〔支障物件：{HIT}〕"
    return TOKEN if re.fullmatch(r"(?:支障物件(?:及び|・|と)(?:地下)?埋設物|(?:地下)?埋設物(?:及び|・|と)支障物件)(?:の?(?:調査|調査結果|整理|一覧))?", t) else ""


def check(items: list[Item], today: date | None = None) -> list[str]:
    today = today or date.today()
    notes = []
    real = [(n, x) for n, x in enumerate(items, 1) if not x.none]

    def tell(text: str, rows: list[int]) -> None:
        if rows:
            notes.append(f"{text}：No.{_more([str(n) for n in rows])}")
    tell(f"区分は {'／'.join(KINDS)} のどちらかにしてください", [n for n, x in enumerate(items, 1) if x.kind not in KINDS])
    tell("種類か管理者が空欄です", [n for n, x in real if not x.name or not x.owner])
    tell(f"支障の有無が決まっていません（{HIT}／{CLEAR}。技術者が決める）", [n for n, x in real if x.undecided])
    tell("支障ありですが、対応が決まっていません", [n for n, x in real if x.state == HIT and x.action not in ACTIONS[:-1]])
    tell("支障ありですが、管理者と協議した日の記録がありません", [n for n, x in real if x.untalked])
    tell("協議日はありますが、協議の結果が空欄です", [n for n, x in real if x.talked and not x.result])
    tell("協議日が読めないか、今日より後の日付です（YYYY-MM-DD で書く）", [n for n, x in real if x.talked and ((d := _date(x.talked)) is None or d > today)])
    tell("土被りは数字（m）で書いてください（幅があるときは 0.90〜1.07）",
         [n for n, x in real if x.depth and any(number(v) is None for v in re.split(r"[〜～~]", x.depth))])
    tell("確認の方法が空欄です", [n for n, x in real if not x.way])
    tell(f"支障ありの埋設物の位置を {DRAWING} だけで確かめています。試掘などで位置を確かめるか、施工への申し送りにするか決めてください",
         [n for n, x in real if x.state == HIT and x.kind == UNDER and x.way == DRAWING])
    if any(x.none and any(y.kind == x.kind for _, y in real) for x in items):
        notes.append("同じ区分に「なし」の行と物件の行の両方があります。「なし」の行を消してください")
    return notes


def write_excel(items: list[Item], out: Path, name: str, draft: bool = True) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    line = Side(style="thin", color="999999")
    box, wrap = Border(left=line, right=line, top=line, bottom=line), Alignment(vertical="top", wrap_text=True)
    head, warn = PatternFill("solid", fgColor="D9E2EC"), PatternFill("solid", fgColor="FFF2CC")

    def sheet(ws, title: str, heads: list[str], widths: list[int], rows: list[tuple[list, bool]]) -> None:
        ws["A1"], ws["A2"] = title + ("（下書き）" if draft else ""), f"業務名：{name}"
        ws["A1"].font = Font(bold=True, size=14)
        for c, (h, w) in enumerate(zip(heads, widths), 1):
            cell = ws.cell(4, c, h)
            cell.font, cell.fill, cell.border, cell.alignment = Font(bold=True), head, box, wrap
            ws.column_dimensions[get_column_letter(c)].width = w
        for r, (values, flag) in enumerate(rows, 5):
            for c, v in enumerate(values, 1):
                cell = ws.cell(r, c, v)
                if isinstance(v, str):
                    cell.data_type = "s"          # 「=」で始まる文字を式にしない
                cell.border, cell.alignment = box, wrap
                if flag:
                    cell.fill = warn
        ws.freeze_panes, ws.print_title_rows = "A5", "4:4"
        ws.page_setup.orientation, ws.page_setup.paperSize, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 8, 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb = Workbook()
    todo = [x.undecided or x.state == HIT and (x.untalked or x.action not in ACTIONS[:-1]) for x in items]
    sheet(wb.active, "支障物件・埋設物の一覧", ["No.", *COLUMNS], [5, 18, 11, 12, 16, 14, 10, 11, 16, 14, 20, 9, 10, 24, 12, 24, 18],
          [([n, *x.row()], f) for n, (x, f) in enumerate(zip(items, todo), 1)])
    wb.active.title = "一覧"
    owners: dict[str, list[tuple[int, Item]]] = {}
    for n, x in enumerate(items, 1):
        if not x.none:
            owners.setdefault(x.owner or "（管理者が空欄）", []).append((n, x))
    rows = []
    for owner, mine in owners.items():
        left = [str(n) for n, x in mine if x.untalked]
        rows.append(([owner, "、".join(dict.fromkeys(x.name for _, x in mine if x.name)), len(mine), sum(x.state == HIT for _, x in mine),
                      sum(x.undecided for _, x in mine), "、".join(left)], bool(left)))
    sheet(wb.create_sheet("管理者ごと"), "管理者ごとの件数と、協議の記録がないもの", ["管理者", "種類", "件数", "支障あり", "支障の有無が未定", "支障ありで協議日のない No."],
          [26, 30, 8, 10, 12, 30], rows)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger, survey
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    created = not f.is_file()
    if created:
        write_list(f, [])
    items = read_list(f)
    if not items:
        notes = []
        try:
            seen = [str(n) for n, x in enumerate(survey.items_of(project), 1) if x.kind == "支障物件・埋設物"]
        except (survey.SurveyError, OSError, csv.Error):
            seen = []
        if seen:
            notes.append(f"現地踏査の記録に、支障物件・埋設物の行があります（No.{_more(seen)}）。一覧に写してください")
        return Result(None, [], created, notes)
    notes = check(items)
    if not draft and any(x.undecided for x in items):
        raise ObstacleError("支障の有無が決まっていない物件があるため、下書き表示を外せません")
    return Result(write_excel(items, project / "output" / OUT_NAME, led.get("業務名") or "", draft), items, created, notes)
