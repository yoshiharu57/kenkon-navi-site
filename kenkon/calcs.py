"""計算結果の一覧と、報告書の 〔計算結果〕（〔計算結果：竪壁〕〔計算結果：A1橋台＋竪壁〕）。

- drafts/計算結果.csv に、設計計算の照査を1つ1行で書く（構造物・部位・状態・項目・計算値・比較・許容値・単位・計算書のページ）。
- 値は技術者が計算書から写す。プログラムは、計算値と許容値の大小を比べ、許容値に対する割合を計算し、書き漏れを知らせる。
- 計算の方法・条件が正しいか、照査の合否は照査技術者が確かめる（大小の比較は照査の合否ではない）。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from .estimate import _flat, _more

LIST_NAME = "計算結果.csv"          # drafts/ に置く
OUT_NAME = "計算結果の一覧.xlsx"
COLUMNS = ("構造物", "部位", "区分", "状態", "項目", "計算値", "比較", "許容値", "単位", "計算書のページ", "適用基準", "対応", "備考")
STABLE, STRESS, MOVE, WATER, QUAKE = "安定", "応力度・耐力", "変位・沈下", "水理", "耐震性能"
KINDS = (STABLE, STRESS, MOVE, WATER, QUAKE, "構造細目", "その他")
LE, GE, LT, GT, IN = "≦", "≧", "＜", "＞", "範囲"
SIGNS = (LE, GE, LT, GT, IN)
_SIGN = {"<=": LE, "≤": LE, "=<": LE, "以下": LE, ">=": GE, "≥": GE, "=>": GE, "以上": GE, "<": LT, "未満": LT, ">": GT, "~": IN, "〜": IN, "以内": LE}
OK, NG = "満たす", "満たさない"
TOKEN = "〔計算結果〕"
TOKEN_RE = re.compile(r"〔計算結果(?:[：:]([^〔〕\n]+))?〕")


class CalcError(ValueError):
    pass


@dataclass
class Item:
    body: str = ""
    part: str = ""
    kind: str = ""
    state: str = ""
    name: str = ""
    value: str = ""
    sign: str = ""
    limit: str = ""
    unit: str = ""
    page: str = ""
    basis: str = ""
    action: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.body, self.part, self.kind, self.state, self.name, self.value, self.sign, self.limit, self.unit, self.page,
                self.basis, self.action, self.note]

    @property
    def mark(self) -> str:
        """比較の記号（「<=」「以下」なども読む）。読めなければ空。"""
        s = unicodedata.normalize("NFKC", self.sign).strip()
        return next((x for x in SIGNS if unicodedata.normalize("NFKC", x) == s), "") or _SIGN.get(s, "")

    @property
    def limits(self) -> list[Decimal]:
        """許容値（範囲なら小さいほう・大きいほう）。読めなければ空。"""
        if self.mark == IN:
            got = [_number(v) for v in re.split(r"[〜～~]", self.limit)]
            return got if len(got) == 2 and None not in got and got[0] <= got[1] else []
        v = _number(self.limit)
        return [] if v is None else [v]

    @property
    def result(self) -> str:
        """計算値と許容値の大小（満たす／満たさない）。値が読めなければ空。"""
        v, lim = _number(self.value), self.limits
        if v is None or not lim or not self.mark:
            return ""
        a = lim[0]
        good = {LE: v <= a, GE: v >= a, LT: v < a, GT: v > a, IN: v >= a and v <= lim[-1]}[self.mark]
        return OK if good else NG

    @property
    def ratio(self) -> str:
        """計算値 ÷ 許容値（％。小数第1位まで）。上限の照査だけ（下限・範囲・0 以下の値では出さない）。"""
        v, lim = _number(self.value), self.limits
        if v is None or not lim or self.mark not in (LE, LT) or v < 0 or lim[0] <= 0:
            return ""
        return f"{(v / lim[0] * 100).quantize(Decimal('0.1'), ROUND_HALF_UP)}%"


@dataclass
class Result:
    path: Path | None              # できた Excel（一覧がまだなければ None）
    items: list[Item]
    created: bool = False
    notes: list[str] = field(default_factory=list)


def _number(text: str) -> Decimal | None:
    t = re.sub(r"[‐－―−]", "-", unicodedata.normalize("NFKC", text or "")).replace(",", "").replace(" ", "")
    if not re.fullmatch(r"[+-]?(?:\d+\.?\d*|\.\d+)", t):
        return None
    try:
        return Decimal(t)
    except InvalidOperation:
        return None


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise CalcError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    heads = [(c or "").strip() for c in rows.fieldnames or []]
    lost = [c for c in ("項目", "計算値", "許容値") if c not in heads]
    if lost:
        raise CalcError(f"{Path(path).name} の1行目に「{'」「'.join(lost)}」の列がありません")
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
    except (CalcError, OSError, csv.Error):
        return False


def pick(items: list[Item], word: str) -> list[tuple[int, Item]]:
    """言葉に当たる行（番号, 行）。「、」はどれか、「＋」はすべてに当たるもの。空なら全部。"""
    groups = [[_flat(w) for w in re.split(r"[＋+]", g) if w.strip()] for g in re.split(r"[、,]", word) if g.strip()]
    rows = list(enumerate(items, 1))
    if not groups:
        return rows
    hay = lambda x: [_flat(v) for v in (x.body, x.part, x.kind, x.state, x.name)]  # noqa: E731
    return [(n, x) for n, x in rows if any(all(any(w in h for h in hay(x)) for w in g) for g in groups)]


def _limit_text(x: Item) -> str:
    return re.sub(r"[～~]", "〜", x.limit) if x.mark == IN else f"{x.mark} {x.limit}"


def markdown(project: Path, word: str = "") -> str:
    from .plantables import _cell
    try:
        items = load(project)
    except (CalcError, OSError, csv.Error) as e:
        return f"[要確認：計算結果（{e}）]"
    if not items:
        return "[要確認：計算結果の一覧（画面の「記録の表に書く」の「計算結果」に、技術者が計算書から照査を1つ1行で写す）]"
    rows = pick(items, word)
    if not rows:
        return f"[要確認：計算結果の一覧に「{word}」に当たる行がない（構造物・部位・区分・状態・項目の言葉で絞る。「A1橋台＋竪壁」は両方に当たる行）]"
    heads = [("構造物", lambda x: _cell(x.body), False), ("部位", lambda x: _cell(x.part), False), ("状態", lambda x: _cell(x.state), False),
             ("照査の項目", lambda x: _cell(x.name) or "[要確認：項目]", True), ("単位", lambda x: _cell(x.unit), False),
             ("計算値", lambda x: _cell(x.value) if _number(x.value) is not None else "[要確認：計算値]", True),
             ("許容値", lambda x: _cell(_limit_text(x)) if x.mark and x.limits else "[要確認：許容値]", True),
             ("計算値／許容値", lambda x: x.ratio, False),
             ("許容値との比較", lambda x: x.result if x.result == OK or not x.result else f"{NG}（{_cell(x.action) or '[要確認：対応]'}）", True),
             ("適用基準", lambda x: _cell(x.basis), False), ("計算書", lambda x: _cell(x.page), False), ("備考", lambda x: _cell(x.note), False)]
    cols = [(h, get) for h, get, must in heads if must or any(get(x) for _, x in rows)]
    out = ["| " + " | ".join(h for h, _ in cols) + " |", "|" + "---|" * len(cols),
           *("| " + " | ".join(get(x) for _, get in cols) + " |" for _, x in rows)]
    return "\n".join(out) + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔計算結果" in text else text


# ---- 報告書のひな形 ----

_PARTS = ("胸壁", "パラペット", "竪壁", "たて壁", "縦壁", "前趾", "後趾", "つま先版", "かかと版", "フーチング", "翼壁", "橋座", "落橋防止", "支承", "門柱", "操作台",
          "頂版", "底版", "側壁", "隔壁", "函体", "函渠", "遮水壁", "基礎", "杭", "擁壁", "ゲート", "スクリーン", "水叩き", "袖部", "主桁", "横桁", "床版")
_LIST = re.compile(r"(?:.{0,8}(?:計算|検討|照査|解析))?結果の?(?:一覧表?|総括表?|集計表?)|計算結果")


_BODY = re.compile(r"[A-Z]\d+(?:橋台|橋脚)")


def _bare(text: str) -> str:
    """空白・[要確認]・かっこの中（「側溝（管（函）渠型側溝）」のような二重も）を除いた題名。"""
    t = re.sub(r"[\s　]+", "", re.sub(r"\[要確認[^\]]*\]", "", text))
    while (u := re.sub(r"[（(][^（）()]*[）)]", "", t)) != t:
        t = u
    return t


def token(title: str, parents: tuple[str, ...] = ()) -> tuple[str, bool]:
    """報告書の節の題名 → (入れる印, 表が節の中心か)。当たらなければ ("", False)。parents は上の見出し（近い順）。"""
    t = re.sub(r"[\s　]+", "", re.sub(r"\[要確認[^\]]*\]", "", title))
    body = next((m.group() for p in (title, *parents) if (m := _BODY.search(unicodedata.normalize("NFKC", re.sub(r"[\s　]+", "", p))))), "")
    base, inside = _bare(title), re.findall(r"[（(]([^（）()]+)[）)]", t)
    if _LIST.fullmatch(base):
        near = next((w for p in parents if (w := _word(p))), "")
        if not near and parents and base == "計算結果":      # 「8.2 門柱レール部」の下の「（4）計算結果」
            near = re.sub(r"の?(?:安定|構造)?(?:計算|設計|検討|照査)$", "", _bare(parents[0]))
            near = near if 2 <= len(near) <= 12 else ""
        word = "＋".join(dict.fromkeys(w for w in (body, "" if body else inside[0] if inside else "", near) if w))
        return (f"〔計算結果：{word}〕" if word else TOKEN), True
    word = _word(title)
    word = f"{body}＋{word}" if body and word else word
    return (f"〔計算結果：{word}〕", False) if word else ("", False)


def _word(title: str) -> str:
    """節の題名 → 計算結果の一覧を絞る言葉（計算の節でなければ空）。"""
    t = _bare(title)
    if m := re.fullmatch(r"(.{1,15}?)の?許容通水量", t):
        return m.group(1)
    if re.fullmatch(r"(?:現況|計画)?流下能力(?:の?(?:計算|検討|照査|把握))?", t):
        return WATER
    if m := re.fullmatch(r"(耐震性能[0-9０-９])の?(?:照査|検討)", t):
        return unicodedata.normalize("NFKC", m.group(1))
    if m := re.fullmatch(r"(地震時の?|常時の?)?.{0,15}?(?:安定性?の?(?:計算|検討|照査))", t):
        return f"{m.group(1).rstrip('の')}＋{STABLE}" if m.group(1) else STABLE
    m = re.fullmatch(r"(.{1,12}?)の?(?:設計|安定・?構造計算|構造計算|応力度?計算|断面計算|計算|照査)", t)
    if m and (part := next((p for p in _PARTS if m.group(1).endswith(p)), "")):
        return part
    return ""


# ---- 確かめ ----

def check(items: list[Item]) -> list[str]:
    notes: list[str] = []
    rows = list(enumerate(items, 1))

    def tell(text: str, nums: list[int]) -> None:
        if nums:
            notes.append(f"{text}：No.{_more([str(n) for n in nums])}")
    tell("許容値を満たさない照査で、対応が空欄です（設計を見直すか、扱いを技術者が決める）", [n for n, x in rows if x.result == NG and not x.action])
    tell("構造物か項目が空欄です", [n for n, x in rows if not x.body or not x.name])
    tell("計算値が空欄か、数字として読めません（単位は「単位」の列に書く）", [n for n, x in rows if _number(x.value) is None])
    tell(f"比較は {'／'.join(SIGNS)} のどれかにしてください", [n for n, x in rows if not x.mark])
    tell("許容値が空欄か、数字として読めません（範囲は -1.80〜16.00 のように小さいほうから書く）", [n for n, x in rows if x.mark and not x.limits])
    tell("計算書のページが空欄です（どの計算書から写したか）", [n for n, x in rows if not x.page])
    same: dict[tuple, list[int]] = defaultdict(list)
    for n, x in rows:
        if x.name:
            same[tuple(_flat(v) for v in (x.body, x.part, x.state, x.name))].append(n)
    tell("構造物・部位・状態・項目が同じ行があります（2度写したか、状態の書き分けがないか確かめる）", [n for ns in same.values() if len(ns) > 1 for n in ns])
    limits: dict[tuple, set] = defaultdict(set)
    where: dict[tuple, list[int]] = defaultdict(list)
    for n, x in rows:
        if x.mark and x.limits and x.name:
            key = tuple(_flat(v) for v in (x.body, x.part, x.state, x.name, x.basis))
            limits[key].add(tuple(x.limits))
            where[key].append(n)
    tell("同じ照査で許容値が違います", [n for k, v in limits.items() if len(v) > 1 for n in where[k]])
    return notes


def unmatched(project: Path, items: list[Item]) -> list[str]:
    """下書きの印の言葉に当たる行がないもの。"""
    from . import tables
    return [t for t in tables.find(project) if (m := TOKEN_RE.fullmatch(t)) and not pick(items, (m.group(1) or "").strip())]


def write_excel(items: list[Item], out: Path, name: str, draft: bool = True) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    line = Side(style="thin", color="999999")
    box, wrap = Border(left=line, right=line, top=line, bottom=line), Alignment(vertical="top", wrap_text=True)
    head, warn = PatternFill("solid", fgColor="D9E2EC"), PatternFill("solid", fgColor="FFF2CC")

    def sheet(ws, title: str, heads: list[str], widths: list[int], rows: list[tuple[list, bool]]) -> None:
        ws["A1"], ws["A2"] = title + ("（下書き）" if draft else ""), f"業務名：{name}"
        ws["A3"] = "値は計算書から写したもの。比較は計算値と許容値の大小だけで、計算の方法・条件と照査の合否は照査技術者が確かめる。"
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
    sheet(wb.active, "計算結果の一覧", ["No.", *COLUMNS[:9], "計算値／許容値", "許容値との比較", *COLUMNS[9:]],
          [5, 16, 14, 13, 14, 24, 11, 7, 15, 10, 12, 12, 18, 24, 24, 20],
          [([n, *x.row()[:9], x.ratio, x.result or "（比べられない）", *x.row()[9:]], x.result != OK) for n, x in enumerate(items, 1)])
    wb.active.title = "一覧"
    bodies: dict[str, list[tuple[int, Item]]] = {}
    for n, x in enumerate(items, 1):
        bodies.setdefault(x.body or "（構造物が空欄）", []).append((n, x))
    rows = []
    for body, mine in bodies.items():
        top = max(((Decimal(x.ratio[:-1]), n, x) for n, x in mine if x.ratio), default=None, key=lambda v: v[0])
        bad = [str(n) for n, x in mine if x.result == NG]
        rows.append(([body, len(mine), sum(x.result == OK for _, x in mine), len(bad), sum(not x.result for _, x in mine), "、".join(bad),
                      f"{top[2].ratio}（No.{top[1]} {top[2].part} {top[2].name}）" if top else ""], len(bad) + sum(not x.result for _, x in mine) > 0))
    sheet(wb.create_sheet("構造物ごと"), "構造物ごとの件数と、割合のいちばん大きい照査", ["構造物", "照査の数", OK, NG, "比べられない", f"{NG} No.", "計算値／許容値の最大"],
          [24, 10, 10, 12, 12, 24, 46], rows)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    created = not f.is_file()
    if created:
        write_list(f, [])
    items = read_list(f)
    if not items:
        return Result(None, [], created, [])
    notes = check(items)
    lost = unmatched(project, items)
    if lost:
        notes.append(f"報告書の印の言葉に当たる行がありません：{'、'.join(lost[:5])}{f' ほか{len(lost) - 5}件' if len(lost) > 5 else ''}")
    from . import calcread
    notes += calcread.verify(project, items)
    bad = [str(n) for n, x in enumerate(items, 1) if not x.result or x.result == NG and not x.action]
    if not draft and bad:
        raise CalcError(f"許容値と比べられない照査か、満たさないのに対応のない照査（No.{_more(bad)}）があるため、下書き表示を外せません")
    return Result(write_excel(items, project / "output" / OUT_NAME, led.get("業務名") or "", draft), items, created, notes)
