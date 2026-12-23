"""概算工事費（共通仕様書 第1211条(5)：監督職員と協議した単価と、概略数量をもとに算定する）。報告書の 〔概算工事費〕。

- 単価は drafts/概算工事費.csv に1項目1行で書く（技術者が書く。プログラムも AI も単価を決めない）。
- 数量が空欄の行は、数量計算データ（quantities/*.yaml）の同じ工種・種別・規格・単位の数量を使う（数量を直せば金額も変わる）。
- 金額・小計・諸経費（率）・消費税・合計はプログラムが計算する。数量か単価のない行があれば合計を出さない。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

LIST_NAME = "概算工事費.csv"          # drafts/ に置く
OUT_NAME = "概算工事費.docx"
COLUMNS = ("案・工区", "費目", "工種", "種別", "規格", "単位", "数量", "単価（円）", "単価の根拠", "単価の協議日", "備考")
DIRECT, OVERHEAD, TAX, LAND = "直接工事費", "諸経費", "消費税", "用地補償費"
KINDS = (DIRECT, OVERHEAD, TAX, LAND)
PERCENT = ("%", "％")
TOKEN = "〔概算工事費〕"
TOKEN_RE = re.compile(r"〔概算工事費(?:[：:]([^〔〕\n]+))?〕")
TITLES = re.compile(r"[^〔〕\[\]]{0,8}?概算(?:工事|事業|工)費(?:の?(?:算出|算定|集計表?))?")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1211条(5)"


class EstimateError(ValueError):
    pass


@dataclass
class Item:
    case: str = ""
    kind: str = ""
    work: str = ""
    name: str = ""
    spec: str = ""
    unit: str = ""
    qty: str = ""
    price: str = ""
    basis: str = ""
    agreed: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.case, self.kind, self.work, self.name, self.spec, self.unit, self.qty, self.price, self.basis, self.agreed, self.note]

    @property
    def group(self) -> str:
        """費目。決まった言葉でないものは直接工事費に入れ、表に [要確認] を出す（黙って合計から落とさない）。"""
        return self.kind if self.kind in KINDS else DIRECT

    @property
    def rate(self) -> bool:
        """率（％）で計算する行。"""
        return self.group in (OVERHEAD, TAX) and self.unit in PERCENT

    @property
    def label(self) -> str:
        return "／".join(x for x in (self.case, self.work, self.name, self.spec) if x) or self.group

    @property
    def key(self) -> tuple[str, ...]:
        return tuple(_flat(x) for x in (self.work, self.name, self.spec, self.unit))


@dataclass
class Line:
    item: Item
    qty: Decimal | None
    digits: int
    price: Decimal | None
    amount: Decimal | None = None


@dataclass
class Case:
    name: str
    lines: list[Line]
    totals: dict[str, Decimal | None]


@dataclass
class Result:
    path: Path | None              # できた Word（単価がまだ1つもなければ None）
    cases: list[Case]
    added: int = 0
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def _flat(text: str) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", text or ""))


def number(text: str) -> Decimal | None:
    """「1,250」「△300」→ 数。単位や文字が混ざるものは None（取り違えて計算しない）。"""
    t = re.sub(r"[\s,]", "", unicodedata.normalize("NFKC", text or "")).replace("△", "-").replace("▲", "-")
    return Decimal(t) if re.fullmatch(r"-?\d+(?:\.\d+)?", t) else None


def _yen(v: Decimal) -> Decimal:
    return v.quantize(Decimal(1), ROUND_HALF_UP)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise EstimateError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "単価（円）" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise EstimateError(f"{Path(path).name} の1行目に「単価（円）」の列がありません")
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


def priced(project: Path) -> bool:
    """単価を1つでも書いてあるか（数量計算データから項目を足しただけの表は、書いたものに数えない）。"""
    try:
        return any(x.price for x in load(project))
    except (EstimateError, OSError, csv.Error):
        return False


def quantities(project: Path) -> list[dict]:
    """数量集計表の行（工種・種別・規格・単位ごと）。数量計算データが読めなければ EstimateError。"""
    from . import quantity
    try:
        return quantity.summarize([(y.name, quantity.load(y)[1]) for y in quantity.data_files(project)])[1]
    except quantity.QuantityError as e:
        raise EstimateError(f"数量計算データを読めません（{e}）") from None


def _calculated(item: Item, table: dict[tuple, dict]) -> tuple[Decimal, int] | None:
    """数量計算データの数量。「案・工区」が数量の区間の名前ならその区間、空欄なら合計。ほかの名前（第1案など）は当てない。"""
    r = table.get(item.key)
    if r is None or item.group != DIRECT:
        return None
    if not item.case:
        return r["合計"], r["桁"]
    hit = [v for k, v in r["区間"].items() if _flat(k) == _flat(item.case)]
    return (hit[0], r["桁"]) if hit else None


def _table(project: Path) -> dict[tuple, dict]:
    return {tuple(_flat(r[c]) for c in ("工種", "種別", "規格", "単位")): r for r in quantities(project)}


def calculate(project: Path, items: list[Item], table: dict[tuple, dict] | None = None) -> list[Case]:
    table = _table(project) if table is None else table
    groups: dict[str, list[Line]] = {}
    for x in items:
        q, digits = number(x.qty), 0
        if q is not None:
            digits = max(0, -q.as_tuple().exponent)
        elif not x.qty and (got := _calculated(x, table)):
            q, digits = got
        groups.setdefault(x.case, []).append(Line(x, q, digits, number(x.price)))
    out = []
    for name, lines in groups.items():
        for ln in lines:
            if not ln.item.rate and ln.qty is not None and ln.price is not None:
                ln.amount = _yen(ln.qty * ln.price)

        def total(*kinds: str, of=lines) -> Decimal | None:
            mine = [ln.amount for ln in of if ln.item.group in kinds]
            return None if any(a is None for a in mine) else sum(mine, Decimal(0))

        def rates(kind: str, base: Decimal | None, of=lines) -> None:
            for ln in of:
                if ln.item.rate and ln.item.group == kind and ln.qty is not None and base is not None:
                    ln.amount = _yen(base * ln.qty / 100)

        direct = total(DIRECT)
        rates(OVERHEAD, direct)
        work = total(DIRECT, OVERHEAD)
        rates(TAX, work)
        out.append(Case(name, lines, {DIRECT: direct, OVERHEAD: total(OVERHEAD), "工事価格": work, TAX: total(TAX),
                                      LAND: total(LAND), "合計": total(*KINDS)}))
    return out


def _fmt(v: Decimal, digits: int = 0) -> str:
    return f"{v:,.{digits}f}"


def case_markdown(c: Case) -> str:
    from .plantables import _cell
    out = ["| 工種 | 種別 | 規格 | 単位 | 数量 | 単価（円） | 金額（円） | 備考 |", "|" + "---|" * 8]

    def total(label: str, v: Decimal | None) -> None:
        out.append(f"| **{label}** |  |  |  |  |  | " + (f"**{_fmt(v)}**" if v is not None else "[要確認：数量か単価のない行がある]") + " |  |")

    def rows(kind: str) -> list[Line]:
        mine = [ln for ln in c.lines if ln.item.group == kind]
        prev = None
        for ln in mine:
            x = ln.item
            memo = "　".join(v for v in (x.basis, x.note, f"[要確認：費目「{x.kind}」]" if x.kind and x.kind not in KINDS else "") if v)
            out.append("| " + " | ".join((
                _cell(x.work or x.group) if (x.work or x.group) != prev else "", _cell(x.name), _cell(x.spec),
                _cell(x.unit) or "[要確認：単位]", _fmt(ln.qty, ln.digits) if ln.qty is not None else "[要確認：数量]",
                "" if x.rate else _fmt(ln.price, max(0, -ln.price.as_tuple().exponent)) if ln.price is not None else "[要確認：単価]",
                _fmt(ln.amount) if ln.amount is not None else "", _cell(memo))) + " |")
            prev = x.work or x.group
        return mine

    rows(DIRECT)
    total("直接工事費 計", c.totals[DIRECT])
    if rows(OVERHEAD):
        total("工事価格", c.totals["工事価格"])
    has_tax, has_land = bool(rows(TAX)), False
    if has_tax:
        t = c.totals
        total("工事費 計（消費税を含む）", t["工事価格"] + t[TAX] if t["工事価格"] is not None and t[TAX] is not None else None)
    has_land = bool(rows(LAND))
    if has_land:
        total("用地補償費 計", c.totals[LAND])
        total("合計", c.totals["合計"])
    end = c.totals["合計"]
    if end is not None:
        what = ("直接工事費" if not any(ln.item.group == OVERHEAD for ln in c.lines) else "工事価格") if not has_tax else "工事費（消費税を含む）"
        thousand = (end / 1000).quantize(Decimal(1), ROUND_HALF_UP)
        out += ["", f"{c.name + 'の' if c.name else ''}{what}{'と用地補償費の合計' if has_land else ''}は、{_fmt(thousand)}千円である（千円未満は四捨五入）。"]
    return "\n".join(out)


def _find(cases: list[Case], name: str) -> list[Case]:
    w = _flat(name)
    return [c for c in cases if _flat(c.name) == w] or [c for c in cases if w and w in _flat(c.name)]


def markdown(project: Path, name: str = "") -> str:
    ask = "[要確認：概算工事費（画面の「概算工事費を作る」で数量の項目を入れ、「記録の表に書く」の「概算工事費」に技術者が単価を書く）]"
    try:
        items = load(project)
        if not any(x.price for x in items):
            return ask
        cases = calculate(project, items)
    except (EstimateError, OSError, csv.Error) as e:
        return f"[要確認：概算工事費（{e}）]"
    if name:
        cases = _find(cases, name)
        if not cases:
            return f"[要確認：概算工事費の「案・工区」に「{name}」がない]"
    out = [f"概算工事費は、監督職員と協議した単価と数量をもとに算定した（{BASIS}）。", ""]
    wait = sum(1 for c in cases for ln in c.lines if ln.item.price and not ln.item.rate and not ln.item.agreed)
    if wait:
        out += [f"[要確認：監督職員との単価の協議（協議日のない単価 {wait}件）]", ""]
    for c in cases:
        if len(cases) > 1:
            out += [f"**{c.name or '全体'}**", ""]
        out += [case_markdown(c), ""]
    return "\n".join(out).rstrip() + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔概算工事費" in text else text


def missing(items: list[Item], rows: list[dict]) -> list[Item]:
    """数量計算データにあって一覧にない項目。"""
    have = {x.key for x in items}
    return [x for r in rows if (x := Item("", DIRECT, r["工種"], r["種別"], r["規格"], r["単位"])).key not in have]


def _more(names: list[str]) -> str:
    return "、".join(names[:5]) + (f" ほか{len(names) - 5}件" if len(names) > 5 else "")


def check(items: list[Item], cases: list[Case], table: dict[tuple, dict]) -> list[str]:
    notes = []
    lines = [ln for c in cases for ln in c.lines]

    def tell(text: str, hit: list[Line]) -> None:
        if hit:
            notes.append(f"{text}：{_more([ln.item.label for ln in hit])}")

    tell("単価がありません", [ln for ln in lines if not ln.item.rate and not ln.item.price])
    tell("単価が数字ではありません（円の数字だけを書く）", [ln for ln in lines if not ln.item.rate and ln.item.price and ln.price is None])
    tell("数量がありません（数量計算データにも同じ工種・種別・規格・単位の項目がない）", [ln for ln in lines if ln.qty is None and not ln.item.qty])
    tell("数量が数字ではありません", [ln for ln in lines if ln.qty is None and ln.item.qty])
    tell(f"費目は {'／'.join(KINDS)} のいずれかにしてください（空欄は {DIRECT}）", [ln for ln in lines if ln.item.kind and ln.item.kind not in KINDS])
    tell("書いてある数量が数量計算データと違います（空欄にすると、数量計算データの数量を使う）",
         [ln for ln in lines if ln.item.qty and ln.qty is not None and (got := _calculated(ln.item, table)) and got[0] != ln.qty])
    used = [ln for ln in lines if ln.item.price and not ln.item.rate]
    tell("単価の根拠が空欄です", [ln for ln in used if not ln.item.basis])
    tell(f"単価の協議日がありません（監督職員と協議した単価で算定する。{BASIS}）", [ln for ln in used if not ln.item.agreed])
    odd = []
    for ln in used:
        if ln.item.agreed:
            try:
                date.fromisoformat(ln.item.agreed)
            except ValueError:
                odd.append(ln)
    tell("単価の協議日は YYYY-MM-DD で書いてください", odd)
    if used:
        for c in cases:
            kinds = {ln.item.group for ln in c.lines}
            head = f"{c.name}：" if c.name else ""
            if OVERHEAD not in kinds:
                notes.append(f"{head}諸経費の行がないので、直接工事費だけの金額です（費目「{OVERHEAD}」、単位「%」、数量に率を書くと、直接工事費に掛けて計算する）")
        if any(c.name for c in cases) and any(not c.name for c in cases):
            notes.append("「案・工区」が空欄の行と書いてある行の両方があります。空欄の行は別の表（全体）になります")
    return notes


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """数量計算データの項目を一覧に足し（「案・工区」を使っている一覧には足さない）、単価があれば Word を作る。"""
    from . import ledger, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    items = load(project)
    rows = quantities(project)
    lack = missing(items, rows)
    split = any(x.case for x in items)       # 案・工区ごとに書いているときは、どの案の項目かをプログラムが決めない
    new = [] if split else lack
    if new or not f.is_file():
        cut = next((n for n, x in enumerate(items) if x.group != DIRECT), len(items))      # 諸経費などの行の前に入れる
        items[cut:cut] = new
        write_list(f, items)
    table = _table(project)
    cases = calculate(project, items, table)
    notes = check(items, cases, table)
    if split and lack:
        notes.append(f"数量計算データにあって、この一覧にない項目：{_more([x.label for x in lack])}")
    if not any(x.price for x in items):
        return Result(None, cases, len(new), 0, notes)
    text = f"# 概算工事費\n\n業務名：{led.get('業務名') or ''}\n\n{markdown(project)}"
    left = review_plan.pending(text)
    if not draft and left:
        raise EstimateError(f"[要確認] が {left}件 残っているため、下書き表示を外せません（drafts/{LIST_NAME} に書く）")
    out = markdown_to_docx(text, project / "output" / OUT_NAME, draft=draft)
    return Result(out, cases, len(new), left, notes)
