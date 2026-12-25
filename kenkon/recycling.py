"""リサイクル計画書（共通仕様書 第1209条第9項：建設副産物の発生抑制・再利用の促進の検討成果）と 〔リサイクル計画〕。

- drafts/リサイクル計画_資材.csv（建設資材利用計画）と drafts/リサイクル計画_副産物.csv（建設副産物搬出計画）に、工区・種類ごとに書く。
- 内訳（現場内利用・再生材・新材、現場内利用・他工事・再資源化施設・最終処分）の量は技術者が書く。総量・計・利用率はプログラムが計算する。
- 再生資源利用率＝（現場内利用＋再生材利用）÷総利用量、現場内利用率＝現場内利用÷発生量。土砂は地山換算とする。
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from .estimate import _flat, _more, number

MATERIAL_NAME, WASTE_NAME = "リサイクル計画_資材.csv", "リサイクル計画_副産物.csv"      # drafts/ に置く
OUT_NAME = "リサイクル計画書.docx"
MATERIAL_COLUMNS = ("工区", "建設資材", "単位", "現場内利用可能量", "再生材利用可能量", "新材利用量", "総利用量", "根拠", "備考")
WASTE_COLUMNS = ("工区", "副産物の種類", "単位", "現場内利用可能量", "他工事への搬出可能量", "再資源化施設への搬出可能量", "最終処分量", "発生量", "根拠", "備考")
SOIL = "発生土"
MATERIALS = ("土砂", "砕石", "アスファルト混合物")
WASTES = ("発生土（礫質土）", "発生土（砂・砂質土）", "発生土（粘性土）", "コンクリート塊", "アスファルト塊", "建設発生木材", "建設汚泥")
UNITS = ("m3", "t")
TOKEN = "〔リサイクル計画〕"
TOKEN_RE = re.compile(r"〔リサイクル計画(?:[：:]([^〔〕\n]+))?〕")
TITLES = re.compile(r"(?:建設)?リサイクル計画(?:書)?(?:の?(?:作成|検討))?|建設副産物(?:の?(?:処理|利用|搬出))?計画")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1209条第9項"
ALL = "全体"


class RecyclingError(ValueError):
    pass


@dataclass
class Row:
    """1行。parts は内訳（資材は3つ、副産物は4つ）。"""
    place: str = ""
    name: str = ""
    unit: str = ""
    parts: list[str] = field(default_factory=list)
    total: str = ""
    basis: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.place, self.name, self.unit, *self.parts, self.total, self.basis, self.note]

    @property
    def written(self) -> bool:
        return any(self.parts) or bool(self.total)

    @property
    def problem(self) -> str:
        """計算できない理由（計算できれば空文字列）。"""
        if not self.name:
            return "種類が空欄"
        if not self.unit:
            return "単位が空欄"
        if not self.written:
            return "量が空欄（ないときは、総量に 0）"
        values = [number(v) if v else Decimal(0) for v in (*self.parts, self.total)]
        if any(v is None or v < 0 for v in values):
            return "量が数字ではない"
        if not any(self.parts):
            return "" if values[-1] == 0 else "内訳が空欄"
        return "内訳の計と総量が合わない" if self.total and sum(values[:-1]) != values[-1] else ""

    @property
    def values(self) -> list[Decimal]:
        return [number(v) if v else Decimal(0) for v in self.parts]

    @property
    def digits(self) -> int:
        return max([0, *(-n.as_tuple().exponent for v in (*self.parts, self.total) if v and (n := number(v)) is not None)])


@dataclass
class Result:
    path: Path | None              # できた Word（まだ量を書いていなければ None）
    materials: list[Row]
    wastes: list[Row]
    created: list[str] = field(default_factory=list)
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def _read(path: Path, columns: tuple[str, ...]) -> list[Row]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise RecyclingError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    lost = [c for c in columns[1:-2] if c not in [(h or "").strip() for h in rows.fieldnames or []]]
    if lost:
        raise RecyclingError(f"{Path(path).name} の1行目に「{'」「'.join(lost)}」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        v = [r.get(c, "") for c in columns]
        if any(v):
            out.append(Row(v[0], v[1], v[2], v[3:-3], *v[-3:]))
    return out


def write(path: Path, columns: tuple[str, ...], rows: list[Row]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(columns)
        w.writerows(x.row() for x in rows)


def first_materials() -> list[Row]:
    return [Row("", n, "m3", [""] * 3) for n in MATERIALS]


def first_wastes() -> list[Row]:
    return [Row("", n, "m3", [""] * 4) for n in WASTES]


def load(project: Path) -> tuple[list[Row], list[Row]]:
    d = Path(project) / "drafts"
    return tuple(_read(d / n, c) if (d / n).is_file() else [] for n, c in ((MATERIAL_NAME, MATERIAL_COLUMNS), (WASTE_NAME, WASTE_COLUMNS)))


def recorded(project: Path) -> bool:
    try:
        return any(x.written for rows in load(project) for x in rows)
    except (RecyclingError, OSError, csv.Error):
        return False


def _fmt(v: Decimal, digits: int) -> str:
    return f"{v:,.{digits}f}"


def _rate(top: Decimal, total: Decimal) -> str:
    return f"{(top * 100 / total).quantize(Decimal('0.1'), ROUND_HALF_UP)}" if total else "－"


def _merged(rows: list[Row]) -> list[Row]:
    """工区を合わせた行（同じ種類・単位ごと）。すべての行が計算できるときだけ使う。"""
    out: dict[tuple[str, str], Row] = {}
    for x in rows:
        k = (_flat(x.name), _flat(x.unit))
        if k in out:
            y = out[k]
            d = max(x.digits, y.digits)
            y.parts = [_fmt(a + b, d) for a, b in zip(y.values, x.values)]
        else:
            out[k] = Row(ALL, x.name, x.unit, [_fmt(v, x.digits) for v in x.values])
    return list(out.values())


def _lines(rows: list[Row], used: int) -> list[str]:
    """表の行。used は利用率の分子に入れる内訳の数（資材は2つ、副産物は1つ）。"""
    from .plantables import _cell
    out = []
    memo = lambda x: _cell("　".join(v for v in (x.basis, x.note) if v))  # noqa: E731

    def line(x: Row, name: str) -> str:
        v, d = x.values, x.digits
        return f"| {name} | {_cell(x.unit)} | {_fmt(sum(v), d)} | " + " | ".join(_fmt(p, d) for p in v) + f" | {_rate(sum(v[:used]), sum(v))} | {memo(x)} |"
    soils = [x for x in rows if x.name.startswith(SOIL)]
    last = len(rows) and max((i for i, x in enumerate(rows) if x.name.startswith(SOIL)), default=-1)
    for i, x in enumerate(rows):
        if x.problem:
            out.append(f"| {_cell(x.name)} | {_cell(x.unit)} | [要確認：{x.problem}] | " + " | ".join(_cell(p) for p in x.parts) + f" |  | {memo(x)} |")
        else:
            out.append(line(x, _cell(x.name)))
        if used == 1 and i == last and len(soils) > 1 and not any(y.problem for y in soils) and len({_flat(y.unit) for y in soils}) == 1:
            t = _merged([Row("", SOIL, y.unit, y.parts) for y in soils])[0]
            out.append(line(t, f"{SOIL} 計"))
    return out


def _tables(materials: list[Row], wastes: list[Row]) -> list[str]:
    out = ["**建設資材利用計画**", ""]
    if materials:
        out += ["| 建設資材 | 単位 | 総利用量 | 現場内利用可能量 | 再生材利用可能量 | 新材利用量 | 再生資源利用率（%） | 備考 |", "|" + "---|" * 8, *_lines(materials, 2)]
    else:
        out.append("[要確認：建設資材利用計画（使う建設資材の行がない）]")
    out += ["", "**建設副産物搬出計画**", ""]
    if wastes:
        out += ["| 副産物の種類 | 単位 | 発生量 | 現場内利用可能量 | 他工事への搬出可能量 | 再資源化施設への搬出可能量 | 最終処分量 | 現場内利用率（%） | 備考 |",
                "|" + "---|" * 9, *_lines(wastes, 1)]
    else:
        out.append("[要確認：建設副産物搬出計画（発生する副産物の行がない）]")
    return [*out, ""]


def markdown(project: Path, place: str = "") -> str:
    try:
        materials, wastes = load(project)
    except (RecyclingError, OSError, csv.Error) as e:
        return f"[要確認：リサイクル計画（{e}）]"
    if not any(x.written for x in (*materials, *wastes)):
        return "[要確認：リサイクル計画（画面の「記録の表に書く」の「リサイクル計画（資材）」「リサイクル計画（副産物）」に技術者が量を書く）]"
    places = list(dict.fromkeys(x.place for x in (*materials, *wastes)))
    if place:
        hit = [p for p in places if _flat(p) == _flat(place)]
        if not hit and _flat(place) != ALL:
            return f"[要確認：リサイクル計画に「{place}」の工区がない]"
        places = hit
    pick = lambda rows, p: [x for x in rows if x.place == p]  # noqa: E731
    out = []
    if not place and len(places) > 1 or place and not places:
        if any(x.problem for x in (*materials, *wastes)):
            out += ["[要確認：リサイクル計画の全体の計（量の決まらない行がある）]", ""]
        else:
            out += [f"（{ALL}）", "", *_tables(_merged(materials), _merged(wastes))]
    for p in places:
        out += [*([f"（{p or '[要確認：工区の名前]'}）", ""] if len(places) > 1 else []), *_tables(pick(materials, p), pick(wastes, p))]
    out.append("注）再生資源利用率は、現場内利用可能量と再生材利用可能量の計を総利用量で割った値、現場内利用率は、現場内利用可能量を発生量で割った値である。再生材利用可能量には、他工事からの流用材を含む。土砂・発生土の量は、地山換算とする。")
    return "\n".join(out) + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔リサイクル計画" in text else text


def check(materials: list[Row], wastes: list[Row]) -> list[str]:
    notes = []
    for what, rows in (("建設資材", materials), ("建設副産物", wastes)):
        bad = [f"{(x.place + ' ') if x.place else ''}{x.name or '（種類なし）'}（{x.problem}）" for x in rows if x.problem]
        if bad:
            notes.append(f"{what}の量が決まらない行：{_more(bad)}")
        keys = [(_flat(x.place), _flat(x.name), _flat(x.unit)) for x in rows]
        twice = [x.name for x, k in zip(rows, keys) if keys.count(k) > 1]
        if twice:
            notes.append(f"{what}に同じ工区・種類の行が2つ以上あります：{_more(list(dict.fromkeys(twice)))}")
        blank = [x.name for x in rows if x.written and not x.problem and sum(x.values) and not x.basis]
        if blank:
            notes.append(f"{what}の量の根拠（数量計算書など）が空欄：{_more(blank)}")
    for p in dict.fromkeys(x.place for x in (*materials, *wastes)):
        used = [x for x in materials if x.place == p and _flat(x.name) == "土砂"]
        made = [x for x in wastes if x.place == p and x.name.startswith(SOIL)]
        if used and made and not any(x.problem for x in (*used, *made)) and len({_flat(x.unit) for x in (*used, *made)}) == 1:
            a, b = sum(x.values[0] for x in used), sum(x.values[0] for x in made)
            if a != b:
                notes.append(f"{(p + '：') if p else ''}現場内で使う土砂の量（{a:,}）と、発生土の現場内利用の量（{b:,}）が違います（同じ量になるはず。土量の換算と流用先を確かめる）")
    dump = [x.name for x in wastes if not x.problem and x.values[-1] > 0 and not x.note]
    if dump:
        notes.append(f"最終処分量がある副産物は、再利用できない理由を備考に書いてください：{_more(dump)}")
    return notes


def hints(project: Path) -> list[str]:
    """数量計算データのうち、副産物・土砂の量の手がかりになりそうな項目（言葉だけの目安）。"""
    from .estimate import EstimateError, quantities
    try:
        rows = quantities(Path(project))
    except EstimateError:
        return []
    return [f"{r['工種']} {r['種別']} {r['合計']:,.{r['桁']}f}{r['単位']}" for r in rows
            if re.search(r"掘削|床掘|埋戻|盛土|残土|発生土|塊|取壊|撤去|切削|伐採|汚泥|路盤|砕石", f"{r['工種']}{r['種別']}{r['規格']}")]


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """記録の表がなければ、主な種類の行を入れて作る。量を書いてあれば、リサイクル計画書の Word を作る。"""
    from . import ledger, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    created = []
    for name, columns, rows in ((MATERIAL_NAME, MATERIAL_COLUMNS, first_materials()), (WASTE_NAME, WASTE_COLUMNS, first_wastes())):
        if not (project / "drafts" / name).is_file():
            write(project / "drafts" / name, columns, rows)
            created.append(name)
    materials, wastes = load(project)
    if not any(x.written for x in (*materials, *wastes)):
        found = hints(project)
        return Result(None, materials, wastes, created, notes=[f"数量計算データの手がかり：{_more(found)}"] if found else [])
    notes = check(materials, wastes)
    text = (f"# リサイクル計画書\n\n業務名：{led.get('業務名') or '[要確認：業務名]'}\n\n"
            f"建設副産物の発生抑制と再利用の促進について検討した結果を示す（{BASIS}）。\n\n{markdown(project)}")
    left = review_plan.pending(text)
    if not draft and left:
        raise RecyclingError(f"[要確認] が {left}件 残っているため、下書き表示を外せません")
    return Result(markdown_to_docx(text, project / "output" / OUT_NAME, draft=draft), materials, wastes, created, left, notes)
