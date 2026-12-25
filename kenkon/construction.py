"""施工計画（共通仕様書 第1211条(6)：計画工程表・使用機械・施工方法・施工管理・仮設備計画・特記事項その他）。
報告書の 〔施工計画〕（〔施工計画：使用機械〕）・〔計画工程表〕。

- drafts/施工計画.csv に、区分ごとの内容を1件1行で書く（技術者が書く）。
- drafts/施工計画_工程.csv に、作業を1行ずつ書く。施工日数は「数量 ÷（日当り施工量 × 班数）」、工程の日数はそれに割増係数
  （雨天・休日など）を掛けて1日未満を切り上げたもの。始まりと終わりは「前の作業」からプログラムが計算する。
- 数量が空欄の行は、数量計算データの同じ工種・種別・規格・単位の数量を使う。日当り施工量・係数・作業の順番は技術者が決める。
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from decimal import ROUND_CEILING, ROUND_HALF_UP, Decimal
from pathlib import Path

from .estimate import EstimateError, _flat, _more, _table, number

LIST_NAME, STEP_NAME = "施工計画.csv", "施工計画_工程.csv"          # drafts/ に置く
REPORT_NAME, OUT_NAME = "施工計画書.md", "施工計画書.docx"
COLUMNS = ("区分", "項目", "内容", "規格・能力", "数量", "根拠・備考")
STEP_COLUMNS = ("作業", "前の作業", "工種", "種別", "規格", "単位", "数量", "日当り施工量", "班数", "施工日数", "割増係数", "根拠", "備考")
CONDITION, METHOD, MACHINE, CONTROL, TEMPORARY, SPECIAL = "施工条件", "施工方法", "使用機械", "施工管理", "仮設備計画", "特記事項"
KINDS = (CONDITION, METHOD, MACHINE, CONTROL, TEMPORARY, SPECIAL)
NEEDED = (METHOD, MACHINE, CONTROL, TEMPORARY, SPECIAL)      # 第1211条(6)の1)。(ｲ)計画工程表は工程の表で見る
START = "着手"                 # 「前の作業」に書くと、工事の始めから行う作業
NONE = ("なし", "無し", "特になし")
TOKEN, STEP_TOKEN = "〔施工計画〕", "〔計画工程表〕"
TOKEN_RE = re.compile(r"〔施工計画(?:[：:]([^〔〕\n]+))?〕")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1211条(6)"
MONTH = 30                     # 計画工程表の1か月の日数


class ConstructionError(ValueError):
    pass


@dataclass
class Item:
    kind: str = ""
    name: str = ""
    text: str = ""
    spec: str = ""
    qty: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.kind, self.name, self.text, self.spec, self.qty, self.note]

    @property
    def written(self) -> bool:
        return any((self.name, self.text, self.spec, self.qty, self.note))


@dataclass
class Step:
    name: str = ""
    after: str = ""
    work: str = ""
    sort: str = ""
    spec: str = ""
    unit: str = ""
    qty: str = ""
    speed: str = ""
    teams: str = ""
    days: str = ""
    factor: str = ""
    basis: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.after, self.work, self.sort, self.spec, self.unit, self.qty, self.speed, self.teams, self.days, self.factor, self.basis, self.note]

    @property
    def label(self) -> str:
        return self.name or " ".join(x for x in (self.work, self.sort) if x)

    @property
    def written(self) -> bool:
        """日当り施工量か施工日数を書いてあるか（数量計算データから足しただけの行は数えない）。"""
        return bool(self.speed or self.days)


@dataclass
class Bar:
    step: Step
    qty: Decimal | None = None
    digits: int = 0
    work_days: Decimal | None = None       # 施工日数（割増の前）
    span: int | None = None                # 工程の日数
    begin: int | None = None               # 工事の始めから何日目か
    end: int | None = None
    error: str = ""


@dataclass
class Result:
    path: Path | None              # できた Word（何も書いていなければ None）
    bars: list[Bar]
    created: list[str] = field(default_factory=list)
    drafted: bool = False
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def _read(path: Path, need: str, columns: tuple[str, ...]) -> list[list[str]]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise ConstructionError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if need not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise ConstructionError(f"{Path(path).name} の1行目に「{need}」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in columns):
            out.append([r.get(c, "") for c in columns])
    return out


def _write(path: Path, columns: tuple[str, ...], rows: list) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(columns)
        w.writerows(x.row() for x in rows)


def write_items(path: Path, items: list[Item]) -> None:
    _write(path, COLUMNS, items)


def write_steps(path: Path, steps: list[Step]) -> None:
    _write(path, STEP_COLUMNS, steps)


def items_of(project: Path) -> list[Item]:
    f = Path(project) / "drafts" / LIST_NAME
    return [Item(*r) for r in _read(f, "内容", COLUMNS)] if f.is_file() else []


def steps_of(project: Path) -> list[Step]:
    f = Path(project) / "drafts" / STEP_NAME
    return [Step(*r) for r in _read(f, "日当り施工量", STEP_COLUMNS)] if f.is_file() else []


def recorded(project: Path) -> bool:
    try:
        return any(x.written for x in items_of(project)) or any(x.written for x in steps_of(project))
    except (ConstructionError, OSError, csv.Error):
        return False


def _ceil(v: Decimal) -> int:
    return int(v.to_integral_value(ROUND_CEILING))


def _positive(text: str) -> Decimal | None:
    v = number(text)
    return v if v is not None and v > 0 else None


def calculate(project: Path, steps: list[Step], table: dict | None = None) -> list[Bar]:
    """施工日数・工程の日数と、始まり・終わり。計算できない行と、その後の作業は空のまま（理由は error）。"""
    if table is None:
        try:
            table = _table(Path(project))
        except EstimateError as e:
            raise ConstructionError(str(e)) from None
    bars = []
    for x in steps:
        b = Bar(x)
        bars.append(b)
        if x.qty:
            b.qty = number(x.qty)
            b.digits = max(0, -b.qty.as_tuple().exponent) if b.qty is not None else 0
        elif (r := table.get(tuple(_flat(v) for v in (x.work, x.sort, x.spec, x.unit)))) is not None:
            b.qty, b.digits = r["合計"], r["桁"]
        factor = _positive(x.factor) if x.factor else Decimal(1)
        if x.days:
            b.work_days = _positive(x.days)
            b.error = "" if b.work_days is not None else "施工日数が数字ではない"
        else:
            speed, teams = _positive(x.speed), _positive(x.teams) if x.teams else Decimal(1)
            if not x.speed:
                b.error = "日当り施工量か施工日数がない"
            elif speed is None or teams is None:
                b.error = "日当り施工量か班数が数字ではない"
            elif b.qty is None or b.qty <= 0:
                b.error = "数量がない"
            else:
                b.work_days = b.qty / (speed * teams)
        if factor is None:
            b.error = b.error or "割増係数が数字ではない"
        elif b.work_days is not None:
            b.span = _ceil(b.work_days * factor)
    names: dict[str, list[int]] = {}
    for n, b in enumerate(bars):
        names.setdefault(_flat(b.step.label), []).append(n)
    before: list[list[int] | None] = []
    for n, b in enumerate(bars):
        words = [w for w in re.split(r"[、,，]", b.step.after) if w.strip()]
        if not words:
            before.append([n - 1] if n else [])
            continue
        prev: list[int] | None = []
        for w in words:
            if _flat(w) == START:
                continue
            hit = [i for i in names.get(_flat(w), []) if i != n]
            if len(hit) != 1:
                b.error = b.error or f"前の作業「{w.strip()}」が{'2つ以上ある' if hit else '見つからない'}"
                prev = None
                break
            prev.append(hit[0])
        before.append(prev)
    left = set(range(len(bars)))
    while left:         # 前の作業が決まったものから順に決める。残ったもの（輪になっているもの・計算できない作業の後）は空のまま
        ready = [n for n in left if bars[n].span is not None and before[n] is not None and all(bars[i].end is not None for i in before[n])]
        if not ready:
            break
        for n in ready:
            b = bars[n]
            b.begin = max((bars[i].end for i in before[n]), default=0) + 1
            b.end = b.begin + b.span - 1
            left.discard(n)
    for n in left:
        if not bars[n].error:
            bars[n].error = "前の作業の日数が決まらない（前の作業が輪になっている場合を含む）"
    return bars


def total_days(bars: list[Bar]) -> int | None:
    return max(b.end for b in bars) if bars and all(b.end is not None for b in bars) else None


def _one_digit(v: Decimal) -> str:
    return f"{v.quantize(Decimal('0.1'), ROUND_HALF_UP):,}"


def steps_markdown(project: Path) -> str:
    """〔計画工程表〕：施工日数の計算の表と、30日ごとの棒の表。"""
    from .plantables import _cell
    try:
        steps = steps_of(project)
        if not any(x.written for x in steps):
            return "[要確認：計画工程表（画面の「施工計画書を作る」で作業の表を作り、「記録の表に書く」の「施工計画の工程」に技術者が日当り施工量などを書く）]"
        bars = calculate(project, steps)
    except (ConstructionError, OSError, csv.Error) as e:
        return f"[要確認：計画工程表（{e}）]"
    out = ["| 作業 | 施工数量 | 単位 | 日当り施工量 | 班数 | 施工日数 | 割増係数 | 工程の日数 | 根拠 |", "|" + "---|" * 9]
    for b in bars:
        x = b.step
        out.append("| " + " | ".join((
            _cell(x.label) or "[要確認：作業の名前]", f"{b.qty:,.{b.digits}f}" if b.qty is not None else "", _cell(x.unit), _cell(x.speed), _cell(x.teams),
            _one_digit(b.work_days) if b.work_days is not None else "", _cell(x.factor),
            str(b.span) if b.span is not None else f"[要確認：{_cell(b.error)}]", _cell("　".join(v for v in (x.basis, x.note) if v)))) + " |")
    out += ["", "施工日数は、施工数量を日当り施工量と班数で割って求めた。工程の日数は、施工日数に割増係数（雨天・休日など）を掛け、1日未満を切り上げた。", ""]
    end = total_days(bars)
    if end is None:
        bad = [f"{b.step.label}：{b.error}" for b in bars if b.end is None]
        return "\n".join(out) + f"[要確認：計画工程表（日数の決まらない作業がある。{_cell(_more(bad))}）]\n"
    months = (end + MONTH - 1) // MONTH
    out += ["| 作業 | 期間（日目） | " + " | ".join(f"{m}" for m in range(1, months + 1)) + " |", "|" + "---|" * (months + 2)]
    for b in bars:
        cells = ["■" if b.begin <= m * MONTH and b.end > (m - 1) * MONTH else "" for m in range(1, months + 1)]
        out.append(f"| {_cell(b.step.label)} | {b.begin}〜{b.end} | " + " | ".join(cells) + " |")
    out += ["", f"表の1、2、…は、工事の始めから{MONTH}日ごとの期間を示す。全体の工程は{end}日（約{_one_digit(Decimal(end) / MONTH)}か月）である。"]
    return "\n".join(out) + "\n"


def _kind_table(kind: str, items: list[Item]) -> str:
    from .plantables import _cell
    mine = [x for x in items if x.kind == kind and x.written]
    if not mine:
        return f"[要確認：{kind}（画面の「記録の表に書く」の「施工計画」に技術者が書く。ないときは、内容に「なし」と書く）]"
    if all(x.text in NONE and not x.name for x in mine):
        return "特に記載する事項はない。"
    heads = [("項目", lambda x: x.name), ("内容", lambda x: x.text), ("規格・能力", lambda x: x.spec), ("数量", lambda x: x.qty), ("根拠・備考", lambda x: x.note)]
    heads = [(h, get) for h, get in heads if any(get(x) for x in mine)]      # どの行にも書いていない列は出さない
    out = ["| No. | " + " | ".join(h for h, _ in heads) + " |", "|" + "---|" * (len(heads) + 1)]
    return "\n".join(out + [f"| {n} | " + " | ".join(_cell(get(x)) for _, get in heads) + " |" for n, x in enumerate(mine, 1)])


def markdown(project: Path, kind: str = "") -> str:
    try:
        items = items_of(project)
    except (ConstructionError, OSError, csv.Error) as e:
        return f"[要確認：施工計画（{e}）]"
    if kind:
        hit = [k for k in KINDS if _flat(k) == _flat(kind)]
        return _kind_table(hit[0], items) + "\n" if hit else f"[要確認：施工計画の区分は {'・'.join(KINDS)} のどれか（「{kind}」はない）]"
    if not any(x.written for x in items):
        return "[要確認：施工計画（画面の「記録の表に書く」の「施工計画」に技術者が、施工方法・使用機械などを書く）]"
    out = []
    for k in KINDS:
        if k in NEEDED or any(x.kind == k and x.written for x in items):
            out += [f"**{k}**", "", _kind_table(k, items), ""]
    return "\n".join(out).rstrip() + "\n"


def expand(text: str, project: Path) -> str:
    if "〔施工計画" in text:
        text = TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text)
    return text.replace(STEP_TOKEN, steps_markdown(Path(project)).rstrip("\n")) if STEP_TOKEN in text else text


_SECTION = {CONDITION: r"施工条件", METHOD: r"施工(?:方法|要領|順序|手順)", MACHINE: r"(?:主要な?|主な)?(?:使用|施工)機械", CONTROL: r"施工管理",
            TEMPORARY: r"仮設備?(?:工)?計画"}


def _own(title: str, chapter: str) -> list[str]:
    """節の題名がちょうど当たる印（施工計画の全体を示す題名は除く）。"""
    t = re.sub(r"[\s　]+", "", title)
    if re.fullmatch(r"(?:計画|施工|工事)工程表?", t) or t in ("工程表", "工程計画") and "施工" in chapter:
        return [STEP_TOKEN]
    return [f"〔施工計画：{k}〕" for k, pat in _SECTION.items() if re.fullmatch(pat, t)]


def tokens(title: str, chapter: str, others: tuple[str, ...] = ()) -> list[str]:
    """報告書の節の題名 → 入れる印。「工程表」は、章の題名に「施工」があるときだけ（業務の工程表と取り違えない）。
    others は同じ章のほかの節の題名。使用機械・工程表などの節が別にあれば、「施工計画」の節にはその表を入れない（同じ表を2度出さない）。"""
    if not re.fullmatch(r"(?:概略)?施工計画書?(?:の?検討)?", re.sub(r"[\s　]+", "", title)):
        return _own(title, chapter)
    there = {m for t in others for m in _own(t, chapter)}
    kinds = [k for k in KINDS if f"〔施工計画：{k}〕" not in there]
    first = [TOKEN] if len(kinds) == len(KINDS) else [f"〔施工計画：{k}〕" for k in kinds if k in NEEDED]
    return first + ([] if STEP_TOKEN in there else [STEP_TOKEN])


def check(items: list[Item], bars: list[Bar]) -> list[str]:
    notes = []
    lack = [k for k in NEEDED if not any(x.kind == k and x.written for x in items)]
    if lack:
        notes.append(f"まだ書いていない区分：{'、'.join(lack)}（{BASIS}。ないときは、内容に「なし」と書く）")
    odd = [x.kind or "空欄" for x in items if x.written and x.kind not in KINDS]
    if odd:
        notes.append(f"区分は {'／'.join(KINDS)} のいずれかにしてください（{'、'.join(dict.fromkeys(odd))}）。このままでは表に出ません")
    used = [b for b in bars if b.step.written]
    if not used:
        notes.append("計画工程表の作業に、日当り施工量か施工日数がまだありません")
        return notes
    bad = [b for b in bars if b.end is None]
    if bad:
        notes.append("日数の決まらない作業：" + _more([f"{b.step.label or '（名前なし）'}（{b.error}）" for b in bad]))
    plain = [b.step.label for b in used if not b.step.factor]
    if plain:
        notes.append(f"割増係数（雨天・休日など）が空欄の作業は、施工日数をそのまま工程の日数にしています：{_more(plain)}")
    low = [b.step.label for b in used if (v := _positive(b.step.factor)) is not None and v < 1]
    if low:
        notes.append(f"割増係数が1より小さい作業：{_more(low)}")
    no = [b.step.label for b in used if not b.step.basis]
    if no:
        notes.append(f"日当り施工量・施工日数の根拠が空欄の作業：{_more(no)}")
    return notes


def first_steps(project: Path) -> list[Step]:
    """初めの作業の表：準備工、数量計算データの項目、後片付け。順番・日当り施工量は技術者が書く。"""
    try:
        rows = _table(Path(project)).values()
    except EstimateError as e:
        raise ConstructionError(str(e)) from None
    return [Step("準備工"), *(Step(f"{r['工種']} {r['種別']}".strip(), "", r["工種"], r["種別"], r["規格"], r["単位"]) for r in rows), Step("後片付け")]


def _report(project: Path) -> Path | None:
    from .meeting_items import is_report_chapter
    found = [f for f in sorted((project / "drafts").glob("*施工計画書*.md")) if not is_report_chapter(f.name)]
    return found[0] if found else None


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """記録の表がなければ作る。書いてあれば、施工計画書の下書き（まだなければ）と Word を作る。"""
    from . import ledger, review_plan, wordstyle
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    d = project / "drafts"
    created = []
    if not (d / LIST_NAME).is_file():
        write_items(d / LIST_NAME, [Item(k) for k in KINDS])
        created.append(LIST_NAME)
    if not (d / STEP_NAME).is_file():
        write_steps(d / STEP_NAME, first_steps(project))
        created.append(STEP_NAME)
    items = items_of(project)
    bars = calculate(project, steps_of(project))
    notes = check(items, bars)
    if not recorded(project):
        return Result(None, bars, created, notes=notes)
    src = _report(project)
    drafted = src is None
    if src is None:
        src = d / REPORT_NAME
        parts = [(k, f"〔施工計画：{k}〕") for k in (CONDITION, METHOD)] + [("計画工程表", STEP_TOKEN)] + [(k, f"〔施工計画：{k}〕") for k in KINDS[2:]]
        src.write_text("# 施工計画書\n\n" + "\n".join(f"## {n} {t}\n\n{token}\n" for n, (t, token) in enumerate(parts, 1)), encoding="utf-8")
    raw = src.read_text(encoding="utf-8-sig")
    body = review_plan.render(raw, project, led)
    if not draft:
        try:
            review_plan.final_guard(body, raw)
        except ValueError as e:
            raise ConstructionError(str(e)) from None
    title = src.stem
    out = markdown_to_docx(body, project / "output" / f"{title}.docx", ledger=led, title=title, draft=draft,
                           style=wordstyle.find(project, wordstyle.kind_of(title)), photos=project)
    return Result(out, bars, created, drafted, review_plan.pending(body), notes)
