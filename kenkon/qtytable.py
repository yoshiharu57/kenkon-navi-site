"""設計書の数量総括表・内訳書から、業務内容（項目・規格・単位・数量）の行を読み取る。

- 文字のある PDF：ページの絵の罫線でマスを見つけ、その中の文字を拾う（文字の並びだけでは列がわからないため）。
- Excel・スキャンの読み取り（ocr.py）：1行をタブでつないだ文字を、見出しの行の列にそって読む。
数量のある行だけを拾う（「1式」だけの上の段・直接経費や消費税などの費用の行は除く）。「数量（前回）」「数量（今回）」の表は今回の数量を使う。
書いてあるとおりに写すだけで、足したり補ったりしない。読めない数量・単位は空欄にして知らせる。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from . import grid, locmap

MAX_PAGES = 30                    # 1つの資料で、罫線の表を見るページの上限
_ITEM = re.compile("工種|種別|細別|名称|項目|工事区分|業務内容|費目|区分")
_SPEC = re.compile("規格|形状|寸法|仕様|内容|条件")
_WORD = re.compile(r"数\s*量")
# 費用の行（数量があっても業務内容ではない）
_COST = re.compile(r"直接(?:人件|経|測量|原|調査)|電子.写|表紙.*費|(?:人件|事務用品|旅費|交通|経|諸経|業務管理|一般管理|使用料|作成|製本|運搬|機械)費|原価|価格|消費税|請負|合計|小計|^計$|^\s*[*※＊]|電子複写|製本|印刷|印紙|電子計算機|使用料")
_MEET = re.compile(r"打合せ|打ち合わせ|設計協議|着手[・、].*納入|初回[・、].*最終|^中間のみ")
UNITS = ("km2", "km", "m2", "m3", "ha", "m", "t", "kg", "橋", "基", "箇所", "業務", "式", "件", "回", "本", "日", "断面", "地点", "路線", "工区", "枚", "部", "冊",
         "人", "孔", "点", "面", "測線", "測点", "試料", "季", "ブロック", "構造物", "径間", "人日", "個", "台", "組")


@dataclass
class Row:
    item: str
    spec: str
    unit: str
    qty: float | int | None
    page: int
    unsure: str = ""              # 読めなかった単位・数量のもとの文字

    def ledger(self) -> dict:
        return {"項目": self.item, "数量": self.qty, "単位": self.unit, "備考": self.spec}


@dataclass
class Table:
    rows: list[Row] = field(default_factory=list)
    pages: list[int] = field(default_factory=list)
    meetings: list[Row] = field(default_factory=list)      # 打合せの行（台帳では打合せの欄に書く）
    dropped: list[str] = field(default_factory=list)       # 今回の数量が 0 の行（変更でなくなった）
    changed: bool = False                                  # 前回・今回の列がある


def _n(t: str) -> str:
    t = unicodedata.normalize("NFKC", str(t or "")).replace("㎡", "m2")
    return re.sub(r"\s+", " ", t).strip()


def _bare(t: str) -> str:
    return re.sub(r"\s", "", _n(t))


@dataclass
class _Cols:
    items: list[int]
    spec: int | None
    unit: int | None
    qty: int
    before: int | None


def _columns(cells: list[str]) -> _Cols | None:
    """見出しの行 → 列の場所。項目・単位・数量の3つがそろう行だけ。"""
    t = [_bare(c) for c in cells]
    qty = [i for i, x in enumerate(t) if re.search("数量|員数", x) and len(x) <= 10]
    # 読み取りで「数」「量」が崩れても、「前回」「今回」の並びでわかる
    now = [i for i, x in enumerate(t) if re.search("今回|変更後", x) and len(x) <= 10]
    old = [i for i, x in enumerate(t) if re.search("前回|変更前|当初|元設計", x) and len(x) <= 10]
    unit = next((i for i, x in enumerate(t) if re.fullmatch(r".?位|単.?|単位", x)), None)
    items = [i for i, x in enumerate(t) if _ITEM.search(x) and i not in qty and len(x) <= 30]
    q = now[-1] if now else next((i for i in reversed(qty) if i not in old), None)
    if q is None or unit is None or not items or items[0] > min(q, unit):
        return None
    items = [i for i in items if i < min(q, unit)] or items[:1]
    spec = next((i for i, x in enumerate(t) if _SPEC.search(x) and i not in items and i < max(q, unit)), None)
    if spec is None and items[-1] + 1 < min(q, unit):
        spec = min(q, unit) - 1             # 「規格」の見出しが読めなくても、単位の前の列
    return _Cols(items, spec, unit, q, old[0] if old else None)


def _unit(t: str, scan: bool) -> tuple[str, str]:
    """（単位, 読めなかった文字）。"""
    x = _bare(t).replace("ヶ所", "箇所").replace("か所", "箇所").replace("ケ所", "箇所").replace("カ所", "箇所").replace("ヵ所", "箇所")
    if scan and re.match(r"[^\w|｜'.・、。]", x):          # 「< m」は km の崩れたもの。残りだけを単位にしない
        return "", _n(t)
    x = re.sub(r"^[^\w㎡]+|[^\w]+$", "", x)
    if x in UNITS:
        return x, ""
    if low := next((u for u in UNITS if u == x.lower()), ""):
        return low, ""
    if scan:
        return ("箇所", "") if len(x) == 2 and x.endswith("所") else ("", _n(t))          # 簡所・科所は「箇所」の読み違い
    return (x, "") if re.fullmatch(r"[一-龥ァ-ヶー]{1,5}", x) else ("", _n(t))              # 「地点回」のような単位


def _number(t: str) -> float | int | None:
    x = _bare(t).replace(",", "").strip("()・'`. ")
    m = re.fullmatch(r"\d+(?:\.\d+)?", x)
    if not m:
        return None
    v = float(x)
    return int(v) if v == int(v) else v


def _item(t: str) -> str:
    """項目の名前。積算の条件の行（A=0.004,B=3,…）は除く。"""
    x = re.split(r"\s+\S{0,3}(?:=|(?<=[A-Z])[.,]\s*\d)|(?<![A-Za-z])[A-Z]\s*=", " " + _n(t))[0]
    x = re.sub(r"\s+(?:[^\w\s（(「]|[^\w\s]{2,})+\s*$", "", x)
    return re.sub(r"(?<=[^\x00-\x7f])\s+|\s+(?=[^\x00-\x7f])", "", x).strip(" *※")


def _read(rows: list[tuple[int, list[str]]], out: Table, scans: set[int] = frozenset()) -> None:
    """（ページ, マス）の並び → 行。見出しの行が出るたびに列を決め直す。"""
    cols: _Cols | None = None
    upper = ""                      # 数量のない上の段（項目が空欄の行に使う）
    last = 0
    for page, cells in rows:
        if page != last and cols is None:
            upper = ""
        last = page
        if found := _columns(cells):
            cols, upper = found, ""
            out.changed = out.changed or found.before is not None
            continue
        if cols is None:
            continue

        def at(i: int | None) -> str:
            return cells[i] if i is not None and i < len(cells) else ""
        names = [_item(at(i)) for i in cols.items]
        name = next((x for x in reversed(names) if x), "")
        raw_name = " ".join(at(i) for i in cols.items)
        q, raw = _number(at(cols.qty)), _n(at(cols.qty))
        unit_cell = _bare(at(cols.unit))
        level = re.fullmatch(r"[\dーュｭlI|]*\s*式", unit_cell) and unit_cell != "式"      # 「1式」：下に内訳のある段
        # スキャンでは、単位が読めているのに数量のない行は、数量を読み落とした行とみて残す（黙って抜かない）
        lost = page in scans and q is None and not level and bool(name) and unit_cell != "式" and bool(_unit(at(cols.unit), True)[0])
        if (not raw or level) and not lost:
            if name and not raw:
                upper = name
            continue
        if page in scans:                   # 積算の条件の行（A=2,B=1）の読み違いの残り
            name = re.sub(r"(?<=[一-龥ァ-ヶ）)])[^一-龥ぁ-んァ-ヶ（()）]*\d[^一-龥ぁ-んァ-ヶ（()）]*$", "", name)
        name = name or upper
        if q is None and not lost and not re.search(r"\d", raw):
            continue
        if not name or not re.search(r"[一-龥ァ-ヶA-Za-z]", name) or _COST.search(_bare(raw_name)) or _COST.search(name):
            continue
        spec = _n(at(cols.spec)) if cols.spec is not None else ""
        if q == 0:
            if cols.before is not None:
                out.dropped.append(name + (f"（{spec}）" if spec else ""))
            continue
        unit, bad = _unit(at(cols.unit), page in scans)
        if page not in scans and (q is None or len(name) > 40):          # 図面の中の表など、数量の表でないもの
            continue
        row = Row(name, spec, unit, q, page, "・".join(x for x in (f"単位「{bad}」" if bad else "" if unit else "単位なし", (f"数量「{raw}」" if raw else "数量が読めない") if q is None else "") if x))
        (out.meetings if _MEET.search(name) else out.rows).append(row)
        if page not in out.pages:
            out.pages.append(page)


_MARK = re.compile(r"^===== .+ p\.(\d+) =====$")


def from_text(text: str, scans: set[int] = frozenset()) -> Table:
    """タブでつないだ行（Excel・スキャンの読み取り）から。scans は機械で読み取ったページ。"""
    rows, page = [], 1
    for ln in text.splitlines():
        if m := _MARK.match(ln):
            page = int(m.group(1))
        elif "\t" in ln:
            rows.append((page, ln.split("\t")))
    out = Table()
    _read(rows, out, scans)
    return out


def _likely(text: str) -> bool:
    t = _bare(text)
    return "数量" in t and "単位" in t and bool(_ITEM.search(t))


def cells(path: Path, no: int) -> list[list[list[str]]]:
    """文字のある PDF の1ページの表（表 → 行 → マスの文字）。"""
    st = Path(path).stat()
    return _cells(str(path), no, st.st_mtime_ns, st.st_size)


@lru_cache(maxsize=256)
def _cells(path: str, no: int, _mtime: int, _size: int) -> list[list[list[str]]]:
    im = locmap.render(Path(path), no, 2400).convert("L")
    found = grid.tables(im)
    out: list[list[list[str]]] = []
    if not found:
        return out
    with locmap._lock:
        doc = locmap._open(Path(path))
        try:
            page = doc[no - 1]
            text = page.get_textpage()
            x0, y0, x1, y1 = page.get_mediabox() if page.get_rotation() == 0 else (0, 0, *page.get_size())
            if page.get_rotation() == 0:
                x0, y0, x1, y1 = page.get_cropbox() or (x0, y0, x1, y1)
            sx, sy = (x1 - x0) / im.width, (y1 - y0) / im.height
            turned = page.get_rotation() != 0
            for g in found:
                rows = []
                for r in range(g.rows):
                    line = []
                    for c in range(g.cols):
                        a, b, d, e = g.cell(r, c)
                        box = (x0 + a * sx, y1 - e * sy, x0 + d * sx, y1 - b * sy)
                        if turned:
                            box = _unturn(box, page.get_rotation(), *page.get_size())
                        line.append(re.sub(r"\s+", " ", text.get_text_bounded(*box)).strip())
                    rows.append(line)
                out.append(rows)
            text.close()
            page.close()
        finally:
            doc.close()
    return out


def _unturn(box, rotation: int, w: float, h: float):
    """回して表示するページの場所（左下が原点）→ 回す前の場所。w・h は表示の大きさ。"""
    x0, y0, x1, y1 = box

    def one(x, y):
        return {90: (h - y, x), 180: (w - x, h - y), 270: (y, w - x)}[rotation % 360]
    (a, b), (c, d) = one(x0, y0), one(x1, y1)
    return min(a, c), min(b, d), max(a, c), max(b, d)


def from_pdf(path: Path, texts: list[tuple[int, str]]) -> Table:
    """文字のある PDF から。texts は（ページ, 文字）。数量の表らしい言葉のあるページだけを見る。"""
    out = Table()
    rows: list[tuple[int, list[str]]] = []
    for no, _ in [x for x in texts if _likely(x[1])][:MAX_PAGES]:
        try:
            for t in cells(Path(path), no):
                rows += [(no, r) for r in t]
        except (locmap.LocmapError, OSError):
            continue
    _read(rows, out)
    return out


def note(t: Table) -> str:
    """候補につける注意。"""
    out = ["設計書の数量の表から写した。まとめの段の行も入ることがある。項目の名前・数量は表と見比べる"]
    if t.changed:
        out.append("「今回」の列の数量を使った")
    if t.dropped:
        out.append(f"今回の数量が 0 の行は入れていない：{'、'.join(t.dropped[:4])}{' ほか' if len(t.dropped) > 4 else ''}")
    if t.meetings:
        out.append("打合せの行は入れていない（打合せの欄に書く）")
    if bad := [f"{r.item}（{r.unsure}）" for r in t.rows if r.unsure]:
        out.append(f"読めない単位・数量：{'、'.join(bad[:4])}{' ほか' if len(bad) > 4 else ''}")
    return "。".join(out)
