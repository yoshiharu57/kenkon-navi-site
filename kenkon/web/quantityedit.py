"""数量計算データ（quantities/*.yaml）を、画面で書くための読み書き。

- 種別ごとに、工種・種別・規格・単位・根拠などの欄と、計算の表（名称・式・部品・値・控除・備考）、断面表（測点・追加距離・断面積）。
- 値は「A1=12.5、A2=14.3、L=20」のように書く。計算はすべてプログラム（kenkon.quantity）が行い、画面では値を計算しない。
- もとのデータに重ねて書くので、画面にない項目は落とさず、変えていない行は値の書き方も変えない。
- 計算できない内容（値の抜け・式の誤り・根拠なしなど）は保存しない。
"""

from __future__ import annotations

import copy
import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

import yaml

from .. import quantity, quantity_parts
from .bridgeedit import NeedText, _text
from .tableedit import _one_line, digest

FIELDS = ("工種", "種別", "規格", "単位", "根拠", "区間", "丸め", "明細丸め", "共通値", "断面積列")
CALC = ("名称", "式", "部品", "値", "控除", "備考")
SECTION = ("測点", "追加距離", "断面積")
MAX_ITEMS, MAX_ROWS = 100, 500
_VALUE = re.compile(r"([^\W\d]\w*)\s*[=:]\s*([-+]?(?:\d+\.?\d*|\.\d+))")


def _load(path: Path) -> dict:
    try:
        doc = yaml.safe_load(path.read_text(encoding="utf-8-sig")) or {}
    except (UnicodeDecodeError, yaml.YAMLError):
        raise NeedText(f"{path.name} の書き方に誤りがあり、画面の表で開けません。文字のまま直してください") from None
    items = doc.get("工種一覧") or [] if isinstance(doc, dict) else None
    if not isinstance(items, list) or not all(isinstance(x, dict) for x in items):
        raise NeedText(f"{path.name} の「工種一覧」を画面の表で開けません。文字のまま直してください")
    return doc


def _values(v) -> str:
    return "、".join(f"{k}={x}" for k, x in v.items()) if isinstance(v, dict) else ""


def _calc_row(r: dict) -> list[str]:
    return [_one_line(r.get("名称")), _one_line(r.get("式")), _one_line(r.get("部品")), _values(r.get("値")), "控除" if r.get("控除") else "",
            _one_line(r.get("備考"))]


def _item(x: dict, path: Path) -> tuple[dict[str, str], list[list[str]], list[list[str]]]:
    calc, table, col = x.get("計算") or [], x.get("断面表") or [], x.get("断面積列")
    ok = isinstance(calc, list) and all(isinstance(r, dict) and not set(r) - set(CALC) and isinstance(r.get("値") or {}, dict) for r in calc)
    ok = ok and isinstance(table, list) and all(isinstance(r, dict) and not set(r) - {"測点", "追加距離", col} for r in table)
    if not ok or not isinstance(x.get("共通値") or {}, dict):
        raise NeedText(f"{path.name} の「{x.get('種別') or '種別なし'}」に、画面の表にない項目があります（断面表に2列以上あるものなど）。文字のまま直してください")
    fields = {k: _values(x.get(k)) if k == "共通値" else _one_line(x.get(k)) for k in FIELDS}
    return fields, [_calc_row(r) for r in calc], [[_one_line(r.get("測点")), _one_line(r.get("追加距離")), _one_line(r.get(col))] for r in table]


def read(path: Path) -> dict:
    """{"fields": key → 文字, "sheets": 名前 → 行, "count": 種別の数}。key は「0/工種」、表は「計算:0」「断面:0」。最後の番号は書き足す欄。"""
    doc = _load(path)
    fields = {"表題": _one_line(doc.get("表題")), "区間": _one_line(doc.get("区間"))}
    sheets: dict[str, list[list[str]]] = {}
    items = doc.get("工種一覧") or []
    if len(items) >= MAX_ITEMS:
        raise NeedText(f"{path.name} は種別が {len(items)}件あります。画面で書けるのは {MAX_ITEMS - 1}件までです。ファイルを分けるか、文字のまま直してください")
    for n, x in enumerate([*items, {}]):
        f, calc, table = _item(x, path)
        fields |= {f"{n}/{k}": v for k, v in f.items()} | {f"{n}/消す": ""}
        sheets[f"計算:{n}"], sheets[f"断面:{n}"] = calc, table
    return {"fields": fields, "sheets": sheets, "count": len(items)}


def clean(data) -> dict:
    """画面から受け取った内容。形が違えば ValueError。種別の数は表の名前（計算:0…）から数える（開いたあとに増減していても、書いた内容を出し直せる）。"""
    fields, sheets = (data.get("@"), {k: v for k, v in data.items() if k != "@"}) if isinstance(data, dict) else (None, None)
    count = len(sheets or ()) // 2 - 1
    want = {"表題", "区間", *(f"{n}/{k}" for n in range(count + 1) for k in (*FIELDS, "消す"))}
    if not isinstance(fields, dict) or not 0 <= count < MAX_ITEMS or set(fields) != want \
            or set(sheets) != {f"{k}:{n}" for n in range(count + 1) for k in ("計算", "断面")} \
            or not all(isinstance(v, str) for v in fields.values()):
        raise ValueError("画面の内容を受け取れませんでした")
    for name, rows in sheets.items():
        w = len(CALC if name.startswith("計算") else SECTION)
        if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
                isinstance(r, list) and len(r) == w and all(isinstance(c, str) for c in r) for r in rows):
            raise ValueError("画面の内容を受け取れませんでした")
    return {"fields": {k: _one_line(v) for k, v in fields.items()},
            "sheets": {n: [[_one_line(c) for c in r] for r in rows if any(c.strip() for c in r)] for n, rows in sheets.items()}, "count": count}


def _num(text: str):
    """YAML に書く数。小数の丸めで値が変わるものは文字のまま（計算は Decimal で行う）。数でなければ文字のまま返し、計算のときに知らせる。"""
    t = unicodedata.normalize("NFKC", text).strip()
    try:
        d = Decimal(t)
    except InvalidOperation:
        return text
    if not d.is_finite():
        return text
    if d == d.to_integral() and "." not in t and "E" not in t.upper():
        return int(d)
    return float(t) if Decimal(str(float(t))) == d else t


def parse_values(text: str, where: str) -> dict:
    """「A1=12.5、A2=14.3」→ {A1: 12.5, A2: 14.3}。"""
    out = {}
    for part in re.split(r"[、,;\n]|\s+(?=[^\W\d]\w*\s*[=:])", unicodedata.normalize("NFKC", text)):
        if not part.strip():
            continue
        m = _VALUE.fullmatch(part.strip())
        if not m:
            raise quantity.QuantityError(f"{where}：値「{part.strip()}」は「A1=12.5」のように書いてください")
        if m.group(1) in out:
            raise quantity.QuantityError(f"{where}：値「{m.group(1)}」が2回あります")
        out[m.group(1)] = _num(m.group(2))
    return out


def _formula(text: str) -> str:
    return unicodedata.normalize("NFKC", text).replace("^", "**")


def _merge(old: dict, got: dict, now: dict) -> dict:
    doc = copy.deepcopy(old)
    f, was = got["fields"], now["fields"]
    for k in ("表題", "区間"):
        if f[k] != was[k]:
            doc[k] = f[k]
    items = []
    for n, x in enumerate([*(doc.get("工種一覧") or []), {}]):
        calc, table = got["sheets"][f"計算:{n}"], got["sheets"][f"断面:{n}"]
        new = n == now["count"]
        if f[f"{n}/消す"] or new and not calc and not table and not any(f[f"{n}/{k}"] for k in FIELDS):
            continue
        name = f[f"{n}/種別"] or f"{n + 1}番目"
        for k in FIELDS:
            v = f[f"{n}/{k}"]
            if v == was[f"{n}/{k}"]:
                continue
            if not v and k not in ("規格",):
                x.pop(k, None)
            elif k == "共通値":
                x[k] = parse_values(v, f"{name}の共通値")
            else:
                x[k] = _num(v) if k in ("丸め", "明細丸め") else v
        if calc != now["sheets"][f"計算:{n}"]:
            before = {tuple(_calc_row(r)): r for r in x.get("計算") or []}      # 変えていない行は、もとの書き方のまま
            rows = []
            for m, r in enumerate(calc, 1):
                if tuple(r) in before:
                    rows.append(before[tuple(r)])
                    continue
                row = {"名称": r[0]}
                if r[1]:
                    row["式"] = _formula(r[1])
                if r[2]:
                    row["部品"] = r[2]
                row["値"] = parse_values(r[3], f"{name}の計算{m}行目")
                if r[4]:
                    row["控除"] = True
                if r[5]:
                    row["備考"] = r[5]
                rows.append(row)
            x["計算"] = rows
            if not rows:
                x.pop("計算")
        col = f[f"{n}/断面積列"]
        if table != now["sheets"][f"断面:{n}"] or table and col != was[f"{n}/断面積列"]:
            if table and not col:
                raise quantity.QuantityError(f"{name}：断面表を使うときは「断面積の名前」（例：掘削）を書いてください")
            x["断面表"] = [{"測点": r[0], "追加距離": _num(r[1]) if r[1] else None, col: _num(r[2]) if r[2] else None} for r in table]
            if not table:
                x.pop("断面表")
        items.append(x)
    doc["工種一覧"] = items
    return doc


def _calc(path: Path, shown: str) -> tuple[str, list[quantity.Item]]:
    try:
        return quantity.load(path)
    except quantity.QuantityError as e:
        raise quantity.QuantityError(str(e).replace(path.name, shown)) from None
    except (ValueError, TypeError, ArithmeticError, SyntaxError) as e:
        raise quantity.QuantityError(f"計算できない内容があります（{e}）") from None


def save(path: Path, got: dict, seen: str) -> list[quantity.Item]:
    """数量計算データを書き、計算した結果を返す。計算できなければ書かずに QuantityError。"""
    if digest(path) != seen:
        raise quantity.QuantityError("この数量計算データは、画面を開いたあとに書き換えられています（保存していません）。"
                                     "書いた内容を控えてから、画面を開き直してください")
    try:
        text = _text(_merge(_load(path), got, read(path)), path.read_text(encoding="utf-8-sig"))
        tmp = path.with_name(f".{path.name}.tmp")
        tmp.write_text(text, encoding="utf-8")
        try:
            _, items = _calc(tmp, path.name)
        except quantity.QuantityError:
            tmp.unlink()
            raise
    except quantity.QuantityError as e:
        raise quantity.QuantityError(f"{e}（保存していません）") from None
    tmp.replace(path)
    return items


def results(path: Path) -> list[dict]:
    """保存してある内容の計算結果（画面の表）。計算できなければ空。"""
    try:
        _, items = _calc(path, path.name)
    except quantity.QuantityError:
        return []
    fmt = lambda v, d: f"{quantity.round_half_up(v, d):,.{max(d, 0)}f}"  # noqa: E731
    return [{"item": it, "total": fmt(it.total, it.digits),
             "rows": [(r.name, r.expr, r.substituted, fmt(r.rounded, it.row_digits), r.note) for r in it.rows]} for it in items]


def parts() -> list[quantity_parts.Part]:
    return list(quantity_parts.PARTS.values())
