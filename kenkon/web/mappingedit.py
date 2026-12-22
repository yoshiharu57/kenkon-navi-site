"""発注者の様式への差し込み定義（forms/*.yaml）を、様式の見取り図を見ながら書くための読み書き。

- 定義がまだなければ、様式の見出し（「業務名」「着手日」など）の右か下の空いたセルに入れる候補を並べる（保存するまで書かない）。
- 変えていない行は、もとの書き方のまま残す。様式のファイルは書き換えない。
"""

from __future__ import annotations

import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, range_boundaries
from openpyxl.utils.exceptions import CellCoordinatesException, InvalidFileException

from .. import forms
from .bridgeedit import NeedText, _text
from .tableedit import _one_line, digest

FIELDS = ("名称", "様式", "シート", "出力名", "区分")
COLUMNS = ("セル", "入れる内容", "書式", "本文の範囲", "表示")
KINDS = ("設計", "橋梁点検", "環境調査")
SHOW = {"西暦": ("和暦", False), "単位つき": ("単位", True)}
MAX_ROWS, GRID_ROWS, GRID_COLS = 300, 100, 40
AFTER = "（下書きを選んで差し込むと入る）"

# 様式の見出し → 入れる内容（候補）
_LABELS = {
    "台帳：業務名": "業務名 委託業務名 業務委託名 業務名称 業務の名称 委託名 件名",
    "台帳：業務番号": "業務番号 委託番号 契約番号",
    "台帳：業務箇所": "業務箇所 業務箇所名 委託箇所 業務場所 履行場所 委託場所",
    "台帳：発注者": "発注者 発注者名 発注機関 発注機関名",
    "台帳：契約日": "契約日 契約年月日 契約締結日",
    "台帳：契約金額": "契約金額 契約額 業務委託料 委託料",
    "台帳：履行期間.着手": "着手 着手日 着手年月日 自",
    "台帳：履行期間.完了": "完了 完了日 履行期限 完了期限 至",
    "台帳：体制.主任技術者": "主任技術者 業務主任技術者 主任技術者名 主任技術者氏名",
    "台帳：体制.照査技術者": "照査技術者 照査技術者名 照査技術者氏名",
    "台帳：体制.担当技術者": "担当技術者 担当技術者名 担当技術者氏名",
    "会社：会社名": "受注者 受注者名 会社名 商号又は名称 請負者 請負者名",
    "会社：住所": "受注者住所 会社住所",
    "会社：電話": "電話 電話番号",
    "下書き項目：打合年月日": "打合年月日 打合せ年月日 打合せ日",
    "下書き項目：打合場所": "打合場所 打合せ場所",
}
_SUGGEST = {w: k for k, ws in _LABELS.items() for w in ws.split()}


class MappingError(ValueError):
    pass


@dataclass
class Grid:
    columns: list[str] = field(default_factory=list)
    rows: list[tuple[int, list[dict]]] = field(default_factory=list)
    cut: bool = False


def templates(project: Path) -> list[str]:
    d = project / forms.PROJECT_DIR
    return sorted(f.name for f in d.glob("*.xlsx") if not f.name.startswith(("~$", "."))) if d.is_dir() else []


def links(project: Path) -> dict[str, str]:
    """forms/ のファイル → 開く差し込み定義（様式なら、それを使う定義。なければ同じ名前でこれから作る）。"""
    d, out = project / forms.PROJECT_DIR, {}
    for y in sorted(d.glob("*.yaml")) if d.is_dir() else []:
        out[f"forms/{y.name}"] = f"forms/{y.name}"
        try:
            name = str((yaml.safe_load(y.read_text(encoding="utf-8-sig")) or {}).get("様式") or "")
        except (OSError, UnicodeDecodeError, yaml.YAMLError, AttributeError):
            continue
        out.setdefault(f"forms/{name}", f"forms/{y.name}")
    for t in templates(project):
        out.setdefault(f"forms/{t}", f"forms/{Path(t).stem}.yaml")
    return out


def book(project: Path, name: str):
    """様式のブック。まだ選んでいなければ None。読めなければ MappingError。"""
    if name not in templates(project):
        return None
    try:
        return load_workbook(project / forms.PROJECT_DIR / name)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, InvalidFileException) as e:
        raise MappingError(f"様式 {name} を読めません（{type(e).__name__}）。Excel で開き「Excelブック（.xlsx）」で保存し直してください") from None


def _top(ws, cell: str) -> str:
    """結合されたセルなら左上の番地。番地でなければ ValueError。"""
    try:
        col, row = coordinate_from_string(cell)
        if row > 1048576 or column_index_from_string(col) > 16384:
            raise ValueError(cell)
    except CellCoordinatesException:
        raise ValueError(cell) from None
    return forms._top_left(ws, cell)


def _sheet(wb, name: str):
    return wb[name] if name in wb.sheetnames else wb.worksheets[0]


# ---- 1行（画面）と定義の書き方の変換 ----

def _content(spec: dict) -> str:
    for k in forms._SOURCES:
        if k in spec:
            v = spec[k]
            if k == "チェック" and isinstance(v, dict):
                return f"{k}：{_content(v)}"
            return f"{k}：{'、'.join(map(str, v)) if isinstance(v, list) else _one_line(v)}"
    return ""


def _row(cell: str, spec: dict) -> list[str]:
    show = next((w for w, (k, on) in SHOW.items() if k in spec and spec[k] is on), "")
    return [cell, _content(spec), str(spec.get("書式") or ""), str(spec.get("範囲") or ""), show]


def _source(text: str, where: str, inner: bool = False) -> dict:
    kind, sep, rest = re.sub(r"[:：]", "：", text, count=1).partition("：")
    kind, rest = kind.strip(), rest.strip()
    if not sep or kind not in forms._SOURCES or inner and kind in ("チェック", "下書き本文"):
        raise MappingError(f"{where}：入れる内容「{text}」は「台帳：業務名」のように、{'・'.join(forms._SOURCES)} のどれかで始めてください")
    if not rest and kind != "下書き本文":
        raise MappingError(f"{where}：「{kind}：」の後ろに、項目の名前か文字を書いてください")
    if kind == "チェック":
        if re.match(rf"(?:{'|'.join(forms._SOURCES)})\s*[:：]", rest):
            return {kind: _source(rest, where, True)}
        return {kind: [w for w in re.split(r"[、,，]\s*", rest) if w]}
    return {kind: rest}


def _spec(row: list[str], where: str) -> dict:
    _, text, style, area, show = row
    spec = _source(text, where)
    if style:
        if "{}" not in style:
            raise MappingError(f"{where}：書式「{style.strip()}」には、値が入るところに {{}} を書いてください（例：自　{{}}）")
        spec["書式"] = style
    if area:
        if "下書き本文" not in spec:
            raise MappingError(f"{where}：本文の範囲は「下書き本文」のときだけ書いてください")
        try:
            c1, r1, c2, r2 = range_boundaries(area)
            if None in (c1, r1, c2, r2) or r2 < r1 or c2 < c1:
                raise ValueError(area)
        except (ValueError, TypeError):
            raise MappingError(f"{where}：本文の範囲「{area}」が正しくありません（例：C21:C45）") from None
        spec["範囲"] = area
    if show:
        if show not in SHOW:
            raise MappingError(f"{where}：表示は {'・'.join(SHOW)} のどれかにしてください")
        k, v = SHOW[show]
        spec[k] = v
    return spec


# ---- 読み書き ----

def _load(path: Path) -> tuple[dict, str]:
    if not path.is_file():
        return {}, ""
    try:
        text = path.read_text(encoding="utf-8-sig")
        doc = yaml.safe_load(text) or {}
    except (UnicodeDecodeError, yaml.YAMLError):
        raise NeedText(f"{path.name} の書き方に誤りがあり、画面で開けません。文字のまま直してください") from None
    known = {*forms._SOURCES, "書式", "範囲", "和暦", "単位"}
    cells = doc.get("差し込み") or {} if isinstance(doc, dict) else None
    if not isinstance(cells, dict) or set(doc) - {*FIELDS, "差し込み"} or not all(
            isinstance(s, dict) and not set(s) - known and sum(k in s for k in forms._SOURCES) == 1 for s in cells.values()):
        raise NeedText(f"{path.name} に、画面にない項目があります。文字のまま直してください")
    return doc, text


def read(project: Path, path: Path) -> dict:
    """{"fields": 名前 → 文字, "rows": [COLUMNS]}"""
    doc, _ = _load(path)
    f = {}
    for k in FIELDS:
        v = doc.get(k)
        s = "、".join(map(str, v)) if isinstance(v, list) and k == "区分" else f"[{v[0]}]" if isinstance(v, list) and v else _one_line(v)
        f[k] = "" if s.startswith("[") else s        # ひな形の「[様式の名前]」は空欄として見せる
    if not f["様式"]:
        ts = templates(project)
        f["様式"] = f"{path.stem}.xlsx" if f"{path.stem}.xlsx" in ts else ts[0] if len(ts) == 1 else ""
    f["名称"] = f["名称"] or path.stem
    f["出力名"] = f["出力名"] or f["名称"]
    return {"fields": f, "rows": [_row(str(c).strip().upper(), s) for c, s in (doc.get("差し込み") or {}).items()]}


def clean(data) -> dict:
    """画面から受け取った内容。形が違えば ValueError。"""
    f, rows = (data.get("@"), data.get("差し込み")) if isinstance(data, dict) else (None, None)
    if not isinstance(f, dict) or set(f) != set(FIELDS) or not all(isinstance(v, str) for v in f.values()) \
            or not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
                isinstance(r, list) and len(r) == len(COLUMNS) and all(isinstance(c, str) for c in r) for r in rows):
        raise ValueError("画面の内容を受け取れませんでした")
    norm = lambda v: unicodedata.normalize("NFKC", v).replace(" ", "").upper()  # noqa: E731 - 全角の「Ｄ１６」も読む
    keep = lambda v: re.sub(r"[\r\n\t]+", " ", v)  # noqa: E731 - 書式の前後の空白は字下げなので残す
    return {"fields": {k: _one_line(v) for k, v in f.items()},
            "rows": [[norm(c), _one_line(t), keep(s) if s.strip() else "", norm(a), _one_line(w)] for c, t, s, a, w in rows if any(x.strip() for x in (c, t, s, a, w))]}


def save(project: Path, path: Path, got: dict, seen: str) -> int:
    """差し込み定義を書き、差し込むセルの数を返す。誤りがあれば書かずに MappingError。"""
    if digest(path) != seen:
        raise MappingError(f"{path.name} は、画面を開いたあとに書き換えられています。書いた内容を控えてから、画面を開き直してください")
    old, text = _load(path)
    f = got["fields"]
    if not f["名称"]:
        raise MappingError("名称を書いてください")
    wb = book(project, f["様式"])
    if wb is None:
        raise MappingError("様式（forms/ にアップロードした .xlsx）を選んでください")
    if f["シート"] and f["シート"] not in wb.sheetnames:
        raise MappingError(f"シート「{f['シート']}」が様式にありません（{'、'.join(wb.sheetnames)}）")
    if re.search(r'[\\/:*?"<>|]', f["出力名"]) or f["出力名"].startswith("."):
        raise MappingError(f"出力名「{f['出力名']}」は、ファイル名に使えない文字があります")
    kinds = [k for k in re.split(r"[、,，\s]+", f["区分"]) if k]
    if bad := [k for k in kinds if k not in KINDS]:
        raise MappingError(f"区分「{bad[0]}」は {'・'.join(KINDS)} のどれかにしてください")
    ws = _sheet(wb, f["シート"])
    before = {str(c).strip().upper(): s for c, s in (old.get("差し込み") or {}).items()}
    cells, where = {}, {}
    for n, r in enumerate(got["rows"], 1):
        at = f"{n}行目（{r[0] or 'セルが空'}）"
        try:
            top = _top(ws, r[0])
        except ValueError:
            raise MappingError(f"{at}：セル番地を D16 のように書いてください（下の見取り図のセルを押しても入る）") from None
        if top in where:
            raise MappingError(f"{at}：{where[top]} と同じセル（結合されたセルを含む）です")
        where[top] = r[0]
        cells[r[0]] = before[r[0]] if r[0] in before and _row(r[0], before[r[0]]) == r else _spec(r, at)
    if not cells:
        raise MappingError("差し込むセルを1つ以上書いてください")
    doc = {"名称": f["名称"], "様式": f["様式"], "シート": f["シート"], "出力名": f["出力名"] or f["名称"]}
    if kinds:
        doc["区分"] = kinds
    doc["差し込み"] = cells
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(_text(doc, text), encoding="utf-8")
    try:
        forms.load_def(tmp)
    except forms.FormError as e:
        tmp.unlink()
        raise MappingError(str(e).replace(tmp.name, path.name)) from None
    tmp.replace(path)
    return len(cells)


# ---- 画面に見せるもの ----

def suggest(ws, rows: list[list[str]]) -> list[list[str]]:
    """様式の見出しの右（右も見出しなら下）の空いたセルに入れる候補。もう書いてあるセルは除く。"""
    def key(v) -> str:
        return re.sub(r"[\s　：:（）()]", "", unicodedata.normalize("NFKC", str(v or "")))

    used = set()
    for r in rows:
        try:
            used.add(_top(ws, r[0]))
        except ValueError:
            continue
    merged = {ws.cell(m.min_row, m.min_col).coordinate: m for m in ws.merged_cells.ranges}
    out = []
    for line in ws.iter_rows(max_row=min(ws.max_row, GRID_ROWS), max_col=min(ws.max_column, GRID_COLS)):
        for c in line:
            what = _SUGGEST.get(key(c.value)) if isinstance(c.value, str) else None
            if not what:
                continue
            m = merged.get(c.coordinate)
            right = ws.cell(c.row, (m.max_col if m else c.column) + 1)
            to = right
            if key(right.value) in _SUGGEST:
                to = ws.cell((m.max_row if m else c.row) + 1, c.column)
            top = _top(ws, to.coordinate)
            if ws[top].value in (None, "") and top not in used:
                used.add(top)
                out.append([top, what, "", "", ""])
    return out


def _preview(src, row: list[str], original: str) -> tuple[str, bool]:
    """そのセルにいま入る値と、確かめることがあるか。"""
    try:
        spec = _spec(row, row[0])
        inner = spec.get("チェック")
        if "下書き本文" in spec or forms._draft_in_check(spec) or "下書き項目" in spec:
            return AFTER, False
        if inner is not None:
            v = src.value(inner, row[0])[0] if isinstance(inner, dict) else inner
            words = v if isinstance(v, list) else re.split(r"[、,\s]+", forms._text(v))
            lost = [w for w in words if w and not re.search(rf"□\s*{re.escape(str(w))}", original)]
            return (f"様式に「□ {'、'.join(map(str, lost))}」がない" if lost else "■ " + "、".join(map(str, words))), bool(lost)
        v, _ = src.value(spec, row[0])
        if v in (None, "", []):
            return "値がない（空欄のまま）", True
        text = forms._text(forms._format(v, spec))
        return text, "[要確認" in text
    except (forms.FormError, MappingError) as e:
        return str(e), True
    except Exception as e:  # noqa: BLE001 - 数量・点検データの誤りで画面を止めない
        return f"もとの記録を読めない（{type(e).__name__}）", True


def previews(project: Path, ws, rows: list[list[str]]) -> dict[str, tuple[str, bool]]:
    src, out = forms._Sources(project, None), {}
    for r in rows:
        try:
            original = str(ws[_top(ws, r[0])].value or "") if ws is not None else ""
        except ValueError:
            continue
        out[r[0]] = _preview(src, r, original)
    return out


def grid(ws, rows: list[list[str]], now: dict[str, tuple[str, bool]]) -> Grid:
    """様式の見取り図（文字・結合・差し込むセル）。"""
    filled = {}
    for r in rows:
        try:
            filled[_top(ws, r[0])] = r
            if r[3]:
                c1, r1, _, r2 = range_boundaries(r[3])
                for n in range(r1, min(r2, GRID_ROWS) + 1):
                    filled.setdefault(_top(ws, f"{get_column_letter(c1)}{n}"), r)
        except (ValueError, TypeError):
            continue
    nr, nc = min(ws.max_row, GRID_ROWS), min(ws.max_column, GRID_COLS)
    spans, hidden = {}, set()
    for m in ws.merged_cells.ranges:
        if m.min_row <= nr and m.min_col <= nc:
            spans[(m.min_row, m.min_col)] = (min(m.max_row, nr) - m.min_row + 1, min(m.max_col, nc) - m.min_col + 1)
            hidden |= {(a, b) for a in range(m.min_row, min(m.max_row, nr) + 1) for b in range(m.min_col, min(m.max_col, nc) + 1)} - {(m.min_row, m.min_col)}
    g = Grid([get_column_letter(c) for c in range(1, nc + 1)], cut=ws.max_row > nr or ws.max_column > nc)
    for a in range(1, nr + 1):
        line = []
        for b in range(1, nc + 1):
            if (a, b) in hidden:
                continue
            at = f"{get_column_letter(b)}{a}"
            r = filled.get(at)
            v = ws.cell(a, b).value
            text = "" if v is None else str(v)
            if r:
                value, warn = now.get(r[0], ("", False))
                if not r[1].startswith("チェック") or warn:
                    text = value
                elif value.startswith("■ "):
                    for w in value[2:].split("、"):
                        text = re.sub(rf"□(\s*){re.escape(w)}", rf"■\g<1>{w}", text, count=1)
                if value == AFTER:
                    text = r[1]
            rs, cs = spans.get((a, b), (1, 1))
            line.append({"at": at, "text": text, "rs": rs, "cs": cs, "on": bool(r), "warn": bool(r) and warn})
        g.rows.append((a, line))
    return g


def choices(project: Path) -> list[tuple[str, str]]:
    """「入れる内容」の候補と、いまの値。"""
    src, out = forms._Sources(project, None), []

    def walk(kind: str, data, base: str = "") -> None:
        for k, v in data.items() if isinstance(data, dict) else ():
            if base == "" and k in ("出典",):
                continue
            if isinstance(v, dict):
                walk(kind, v, f"{base}{k}.")
            elif not (isinstance(v, list) and any(isinstance(x, (dict, list)) for x in v)):
                out.append((f"{kind}：{base}{k}", forms._text(v)[:40] or "（空欄）"))

    walk("台帳", src.led.data)
    walk("会社", src.company)
    try:
        walk("点検", src.inspection())
        qs = src.quantities()
        for f, k, t, u in qs:
            same = sum(1 for q in qs if q[1] == k) > 1
            out.append((f"数量：{f.removesuffix('.yaml') + '/' if same else ''}{k}", f"{t}{u}"))
    except Exception:  # noqa: BLE001 - 記録の誤りは各コマンドで知らせる。候補を減らすだけ
        pass
    items, heads = {}, {}
    d = project / "drafts"
    for f in sorted(d.glob("*打合せ*.md")) if d.is_dir() else []:
        try:
            lines = f.read_text(encoding="utf-8-sig").splitlines()
        except (OSError, UnicodeDecodeError):
            continue
        for ln in lines:
            if h := re.match(r"^#{2,}\s*(.+)$", ln):
                heads.setdefault(h.group(1).strip(), f.name)
            elif (m := forms._ITEM.match(ln) or forms._ROW.match(ln)) and 1 < len(m.group("k").strip()) <= 20:
                items.setdefault(m.group("k").strip(), f.name)
    out += [(f"下書き項目：{k}", f) for k, f in list(items.items())[:60]] + [(f"下書き本文：{k}", f) for k, f in list(heads.items())[:40]]
    return list(dict(out).items())
