"""数量計算。

AIに数値を直接書かせないための仕組み。AIは図面から寸法を読み取り、計算式と値を
YAMLに書く。計算そのものはこのモジュールが10進数（Decimal）で行い、計算式・代入式・
根拠図面つきのExcel数量計算書を出力するので、技術者が検算できる。

YAMLの形式は templates/project/quantity_sample.yaml を参照。
"""

from __future__ import annotations

import ast
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import quantity_parts

DEFAULT_ROUND = 1       # 数量（合計）の小数点以下桁数
DEFAULT_ROW_ROUND = 2   # 明細（各行）の小数点以下桁数


class QuantityError(ValueError):
    pass


def _dec(value, where: str) -> Decimal:
    if isinstance(value, bool):
        raise QuantityError(f"{where}: 数値ではありません: {value}")
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError):
        raise QuantityError(f"{where}: 数値ではありません: {value}") from None


def round_half_up(value: Decimal, digits: int) -> Decimal:
    q = Decimal(1).scaleb(-digits)
    return value.quantize(q, rounding=ROUND_HALF_UP)


_FUNCS = {
    "min": lambda *a: min(a),
    "max": lambda *a: max(a),
    "abs": lambda a: abs(a),
    "sqrt": lambda a: a.sqrt(),
}


def evaluate(expr: str, values: dict[str, Decimal], where: str = "") -> Decimal:
    """四則演算・べき乗・括弧・min/max/abs/sqrt だけを許す安全な計算。"""
    try:
        tree = ast.parse(str(expr).replace("×", "*").replace("÷", "/"), mode="eval")
    except SyntaxError:
        raise QuantityError(f"{where}: 計算式の書き方が正しくありません: {expr}") from None

    def ev(node) -> Decimal:
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            return Decimal(str(node.value))
        if isinstance(node, ast.Name):
            if node.id not in values:
                raise QuantityError(f"{where}: 「{node.id}」の値がありません（値: に追加してください）")
            return values[node.id]
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            v = ev(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp):
            a, b = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return a + b
            if isinstance(node.op, ast.Sub):
                return a - b
            if isinstance(node.op, ast.Mult):
                return a * b
            if isinstance(node.op, ast.Div):
                if b == 0:
                    raise QuantityError(f"{where}: 0で割っています: {expr}")
                return a / b
            if isinstance(node.op, ast.Pow):
                return a ** b
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in _FUNCS and not node.keywords:
            return _FUNCS[node.func.id](*[ev(a) for a in node.args])
        raise QuantityError(f"{where}: 使えない記号・関数が含まれています: {expr}")

    return ev(tree)


@dataclass
class Row:
    name: str
    expr: str
    substituted: str
    value: Decimal
    rounded: Decimal
    note: str = ""


@dataclass
class Item:
    category: str
    kind: str
    spec: str
    unit: str
    basis: str
    digits: int
    row_digits: int
    rows: list[Row] = field(default_factory=list)
    section: str = ""   # 区間（工区・測点の範囲など。数量集計表の列になる）

    @property
    def subtotal(self) -> Decimal:
        return sum((r.rounded for r in self.rows), Decimal(0))

    @property
    def total(self) -> Decimal:
        return round_half_up(self.subtotal, self.digits)


def _substitute(expr: str, values: dict[str, Decimal]) -> str:
    tree = ast.parse(str(expr).replace("×", "*").replace("÷", "/"), mode="eval")

    class Sub(ast.NodeTransformer):
        def visit_Name(self, node):
            if node.id in values:
                return ast.Constant(value=float(values[node.id]) if values[node.id] != values[node.id].to_integral() else int(values[node.id]))
            return node

    return _pretty(ast.unparse(Sub().visit(tree)))


def _pretty(expr: str) -> str:
    return expr.replace("**", "^").replace("*", "×").replace("/", "÷")


def load(path: str | Path) -> tuple[str, list[Item]]:
    with open(path, encoding="utf-8") as f:
        doc = yaml.safe_load(f) or {}
    title = doc.get("表題", "数量計算書")
    file_section = str(doc.get("区間") or "")
    items: list[Item] = []
    for n, raw in enumerate(doc.get("工種一覧") or [], 1):
        where = f"{Path(path).name} {n}番目（{raw.get('種別', '')}）"
        for key in ("工種", "種別", "単位", "根拠"):
            if not raw.get(key):
                raise QuantityError(f"{where}: 「{key}」は必須です（根拠には図面番号などを書く）")
        item = Item(
            category=raw["工種"], kind=raw["種別"], spec=str(raw.get("規格", "")), unit=raw["単位"],
            basis=raw["根拠"], digits=int(raw.get("丸め", DEFAULT_ROUND)),
            row_digits=int(raw.get("明細丸め", DEFAULT_ROW_ROUND)),
            section=str(raw.get("区間") or file_section),
        )
        shared = {k: _dec(v, f"{where} 共通値 {k}") for k, v in (raw.get("共通値") or {}).items()}
        rows = _section_rows(raw, where) + list(raw.get("計算") or [])
        if not rows:
            raise QuantityError(f"{where}: 「計算」または「断面表」が1行もありません")
        for m, r in enumerate(rows, 1):
            rw = f"{where} 計算{m}行目" if not r.get("_断面表") else f"{where} 断面表 {r.get('名称', '')}"
            values = dict(shared)
            values.update({k: _dec(v, f"{rw} 値 {k}") for k, v in (r.get("値") or {}).items()})
            expr, note = _row_expr(r, values, rw)
            value = evaluate(expr, values, rw)
            if r.get("控除"):
                value = -abs(value)
            item.rows.append(Row(
                name=str(r.get("名称", "")), expr=_pretty(str(expr)),
                substituted=_substitute(expr, values), value=value,
                rounded=round_half_up(value, item.row_digits),
                note="　".join(x for x in (note, str(r.get("備考", "") or "")) if x) + ("（控除）" if r.get("控除") else ""),
            ))
        items.append(item)
    return title, items


def _row_expr(r: dict, values: dict[str, Decimal], where: str) -> tuple[str, str]:
    """計算行の式を決める。「式」か「部品」のどちらか一方を書く。"""
    if "式" in r and r.get("部品"):
        raise QuantityError(f"{where}: 「式」と「部品」は片方だけ書いてください")
    if "式" in r:
        return str(r["式"]), ""
    if not r.get("部品"):
        raise QuantityError(f"{where}: 「式」または「部品」がありません")
    part = quantity_parts.get(r["部品"])
    if part is None:
        raise QuantityError(f"{where}: 部品「{r['部品']}」はありません（使える部品: {'、'.join(quantity_parts.names())}）")
    missing = [f"{k}（{v}）" for k, v in part.values.items() if k not in values]
    if missing:
        raise QuantityError(f"{where}: 部品「{part.name}」に必要な値がありません: {'、'.join(missing)}")
    extra = [k for k in (r.get("値") or {}) if k not in part.values]
    if extra:
        raise QuantityError(f"{where}: 部品「{part.name}」では使わない値があります: {'、'.join(extra)}"
                            f"（使う値: {'、'.join(part.values)}）")
    return part.expr, part.name


def _section_rows(raw: dict, where: str) -> list[dict]:
    """断面表（測点・追加距離・断面積）から平均断面法の計算行を作る。"""
    table = raw.get("断面表")
    if not table:
        return []
    col = raw.get("断面積列")
    if not col:
        raise QuantityError(f"{where}: 断面表を使うときは「断面積列」（例: 掘削）を書いてください")
    if not isinstance(table, list) or len(table) < 2:
        raise QuantityError(f"{where}: 断面表には測点を2つ以上書いてください")
    points = []
    for n, pt in enumerate(table, 1):
        pw = f"{where} 断面表{n}行目"
        if not isinstance(pt, dict) or not pt.get("測点"):
            raise QuantityError(f"{pw}: 「測点」がありません")
        for key in ("追加距離", col):
            if key not in pt or pt[key] is None:
                raise QuantityError(f"{pw}（{pt['測点']}）: 「{key}」がありません")
        points.append((str(pt["測点"]), _dec(pt["追加距離"], f"{pw} 追加距離"), _dec(pt[col], f"{pw} {col}")))
    rows = []
    for (s1, d1, a1), (s2, d2, a2) in zip(points, points[1:]):
        if d2 <= d1:
            raise QuantityError(f"{where}: 断面表の追加距離が増えていません（{s1} {d1} → {s2} {d2}）")
        rows.append({"名称": f"{s1}〜{s2}", "部品": "平均断面法", "_断面表": True,
                     "値": {"A1": a1, "A2": a2, "L": d2 - d1}})
    return rows


_THIN = Side(style="thin", color="7F8C9D")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD_FILL = PatternFill("solid", fgColor="14305A")
_SUB_FILL = PatternFill("solid", fgColor="EAF1F9")
_HEAD_FONT = Font(name="游ゴシック", bold=True, color="FFFFFF")
_FONT = Font(name="游ゴシック")
_BOLD = Font(name="游ゴシック", bold=True)


def _fmt(digits: int) -> str:
    return "#,##0" + ("." + "0" * digits if digits > 0 else "")


def _header(ws, row: int, labels: list[str]) -> None:
    for c, label in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.font, cell.fill, cell.border = _HEAD_FONT, _HEAD_FILL, _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_excel(title: str, items: list[Item], out_path: str | Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "総括表"
    ws["A1"] = title + "　数量総括表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    if draft:
        ws["A2"] = "【下書き】計算はプログラムで実施。寸法の読み取り・丸めの桁は技術者が確認すること。"
        ws["A2"].font = Font(name="游ゴシック", bold=True, color="C00000")
    _header(ws, 4, ["No.", "工種", "種別", "規格", "単位", "数量", "根拠（図面番号等）"])
    for i, it in enumerate(items, 1):
        r = 4 + i
        for c, v in enumerate([i, it.category, it.kind, it.spec, it.unit, float(it.total), it.basis], 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border = _FONT, _BORDER
        ws.cell(row=r, column=6).number_format = _fmt(it.digits)
    for col, w in zip("ABCDEFG", (6, 16, 22, 18, 8, 14, 36)):
        ws.column_dimensions[col].width = w

    ws2 = wb.create_sheet("数量計算明細")
    ws2["A1"] = title + "　数量計算明細"
    ws2["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    r = 3
    for i, it in enumerate(items, 1):
        ws2.cell(row=r, column=1, value=f"{i}. {it.category}／{it.kind}" + (f"（{it.spec}）" if it.spec else "") + f"　単位：{it.unit}　根拠：{it.basis}").font = _BOLD
        r += 1
        _header(ws2, r, ["名称（測点等）", "計算式", "代入式", "計算値", f"明細値（小数{it.row_digits}位）", "備考"])
        r += 1
        for row in it.rows:
            vals = [row.name, row.expr, row.substituted, float(row.value), float(row.rounded), row.note]
            for c, v in enumerate(vals, 1):
                cell = ws2.cell(row=r, column=c, value=v)
                cell.font, cell.border = _FONT, _BORDER
            ws2.cell(row=r, column=4).number_format = "#,##0.0000"
            ws2.cell(row=r, column=5).number_format = _fmt(it.row_digits)
            r += 1
        for label, value, digits in (("小計", it.subtotal, it.row_digits), (f"数量（小数{it.digits}位で四捨五入）", it.total, it.digits)):
            ws2.cell(row=r, column=1, value=label).font = _BOLD
            cell = ws2.cell(row=r, column=5, value=float(value))
            cell.font, cell.number_format = _BOLD, _fmt(digits)
            for c in range(1, 7):
                ws2.cell(row=r, column=c).fill = _SUB_FILL
                ws2.cell(row=r, column=c).border = _BORDER
            r += 1
        r += 1
    for col, w in zip("ABCDEF", (20, 30, 36, 14, 16, 24)):
        ws2.column_dimensions[col].width = w

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


NO_SECTION = "（区間なし）"
SUMMARY_NAME = "数量集計表.xlsx"


def summarize(files: list[tuple[str, list[Item]]]) -> tuple[list[str], list[dict], list[str]]:
    """全ファイルの数量を 工種／種別／規格／単位 ごと・区間ごとに集計する（各種別の数量＝丸め後の値を合計）。

    返り値：区間の並び、集計の行（{"工種","種別","規格","単位","桁","区間": {区間: Decimal}, "合計", "出典"}）、注意
    """
    sections: list[str] = []
    rows: dict[tuple, dict] = {}
    notes: list[str] = []
    seen_units: dict[tuple, set] = {}
    for fname, items in files:
        for it in items:
            sec = it.section or NO_SECTION
            if sec not in sections:
                sections.append(sec)
            key = (it.category, it.kind, it.spec, it.unit)
            seen_units.setdefault(key[:3], set()).add(it.unit)
            row = rows.setdefault(key, {"工種": it.category, "種別": it.kind, "規格": it.spec, "単位": it.unit,
                                        "桁": it.digits, "区間": {}, "出典": []})
            if it.digits != row["桁"]:
                notes.append(f"{it.category}／{it.kind}（{it.spec}）の丸めの桁がファイルによって違います"
                             f"（{row['桁']}桁と{it.digits}桁）。集計表は多いほうの桁で表示します")
                row["桁"] = max(row["桁"], it.digits)
            row["区間"][sec] = row["区間"].get(sec, Decimal(0)) + it.total
            row["出典"].append(f"{fname}（{sec}）" if it.section else fname)
    for k, units in seen_units.items():
        if len(units) > 1:
            notes.append(f"{k[0]}／{k[1]}（{k[2]}）の単位がそろっていません（{'、'.join(sorted(units))}）。別の行に分けました")
    if NO_SECTION in sections and len(sections) > 1:
        notes.append("「区間」が書かれていない種別があります（「（区間なし）」の列に集計）。"
                     "区間ごとに集計する場合は、数量計算データの各種別またはファイルの先頭に「区間」を書いてください")
    order = {c: i for i, c in enumerate(dict.fromkeys(r["工種"] for r in rows.values()))}
    out = sorted(rows.values(), key=lambda r: order[r["工種"]])  # 工種は最初に出てきた順、その中はファイルの順
    for r in out:
        r["合計"] = sum(r["区間"].values(), Decimal(0))
    return sections, out, notes


def write_summary(title: str, files: list[tuple[str, list[Item]]], out_path: str | Path, draft: bool = True) -> tuple[Path, list[str]]:
    sections, rows, notes = summarize(files)
    wb = Workbook()
    ws = wb.active
    ws.title = "数量集計表"
    ws["A1"] = title + "　数量集計表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    if draft:
        ws["A2"] = "【下書き】各数量計算書の数量（丸め後）をプログラムで合計した。区間の分け方・集計の単位は技術者が確認すること。"
        ws["A2"].font = Font(name="游ゴシック", bold=True, color="C00000")
    show_sections = sections if sections != [NO_SECTION] else []
    labels = ["No.", "工種", "種別", "規格", "単位", *show_sections, "合計", "出典（数量計算データ）"]
    _header(ws, 4, labels)
    prev = None
    for i, r in enumerate(rows, 1):
        rr = 4 + i
        vals = [i, r["工種"] if r["工種"] != prev else "", r["種別"], r["規格"], r["単位"],
                *[(float(r["区間"][s]) if s in r["区間"] else None) for s in show_sections],
                float(r["合計"]), "、".join(dict.fromkeys(r["出典"]))]
        prev = r["工種"]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c, value=v)
            cell.font, cell.border = _FONT, _BORDER
            if 6 <= c < 6 + len(show_sections) + 1:
                cell.number_format = _fmt(r["桁"])
        ws.cell(row=rr, column=6 + len(show_sections)).font = _BOLD
    from openpyxl.utils import get_column_letter
    widths = [6, 16, 22, 18, 8, *[14] * len(show_sections), 14, 40]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "F5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws2 = wb.create_sheet("集計の記録")
    _header(ws2, 1, ["数量計算データ", "区間", "工種", "種別", "規格", "単位", "数量"])
    r2 = 1
    for fname, items in files:
        for it in items:
            r2 += 1
            for c, v in enumerate([fname, it.section or NO_SECTION, it.category, it.kind, it.spec, it.unit, float(it.total)], 1):
                cell = ws2.cell(row=r2, column=c, value=v)
                cell.font, cell.border = _FONT, _BORDER
            ws2.cell(row=r2, column=7).number_format = _fmt(it.digits)
    for i, n in enumerate(notes, r2 + 2):
        ws2.cell(row=i, column=1, value=f"注意：{n}").font = _BOLD
    for col, w in zip("ABCDEFG", (22, 16, 16, 22, 18, 8, 14)):
        ws2.column_dimensions[col].width = w

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out, notes


def is_blank(path: Path) -> bool:
    """記入前のひな形（業務フォルダを作ったときの quantities/sample.yaml）か：すべての根拠が「[__]」のままで、数量がすべて 0。"""
    try:
        items = load(path)[1]
        return bool(items) and all("[__]" in it.basis and it.total == 0 for it in items)
    except Exception:  # noqa: BLE001  読めないファイルはひな形とみなさない（計算のときに誤りを知らせる）
        return False


def data_files(project: str | Path) -> list[Path]:
    """数量計算データ（quantities/*.yaml）。記入前のひな形は除く（0 の行を数量集計表・報告書に入れない）。"""
    return [y for y in sorted((Path(project) / "quantities").glob("*.yaml")) if not is_blank(y)]


def run(project_dir: str | Path, draft: bool = True) -> list[Path]:
    """quantities/*.yaml をすべて計算し、output/ に数量計算書（ファイルごと）と数量集計表（業務全体）を出力する。

    数量集計表は最後の要素（数量計算データが1件以上あるとき）。
    """
    project = Path(project_dir)
    outputs, files, titles = [], [], []
    for y in data_files(project):
        title, items = load(y)
        outputs.append(write_excel(title, items, project / "output" / f"数量計算書_{y.stem}.xlsx", draft))
        files.append((y.name, items))
        titles.append(title)
    if files:
        title = titles[0] if len(set(titles)) == 1 else "数量集計表"
        out, _ = write_summary(title, files, project / "output" / SUMMARY_NAME, draft)
        outputs.append(out)
    return outputs


# ---- 報告書の 〔数量集計表〕 ----

TOKEN = "〔数量集計表〕"


def _num(v: Decimal, digits: int) -> str:
    return f"{round_half_up(v, digits):,.{digits}f}"


def summary_markdown(project: Path) -> str:
    """数量集計表（工種・種別・規格・単位・区間ごとの数量・合計）。数量は数量計算データからプログラムで計算した値。"""
    project = Path(project)
    paths = data_files(project)
    if not paths:
        return "[要確認：数量計算データ（quantities/*.yaml）がない。「数量計算書を作る」の前に数量計算データを作る]"
    files = []
    try:
        for y in paths:
            files.append((y.name, load(y)[1]))
    except QuantityError as e:
        return f"[要確認：数量計算データを読めない（{e}）]"
    sections, rows, notes = summarize(files)
    show = sections if sections != [NO_SECTION] else []
    lines = ["| No. | 工種 | 種別 | 規格 | 単位 | " + "".join(f"{s} | " for s in show) + "合計 |",
             "|" + "---|" * (6 + len(show))]
    prev = None
    for i, r in enumerate(rows, 1):
        cells = [str(i), r["工種"] if r["工種"] != prev else "", r["種別"], r["規格"], r["単位"],
                 *[_num(r["区間"][s], r["桁"]) if s in r["区間"] else "" for s in show], _num(r["合計"], r["桁"])]
        prev = r["工種"]
        lines.append("| " + " | ".join(c.replace("|", "／") for c in cells) + " |")
    lines += ["", f"（数量計算データ（quantities/ の {len(files)}ファイル）から、プログラムで合計した）", "",
              "（数量は丸め後の値を合計した。計算式・根拠図面は数量計算書による）"]
    lines += [f"[要確認：{n}]" for n in notes]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if TOKEN not in text:
        return text
    return text.replace(TOKEN, summary_markdown(Path(project)).rstrip("\n"))
