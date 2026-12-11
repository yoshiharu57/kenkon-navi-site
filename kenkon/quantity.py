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
        )
        shared = {k: _dec(v, f"{where} 共通値 {k}") for k, v in (raw.get("共通値") or {}).items()}
        rows = raw.get("計算") or []
        if not rows:
            raise QuantityError(f"{where}: 「計算」が1行もありません")
        for m, r in enumerate(rows, 1):
            rw = f"{where} 計算{m}行目"
            if "式" not in r:
                raise QuantityError(f"{rw}: 「式」がありません")
            values = dict(shared)
            values.update({k: _dec(v, f"{rw} 値 {k}") for k, v in (r.get("値") or {}).items()})
            value = evaluate(r["式"], values, rw)
            if r.get("控除"):
                value = -abs(value)
            item.rows.append(Row(
                name=str(r.get("名称", "")), expr=_pretty(str(r["式"])),
                substituted=_substitute(r["式"], values), value=value,
                rounded=round_half_up(value, item.row_digits), note=str(r.get("備考", "")) + ("（控除）" if r.get("控除") else ""),
            ))
        items.append(item)
    return title, items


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


def run(project_dir: str | Path, draft: bool = True) -> list[Path]:
    """quantities/*.yaml をすべて計算し、output/ にExcelを出力する。"""
    project = Path(project_dir)
    outputs = []
    for y in sorted((project / "quantities").glob("*.yaml")):
        title, items = load(y)
        outputs.append(write_excel(title, items, project / "output" / f"数量計算書_{y.stem}.xlsx", draft))
    return outputs
