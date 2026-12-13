"""設計種別・調査種別の一覧（python -m kenkon kinds、画面の「基準の要点」→「設計種別・調査種別の一覧」）。

業務内容の確認（roadwork）と成果品一覧表との照合（deliverables）が使う社内の写しを、業務を開かずに見渡すための一覧。
種別ごとに、編・条・原本のページ、業務内容（各条の第2項）、条件つきの項目と行う条件、設計概要書の項目、標準の貸与資料（第3項）、
条文が求めること、成果品一覧表の図面・計算書と縮尺を並べる。業務計画書の業務内容を書くとき・特記仕様書と見比べるときに使う。

- 設計：道路編 第6403条〜第6432条・第6503条〜第6516条・第6603条〜第6610条・第6703条〜第6715条・第6803条〜第6810条（standards/design/道路設計_業務内容.yaml）、
  河川編 第2303条〜第2322条（河川構造物設計_業務内容.yaml）、成果品一覧表（第6433条・第6517条・第6611条・第6716条・第6811条・第2323条）。
- 環境調査：河川水辺環境調査 河川編 第2111条〜第2121条、環境影響評価 道路編 第6101条〜第6110条・河川編 第2102条〜第2110条
  （standards/environment/*_業務内容.yaml）。
- 写しは社内の整理であり、原本（PDF）を正とする。業務内容・貸与資料・成果品は標準で、実際は特記仕様書による。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import deliverables, roadwork

OUT_NAME = "設計種別・調査種別の一覧.xlsx"
KINDS = (roadwork.DESIGN, roadwork.ENV)   # 業務区分（橋梁点検には種別の条がない）


@dataclass
class Entry:
    kind: str                  # 業務区分（設計／環境調査）
    series: str                # 区分（道路設計・橋梁設計・河川構造物設計・環境影響評価・河川水辺環境調査）
    name: str
    aliases: list[str]
    part: str
    article: str
    page: str
    works: list[str]
    conditional: dict[str, str]
    summary: list[str]
    loans: list[str]
    checks: list[str]
    follows: str = ""
    products: list[str] = field(default_factory=list)   # 成果品一覧表：「設計項目：成果品（縮尺）」
    table: str = ""                                      # 成果品一覧表の表番号とページ

    @property
    def where(self) -> str:
        return f"{self.part} {self.article}（p.{self.page}）"


def _series(k: roadwork.Kind) -> str:
    if k.series:
        return k.series
    if k.part == "河川編":
        return "河川構造物設計"
    no = int("".join(c for c in k.article if c.isdigit()) or 0)
    return "橋梁設計" if 6800 <= no < 6900 else "地下構造物設計" if 6500 <= no < 6600 else "地下駐車場計画・設計" if 6600 <= no < 6700 else "トンネル設計" if 6700 <= no < 6800 else "道路設計"


_TABLE_ARTICLE = (("表6.4.", "第6433条"), ("表6.5.", "第6517条"), ("表6.6.", "第6611条"), ("表6.7.", "第6716条"), ("表6.8.", "第6811条"), ("表2.3.", "第2323条"))


def _products(k: roadwork.Kind, dkinds: list[deliverables.Kind]) -> tuple[list[str], str]:
    hit = next((d for d in dkinds if d.name == k.name), None)
    if hit is None:
        m, _ = deliverables.match([k.name], dkinds)
        hit = m[0].kind if m else None
    if hit is None:
        return [], ""
    out = []
    for p in hit.products:
        scale = f"（{p.scale}）" if p.scale and p.scale not in ("-", "－") else ""
        out.append((f"{p.item}：" if p.item and p.item != p.name else "") + p.name + scale)
    art = next((v for t, v in _TABLE_ARTICLE if hit.table.startswith(t)), "")
    return out, f"{hit.part} {art} {hit.table}（p.{hit.page}）"


def load(kind: str | None = None) -> list[Entry]:
    """業務区分ごとの種別の一覧。kind がなければ設計・環境調査のすべて。橋梁点検は空。"""
    if kind and kind not in KINDS:
        return []
    _, dkinds = deliverables.load()
    out = []
    for mode in (kind,) if kind else KINDS:
        _, ks = roadwork.load(mode=mode)
        for k in ks:
            prods, table = _products(k, dkinds) if mode == roadwork.DESIGN else ([], "")
            out.append(Entry(mode, _series(k), k.name, list(k.aliases), k.part, k.article, k.page, list(k.works), dict(k.conditional),
                             list(k.summary), list(k.loans),
                             [c.item + (f"（条件：{c.cond}）" if c.cond else "") for c in k.checks], k.follows, prods, table))
    return out


_HEAD = PatternFill("solid", fgColor="14305A")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _works(e: Entry) -> str:
    return "\n".join(f"{w}（条件つき：{e.conditional[w]}）" if w in e.conditional else w for w in e.works) + (
        f"\n※業務内容は {e.follows} に準ずる" if e.follows else "")


def write_excel(items: list[Entry], out, kind: str | None = None):
    """out は保存先のパス、またはファイルのように書けるもの（画面のダウンロード用）。"""
    wb = Workbook()
    wb.remove(wb.active)
    for mode in [m for m in ((kind,) if kind else KINDS) if m in KINDS]:
        rows = [e for e in items if e.kind == mode]
        ws = wb.create_sheet("設計種別" if mode == roadwork.DESIGN else "調査種別")
        ws["A1"] = ("設計種別の業務内容・貸与資料・成果品一覧表" if mode == roadwork.DESIGN else "調査種別の業務内容と条文が求めること")
        ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
        ws["A2"] = (f"{roadwork.MODES[mode].basis}。{len(rows)}種別。栃木県 設計業務等共通仕様書（令和2年度版）の社内の写しであり、原本を正とする。"
                    "業務内容・貸与資料・成果品は標準で、実際は特記仕様書による")
        ws["A2"].font = _F
        if mode == roadwork.DESIGN:
            heads = [("区分", 12), ("種別（別名）", 22), ("条・ページ", 16), ("業務内容", 34), ("設計概要書の項目", 30),
                     ("標準の貸与資料", 30), ("成果品一覧表（図面・計算書と縮尺）", 44)]
        else:
            heads = [("区分", 14), ("種別（別名）", 24), ("条・ページ", 16), ("業務内容", 40), ("条文が求めること", 60)]
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(heads))
        ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[2].height = 42
        for c, (h, w) in enumerate(heads, 1):
            cell = ws.cell(row=4, column=c, value=h)
            cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[cell.column_letter].width = w
        for n, e in enumerate(rows, 1):
            name = e.name + (f"\n（{'・'.join(e.aliases)}）" if e.aliases else "")
            vals = [e.series, name, e.where, _works(e) + ("".join(f"\n※確かめること：{c}" for c in e.checks) if mode == roadwork.DESIGN else "")]
            if mode == roadwork.DESIGN:
                vals += ["\n".join(e.summary) or "定めなし", "\n".join(e.loans) or "定めなし",
                         (e.table + "\n" if e.table else "") + ("\n".join(e.products) or "表にない（特記仕様書による）")]
            else:
                vals += ["\n".join(e.checks)]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row=4 + n, column=c, value=v)
                cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "C5"
        ws.print_title_rows = "4:4"
        ws.page_setup.paperSize = ws.PAPERSIZE_A3 if mode == roadwork.DESIGN else ws.PAPERSIZE_A4
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = "&P / &N"
    if not wb.sheetnames:
        ws = wb.create_sheet("種別")
        ws["A1"] = f"{kind}には、共通仕様書の種別ごとの条がありません（橋梁点検は道路橋定期点検要領による）"
    if isinstance(out, (str, Path)):
        out = Path(out)
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(out))
    else:
        wb.save(out)
    return out
