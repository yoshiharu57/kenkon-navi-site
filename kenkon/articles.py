"""共通仕様書の条文と建コンナビの対応表（python -m kenkon articles、画面の「基準の要点」→「条文の対応表」）。

standards/tochigi/条文の対応表.yaml（社内の整理）を読み、条文ごとに、建コンナビで見ること・使うコマンド（ボタン）・
技術者が行うことを一覧にする。どこまでを仕組みで確かめ、どこからを技術者が判断するかを見渡すためのもの。
原本（standards/tochigi/原本/sekkeikyoutuuhen2020.pdf）を正とする。
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parent.parent
FILE = ROOT / "standards" / "tochigi" / "条文の対応表.yaml"
OUT_NAME = "条文の対応表.xlsx"
SPEC = "栃木県 業務委託共通仕様書（令和2年度版、令和3年4月一部改訂）設計業務等 共通編"
GROUPS = ("共通", "設計", "調査")
NOT_HANDLED = "扱わない"


class ArticlesError(ValueError):
    pass


@dataclass
class Article:
    no: int
    title: str
    page: str
    group: str
    commands: list[str]
    tool: str
    engineer: str

    @property
    def label(self) -> str:
        return f"第{self.no}条"

    @property
    def handled(self) -> bool:
        return bool(self.commands)


def load(path: Path = FILE) -> list[Article]:
    try:
        raw = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as e:
        raise ArticlesError(f"{Path(path).name} を読み込めません: {e}") from None
    out = []
    for i, r in enumerate(raw.get("条文") or [], 1):
        if not isinstance(r, dict) or not r.get("条"):
            raise ArticlesError(f"{Path(path).name}: {i}件目に「条」がありません")
        cmds = r.get("コマンド") or []
        out.append(Article(int(r["条"]), str(r.get("題名") or ""), str(r.get("ページ") or ""), str(r.get("区分") or "共通"),
                           [str(c) for c in cmds], str(r.get("建コンナビ") or ""), str(r.get("技術者") or "")))
    return out


def for_kind(items: list[Article], kind: str | None) -> list[Article]:
    """業務区分（設計／橋梁点検／環境調査）に当たる条文。kind がなければすべて。"""
    if not kind:
        return items
    group = "設計" if kind == "設計" else "調査"
    return [a for a in items if a.group in ("共通", group)]


_HEAD = PatternFill("solid", fgColor="14305A")
_NONE = PatternFill("solid", fgColor="F2F2F2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(items: list[Article], out, kind: str | None = None):
    """out は保存先のパス、またはファイルのように書けるもの（画面のダウンロード用）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "条文の対応表"
    ws["A1"] = "共通仕様書の条文と建コンナビの対応表" + (f"（{kind}）" if kind else "")
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    n_tool = sum(1 for a in items if a.handled)
    ws["A2"] = (f"{SPEC} 第1章・第2章 全{len(items)}条のうち、建コンナビで扱う条文 {n_tool}条。社内の整理であり、原本を正とする。"
                "建コンナビは期限の計算・記録の抜けの指摘・下書きまでで、判断と最終責任は技術者が担う")
    ws["A2"].font = _F
    ws.merge_cells("A2:G2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    heads = [("条", 9), ("題名", 26), ("原本", 9), ("区分", 7), ("建コンナビで見ること", 60), ("コマンド（ボタン）", 22), ("技術者が行うこと", 40)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, a in enumerate(items, 1):
        vals = [a.label, a.title, f"p.{a.page}", a.group, a.tool, "、".join(a.commands), a.engineer]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
            if not a.handled:
                cell.fill = _NONE
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"
    if isinstance(out, (str, Path)):
        out = Path(out)
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(out))
    else:
        wb.save(out)
    return out
