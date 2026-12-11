"""Markdownの下書きをWord（.docx）に変換する。

AI（Claude Code）は drafts/ にMarkdownで下書きを書き、このモジュールで会社の書式の
Wordに変換する。技術者の確認前は、ヘッダーに「下書き」の表示を必ず入れる。

対応する記法: 見出し(#〜####)、段落、箇条書き(- / *)、番号付き(1.)、表(| 区切り)、
**太字**、改ページ(<!-- pagebreak -->)。
"""

from __future__ import annotations

import json
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from .ledger import Ledger

ROOT = Path(__file__).resolve().parent.parent
COMPANY_FILE = ROOT / "standards" / "company" / "company.json"

BODY_FONT = "游明朝"
HEAD_FONT = "游ゴシック"
DRAFT_MARK = "【下書き】AIが作成した案です。技術者の確認・照査前のため、そのまま提出しないでください。"

_BOLD = re.compile(r"\*\*(.+?)\*\*")
_NUM = re.compile(r"^\d+[.)．]\s+")
_SEP = re.compile(r"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?$")


def wareki_month(d: date) -> str:
    """書類の日付は和暦（令和）で書く。"""
    n = d.year - 2018
    return f"令和{'元' if n == 1 else n}年{d.month}月"


def company_info() -> dict:
    if COMPANY_FILE.exists():
        return json.loads(COMPANY_FILE.read_text(encoding="utf-8"))
    return {}


def _set_font(run, name: str, size: float | None = None, bold: bool | None = None) -> None:
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def _add_inline(paragraph, text: str, size: float = 10.5, font: str = BODY_FONT) -> None:
    pos = 0
    for m in _BOLD.finditer(text):
        if m.start() > pos:
            _set_font(paragraph.add_run(text[pos:m.start()]), font, size)
        _set_font(paragraph.add_run(m.group(1)), font, size, bold=True)
        pos = m.end()
    if pos < len(text):
        _set_font(paragraph.add_run(text[pos:]), font, size)


def _new_document(draft: bool) -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Mm(297), Mm(210)
    sec.top_margin = sec.bottom_margin = Mm(25)
    sec.left_margin, sec.right_margin = Mm(25), Mm(20)
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(10.5)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), BODY_FONT)
    if draft:
        p = sec.header.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(DRAFT_MARK)
        _set_font(r, HEAD_FONT, 9, bold=True)
    return doc


def _cover(doc: Document, ledger: Ledger, title: str) -> None:
    info = company_info()
    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(p.add_run(ledger.get("業務名", "")), HEAD_FONT, 18, bold=True)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(p.add_run(title), HEAD_FONT, 24, bold=True)
    for _ in range(10):
        doc.add_paragraph()
    lines = [
        f"業務番号　{ledger.get('業務番号', '')}",
        f"発注者　　{ledger.get('発注者', '')}",
        wareki_month(date.today()),
        info.get("会社名", "[会社名]"),
    ]
    for line in lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_font(p.add_run(line), BODY_FONT, 12)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def _table(doc: Document, rows: list[list[str]]) -> None:
    ncols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j in range(ncols):
            cell = table.cell(i, j)
            cell.paragraphs[0].text = ""
            text = row[j] if j < len(row) else ""
            if i == 0:
                _set_font(cell.paragraphs[0].add_run(text.replace("**", "")), HEAD_FONT, 9.5, bold=True)
            else:
                _add_inline(cell.paragraphs[0], text, 9.5)
    doc.add_paragraph()


def _split_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def markdown_to_docx(markdown: str, out_path: str | Path, ledger: Ledger | None = None,
                     title: str | None = None, draft: bool = True) -> Path:
    doc = _new_document(draft)
    if ledger is not None and title:
        _cover(doc, ledger, title)

    lines = markdown.splitlines()
    i = 0
    para: list[str] = []

    def flush():
        if para:
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(10.5)
            _add_inline(p, "".join(s.strip() for s in para))
            para.clear()

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            flush()
        elif stripped == "<!-- pagebreak -->":
            flush()
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif stripped.startswith("<!--"):
            flush()  # その他のコメントは出力しない
        elif stripped.startswith("#"):
            flush()
            level = min(len(stripped) - len(stripped.lstrip("#")), 4)
            h = doc.add_paragraph()
            size = {1: 16, 2: 13, 3: 11.5, 4: 10.5}[level]
            h.paragraph_format.space_before = Pt(10 if level <= 2 else 6)
            _set_font(h.add_run(stripped.lstrip("#").strip()), HEAD_FONT, size, bold=True)
        elif stripped.startswith("|"):
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                if not _SEP.match(lines[i].strip()):
                    rows.append(_split_row(lines[i]))
                i += 1
            if rows:
                _table(doc, rows)
            continue
        elif stripped.startswith(("- ", "* ", "・")):
            flush()
            text = stripped[1:].strip() if stripped.startswith("・") else stripped[2:]
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(21)
            p.paragraph_format.first_line_indent = Pt(-10.5)
            _add_inline(p, "・" + text)
        elif _NUM.match(stripped):
            flush()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(21)
            p.paragraph_format.first_line_indent = Pt(-15)
            _add_inline(p, stripped)
        else:
            para.append(line)
        i += 1
    flush()

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out


def docx_text(path: str | Path) -> str:
    """照査用: Wordファイルの本文と表の文字をまとめて取り出す。"""
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            parts.append(" | ".join(c.text for c in row.cells))
    return "\n".join(parts)
