"""Markdownの下書きをWord（.docx）に変換する。

AI（Claude Code）は drafts/ にMarkdownで下書きを書き、このモジュールで会社の書式の
Wordに変換する。技術者の確認前は、ヘッダーに「下書き」の表示を必ず入れる。

対応する記法: 見出し(#〜####)、段落、箇条書き(- / *)、番号付き(1.)、表(| 区切り)、
**太字**、改ページ(<!-- pagebreak -->)。
見出しは Word の「見出し1〜4」スタイルにする（目次・ナビゲーションに使える）。
"""

from __future__ import annotations

import json
import re
import unicodedata
from datetime import date
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Mm, Pt, RGBColor

from .ledger import Ledger
from .captions import LINE as TABLE_TITLE
from .flow import start_of as flow_start
from .photofig import IMAGE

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


def _add_inline(paragraph, text: str, size: float | None = 10.5, font: str | None = BODY_FONT) -> None:
    """**太字** を含む文字を入れる。font が None なら段落のスタイルのフォント・大きさのまま。"""
    def put(s: str, bold: bool | None = None):
        r = paragraph.add_run(s)
        if font is None:
            if bold:
                r.bold = True
        else:
            _set_font(r, font, size, bold=bold)
    pos = 0
    for m in _BOLD.finditer(text):
        if m.start() > pos:
            put(text[pos:m.start()])
        put(m.group(1), True)
        pos = m.end()
    if pos < len(text):
        put(text[pos:])


def _field(paragraph, instr: str, placeholder: str = "") -> None:
    """Word のフィールド（PAGE・TOC など）を入れる。値は Word が開くときに計算する。"""
    def fld(kind: str):
        r = OxmlElement("w:r")
        c = OxmlElement("w:fldChar")
        c.set(qn("w:fldCharType"), kind)
        r.append(c)
        return r
    p = paragraph._p
    p.append(fld("begin"))
    r = OxmlElement("w:r")
    t = OxmlElement("w:instrText")
    t.set(qn("xml:space"), "preserve")
    t.text = f" {instr} "
    r.append(t)
    p.append(r)
    p.append(fld("separate"))
    if placeholder:
        _set_font(paragraph.add_run(placeholder), BODY_FONT, 10.5)
    p.append(fld("end"))


def _page_numbers(doc: Document, skip_first: bool = False, styled: bool = False) -> None:
    if styled and _has_page_field(doc):
        # 書式の見本にページ番号があればそれを使う。表紙だけ番号を出さない
        if skip_first:
            for sec in doc.sections[:1]:  # 表紙が別のセクションなら、表紙のセクションだけ
                head = sec.header.paragraphs[0].text if sec.header.paragraphs else ""
                if not sec.different_first_page_header_footer:
                    sec.different_first_page_header_footer = True
                    if head:
                        q = sec.first_page_header.paragraphs[0]
                        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        _set_font(q.add_run(head), HEAD_FONT, 9, bold=True)
        return
    for sec in doc.sections:
        if skip_first:  # 表紙にはページ番号を出さない（下書き表示は表紙にも出す）
            sec.different_first_page_header_footer = True
            head = sec.header.paragraphs[0].text
            if head:
                q = sec.first_page_header.paragraphs[0]
                q.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _set_font(q.add_run(head), HEAD_FONT, 9, bold=True)
        p = sec.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("- ")
        _set_font(r, BODY_FONT, 9)
        _field(p, "PAGE")
        _set_font(p.add_run(" -"), BODY_FONT, 9)


def _toc(doc: Document, entries: list[tuple[int, str]]) -> None:
    """目次（Word の TOC フィールド）。仮の表示として見出しの一覧を入れておき、ページ番号は Word の更新で入る。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(p.add_run("目　次"), HEAD_FONT, 14, bold=True)

    def fld(kind: str):
        r = OxmlElement("w:r")
        c = OxmlElement("w:fldChar")
        c.set(qn("w:fldCharType"), kind)
        r.append(c)
        return r

    lines = [(lv, t) for lv, t in entries if lv <= 3] or [(1, "（目次は、Word で開いて「目次の更新」をすると表示される）")]
    paras = []
    for lv, text in lines:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Pt(10.5 * (lv - 1))
        q.paragraph_format.space_after = Pt(2)
        paras.append((q, text))
    first, last = paras[0][0]._p, paras[-1][0]._p
    first.append(fld("begin"))
    r = OxmlElement("w:r")
    t = OxmlElement("w:instrText")
    t.set(qn("xml:space"), "preserve")
    t.text = ' TOC \\o "1-3" \\h \\z \\u '
    r.append(t)
    first.append(r)
    first.append(fld("separate"))
    for q, text in paras:
        _set_font(q.add_run(text), BODY_FONT, 10.5)
    last.append(fld("end"))
    note = doc.add_paragraph()
    _set_font(note.add_run("※ページ番号は、Word で開いて目次を更新すると入る（開くときに更新を確かめる表示が出たら「はい」）。"),
              BODY_FONT, 8.5)
    # 開くときに目次・ページ番号を更新するよう Word に求める
    settings = doc.settings.element
    upd = settings.find(qn("w:updateFields"))
    if upd is None:
        upd = OxmlElement("w:updateFields")
        settings.append(upd)
    upd.set(qn("w:val"), "true")
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def _new_document(draft: bool, style: str | Path | None = None, ledger: Ledger | None = None,
                  cover: bool = False, title: str = "") -> tuple[Document, bool]:
    """(文書, 書式の見本の表紙を使ったか)。"""
    if style:
        # 書式の見本（参考報告書の用紙・余白・スタイル・表紙。wordstyle.py）。表紙のほかの本文は消す
        from .wordstyle import clean, cover_count, fill_cover
        doc = Document(str(style))
        n = cover_count(doc) if cover and ledger is not None else 0
        clean(doc, keep=n)
        if n:
            fill_cover(doc, ledger, title)
        if draft:
            for k, sec in enumerate(doc.sections):
                head = sec.header
                if head.is_linked_to_previous and k > 0:  # 前のセクションと同じヘッダー
                    continue
                head.is_linked_to_previous = False
                first = head.paragraphs[0] if head.paragraphs else head.add_paragraph()
                p = first.insert_paragraph_before() if any(
                    c.tag == qn("w:r") or c.tag == qn("w:fldSimple") for c in first._p) else first
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _set_font(p.add_run(DRAFT_MARK), HEAD_FONT, 9, bold=True)
        return doc, bool(n)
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
    return doc, False


_HEAD_NO = re.compile(r"^(?:第\s*[0-9０-９]+\s*章|[0-9０-９]+(?:[.．\-－][0-9０-９]+)*[.．]?)[\s　]*")


def _numbered(style) -> bool:
    """スタイル（またはその基のスタイル）に段落番号（numPr）があるか。"""
    seen = 0
    while style is not None and seen < 10:
        ppr = style.element.pPr
        if ppr is not None and ppr.find(qn("w:numPr")) is not None:
            num = ppr.find(qn("w:numPr")).find(qn("w:numId"))
            return num is None or num.get(qn("w:val")) != "0"
        style, seen = style.base_style, seen + 1
    return False


def _has_page_field(doc: Document) -> bool:
    for sec in doc.sections:
        for hf in (sec.footer, sec.header, sec.first_page_footer):
            el = hf._element
            if any("PAGE" in (t.text or "") for t in el.iter(qn("w:instrText"))):
                return True
            if any("PAGE" in (f.get(qn("w:instr")) or "") for f in el.iter(qn("w:fldSimple"))):
                return True
    return False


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


def _borders(table) -> None:
    """罫線（書式の見本に「表 (格子)」のスタイルがないとき）。"""
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


def _flow(doc: Document, rows: list[list[str]], font: str | None, start: str) -> None:
    """業務のフローチャート（flow.py）。罫線の表で描く：左に照査・資料、中央に作業、右に打合せ。Word の中で文字を直せる。"""
    from .flow import numbered, split
    steps = [["", start, "", ""]] + [(r + [""] * 4)[:4] for r in rows]
    sec = doc.sections[-1]
    k = min(1.0, (sec.page_width - sec.left_margin - sec.right_margin) / Mm(160))
    widths = [Mm(w * k) for w in (32, 9, 72, 9, 38)]
    table = doc.add_table(rows=len(steps) * 2 - 1, cols=5)
    table.style = None
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for col, w in zip(table.columns, widths):
        col.width = w

    def write(cell, lines: list[str], size: float = 9, bold: bool = False, left: bool = False) -> None:
        for n, t in enumerate(lines):
            p = cell.paragraphs[0] if n == 0 else cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if left and n else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.first_line_indent = Pt(0)
            if left and n:
                p.paragraph_format.left_indent = Mm(4)
            _add_inline(p, f"**{t}**" if bold and n == 0 and "[要確認" not in t else t, size, font)

    def box(cell, fill: str) -> None:
        pr = cell._tc.get_or_add_tcPr()
        b = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement(f"w:{side}")
            for a, v in (("val", "single"), ("sz", "6"), ("space", "0"), ("color", "404040")):
                e.set(qn(f"w:{a}"), v)
            b.append(e)
        pr.append(b)
        shd = OxmlElement("w:shd")
        for a, v in (("val", "clear"), ("color", "auto"), ("fill", fill)):
            shd.set(qn(f"w:{a}"), v)
        pr.append(shd)
        m = OxmlElement("w:tcMar")
        for side in ("top", "bottom"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:w"), "50")
            e.set(qn("w:type"), "dxa")
            m.append(e)
        pr.append(m)

    for i, row in enumerate(table.rows):
        for cell, w in zip(row.cells, widths):
            cell.width = w
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        cells = row.cells
        for c in cells:      # 何も書かない欄の余白で、枠の高さがばらつかないようにする
            f = c.paragraphs[0].paragraph_format
            f.space_before = f.space_after = Pt(0)
            f.line_spacing = Pt(10)
        if i % 2:      # 作業の間の矢印。次の枠と同じページに置く
            write(cells[2], ["↓"], 9)
            continue
        row.height = Mm(6.5)      # これより低くしない（文字が多ければ広がる）
        left, name, parts, right = steps[i // 2]
        edge = i == 0 or i == len(table.rows) - 1
        items = numbered(split(parts))
        write(cells[2], [name, *items], bold=True, left=len(items) > 1)
        box(cells[2], "D9E2F3" if edge else "F2F2F2")
        if left:
            write(cells[0], split(left))
            box(cells[0], "FBE4D5")
            write(cells[1], ["→"])
        if right:
            write(cells[4], split(right))
            box(cells[4], "E2EFD9")
            write(cells[3], ["―"])
        for c in cells:
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for row in list(table.rows)[:-1]:      # 1ページに入るなら図を途中で分けない（入らなければ Word が枠の間で分ける）
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True
    doc.add_paragraph()


def column_widths(rows: list[list[str]], total: float) -> list[float]:
    """表の列幅（total は全角の文字数）。書いてある長さに合わせ、足りなければ長い列から譲る。余れば長い列に多く足す。"""
    def size(text: str) -> float:
        text = re.sub(r"\[要確認[^\]]*\]", "［要確認：○○○○○］", text.replace("**", ""))     # 埋まれば消えるので、長さに引きずられない
        return sum(1 if unicodedata.east_asian_width(c) in "FWA" else 0.55 for c in text)
    n = max(len(r) for r in rows)
    want = []
    for j in range(n):
        cells = [size(r[j]) if j < len(r) else 0 for r in rows]
        empty = not any(cells[1:])       # 書き込む欄（受領日・備考など）は少し広くとる
        want.append(max(max(cells) + 2.5, 7 if empty else 3.5))
    if sum(want) <= total:
        long = [w if w > 6 else 0 for w in want]      # No.・数量・単位のような短い列は広げない
        base = sum(long) or sum(want)
        return [w + (total - sum(want)) * (x if sum(long) else w) / base for w, x in zip(want, long)]
    low, high = 0.0, total               # 足りないとき：長さの平方根に比例させる（長い列ほど広く、短い列はつぶさない）
    for _ in range(40):
        mid = (low + high) / 2
        low, high = (mid, high) if sum(min(w, mid * w ** 0.5) for w in want) < total else (low, mid)
    return [min(w, high * w ** 0.5) for w in want]


def _table(doc: Document, rows: list[list[str]], styled: bool = False) -> None:
    ncols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=ncols)
    try:
        table.style = "Table Grid"
    except KeyError:
        _borders(table)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    size = 9.5 if ncols < 7 else 8   # 列の多い表（点検結果・確認種・協議事項など）は小さめの字
    sec = doc.sections[-1]
    room = Pt((sec.page_width - sec.left_margin - sec.right_margin) / Pt(1))
    em = Pt(size)
    widths = [int(w * em) for w in column_widths(rows, room / em)]
    table.autofit = False
    for col, w in zip(table.columns, widths):
        col.width = w
    for i, row in enumerate(rows):
        trPr = table.rows[i]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))      # 行の途中でページを分けない
        if i == 0:
            trPr.append(OxmlElement("w:tblHeader"))  # 見出しの行を次のページにも繰り返す
        cells = table.rows[i].cells
        for j in range(ncols):
            cell = cells[j]
            cell.width = widths[j]
            text = row[j] if j < len(row) else ""
            if styled:  # 書式の見本のフォント・大きさを使う
                if i == 0:
                    cell.paragraphs[0].add_run(text.replace("**", "")).bold = True
                else:
                    _add_inline(cell.paragraphs[0], text, None, None)
            elif i == 0:
                _set_font(cell.paragraphs[0].add_run(text.replace("**", "")), HEAD_FONT, size, bold=True)
            else:
                _add_inline(cell.paragraphs[0], text, size)
    doc.add_paragraph()


def _figures(doc: Document, project: Path, figs: list[tuple[str, str]], font: str | None) -> None:
    """写真と題。1枚なら中央に大きく、続けて2枚以上あれば2枚ずつ横に並べる。"""
    from .photobook import PHOTO_MAX_PX, line_image, thumbnail

    def put(p, title: str, rel: str, caption, box: tuple[float, float]) -> None:
        from PIL import Image
        base = (project / rel.split("/", 1)[0]).resolve()
        src = (project / rel).resolve()
        p.alignment = caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        try:
            if not src.is_relative_to(base):
                raise ValueError(rel)
            data = line_image(src) if rel.startswith("figures/") else thumbnail(src, PHOTO_MAX_PX)
            with Image.open(BytesIO(data)) as im:
                w, h = im.size
            k = min(box[0] / w, box[1] / h)
            p.add_run().add_picture(BytesIO(data), width=Mm(w * k), height=Mm(h * k))
        except Exception:  # noqa: BLE001 - 読めない写真で Word 全体を止めない
            _add_inline(p, f"[要確認：{rel} を読めない]", 9.5, font)
        _add_inline(caption, title, 9.5, font)

    sec = doc.sections[-1]
    width = (sec.page_width - sec.left_margin - sec.right_margin) / Mm(1)
    if len(figs) == 1:
        p = doc.add_paragraph()
        p.paragraph_format.keep_with_next = True      # 写真と題を同じページに置く（表では行を分けないので要らない。つけると表全体が次のページへ送られる）
        put(p, figs[0][0], figs[0][1], doc.add_paragraph(), (width, 170) if figs[0][1].startswith("figures/") else (min(120, width), 90))
        return
    table = doc.add_table(rows=(len(figs) + 1) // 2, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for n, (title, rel) in enumerate(figs):
        cell = table.cell(n // 2, n % 2)
        put(cell.paragraphs[0], title, rel, cell.add_paragraph(), (width / 2 - 6, 62))
    for row in table.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    doc.add_paragraph()


def _split_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def markdown_to_docx(markdown: str, out_path: str | Path, ledger: Ledger | None = None,
                     title: str | None = None, draft: bool = True, toc: bool = False, page_numbers: bool = False,
                     style: str | Path | None = None, photos: str | Path | None = None) -> Path:
    """style：書式の見本（wordstyle.py。参考報告書の用紙・余白・スタイル）。なければ会社の標準の書式。
    photos：写真の行（![題](photos/…)。印 〔写真：…〕 から作る）の写真がある業務フォルダ。なければ文字のまま。"""
    styled = bool(style)
    doc, own_cover = _new_document(draft, style, ledger, cover=ledger is not None and bool(title), title=title or "")
    bfont, bsize = (None, None) if styled else (BODY_FONT, 10.5)
    if ledger is not None and title and not own_cover:
        _cover(doc, ledger, title)
    if toc:
        entries = []
        for ln in markdown.splitlines():
            st = ln.strip()
            if st.startswith("#") and not st.startswith("#!"):
                entries.append((min(len(st) - len(st.lstrip("#")), 4), st.lstrip("#").strip()))
        _toc(doc, entries)
    if page_numbers:
        _page_numbers(doc, skip_first=ledger is not None and bool(title), styled=styled)

    lines = markdown.splitlines()
    i = 0
    flow = ""            # 次の表をフローチャートとして描くときの、初めの枠の言葉
    para: list[str] = []

    def flush():
        if para:
            p = doc.add_paragraph()
            if not styled:
                p.paragraph_format.first_line_indent = Pt(10.5)
            _add_inline(p, "".join(s.strip() for s in para), bsize, bfont)
            para.clear()

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            flush()
        elif stripped == "<!-- pagebreak -->":
            flush()
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif start := flow_start(stripped):
            flush()
            flow = start
        elif stripped.startswith("<!--"):
            flush()  # その他のコメントは出力しない
        elif stripped.startswith("#"):
            flush()
            level = min(len(stripped) - len(stripped.lstrip("#")), 4)
            if styled:
                text = stripped.lstrip("#").strip()
                try:  # 書式の見本の見出しのスタイル（フォント・大きさ・番号）をそのまま使う
                    h = doc.add_paragraph(style=f"Heading {level}")
                except KeyError:
                    h = doc.add_paragraph()
                    h.add_run(text).bold = True
                else:
                    if _numbered(h.style):  # 見出しに自動の番号があれば、下書きの番号は外す（二重にしない）
                        text = _HEAD_NO.sub("", text, count=1) or text
                    h.add_run(text)
                i += 1
                continue
            h = doc.add_paragraph(style=f"Heading {level}")
            size = {1: 16, 2: 13, 3: 11.5, 4: 10.5}[level]
            h.paragraph_format.space_before = Pt(10 if level <= 2 else 6)
            h.paragraph_format.space_after = Pt(4)
            r = h.add_run(stripped.lstrip("#").strip())
            _set_font(r, HEAD_FONT, size, bold=True)
            r.font.color.rgb = RGBColor(0, 0, 0)
            r.italic = False
        elif photos is not None and IMAGE.fullmatch(stripped):
            flush()
            figs = []
            while i < len(lines) and (m := IMAGE.fullmatch(lines[i].strip())):
                figs.append(m.groups())
                i += 1
            _figures(doc, Path(photos), figs, bfont)
            continue
        elif stripped.startswith("表") and TABLE_TITLE.fullmatch(stripped) and \
                next((s for s in lines[i + 1:] if s.strip()), "").strip().startswith(("|", "[要確認")):
            flush()      # 表の番号と題（表の上・中央。表と同じページに置く）
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(6), Pt(2)
            _add_inline(p, stripped, 9.5, bfont)
        elif stripped.startswith("|"):
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                if not _SEP.match(lines[i].strip()):
                    rows.append(_split_row(lines[i]))
                i += 1
            if rows and flow:
                _flow(doc, rows[1:], bfont, flow)
            elif rows:
                _table(doc, rows, styled)
            flow = ""
            continue
        elif stripped.startswith(("- ", "* ", "・")):
            flush()
            text = stripped[1:].strip() if stripped.startswith("・") else stripped[2:]
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(21)
            p.paragraph_format.first_line_indent = Pt(-10.5)
            _add_inline(p, "・" + text, bsize, bfont)
        elif _NUM.match(stripped):
            flush()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(21)
            p.paragraph_format.first_line_indent = Pt(-15)
            _add_inline(p, stripped, bsize, bfont)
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
