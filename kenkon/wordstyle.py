"""Word の書式の見本（参考報告書の用紙・余白・フォント・見出しのスタイル）。

参考報告書（過去の業務の報告書・業務計画書の Word）から本文を消した「書式の見本」を業務フォルダの
書式/<報告書|業務計画書>.docx に作り、報告書のとりまとめ（report）・Word にする（docx）でその書式を使う。

- 書式の見本には、参考報告書の用紙の大きさ・余白・スタイル（標準・見出し 1〜4・表のスタイル）・段落番号の定義・
  ヘッダー・フッターのページ番号のフィールドだけを残す。本文・ヘッダー・フッターの文字（前の業務の業務名など）・
  文書のプロパティ（タイトル・作成者など）は消す。図（ロゴなど）も消す。
- 書式の見本がなければ会社の標準の書式（docx_writer）で作る。
- 書式の見本は、outline が Word の参考報告書を選んだときに作る（python -m kenkon wordstyle でも作れる）。
  会社で決めた書式の Word があれば、それを書式/<書類>.docx に置いてもよい。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm

DIR = "書式"
KINDS = ("報告書", "業務計画書")


@dataclass
class Result:
    path: Path
    source: str
    removed_body: int = 0
    removed_header: int = 0
    notes: list[str] = field(default_factory=list)


def path(project: str | Path, kind: str) -> Path:
    return Path(project) / DIR / f"{kind}.docx"


def kind_of(name: str) -> str:
    """書類の名前（ファイル名・題名）から書式の見本の種類。当たらなければ空。"""
    if "計画書" in name and "変更" not in name:
        return "業務計画書"
    if "報告書" in name and "照査" not in name:
        return "報告書"
    return ""


def find(project: str | Path, kind: str) -> Path | None:
    if kind not in KINDS:
        return None
    p = path(project, kind)
    return p if p.is_file() else None


def _is_field_run(el) -> bool:
    return el.find(qn("w:fldChar")) is not None or el.find(qn("w:instrText")) is not None


def _strip_part(part_el) -> int:
    """ヘッダー・フッターから文字と図を消す（ページ番号などのフィールドは残す）。消した文字の数を返す。"""
    removed = 0
    for t in part_el.iter(qn("w:t")):
        removed += len(t.text or "")
    for el in list(part_el.iter()):
        tag = el.tag
        if tag == qn("w:r") and not _is_field_run(el):
            el.getparent().remove(el)
        elif tag in (qn("w:tbl"), qn("w:sdt")):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    # フィールドの結果（separate〜end の間の文字）は Word が開くときに計算し直す
    for t in part_el.iter(qn("w:t")):
        removed -= len(t.text or "")
        t.text = ""
    return max(removed, 0)


def clean(doc: Document) -> tuple[int, int]:
    """本文・ヘッダー・フッターの文字・文書のプロパティを消す。（消した本文の段落・表の数, ヘッダー等の文字数）"""
    body = doc.element.body
    n_body = 0
    for el in list(body):
        if el.tag == qn("w:sectPr"):
            continue
        if el.tag == qn("w:p"):
            # 途中の節の区切り（sectPr を持つ段落）は最後の節の設定だけを残すので消す
            n_body += 1
        elif el.tag in (qn("w:tbl"), qn("w:sdt")):
            n_body += 1
        body.remove(el)
    n_head = 0
    seen = set()
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer,
                   sec.even_page_header, sec.even_page_footer):
            if hf.is_linked_to_previous:
                continue
            el = hf._element
            if id(el) in seen:
                continue
            seen.add(id(el))
            n_head += _strip_part(el)
    cp = doc.core_properties
    for name in ("title", "subject", "author", "keywords", "comments", "last_modified_by", "category",
                 "content_status", "identifier", "version"):
        try:
            setattr(cp, name, "")
        except (ValueError, TypeError):
            pass
    # コメントは文書の部品ごと残ることがあるので、本文を消したうえで部品も外す
    for rel in list(doc.part.rels.values()):
        if rel.reltype.endswith("/comments"):
            doc.part.drop_rel(rel.rId)
    return n_body, n_head


def make(src: str | Path, out: str | Path, source_name: str = "") -> Result:
    src, out = Path(src), Path(out)
    if src.suffix.lower() != ".docx":
        raise ValueError(f"書式の見本にできるのは Word（.docx）だけです：{src.name}")
    doc = Document(str(src))
    n_body, n_head = clean(doc)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    res = Result(out, source_name or src.name, n_body, n_head)
    res.notes.append(describe(out))
    return res


def describe(p: str | Path) -> str:
    """書式の見本の要点（用紙・余白・標準のフォント・見出しのスタイル）。"""
    doc = Document(str(p))
    sec = doc.sections[-1]
    def mm(v):
        return f"{round(v / Mm(1))}" if v is not None else "?"
    size = f"{mm(sec.page_width)}×{mm(sec.page_height)}mm"
    margin = f"上{mm(sec.top_margin)}・下{mm(sec.bottom_margin)}・左{mm(sec.left_margin)}・右{mm(sec.right_margin)}mm"
    normal = doc.styles["Normal"]
    rf = normal.element.rPr.rFonts if normal.element.rPr is not None and normal.element.rPr.rFonts is not None else None
    east = rf.get(qn("w:eastAsia")) if rf is not None else None
    font = east or normal.font.name or "既定"
    pt = f"{normal.font.size.pt:g}pt" if normal.font.size else ""
    heads = [n for n in (f"Heading {i}" for i in range(1, 5)) if _has_style(doc, n)]
    from .docx_writer import _numbered
    numbered = "（見出しに自動の番号があるので、下書きの見出しの番号は外して入れる）" if heads and _numbered(doc.styles[heads[0]]) else ""
    return (f"用紙 {size}、余白 {margin}、標準のフォント {font}{(' ' + pt) if pt else ''}、"
            f"見出しのスタイル {len(heads)}段（見出し 1〜{len(heads)}）{numbered}" if heads else
            f"用紙 {size}、余白 {margin}、標準のフォント {font}{(' ' + pt) if pt else ''}、見出しのスタイルなし")


def _has_style(doc: Document, name: str) -> bool:
    try:
        doc.styles[name]
        return True
    except KeyError:
        return False


def run(project: str | Path, kind: str = "報告書", src: str | Path | None = None,
        ref: str = "", file: str = "", force: bool = False) -> Result:
    """書式の見本を作る。src を指定しなければ参考報告書（Word）から選ぶ。"""
    from . import ledger, outline
    project = Path(project)
    if kind not in KINDS:
        raise ValueError(f"書式の見本の種類は {'・'.join(KINDS)} のどれかです：{kind}")
    out = path(project, kind)
    if out.exists() and not force:
        raise ValueError(f"書式の見本は既にあります（{DIR}/{out.name}）。作り直すときは --force")
    if src is None:
        led = ledger.load(project)
        r, doc, _ = outline.choose(project.parent, str(led.get("業務区分") or ""), ref, file, kind == "業務計画書")
        if doc.pdf.suffix.lower() != ".docx":
            raise ValueError(f"参考報告書「{doc.pdf.name}」は Word（.docx）ではないので書式の見本にできません"
                             "（PDF・Excel の書式は読めません。--file で .docx を選ぶか、会社の書式の Word を置いてください）")
        src, name = doc.pdf, f"{r.kind}/{r.name}/{doc.pdf.name}"
    else:
        name = Path(src).name
    return make(src, out, name)
