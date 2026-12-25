"""Word の書式の見本（参考報告書の用紙・余白・フォント・見出しのスタイル）。

参考報告書（過去の業務の報告書・業務計画書の Word）から本文を消した「書式の見本」を業務フォルダの
書式/<報告書|業務計画書>.docx に作り、報告書のとりまとめ（report）・Word にする（docx）でその書式を使う。

- 書式の見本には、参考報告書の用紙の大きさ・余白・スタイル（標準・見出し 1〜4・表のスタイル）・段落番号の定義・
  ヘッダー・フッターのページ番号のフィールドだけを残す。本文・ヘッダー・フッターの文字（前の業務の業務名など）・
  文書のプロパティ（タイトル・作成者など）は消す。図（ロゴなど）も消す。
- 参考報告書の初めに表紙（最初の改ページ・セクション区切りまで。その前に章・目次の見出しがないもの）があれば残し、
  業務名・書名・業務番号・発注者・年月を伏せ字（〔業務名〕〔書名〕〔業務番号〕〔発注者〕〔年月〕）に、ほかの写さない言葉を
  [要確認：今回の名称] にする。Word にするとき伏せ字を業務台帳の値・書名・作った年月にして、会社の標準の表紙の代わりに使う。
- 書式の見本がなければ会社の標準の書式（docx_writer）で作る。
- 書式の見本は、outline が Word の参考報告書を選んだときに作る（python -m kenkon wordstyle でも作れる）。
  会社で決めた書式の Word があれば、それを書式/<書類>.docx に置いてもよい。
"""

from __future__ import annotations

import re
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
    cover: bool = False
    notes: list[str] = field(default_factory=list)


def path(project: str | Path, kind: str) -> Path:
    return Path(project) / DIR / f"{kind}.docx"


def kind_of(name: str) -> str:
    """書類の名前（ファイル名・題名）から書式の見本の種類。当たらなければ空。"""
    if re.match(r"^報告書_第\s*\d+\s*章", Path(name).name):
        return "報告書"     # 報告書の章（「報告書_第2章_電線共同溝整備計画書」）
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


def clean(doc: Document, keep: int = 0) -> tuple[int, int]:
    """本文・ヘッダー・フッターの文字・文書のプロパティを消す（keep：本文の初めから残す数。表紙）。
    （消した本文の段落・表の数, ヘッダー等の文字数）"""
    body = doc.element.body
    n_body = 0
    for k, el in enumerate(list(body)):
        if el.tag == qn("w:sectPr") or k < keep:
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


# ---- 表紙 ----
# 参考報告書の表紙（最初の改ページ・セクション区切りまで）を残し、業務名などを伏せ字にする。
# Word にするとき伏せ字を業務台帳の値に戻す（hikari.fill_tokens と同じ〔業務名〕など。〔年月〕は作った月）。

COVER_MAX = 60          # 表紙とみなす本文の段落・表の数の上限
MONTH = "〔年月〕"
NAME_TOKEN = "[要確認：今回の名称]"
_DATE = re.compile(r"(?:令和|平成)\s*[0-9０-９元]+\s*年\s*[0-9０-９]+\s*月(?:\s*[0-9０-９]+\s*日)?")
_LABEL_NO = re.compile(r"^(?P<label>(?:業務|契約|委託)番号)[\s　:：]*(?P<value>.+)$")
_LABEL_ORDER = re.compile(r"^(?P<label>発\s*注\s*者|発注機関|発注者名)[\s　:：]*(?P<value>.+)$")
_CHAPTER_HEAD = re.compile(r"^\s*(?:第\s*[0-9０-９一二三四五六七八九十]+\s*章|目\s*次)")
_TITLE_SUFFIX = re.compile(r"(?:業務)?(?:報告書|計画書|業務計画書)$")


def _ptext(p) -> str:
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def _breaks_page(el) -> bool:
    for br in el.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    if el.find(qn("w:pPr")) is not None and el.find(qn("w:pPr")).find(qn("w:sectPr")) is not None:
        return True
    ppr = el.find(qn("w:pPr"))
    return False if ppr is None else ppr.find(qn("w:pageBreakBefore")) is not None


def cover_count(doc: Document) -> int:
    """本文の初めの表紙の段落・表の数（最初の改ページ・セクション区切りまで）。見つからなければ 0。"""
    body = list(doc.element.body)
    for k, el in enumerate(body[:COVER_MAX + 1]):
        if el.tag == qn("w:p"):
            ppr = el.find(qn("w:pPr"))
            style = ppr.find(qn("w:pStyle")).get(qn("w:val")) if ppr is not None and ppr.find(qn("w:pStyle")) is not None else ""
            text = _ptext(el)
            if (style and ("heading" in style.lower() or style in ("1", "2", "Heading1"))) or _CHAPTER_HEAD.match(text):
                return 0          # 改ページより前に章・目次が来る：表紙ではない
            if ppr is not None and ppr.find(qn("w:pageBreakBefore")) is not None and k > 0:
                return k
            if _breaks_page(el):
                return k + 1
        elif el.tag == qn("w:sectPr"):
            return 0
    return 0


def _set_ptext(p, text: str) -> None:
    """段落の文字を置き換える（最初の文字の書式を使う。フィールド・図は残す）。"""
    runs = [r for r in p.iter(qn("w:r")) if r.find(qn("w:t")) is not None]
    if not runs:
        return
    first = True
    for r in runs:
        for t in r.findall(qn("w:t")):
            if first:
                t.text = text
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                first = False
            else:
                r.remove(t)


def mask_cover(doc: Document, n: int, words: list[str]) -> list[str]:
    """表紙の文字を伏せ字にする。業務名→〔業務名〕、報告書・計画書の書名→〔書名〕、発注者→〔発注者〕、業務番号→〔業務番号〕、年月→〔年月〕、
    ほかの写さない言葉→[要確認：今回の名称]。変えたことの一覧を返す。"""
    done: list[str] = []
    body = list(doc.element.body)[:n]
    office = [w for w in words if w.endswith("事務所")]
    others = sorted((w for w in words if w not in office), key=len, reverse=True)
    for el in body:
        for p in el.iter(qn("w:p")):
            raw = _ptext(p)
            flat = re.sub(r"[\s　]+", "", raw)
            if not flat:
                continue
            new = raw
            core = _TITLE_SUFFIX.sub("", flat) if flat.endswith(("委託報告書", "委託業務報告書", "委託業務計画書")) else flat
            m_no, m_order = _LABEL_NO.match(raw.strip()), _LABEL_ORDER.match(raw.strip())
            if 6 <= len(core) <= 60 and (core.endswith(("業務委託", "業務")) or "業務委託" in core) and not m_no:
                new = "〔業務名〕" + flat[len(core):]
                done.append("業務名")
            elif flat.endswith(("報告書", "計画書")) and len(flat) <= 15 and "業務委託" not in flat:
                new = "〔書名〕"
                done.append("書名")
            elif m_no:
                new = m_no.group("label") + "　〔業務番号〕"
                done.append("業務番号")
            elif m_order or any(o in flat for o in office):
                new = (m_order.group("label") + "　" if m_order else "") + "〔発注者〕"
                done.append("発注者")
            else:
                if _DATE.search(new):
                    new = _DATE.sub(MONTH, new)
                    done.append("年月")
                for w in others:
                    key = re.sub(r"\s+", "", w)
                    if key and key in re.sub(r"[\s　]+", "", new):
                        new = re.sub(r"[\s　]*".join(map(re.escape, key)), NAME_TOKEN, new)
                        done.append("名称")
            if new != raw:
                _set_ptext(p, new)
    return done


def fill_cover(doc: Document, led, title: str = "") -> int:
    """表紙の伏せ字を業務台帳の値に戻す。表紙がなければ 0、あれば表紙の段落・表の数。"""
    from datetime import date
    from .docx_writer import wareki_month
    from .hikari import fill_tokens
    body = [el for el in doc.element.body if el.tag != qn("w:sectPr")]
    if not body:
        return 0
    data = getattr(led, "data", led) or {}
    for el in body:
        for t in el.iter(qn("w:t")):
            if t.text and "〔" in t.text:
                v = fill_tokens(t.text, data).replace(MONTH, wareki_month(date.today()))
                if title:
                    v = v.replace("〔書名〕", title)
                t.text = re.sub(r"〔([^〕]+)〕", r"[要確認：\1]", v)
    return len(body)


def cover_pending(p: str | Path) -> int:
    """書式の見本の表紙に残る [要確認] の数。"""
    doc = Document(str(p))
    n = cover_count(doc)
    return sum(_ptext(q).count("[要確認") for el in list(doc.element.body)[:n] for q in el.iter(qn("w:p")))


def make(src: str | Path, out: str | Path, source_name: str = "", words: list[str] | None = None,
         cover: bool = True) -> Result:
    src, out = Path(src), Path(out)
    if src.suffix.lower() != ".docx":
        raise ValueError(f"書式の見本にできるのは Word（.docx）だけです：{src.name}")
    doc = Document(str(src))
    n_cover = cover_count(doc) if cover else 0
    changed = mask_cover(doc, n_cover, list(words or [])) if n_cover else []
    n_body, n_head = clean(doc, keep=n_cover)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    res = Result(out, source_name or src.name, n_body, n_head)
    res.notes.append(describe(out))
    if n_cover:
        kinds = "・".join(dict.fromkeys(changed)) or "なし"
        res.cover = True
        res.notes.append(f"表紙（{n_cover}段落・表）を残しました。台帳の値に差し替える言葉：{kinds}"
                         "（Word にするとき業務台帳の値と作った年月を入れる。表紙のほかの文字・ロゴが今回の業務に合うかは技術者が確かめる）")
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
        ref: str = "", file: str = "", force: bool = False, cover: bool = True) -> Result:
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
        r, doc, _ = outline.choose(project.parent, str(led.get("業務区分") or ""), ref, file, kind == "業務計画書", project=project)
        if doc.pdf.suffix.lower() != ".docx":
            raise ValueError(f"参考報告書「{doc.pdf.name}」は Word（.docx）ではないので書式の見本にできません"
                             "（PDF・Excel の書式は読めません。--file で .docx を選ぶか、会社の書式の Word を置いてください）")
        src, name, words = doc.pdf, f"{r.kind}/{r.name}/{doc.pdf.name}", r.words
    else:
        name, words = Path(src).name, []
    return make(src, out, name, words, cover)
