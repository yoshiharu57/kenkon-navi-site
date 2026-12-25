"""設計書・特記仕様書・参考報告書などの PDF・Word（.docx）・Excel（.xlsx）からテキストを取り出す。

AIが読み取り元のページを台帳の「出典」に書けるよう、ページ番号の区切り（===== 名前 p.N =====）を入れて出力する。
- PDF：ページごと。スキャンPDF（画像のみ）の場合は文字が取れないため、その旨を表示する。50ページ以上は複数のプロセスで
  ページを分けて読む（図面のページは1ページ10秒ほどかかることがあるため。数百ページの参考報告書で数分→1分ほど）。
- Word：改ページ（Word が保存したページの区切り。なければ改ページ・改ページ前の段落・セクション区切り）でページに分ける。
  ページ番号は目安（Word で開いたときのページと少し違うことがある）。表は行ごとに「｜」でつなぐ。
  自動の章番号の見出し（見出し 1）で本文に「第n章」がないときは「第n章」を補う（章ごとに分けるため）。
- Excel：シートごとに1ページ（区切りの次の行に［シート名］）。値（計算結果）を行ごとにタブでつなぐ。
古い形式（.doc・.xls）は読めないので、.docx・.xlsx か PDF にして入れる。
"""

from __future__ import annotations

import re
from pathlib import Path

from pypdf import PdfReader

SUFFIXES = (".pdf", ".docx", ".xlsx")
PARTS_DIR = "_分割"   # 分けて入れた PDF をつないだあと、元の分けたファイルを置くフォルダ（読み込まない）
OLD_SUFFIXES = (".doc", ".xls")
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_CHAPTER_TEXT = re.compile(r"^\s*(?:第\s*[0-9０-９一二三四五六七八九十]+\s*章|[0-9０-９]+\s*[.．\s　])")


def text_stem(path: Path) -> str:
    """取り出した文字のファイル名（拡張子なし）。PDF は元の名前、Word・Excel は「名前_docx」など（同じ名前の PDF と重ならないように）。"""
    path = Path(path)
    return path.stem if path.suffix.lower() == ".pdf" else f"{path.stem}_{path.suffix.lower().lstrip('.')}"


def extract(path: str | Path) -> tuple[str, list[int]]:
    """テキストと、文字が取れなかったページ番号の一覧を返す（拡張子で PDF・Word・Excel を見分ける）。"""
    suffix = Path(path).suffix.lower()
    if suffix == ".docx":
        return extract_docx(path)
    if suffix == ".xlsx":
        return extract_xlsx(path)
    reader = PdfReader(str(path))
    n = len(reader.pages)
    texts = _parallel(path, n) if n >= PARALLEL_PAGES else None
    if texts is None:
        texts = [(page.extract_text() or "").strip() for page in reader.pages]
    parts: list[str] = []
    empty: list[int] = []
    for i, text in enumerate(texts, 1):
        if not text:
            empty.append(i)
        parts.append(f"===== {Path(path).name} p.{i} =====\n{text}")
    return "\n\n".join(parts) + "\n", empty


# ---- 大きな PDF（参考報告書など数百ページ）は複数のプロセスでページを分けて読む ----
# 図面のページは描画の命令が多く、1ページ10秒ほどかかることがある（pypdf は Python だけで読むため）。
PARALLEL_PAGES = 50
_READER = None


def _init_worker(path: str) -> None:
    global _READER
    _READER = PdfReader(path)


def _page_text(i: int) -> str:
    try:
        return (_READER.pages[i].extract_text() or "").strip()
    except Exception:  # noqa: BLE001  壊れたページは文字なしとする
        return ""


def _parallel(path: str | Path, n: int) -> list[str] | None:
    """ページの文字の一覧。プロセスを使えないとき（環境の制限など）は None（1ページずつ読む）。"""
    import os
    from concurrent.futures import ProcessPoolExecutor
    workers = min(4, os.cpu_count() or 1)
    if workers < 2:
        return None
    try:
        with ProcessPoolExecutor(max_workers=workers, initializer=_init_worker, initargs=(str(path),)) as ex:
            # 重いページ（図面）は続いて並ぶことが多いので、少しずつ順に配る
            return list(ex.map(_page_text, range(n), chunksize=4))
    except Exception:  # noqa: BLE001
        return None


def _join(pages: list[list[str]], name: str) -> tuple[str, list[int]]:
    parts, empty = [], []
    for i, lines in enumerate(pages, 1):
        text = "\n".join(lines).strip()
        if not text or (len(lines) == 1 and lines[0].startswith("［") and lines[0].endswith("］")):
            empty.append(i)
        parts.append(f"===== {name} p.{i} =====\n{text}")
    return "\n\n".join(parts) + "\n", empty


def extract_docx(path: str | Path) -> tuple[str, list[int]]:
    from docx import Document
    doc = Document(str(path))
    body = doc.element.body
    rendered = any(True for _ in body.iter(f"{_W}lastRenderedPageBreak"))
    styles = {s.style_id: (s.name or "") for s in doc.styles if getattr(s, "style_id", None)}
    pages: list[list[str]] = [[]]
    chapter = 0

    def para_text(p) -> tuple[str, int]:
        """段落の文字と、その段落の中のページの区切りの数。"""
        texts, breaks = [], 0
        for el in p.iter():
            if el.tag == f"{_W}t":
                texts.append(el.text or "")
            elif el.tag == f"{_W}tab":
                texts.append("\t")
            elif rendered and el.tag == f"{_W}lastRenderedPageBreak":
                breaks += 1
            elif not rendered and el.tag == f"{_W}br" and el.get(f"{_W}type") == "page":
                breaks += 1
        return "".join(texts), breaks

    def style_of(p) -> tuple[str, bool]:
        ppr = p.find(f"{_W}pPr")
        if ppr is None:
            return "", False
        st = ppr.find(f"{_W}pStyle")
        name = styles.get(st.get(f"{_W}val"), st.get(f"{_W}val")) if st is not None else ""
        before = ppr.find(f"{_W}pageBreakBefore") is not None
        return name or "", before

    for el in body.iterchildren():
        if el.tag == f"{_W}p":
            text, breaks = para_text(el)
            name, before = style_of(el)
            if not rendered and before and pages[-1]:
                pages.append([])
            for _ in range(breaks):
                if pages[-1]:
                    pages.append([])
            if re.fullmatch(r"(?:Heading|見出し)\s*1", name.strip()) and text.strip():
                chapter += 1
                if not _CHAPTER_TEXT.match(text):
                    text = f"第{chapter}章 {text.strip()}"
            if text.strip():
                pages[-1].append(text)
            ppr = el.find(f"{_W}pPr")
            if not rendered and ppr is not None and ppr.find(f"{_W}sectPr") is not None:
                pages.append([])
        elif el.tag == f"{_W}tbl":
            for tr in el.iter(f"{_W}tr"):
                cells, breaks = [], 0
                for tc in tr.iterchildren(f"{_W}tc"):
                    t, b = para_text(tc)
                    breaks += b
                    t = t.strip()
                    if not cells or cells[-1] != t:  # 結合したセルの重なりを除く
                        cells.append(t)
                if breaks and pages[-1]:
                    pages.append([])
                if any(cells):
                    pages[-1].append("｜".join(cells))
    while len(pages) > 1 and not pages[-1]:
        pages.pop()
    return _join(pages, Path(path).name)


def extract_xlsx(path: str | Path) -> tuple[str, list[int]]:
    from openpyxl import load_workbook
    wb = load_workbook(str(path), read_only=True, data_only=True)
    pages = []
    try:
        for ws in wb.worksheets:
            lines = [f"［{ws.title}］"]
            for row in ws.iter_rows(values_only=True):
                vals = ["" if v is None else str(v).strip() for v in row]
                while vals and not vals[-1]:
                    vals.pop()
                if any(vals):
                    lines.append("\t".join(vals))
            pages.append(lines)
    finally:
        wb.close()
    return _join(pages, Path(path).name)


def sources(folder: str | Path, skip: str = "_text") -> list[Path]:
    """フォルダの中の PDF・Word・Excel（取り出した文字のフォルダと、Office の一時ファイル ~$ は除く）。"""
    folder = Path(folder)
    return sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() in SUFFIXES
                  and skip not in p.relative_to(folder).parts and PARTS_DIR not in p.relative_to(folder).parts
                  and not p.name.startswith(("~$", ".")))


def old_formats(folder: str | Path, skip: str = "_text") -> list[Path]:
    folder = Path(folder)
    return sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() in OLD_SUFFIXES
                  and skip not in p.relative_to(folder).parts and PARTS_DIR not in p.relative_to(folder).parts
                  and not p.name.startswith(("~$", ".")))


def extract_dir(input_dir: str | Path, out_dir: str | Path, only: list[Path] | None = None) -> list[tuple[Path, list[int]]]:
    """input/ 内の PDF・Word・Excel をすべて読み、.txt を out_dir に書き出す（PDF は同じ名前、Word・Excel は 名前_docx.txt など）。

    文字のないページは、前に機械で読み取った文字（ocr.py）があればそれを入れ、どのページかをファイルの先頭に書く。
    """
    from . import ocr
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    results = []
    for src in sources(input_dir) if only is None else only:
        text, empty = extract(src)
        if empty and src.suffix.lower() == ".pdf" and (got := ocr.load(Path(input_dir).parent, src)).pages:
            used = [i for i in empty if got.pages.get(i)]
            for i in used:
                text = text.replace(f"===== {src.name} p.{i} =====\n", f"===== {src.name} p.{i} =====\n{got.pages[i]}", 1)
            text, empty = ocr.head(used) + text, [i for i in empty if i not in used]
        dest = out / (text_stem(src) + ".txt")
        dest.write_text(text, encoding="utf-8")
        results.append((dest, empty))
    return results
