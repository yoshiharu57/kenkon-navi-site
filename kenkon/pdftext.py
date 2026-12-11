"""設計書・特記仕様書などのPDFからテキストを取り出す。

AIが読み取り元のページを台帳の「出典」に書けるよう、ページ番号の区切りを入れて出力する。
スキャンPDF（画像のみ）の場合は文字が取れないため、その旨を表示する。
"""

from __future__ import annotations

from pathlib import Path

from pypdf import PdfReader


def extract(pdf_path: str | Path) -> tuple[str, list[int]]:
    """テキストと、文字が取れなかったページ番号の一覧を返す。"""
    reader = PdfReader(str(pdf_path))
    parts: list[str] = []
    empty: list[int] = []
    for i, page in enumerate(reader.pages, 1):
        text = (page.extract_text() or "").strip()
        if not text:
            empty.append(i)
        parts.append(f"===== {Path(pdf_path).name} p.{i} =====\n{text}")
    return "\n\n".join(parts) + "\n", empty


def extract_dir(input_dir: str | Path, out_dir: str | Path) -> list[tuple[Path, list[int]]]:
    """input/ 内のPDFをすべて読み、同名の .txt を out_dir に書き出す。"""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    results = []
    for pdf in sorted(Path(input_dir).rglob("*.pdf")):
        text, empty = extract(pdf)
        dest = out / (pdf.stem + ".txt")
        dest.write_text(text, encoding="utf-8")
        results.append((dest, empty))
    return results
