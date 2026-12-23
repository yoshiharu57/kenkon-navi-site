"""発注者資料（input/ の設計書・特記仕様書など）を1ページずつ見せる。業務台帳を、資料を横に見ながら書くため。

PDF はページの絵（スキャンでも読める）と、取り出してある文字（写すため）。Word・Excel は取り出してある文字だけ。
文字は「発注者資料から文字を取り出す」で作った input/_text/ のもの（資料のほうが新しければ、古いと知らせる）。
"""

from __future__ import annotations

import re
from pathlib import Path

from .. import locmap, pdftext


def files(project: Path) -> list[str]:
    """見られる資料。設計書・特記仕様書を先に。"""
    d = Path(project) / "input"
    out = [f.relative_to(project).as_posix() for f in sorted(d.rglob("*")) if f.is_file() and f.suffix.lower() in pdftext.SUFFIXES
           and not any(x.startswith((".", "~$", "_")) for x in f.relative_to(d).parts)] if d.is_dir() else []
    return sorted(out, key=lambda x: (0 if "設計書" in x else 1 if "特記" in x or "仕様書" in x else 2, x))


def _texts(project: Path, path: Path) -> tuple[list[str], str]:
    f = Path(project) / "input" / "_text" / f"{pdftext.text_stem(path)}.txt"
    if not f.is_file():
        return [], "文字はまだ取り出していません（業務の画面の「発注者資料から文字を取り出す」で、写せる文字が出ます）"
    parts = re.split(rf"^===== {re.escape(path.name)} p\.\d+ =====\n", f.read_text(encoding="utf-8"), flags=re.M)[1:]
    old = f.stat().st_mtime + 1 < path.stat().st_mtime
    return [x.strip() for x in parts], "文字を取り出した後に資料が変わっています（取り出し直してください）" if old else ""


def page(project: Path, path: Path, no: int) -> dict:
    """1ページの文字と全ページ数。"""
    texts, note = _texts(project, path)
    pdf = path.suffix.lower() == ".pdf"
    total = locmap.count(path) if pdf else len(texts)
    no = min(max(no, 1), max(total, 1))
    text = texts[no - 1] if no <= len(texts) else ""
    if not text and not note:
        note = "このページは文字が取れません（スキャンした画像）。絵を見て書いてください" if pdf else "このページに文字はありません"
    return {"no": no, "total": total, "text": text, "note": note, "image": pdf}
