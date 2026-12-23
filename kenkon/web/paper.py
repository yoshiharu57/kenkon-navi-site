"""発注者資料（input/ の設計書・特記仕様書など）を1ページずつ見せる。業務台帳を、資料を横に見ながら書くため。

PDF はページの絵（スキャンでも読める）と、取り出してある文字（写すため）。Word・Excel は取り出してある文字だけ。
文字は「発注者資料から文字を取り出す」で作った input/_text/ のもの（資料のほうが新しければ、古いと知らせる）。
"""

from __future__ import annotations

import re
from pathlib import Path

from .. import locmap, ocr, pdftext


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


MADE = ("drafts", "output", "delivery", "review", "forms", "quantities", "bridge", "env", "photos", "schedule", "figures")


def made(rel: str) -> bool:
    """作った書類（発注者資料でない Word・Excel・PDF）か。"""
    parts = Path(rel).parts
    return len(parts) > 1 and parts[0] in MADE and not any(x.startswith((".", "~$")) for x in parts) and rel.lower().endswith(pdftext.SUFFIXES)


def _made_page(project: Path, path: Path, no: int) -> dict:
    """作った書類の1ページ（Word は目安のページ、Excel はシート）。いまのファイルから読む。"""
    pdf, note = path.suffix.lower() == ".pdf", ""
    try:
        if pdf:
            from .. import calcread
            texts, scans = calcread.read(project, path)
            note = ocr.NOTE if no in scans else ""
        else:
            texts = tuple(x.strip() for x in re.split(r"^===== .+ p\.\d+ =====\n", pdftext.extract(path)[0], flags=re.M)[1:])
            note = "Word のページは目安。体裁は、もとのファイルを開いて確かめる" if path.suffix.lower() == ".docx" else "シートごとの値。体裁は、もとのファイルを開いて確かめる"
    except locmap.LocmapError:
        raise
    except Exception as e:  # noqa: BLE001 - 壊れたファイル・パスワードのついたファイル
        raise locmap.LocmapError(f"{path.name} を読めません（{type(e).__name__}）") from None
    no = min(max(no, 1), max(len(texts), 1))
    area = path.relative_to(Path(project).resolve()).parts[0] if path.is_absolute() else ""
    return {"no": no, "total": max(len(texts), 1), "text": texts[no - 1] if texts else "", "note": note, "image": pdf and area in locmap.PDF_AREAS}


def page(project: Path, path: Path, no: int) -> dict:
    """1ページの文字と全ページ数。"""
    if (Path(project) / "input").resolve() not in Path(path).resolve().parents:
        return _made_page(project, Path(path).resolve(), no)
    texts, note = _texts(project, path)
    pdf = path.suffix.lower() == ".pdf"
    total = locmap.count(path) if pdf else len(texts)
    no = min(max(no, 1), max(total, 1))
    text = texts[no - 1] if no <= len(texts) else ""
    if text and pdf and no in ocr.load(project, path).pages:
        note = ocr.NOTE + (f"。{note}" if note else "")
    if not text and not note:
        note = ("このページは文字が取れません（スキャンした画像）。絵を見て書くか、業務の画面の「スキャンのページの文字を読み取る」を使ってください" if pdf
                else "このページに文字はありません")
    return {"no": no, "total": total, "text": text, "note": note, "image": pdf}
