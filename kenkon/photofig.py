"""報告書などに写真を入れる印（〔写真：P001.jpg〕 と 〔写真番号：P001.jpg〕）。

- 〔写真：ファイル名〕：Word にするとき、photos/ の写真と「写真3　説明」の題になる。「、」で区切ると2枚ずつ横に並べる。
- 〔写真番号：ファイル名〕：文の中で「写真3」になる（番号を振り直しても本文とずれない）。
- 番号・説明は写真一覧（photos/写真台帳.csv）から写す。一覧にない・番号や説明が空のものは [要確認] にする。
"""

from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:       # docx_writer と写真台帳の読み込みが輪にならないように、使うときに読み込む
    from . import photobook

TOKEN, NUMBER = "〔写真〕", "〔写真番号〕"
_FIG = re.compile(r"[ \t　]*〔写真(?:[：:]([^〔〕\n]*))?〕[ \t　]*")
_NUM = re.compile(r"〔写真番号(?:[：:]([^〔〕\n]*))?〕")
# Word にする本文の中の写真の行：![写真3　説明](photos/P001.jpg)
IMAGE = re.compile(r"!\[(.*)\]\((photos/.+)\)")
# 下書きに番号を直接書いたところ（「写真3」「写真-3」）
DIRECT = re.compile(r"写真\s*[-－‐・.．]?\s*[0-9０-９]+")
HOW = "印に写真のファイル名をつける（例：写真：P001.jpg）"


def _find(photos: list[photobook.Photo], name: str) -> photobook.Photo | None:
    """photos/ からのパス、または（1つに決まるとき）ファイル名だけでさがす。"""
    name = name.strip().replace("\\", "/").removeprefix("photos/")
    hit = [p for p in photos if p.file == name] or [p for p in photos if p.file.rsplit("/", 1)[-1] == name]
    return hit[0] if len(hit) == 1 else None


def _label(p: photobook.Photo) -> str:
    if p.skip:
        return f"[要確認：{p.file} は「台帳に入れない」写真。使うなら「写真の説明」で台帳に入れる]"
    return f"写真{p.number}" if p.number else f"[要確認：{p.file} の写真番号]"


def _readable(path: Path) -> bool:
    try:
        from PIL import Image
        with Image.open(path) as im:
            im.verify()
        return True
    except Exception:  # noqa: BLE001 - 壊れた写真など
        return False


def expand(text: str, project: Path) -> str:
    if "〔写真" not in text:
        return text
    from . import photobook
    root = Path(project) / "photos"
    path = root / photobook.LIST_NAME
    try:
        photos = photobook.read_list(path) if path.is_file() else []
    except (UnicodeDecodeError, csv.Error):
        photos = []

    def missing(name: str) -> str:
        return f"[要確認：写真「{name.strip()}」が写真一覧にない（ファイル名を確かめ、「写真の説明」の画面で保存する）]"

    def number(m: re.Match) -> str:
        name = (m.group(1) or "").strip()
        p = _find(photos, name) if name else None
        return _label(p) if p else missing(name) if name else f"[要確認：{HOW}]"

    def figure(m: re.Match) -> str:
        names = [x for x in re.split(r"[、,，]", m.group(1) or "") if x.strip()]
        out = []
        for name in names:
            p = _find(photos, name)
            if p is None:
                out.append(missing(name))
                continue
            title = f"{_label(p)}　{p.text or '[要確認：写真の説明]'}"
            src = photobook._resolve(root, p.file)
            if src is None or not src.is_file() or not _readable(src):
                out.append(f"{title}　[要確認：photos/{p.file} が見つからないか読めない]")
            else:
                out.append(f"![{title}](photos/{p.file})")
        return "\n\n" + ("\n".join(out) or f"[要確認：{HOW}]") + "\n\n"

    return _FIG.sub(figure, _NUM.sub(number, text))


def direct_numbers(project: Path) -> list[str]:
    """下書きのうち、写真番号を直接書いたもの（番号を変えたときに本文とずれる）。"""
    d, out = Path(project) / "drafts", []
    for f in sorted(d.glob("*.md")) if d.is_dir() else []:
        try:
            if DIRECT.search(f.read_text(encoding="utf-8-sig")):
                out.append(f.name)
        except (OSError, UnicodeDecodeError):
            continue
    return out
