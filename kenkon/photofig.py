"""報告書などに写真・図を入れる印（〔写真：P001.jpg〕〔写真番号：P001.jpg〕〔図：位置図.png｜業務位置図〕〔図番号：位置図.png〕）。

- 〔写真：ファイル名〕：Word にするとき、photos/ の写真と「写真3　説明」の題になる。「、」で区切ると2枚ずつ横に並べる。
- 〔写真番号：ファイル名〕：文の中で「写真3」になる（番号を振り直しても本文とずれない）。
- 番号・説明は写真一覧（photos/写真台帳.csv）から写す。一覧にない・番号や説明が空のものは [要確認] にする。
- 〔図：ファイル名｜題〕：figures/ の画像と「図1　題」。題を省くとファイル名になる。番号は、Word にする文の中で出てくる順にふる（形は captions.py：図1・図3.1 など）。
- 〔図番号：ファイル名〕：文の中で「図1」になる（図を足したり並べ替えたりしても本文とずれない）。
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
IMAGE = re.compile(r"!\[(.*)\]\(((?:photos|figures)/.+)\)")
FIG_DIR = "figures"
FIG_TOKEN, FIG_NUMBER = "〔図〕", "〔図番号〕"
_DRAW = re.compile(r"[ \t　]*〔図(?:[：:]([^〔〕\n]*))?〕[ \t　]*")
_DRAWNUM = re.compile(r"〔図番号(?:[：:]([^〔〕\n]*))?〕")
FIG_HOW = "印に図のファイル名と題をつける（例：図：位置図.png｜業務位置図）"
ELSEWHERE = "図（ほかの下書きにある図。まとめて Word にすると番号が入る）"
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


def _name(text: str) -> tuple[str, str]:
    """「位置図.png｜業務位置図」→ (figures/ からのパス, 題)。"""
    name, _, title = text.replace("|", "｜").partition("｜")
    return name.strip().replace("\\", "/").removeprefix(f"{FIG_DIR}/"), title.strip()


def _names(text: str) -> list[tuple[str, str]]:
    return [_name(x) for x in re.split(r"[、,，]", text or "") if _name(x)[0]]


def figures(project: Path) -> list[str]:
    """figures/ にある、報告書に入れられる画像。"""
    from .photobook import image_files
    d = Path(project) / FIG_DIR
    return image_files(d) if d.is_dir() else []


def _expand_figures(text: str, project: Path) -> str:
    from . import captions, locmap, photobook
    root = Path(project) / FIG_DIR
    if locmap.TOKEN in text:      # 位置図（1つの図をどの書類にも入れる）
        now = locmap.current(project)
        text = re.sub(rf"[ \t　]*{locmap.TOKEN}[ \t　]*", f"\n\n〔図：{now}｜{locmap.TITLE}〕\n\n" if now else
                      "\n\n[要確認：位置図（画面の「位置図」で、設計書の PDF から切り出すか画像を入れる）]\n\n", text)
    have = [n for n in figures(project) if "/" not in n]

    def full(name: str) -> str:       # 拡張子を省いた名前（〔図番号：位置図〕）
        if "/" not in name and Path(name).stem == locmap.NAME:       # 位置図は、差し替えて形式（.png・.jpg）が変わっても同じ図
            return locmap.current(project) or name
        hit = [n for n in have if Path(n).stem == name]
        return hit[0] if len(hit) == 1 else name

    order: dict[str, str] = {}
    num = captions.Numberer(text, captions.style(project))
    for m in _DRAW.finditer(text):       # 番号は出てくる順。同じ図を2回入れたら同じ番号
        for name, _ in _names(m.group(1)):
            if full(name) not in order:
                order[full(name)] = num.next("図", m.start())

    def number(m: re.Match) -> str:
        name = full(_name(m.group(1) or "")[0])
        if not name:
            return f"[要確認：{FIG_HOW}]"
        if name in order:
            return order[name]
        return ELSEWHERE if name in _placed(project) else f"[要確認：図「{name}」が下書きに入っていない（図の印で入れる）]"

    def figure(m: re.Match) -> str:
        out = []
        for name, title in _names(m.group(1)):
            name = full(name)
            head = f"{order[name]}　{title or Path(name).stem}"
            src = photobook._resolve(root, name)
            if src is None or src.suffix.lower() not in photobook.IMAGE_SUFFIX or not src.is_file() or not _readable(src):
                out.append(f"{head}　[要確認：{FIG_DIR}/{name} が見つからないか読めない（PNG・JPEG の画像にする）]")
            else:
                out.append(f"![{head}]({FIG_DIR}/{name})")
        return "\n\n" + ("\n".join(out) or f"[要確認：{FIG_HOW}]") + "\n\n"

    return _DRAW.sub(figure, _DRAWNUM.sub(number, text))


def _placed(project: Path) -> set[str]:
    """どれかの下書きに 〔図：…〕 で入れてある図。"""
    d, out = Path(project) / "drafts", set()
    for f in sorted(d.glob("*.md")) if d.is_dir() else []:
        try:
            text = f.read_text(encoding="utf-8-sig")
        except (OSError, UnicodeDecodeError):
            continue
        if "〔位置図〕" in text:
            from .locmap import current
            out.add(current(project))
        out |= {name for m in _DRAW.finditer(text) for name, _ in _names(m.group(1))}
    return out


def expand(text: str, project: Path) -> str:
    if "〔図" in text or "〔位置図〕" in text:
        text = _expand_figures(text, project)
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
