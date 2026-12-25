"""写真一覧（photos/写真台帳.csv）を、写真を見ながら書くための読み書き。

- まだ一覧にない写真は、撮影情報の日付と点検データの記録（橋梁点検）を初めの値にして末尾に並べる（保存するまで一覧に入れない）。
- 並べた順が写真台帳の順になる。「台帳に入れない」写真は一覧に残し、写真台帳だけから外す。
"""

from __future__ import annotations

import csv
from datetime import date
from pathlib import Path

from .. import photobook, photofig
from .bridgeedit import NeedText
from .tableedit import TableError, _one_line, digest, read as read_table, to_day

# 画面の表の列（送る順）。ファイルは書き換えない
COLUMNS = ("ファイル", "写真番号", "撮影日", "撮影場所", "説明", "備考", "台帳")
MAX_ROWS = 3000


class PhotoError(ValueError):
    pass


def read(project: Path) -> list[list[str]]:
    path = project / "photos" / photobook.LIST_NAME
    if path.is_file():
        try:
            head, _ = read_table(path)
        except TableError as e:
            raise NeedText(str(e)) from None
        if "ファイル" not in head or set(head) - set(photobook.COLUMNS):
            raise NeedText("写真一覧に、写真の画面にない列があります。表で直してください")
    try:
        photos, _ = photobook.merged_list(project)
    except (UnicodeDecodeError, csv.Error):
        raise NeedText("写真一覧を読めません。Excel で「CSV UTF-8」で保存し直してください") from None
    return [[_one_line(v) for v in (p.file, p.number, p.date, p.place, p.text, p.note, p.book)] for p in photos]


def unlisted(project: Path) -> set[str]:
    """photos/ にあって、まだ一覧にない写真。"""
    path = project / "photos" / photobook.LIST_NAME
    try:
        listed = {p.file for p in photobook.read_list(path)} if path.is_file() else set()
    except (UnicodeDecodeError, csv.Error):
        listed = set()
    return set(photobook.image_files(project / "photos")) - listed


def clean(rows) -> list[list[str]]:
    """画面から受け取った行。形が違えば ValueError。"""
    if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
            isinstance(r, list) and len(r) == len(COLUMNS) and all(isinstance(c, str) for c in r) and r[0].strip() for r in rows):
        raise ValueError("画面の内容を受け取れませんでした")
    rows = [[to_day(_one_line(v)) if c == "撮影日" else _one_line(v) for c, v in zip(COLUMNS, r)] for r in rows]
    if len({r[0] for r in rows}) != len(rows):
        raise ValueError("同じ写真が2回あります")
    return rows


def save(project: Path, rows: list[list[str]], seen: str, renumber: bool = False) -> list[str]:
    """写真一覧を書き、知らせることを返す。誤りがあれば書かずに PhotoError。"""
    path = project / "photos" / photobook.LIST_NAME
    if digest(path) != seen:
        raise PhotoError("写真一覧は、画面を開いたあとに書き換えられています（保存していません）。書いた内容を控えてから、画面を開き直してください")
    for r in rows:
        if r[2] and not r[2].startswith("[要確認"):
            try:
                date.fromisoformat(r[2])
            except ValueError:
                raise PhotoError(f"{r[0]}：撮影日「{r[2]}」は日付として読めません。2026-10-05 のように書いてください（保存していません）") from None
    photos = [photobook.Photo(number, file, day, place, text, note, photobook.SKIP if book else "") for file, number, day, place, text, note, book in rows]
    used = [p for p in photos if not p.skip]
    if renumber:
        for n, p in enumerate(used, 1):
            p.number = str(n)
        for p in photos:
            if p.skip:
                p.number = ""
    try:
        before = {p.file: p.number for p in photobook.read_list(path) if p.number} if path.is_file() else {}
    except (UnicodeDecodeError, csv.Error):
        before = {}
    moved = any(p.file in before and before[p.file] != p.number for p in photos)
    tmp = path.with_name(f".{path.name}.tmp")
    photobook.write_list(tmp, photos)
    tmp.replace(path)
    notes = []
    if len(used) < len(photos):
        notes.append(f"台帳に入れない {len(photos) - len(used)}枚")
    if blank := sum(1 for p in used if not p.text):
        notes.append(f"説明が空 {blank}枚")
    numbers = [p.number for p in used if p.number]
    if len(set(numbers)) != len(numbers):
        notes.append("同じ写真番号が2つ以上ある")
    if moved and (names := photofig.direct_numbers(project)):
        notes.append(f"写真番号が変わった。下書きに番号を直接書いたところがあるので、合っているか確かめる：{'、'.join(names[:3])}{' ほか' if len(names) > 3 else ''}")
    return notes
