"""成果品の構成（delivery/成果品.yaml）を、画面の表で書くための読み書き。

- 1行に1ファイル。名称が空欄の行は、すぐ上の成果品のファイルになる。
- まだなければ、業務台帳の成果品から作ったひな形を出し、保存したときに作る。
- 表で扱えない項目があれば、黙って落とさないよう「文字のまま編集」に案内する（NeedText）。
"""

from __future__ import annotations

from pathlib import Path

import yaml

from .. import delivery
from .bridgeedit import NeedText, _text
from .tableedit import _one_line, digest

COLUMNS = ("名称", "部数", "ファイル", "備考")
MAX_ROWS = 1000


def read(project: Path, led: dict) -> list[list[str]]:
    path = project / delivery.FILE
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8-sig") if path.is_file() else delivery.template(project, led)) or {}
    except (UnicodeDecodeError, yaml.YAMLError):
        raise NeedText("成果品の構成の書き方に誤りがあり、表で開けません。文字のまま直すか、ファイルを消して作り直してください") from None
    items = raw.get("成果品") if isinstance(raw, dict) else None
    if not isinstance(items, list) or set(raw) != {"成果品"} or not all(isinstance(r, dict) and not set(r) - set(COLUMNS) for r in items):
        raise NeedText("成果品の構成に、画面の表にない項目があります。文字のまま直してください")
    rows = []
    for r in items:
        files = r.get("ファイル") or [""]
        files = files if isinstance(files, list) else [files]
        rows.append([_one_line(r.get("名称")), _one_line(r.get("部数")), _one_line(files[0]), _one_line(r.get("備考"))])
        rows += [["", "", _one_line(f), ""] for f in files[1:]]
    return rows


def clean(rows) -> list[list[str]]:
    """画面から受け取った表。形が違えば ValueError。"""
    if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
            isinstance(r, list) and len(r) == len(COLUMNS) and all(isinstance(c, str) for c in r) for r in rows):
        raise ValueError("表の形が正しくありません")
    return [r for r in ([_one_line(c) for c in r] for r in rows) if any(r)]


def save(project: Path, rows: list[list[str]], seen: str) -> int:
    """成果品の構成を書き、成果品の数を返す。誤りがあれば書かずに DeliveryError。"""
    path = project / delivery.FILE
    if digest(path) != seen:
        raise delivery.DeliveryError("成果品の構成は、画面を開いたあとに書き換えられています（保存していません）。"
                                     "書いた内容を控えてから、画面を開き直してください")
    items: list[dict] = []
    for n, (name, copies, file, note) in enumerate(rows, 1):
        if name:
            items.append({"名称": name, "部数": int(copies) if copies.isascii() and copies.isdigit() else copies or None, "ファイル": []}
                         | ({"備考": note} if note else {}))
        elif not items:
            raise delivery.DeliveryError(f"{n}行目：成果品の名称を書いてください（保存していません）")
        elif copies or note:
            raise delivery.DeliveryError(f"{n}行目：部数・備考は、名称を書いた行に書いてください（名称が空欄の行は、上の成果品のファイル。保存していません）")
        if file and file not in items[-1]["ファイル"]:
            items[-1]["ファイル"].append(file.replace("\\", "/"))
    old = path.read_text(encoding="utf-8-sig") if path.is_file() else delivery.template(project, {})
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(_text({"成果品": items}, old), encoding="utf-8")
    tmp.replace(path)
    return len(items)


def files(project: Path) -> list[str]:
    """成果品に入れられるファイル（output/ のうち作業用を除いたものと、delivery/ のもの）。photos/ の写真は数が多いので並べない（書けば使える）。"""
    d = project / "delivery"
    own = sorted(f.relative_to(project).as_posix() for f in d.rglob("*") if f.is_file() and not f.name.startswith((".", "~$"))
                 and f.suffix.lower() != ".yaml") if d.is_dir() else []
    return delivery._candidates(project) + own


def checks(project: Path) -> tuple[list[tuple[str, str, list[str]]], list[str]]:
    """保存してある構成の確認（成果品・ファイル・指摘）と、どの成果品にも入っていないファイル。"""
    if not (project / delivery.FILE).is_file():
        return [], []
    try:
        items = delivery.load(project)
    except (OSError, UnicodeDecodeError, delivery.DeliveryError):
        return [], []
    out = []
    for it in items:
        out += [(it.name, f, delivery.check_file(project, f)) for f in it.files] or [(it.name, "（なし）", ["ファイルが指定されていません"])]
    used = {f for it in items for f in it.files}
    return out, [f for f in files(project) if f not in used]
