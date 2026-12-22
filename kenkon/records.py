"""drafts/ の記録の表（CSV）に中身が書いてあるか。

記録の表はコマンド・画面のボタンで見出しだけのひな形ができる。ひな形だけの表を「記録の抜けなし」「済」と数えないために、
進み具合（progress）と完了検査準備表（completion）で使う。
"""

from __future__ import annotations

import csv
from pathlib import Path


def rows(path: str | Path) -> list[dict[str, str]]:
    """何か書いてある行（すべて空欄の行は除く）。Excel で「CSV」保存したもの（Shift_JIS）も読む。"""
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k and not isinstance(v, list)}
        if any(r.values()):
            out.append(r)
    return out


def is_blank(path: str | Path, *columns: str) -> bool:
    """表がひな形のままか。columns を渡すと、その列がどの行も空欄なら（業務台帳から写した行だけでも）ひな形とみなす。
    ファイルがない・読めないときは False（別のところで知らせる）。"""
    try:
        got = rows(path)
    except (OSError, UnicodeDecodeError, csv.Error):
        return False
    return not any(any(r.get(c) for c in columns) if columns else True for r in got)
