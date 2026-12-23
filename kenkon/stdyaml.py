"""基準の写し（standards/ の YAML）を読む。大きく、めったに変わらないので、一度読んだら覚えておく（ファイルが変われば読み直す）。

返す値は覚えているものそのものなので、書き換えないこと。業務フォルダの YAML（技術者が書くもの）には使わない。
"""

from __future__ import annotations

from pathlib import Path

import yaml

_cache: dict[str, tuple[tuple[int, int], dict]] = {}


def read(path: str | Path) -> dict:
    """読めないとき・書式の誤りは、覚えずに OSError・yaml.YAMLError を出す。"""
    f = Path(path)
    st = f.stat()
    stamp = (st.st_mtime_ns, st.st_size)
    hit = _cache.get(str(f))
    if hit and hit[0] == stamp:
        return hit[1]
    raw = yaml.safe_load(f.read_text(encoding="utf-8")) or {}
    _cache[str(f)] = (stamp, raw)
    return raw
