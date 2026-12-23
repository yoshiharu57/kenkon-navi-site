"""基準の写し（standards/ の YAML）を読む。大きく、めったに変わらないので、一度読んだら覚えておく（中身が変われば読み直す。
更新日時は、Windows で刻みが粗く書き換えを見落とすことがあるので使わない）。

返す値は覚えているものそのものなので、書き換えないこと。業務フォルダの YAML（技術者が書くもの）には使わない。
"""

from __future__ import annotations

from pathlib import Path

import yaml

_cache: dict[str, tuple[bytes, dict]] = {}


def read(path: str | Path) -> dict:
    """読めないとき・書式の誤りは、覚えずに OSError・yaml.YAMLError を出す。"""
    f = Path(path)
    data = f.read_bytes()
    hit = _cache.get(str(f))
    if hit and hit[0] == data:
        return hit[1]
    raw = yaml.safe_load(data.decode("utf-8")) or {}
    _cache[str(f)] = (data, raw)
    return raw
