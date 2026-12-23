"""一度読み取った・計算した結果を、もとのファイルが変わるまで覚えておく（サーバーのメモリの中だけ。止めると消える）。

業務が増えても、業務一覧・期限の一覧・言葉でさがすが遅くならないようにするため。
もとのファイルの更新日時・大きさが変われば計算し直すので、古い内容は出ない。
"""

from __future__ import annotations

import os
import pickle
import threading
import zlib
from collections import OrderedDict
from pathlib import Path

SKIP = {".history", "__pycache__"}


class Keep:
    """名前 → （もとの状態の印, 結果）。まとめて max_bytes まで、古くに使ったものから捨てる。"""

    def __init__(self, max_bytes: int):
        self.max_bytes, self._size, self._lock = max_bytes, 0, threading.Lock()
        self._items: OrderedDict[str, tuple[object, bytes]] = OrderedDict()

    def get(self, name: str, mark: object, make):
        with self._lock:
            had = self._items.get(name)
            if had and had[0] == mark:
                self._items.move_to_end(name)
            else:
                had = None
        if had:
            return pickle.loads(zlib.decompress(had[1]))       # 自分がメモリに入れたものだけを戻す（ファイルからは読まない）
        got = make()
        raw = zlib.compress(pickle.dumps(got), 1)
        with self._lock:
            old = self._items.pop(name, None)
            self._size += len(raw) - (len(old[1]) if old else 0)
            self._items[name] = (mark, raw)
            while self._size > self.max_bytes and self._items:
                self._size -= len(self._items.popitem(last=False)[1][1])
        return got


def state(folder: Path) -> tuple:
    """フォルダの中のすべてのファイルの（場所, 更新日時, 大きさ）。変更の履歴は除く。"""
    out, todo = [], [str(folder)]
    while todo:
        try:
            with os.scandir(todo.pop()) as it:
                for e in it:
                    if e.is_dir(follow_symlinks=False):
                        if e.name not in SKIP:
                            todo.append(e.path)
                    else:
                        st = e.stat()
                        out.append((e.path, st.st_mtime_ns, st.st_size))
        except OSError:                 # 見ている間に消えたファイル・フォルダ
            out.append((str(folder), 0, len(out)))
    return tuple(sorted(out))
