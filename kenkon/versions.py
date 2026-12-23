"""変更の履歴：下書き・記録・業務台帳の前の内容を残し、見比べて戻せるようにする。

業務フォルダの .history/ に、内容（objects/）と変更の記録（log.jsonl）を置く。
- 残すのは、画面で書く文字のファイルだけ（下書き・記録の表・工程・数量・点検・調査のデータ・業務台帳）。
  発注者資料（input/）・写真・図・Word・Excel は残さない（返却・消去した資料の写しを残さないため。第1130条）。
- 個人情報などを消したいときは、履歴ごと消せる（clear）。
"""

from __future__ import annotations

import difflib
import hashlib
import json
import os
import secrets
import shutil
import threading
from collections import defaultdict
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path

DIR = ".history"
AREAS = ("drafts", "schedule", "quantities", "bridge", "env", "forms", "delivery", "photos", "figures")
SUFFIX = (".md", ".txt", ".csv", ".yaml", ".yml", ".json")
MAX_SIZE = 5 * 1024 * 1024
KEEP = 50                 # 1つのファイルに残す数
FIRST = "はじめに残した内容"
OUTSIDE = "画面の外での変更"
_locks: dict[str, threading.Lock] = defaultdict(threading.Lock)


class VersionError(ValueError):
    pass


@dataclass
class Version:
    id: str
    time: str
    user: str
    action: str
    path: str             # 業務フォルダからのパス
    sha: str              # 内容（"" は削除）
    size: int = 0


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def kept(rel: str) -> bool:
    """履歴を残すファイルか。"""
    parts = rel.split("/")
    if rel == "ledger.json":
        return True
    return len(parts) > 1 and parts[0] in AREAS and Path(rel).suffix.lower() in SUFFIX and not any(p.startswith((".", "~$")) for p in parts)


def _targets(project: Path) -> dict[str, Path]:
    found = {"ledger.json": project / "ledger.json"} if (project / "ledger.json").is_file() else {}
    for a in AREAS:
        if (project / a).is_dir():
            for f in (project / a).rglob("*"):
                rel = f.relative_to(project).as_posix()
                if kept(rel) and f.is_file() and not f.is_symlink() and f.stat().st_size <= MAX_SIZE:
                    found[rel] = f
    return found


def log(project: Path) -> list[Version]:
    """変更の記録（古い順）。書きかけで壊れた行は読み飛ばす。"""
    f = Path(project) / DIR / "log.jsonl"
    out = []
    for line in f.read_text(encoding="utf-8").splitlines() if f.is_file() else []:
        try:
            out.append(Version(**json.loads(line)))
        except (ValueError, TypeError):
            continue
    return out


def _object(project: Path, sha: str) -> Path:
    return project / DIR / "objects" / sha[:2] / sha


def _write(path: Path, data: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.{secrets.token_hex(4)}.tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def capture(project: str | Path, user: str = "", action: str = OUTSIDE) -> list[Version]:
    """いまの内容を、前に残したものと比べ、変わったファイルだけ残す。"""
    project = Path(project)
    if not (project / "ledger.json").is_file():
        return []
    with _locks[str(project)]:
        old = log(project)
        last = {v.path: v for v in old}
        now, new = datetime.now().isoformat(timespec="seconds"), []
        found = _targets(project)
        for rel, f in found.items():
            try:
                data = f.read_bytes()
            except OSError:
                continue
            sha, before = digest(data), last.get(rel)
            if before and before.sha == sha:
                continue
            if not _object(project, sha).is_file():
                _write(_object(project, sha), data)
            first = before is None and action == OUTSIDE
            new.append(Version(secrets.token_hex(6), now, user, FIRST if first else action, rel, sha, len(data)))
        for rel, v in last.items():
            if v.sha and rel not in found and not (project / rel).exists():
                new.append(Version(secrets.token_hex(6), now, user, action, rel, ""))
        if new:
            _save(project, old + new)
        return new


def _save(project: Path, versions: list[Version]) -> None:
    """1つのファイルに KEEP 件まで残し、使わなくなった内容を消す。"""
    count: dict[str, int] = defaultdict(int)
    keep = []
    for v in reversed(versions):
        count[v.path] += 1
        if count[v.path] <= KEEP:
            keep.append(v)
    keep.reverse()
    _write(project / DIR / "log.jsonl", "".join(json.dumps(asdict(v), ensure_ascii=False) + "\n" for v in keep).encode("utf-8"))
    for sha in {v.sha for v in versions} - {v.sha for v in keep} - {""}:
        _object(project, sha).unlink(missing_ok=True)


def find(project: str | Path, version_id: str) -> Version:
    v = next((x for x in log(Path(project)) if x.id == version_id), None)
    if not v:
        raise VersionError("この履歴は見つかりません（古い履歴は消えます）")
    return v


def content(project: str | Path, v: Version) -> bytes:
    f = _object(Path(project), v.sha)
    if not v.sha or not f.is_file():
        raise VersionError("この履歴には内容がありません（削除の記録など）")
    return f.read_bytes()


def current(project: str | Path, rel: str) -> bytes | None:
    f = Path(project) / rel
    return f.read_bytes() if kept(rel) and f.is_file() else None


def previous(project: str | Path, v: Version) -> Version | None:
    """同じファイルの、1つ前の履歴。"""
    same = [x for x in log(Path(project)) if x.path == v.path]
    i = next((n for n, x in enumerate(same) if x.id == v.id), 0)
    return same[i - 1] if i else None


def restore(project: str | Path, version_id: str, base: str) -> Version:
    """前の内容に戻す。base は見比べたときの、いまの内容の印（ほかの人が書き換えていれば戻さない）。"""
    project = Path(project)
    v = find(project, version_id)
    data = content(project, v)
    now = current(project, v.path)
    if (digest(now) if now is not None else "") != base:
        raise VersionError(f"{v.path} は、画面を開いたあとに書き換えられています（戻していません）。もう一度見比べてください")
    _write(project / v.path, data)
    return v


def clear(project: str | Path, rel: str = "") -> int:
    """履歴を消す（rel があればそのファイルだけ）。いまのファイルは消さない。"""
    project = Path(project)
    with _locks[str(project)]:
        old = log(project)
        if not rel:
            shutil.rmtree(project / DIR, ignore_errors=True)
            return len(old)
        left = [v for v in old if v.path != rel]
        _save(project, left)
        for sha in {v.sha for v in old} - {v.sha for v in left} - {""}:
            _object(project, sha).unlink(missing_ok=True)
        return len(old) - len(left)


def lines(before: bytes, after: bytes, around: int = 2) -> list[tuple[str, str, str]]:
    """見比べる行（種類, 前, 後）。種類は 同じ／変更／削除／追加／省略。"""
    a, b = (x.decode("utf-8-sig", errors="replace").splitlines() for x in (before, after))
    out: list[tuple[str, str, str]] = []
    ops = difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    for n, (tag, i1, i2, j1, j2) in enumerate(ops):
        if tag == "equal":
            rows = [("同じ", x, x) for x in a[i1:i2]]
            head, tail = around if n else 0, around if n < len(ops) - 1 else 0
            if len(rows) > head + tail + 1:
                rows = rows[:head] + [("省略", f"（同じ {len(rows) - head - tail}行）", "")] + (rows[-tail:] if tail else [])
            out += rows
            continue
        for k in range(max(i2 - i1, j2 - j1)):
            x, y = (a[i1 + k] if i1 + k < i2 else None), (b[j1 + k] if j1 + k < j2 else None)
            out.append(("追加" if x is None else "削除" if y is None else "変更", x or "", y or ""))
    return out
