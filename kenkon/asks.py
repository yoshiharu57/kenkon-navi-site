"""確認の依頼と返事：「この章を見てください」「ここを直してください」と、その返事を業務ごとに残す。

- 1つの依頼に、頼んだ人・頼む相手・ファイルと場所・内容・いつまで、と、やりとり（返事）が並ぶ。
- 返事を待っている人は、最後に書いた人で決まる。頼まれた人が返事をすれば、頼んだ人が見て「終わり」にするか、もう一度頼む。
- 終わりにできるのは頼んだ人（いなくなったときのために管理者も）。書いたものは消さずに残す。
社内のやりとりの記録で、照査の合否・監督職員の承諾・打合せ記録簿の代わりにはならない。書くのは人で、AI は依頼も返事も書かない。
"""

from __future__ import annotations

import json
import secrets
import threading
from collections import defaultdict
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from pathlib import Path

NAME = ".asks.json"
OPEN, DONE = "続いている", "終わり"
ASK, REPLY, AGAIN, CLOSE, REOPEN = "依頼", "返事", "もう一度頼む", "終わり", "もう一度始める"
MAX_TEXT = 2000
_locks: dict[str, threading.Lock] = defaultdict(threading.Lock)


class AskError(ValueError):
    pass


@dataclass
class Note:
    by: str
    at: str                       # 2026-12-23 10:30
    kind: str
    text: str = ""


@dataclass
class Ask:
    id: str
    by: str
    to: list[str]
    text: str
    path: str = ""                # 業務フォルダからの場所（なければ業務全体のこと）
    place: str = ""               # 章・節・ページなど
    due: str = ""                 # いつまで（YYYY-MM-DD）
    state: str = OPEN
    notes: list[Note] = field(default_factory=list)

    @property
    def at(self) -> str:
        return self.notes[0].at if self.notes else ""

    @property
    def waiting(self) -> list[str]:
        """いま返事・確かめを待たれている人。"""
        if self.state == DONE:
            return []
        last = next((n for n in reversed(self.notes) if n.kind in (ASK, REPLY, AGAIN, REOPEN)), None)
        return [self.by] if last and last.kind == REPLY else list(self.to)

    @property
    def replied(self) -> bool:
        return self.state == OPEN and self.waiting == [self.by]

    def late(self, today: date | None = None) -> bool:
        return bool(self.due) and self.state == OPEN and not self.replied and self.due < (today or date.today()).isoformat()


def load(project: Path) -> list[Ask]:
    """続いているものを先に、新しい順。"""
    f = Path(project) / NAME
    if not f.is_file():
        return []
    try:
        out = [Ask(**{**d, "notes": [Note(**n) for n in d.get("notes", [])]}) for d in json.loads(f.read_text(encoding="utf-8"))]
    except (ValueError, TypeError, AttributeError) as e:
        raise AskError(f"確認の依頼の記録が読めません（{type(e).__name__}）。管理者に知らせてください") from None
    return sorted(sorted(out, key=lambda a: a.at, reverse=True), key=lambda a: a.state == DONE)


def _save(project: Path, asks: list[Ask]) -> None:
    f = Path(project) / NAME
    tmp = f.with_name(f"{NAME}.tmp")
    tmp.write_text(json.dumps([asdict(a) for a in sorted(asks, key=lambda a: a.at)], ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(f)


def _now() -> str:
    return datetime.now().isoformat(sep=" ", timespec="seconds")


def _text(t: str, need: str) -> str:
    t = str(t or "").replace("\r\n", "\n").strip()
    if need and not t:
        raise AskError(need)
    if len(t) > MAX_TEXT:
        raise AskError(f"{MAX_TEXT}文字までにしてください")
    return t


def add(project: Path, by: str, to: list[str], text: str, path: str = "", place: str = "", due: str = "") -> Ask:
    text = _text(text, "見てほしいこと・直してほしいことを書いてください")
    to = [u for u in dict.fromkeys(to) if u and u != by]
    if not to:
        raise AskError("頼む相手を選んでください")
    if due:
        try:
            due = date.fromisoformat(due.strip()).isoformat()
        except ValueError:
            raise AskError("「いつまで」の日付が読めません") from None
    with _locks[str(project)]:
        asks = load(project)
        a = Ask(secrets.token_hex(6), by, to, text, path, _text(place, "")[:100], due, OPEN, [Note(by, _now(), ASK)])
        _save(project, [*asks, a])
    return a


def answer(project: Path, id: str, by: str, kind: str, text: str = "", admin: bool = False) -> Ask:
    """返事・もう一度頼む・終わりにする・もう一度始める。"""
    with _locks[str(project)]:
        asks = load(project)
        a = next((x for x in asks if x.id == id), None)
        if a is None:
            raise AskError("この依頼は見つかりません")
        if kind not in (REPLY, AGAIN, CLOSE, REOPEN):
            raise AskError("することを選んでください")
        if kind in (AGAIN, CLOSE, REOPEN) and by != a.by and not admin:
            raise AskError(f"「{kind}」は頼んだ人だけができます")
        if kind == REOPEN and a.state != DONE or kind != REOPEN and a.state == DONE:
            raise AskError("この依頼の状態が変わっています。画面を開き直してください")
        text = _text(text, "" if kind in (CLOSE, REOPEN) else "返事の内容を書いてください" if kind == REPLY else "もう一度頼むことを書いてください")
        a.notes.append(Note(by, _now(), kind, text))
        a.state = DONE if kind == CLOSE else OPEN
        _save(project, asks)
    return a


def waiting(project: Path, user: str) -> list[Ask]:
    """この人が返事・確かめを待たれている依頼。"""
    try:
        return [a for a in load(project) if user in a.waiting]
    except AskError:
        return []
