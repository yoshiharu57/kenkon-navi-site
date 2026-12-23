"""図・表の番号と題。

- 番号の形（図1・図3.1・図3-1・図-3.1・節ごとの図3.1.1 など）を業務ごとに1つ決める（drafts/図表番号の付け方.txt。なければ通し番号）。
- 〔表題：設計条件の一覧〕：すぐ下の表の上に「表3.1　設計条件の一覧」と出る。〔表番号：設計条件の一覧〕：文の中で「表3.1」になる。
- 番号は、Word にする文の中で出てくる順にプログラムがふる。章ごとの番号は、見出しの「第3章」「3 」から読む。
- 題のない表（表の差し込みの印・Markdown の表）をさがし、題の候補をつけて 〔表題：…〕 を入れる。題は技術者が確かめる。
"""

from __future__ import annotations

import bisect
import hashlib
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

STYLE_FILE = "drafts/図表番号の付け方.txt"
# 番号の形 → (「図」の後のハイフン, 区切り, 見出しの深さ 0：通し 1：章ごと 2：節ごと), 説明
STYLES = {
    "図1": ("", "", 0, "通し番号"),
    "図-1": ("-", "", 0, "通し番号"),
    "図3.1": ("", ".", 1, "章ごと（第3章の1つ目）"),
    "図3-1": ("", "-", 1, "章ごと"),
    "図-3.1": ("-", ".", 1, "章ごと"),
    "図3.2.1": ("", ".", 2, "節ごと（3.2 節の1つ目）"),
    "図3-2-1": ("", "-", 2, "節ごと"),
    "図-3.2.1": ("-", ".", 2, "節ごと"),
}
DEFAULT = "図1"
TITLE_TOKEN, NUMBER_TOKEN = "〔表題〕", "〔表番号〕"
_TITLE = re.compile(r"^[ \t　]*〔表題(?:[：:]([^〔〕\n]*))?〕[ \t　]*$", re.M)
_NUMBER = re.compile(r"〔表番号(?:[：:]([^〔〕\n]*))?〕")
HOW = "印に表の題をつける（例：表題：設計条件の一覧）"
ELSEWHERE = "表（ほかの下書きにある表。まとめて Word にすると番号が入る）"
LINE = re.compile(r"表-?\d+(?:[.\-]\d+)*　\S.*")          # Word にする本文の中の表の題
_HEAD = re.compile(r"^(#{1,6})[ \t]+(.+?)[ \t]*$", re.M)
_CHAPTER = re.compile(r"第\s*(\d+(?:-\d+)?)\s*[章編]|§\s*(\d+)|(\d+)\s*[.)、]?\s+(?=\S)|(\d+)[.、](?=\D)")
_SECTION = re.compile(r"(\d+(?:-\d+)?)\s*[.\-]\s*(\d+)(?![\d]|\s*[.\-]\s*\d)")
# 手で書いた表の題（「表3.1 設計条件」）
_BY_HAND = re.compile(r"^\s*\**\s*表\s*[-－‐]?\s*[0-9０-９]+(?:\s*[.．\-－‐]\s*[0-9０-９]+)*[\s　:：]+(\S.*?)\**\s*$")


class CaptionError(ValueError):
    pass


def style(project: Path) -> str:
    try:
        s = (Path(project) / STYLE_FILE).read_text(encoding="utf-8-sig").strip()
    except (OSError, UnicodeDecodeError):
        return DEFAULT
    return s if s in STYLES else DEFAULT


def set_style(project: Path, name: str) -> None:
    if name not in STYLES:
        raise CaptionError("番号の形は次から選んでください：" + "、".join(STYLES))
    f = Path(project) / STYLE_FILE
    f.parent.mkdir(parents=True, exist_ok=True)
    tmp = f.with_name(f".{f.name}.tmp")
    tmp.write_text(name + "\n", encoding="utf-8")
    tmp.replace(f)


def _norm(t: str) -> str:
    return re.sub(r"[‐－―]", "-", unicodedata.normalize("NFKC", t)).strip()


class Numberer:
    """文の中の位置（文字の番目）から「3.1」などの頭の番号を決め、出てくる順に番号をふる。"""

    def __init__(self, text: str, style_name: str):
        self.hyphen, self.sep, depth, _ = STYLES[style_name]
        self.at, self.prefix = [0], [""]
        self.count: Counter = Counter()
        heads = [(m.start(), len(m.group(1)), _norm(m.group(2))) for m in _HEAD.finditer(text)] if depth else []
        level = min((lv for _, lv, t in heads if _CHAPTER.match(t)), default=0)
        chapter = ""
        for pos, lv, t in heads:
            if lv <= level:
                m = _CHAPTER.match(t) if lv == level else None
                chapter = next((g for g in m.groups() if g), "") if m else ""
                now = chapter
            elif depth == 2 and chapter and (m := _SECTION.match(t)) and m.group(1) == chapter:
                now = f"{chapter}{self.sep}{m.group(2)}"
            else:
                continue
            self.at.append(pos)
            self.prefix.append(now)

    def next(self, word: str, pos: int) -> str:
        head = self.prefix[bisect.bisect_right(self.at, pos) - 1]
        self.count[head] += 1
        return f"{word}{self.hyphen}{head + self.sep if head else ''}{self.count[head]}"


def _block(text: str, start: int) -> str:
    """題の下から、次の見出し・次の題まで。"""
    ends = [m.start() for p in (_HEAD, _TITLE) if (m := p.search(text, start))]
    return text[start:min(ends, default=len(text))]


def expand(text: str, project: Path) -> str:
    """〔表題：…〕〔表番号：…〕を番号にする。表の印を表にしたあとに使う。"""
    if "〔表題" not in text and "〔表番号" not in text:
        return text
    num = Numberer(text, style(project))
    alone = not _TITLE.sub("", text).strip()
    order: dict[str, list[str]] = {}
    out, done = [], 0
    for m in _TITLE.finditer(text):
        title = (m.group(1) or "").strip()
        out.append(text[done:m.start()])
        done = m.end()
        if not title:
            out.append(f"[要確認：{HOW}]")
            continue
        block = _block(text, m.end())
        table = re.search(r"^[ \t]*\|", block, re.M)
        if not table and "[要確認" not in block and not alone:      # 表のない題は印のまま残す（「置き換わらない印」で知らせる）
            out.append(m.group(0))
            continue
        label = num.next("表", m.start())
        order.setdefault(title, []).append(label)
        between = block[:table.start()] if table else ""      # 「履行期間：…」のような表の前書きは題の上に出し、題を表のすぐ上に置く
        if between.strip():
            out.append(between.strip("\n") + "\n\n")
            done += len(between)
            out.append(f"{label}　{title}\n\n")
        else:
            out.append(f"{label}　{title}")
    text = "".join(out) + text[done:]

    def number(m: re.Match) -> str:
        title = (m.group(1) or "").strip()
        if not title:
            return f"[要確認：{HOW}]"
        hit = order.get(title, [])
        if len(hit) == 1:
            return hit[0]
        if hit:      # 同じ題の表が2つ以上。どちらか決められないので印のまま残す
            return m.group(0)
        return ELSEWHERE if title in _placed(project) else f"[要確認：表「{title}」が下書きにない（表題の印の題と同じに書く）]"

    return _NUMBER.sub(number, text)


def _read(f: Path) -> str:
    try:
        return f.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return ""


def _placed(project: Path) -> set[str]:
    d = Path(project) / "drafts"
    return {(m.group(1) or "").strip() for f in sorted(d.glob("*.md")) for m in _TITLE.finditer(_read(f))} if d.is_dir() else set()


# ---- 題のない表をさがして、題をつける ----

@dataclass
class Table:
    file: str            # drafts/ のファイル名
    line: int            # 〔表題〕を入れる行（手で書いた題があれば、その行）
    what: str            # 印、または表の見出しの行
    section: str
    title: str           # 題の候補
    by_hand: str = ""    # 手で書いた題の行（置き換える）

    @property
    def key(self) -> str:
        return f"{self.file}|{self.line}"


@dataclass
class Book:
    name: str
    files: list[Path]
    tables: list[Table] = field(default_factory=list)              # 題のない表
    numbers: list[tuple[str, str, str]] = field(default_factory=list)    # (番号, 題, 文の中で引くときの印)


_NO_TABLE = {"写真", "写真番号", "位置図", "図", "図番号", "表題", "表番号", "その他の事項"}


def _clean_title(t: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[〔〕|｜\r\n]", " ", t)).strip(" 　")


def _guess(token: str) -> str:
    name, _, arg = token.strip("〔〕").replace(":", "：").partition("：")
    name = {"業務内容の条": "業務内容", "使用する技術基準": "使用する主な図書及び基準", "損傷一覧": "損傷の一覧"}.get(name, name)
    return name + (f"（{arg.strip()}）" if arg.strip() else "")


def _untitled(f: Path) -> list[Table]:
    from .locmap import _plain
    from .tables import _FOUND
    out, section, titled, hand = [], "", False, None
    lines = _read(f).splitlines()
    for i, ln in enumerate(lines):
        st = ln.strip()
        if h := _HEAD.match(ln):
            section, titled, hand = h.group(2), False, None
            continue
        if not st:
            continue
        if _TITLE.match(ln):
            titled, hand = True, None
            continue
        token = _FOUND.fullmatch(st)
        table = st.startswith("|") and not (i and lines[i - 1].strip().startswith("|"))
        if (token and token.group(0).strip("〔〕").replace(":", "：").partition("：")[0] not in _NO_TABLE) or table:
            if not titled:
                what = st if token else "表（" + "・".join(c.strip() for c in st.strip("|").split("|"))[:40] + "）"
                title = _BY_HAND.match(hand[1]).group(1) if hand else _guess(st) if token else _plain(section)
                out.append(Table(f.name, hand[0] if hand else i, what, section, _clean_title(title), hand[1].strip() if hand else ""))
            titled, hand = False, None
        elif not st.startswith("|"):
            hand = (i, ln) if _BY_HAND.match(ln) and len(st) <= 60 else None      # 表のすぐ上の行だけを題とみる
    return out


def books(project: Path, numbers: bool = True) -> list[Book]:
    """図・表のある書類：業務計画書などの計画書と、報告書（章ごとの下書きはまとめて1つ）。"""
    from . import locmap, review_plan
    out = []
    for t in locmap.targets(project):
        b = Book(t.name, t.files)
        used = Counter((m.group(1) or "").strip() for f in t.files for m in _TITLE.finditer(_read(f)))
        for f in t.files:
            for x in _untitled(f):
                used[x.title] += 1
                if used[x.title] > 1:        # 同じ題は 〔表番号〕 で引けないので分ける
                    x.title = f"{x.title}（{used[x.title]}）"
                b.tables.append(x)
        if numbers:
            try:
                text = review_plan.render("\n\n".join(_read(f) for f in t.files), project)
            except Exception:  # noqa: BLE001 - 記録の誤りは各コマンドで知らせる
                text = ""
            titles = {(m.group(1) or "").strip() for f in t.files for m in _TITLE.finditer(_read(f))}
            b.numbers = [x for x in _numbers(text) if x[0].startswith("図") or x[1] in titles]      # 手で書いた番号は印で引けないので出さない
        out.append(b)
    return out


def _numbers(text: str) -> list[tuple[str, str, str]]:
    from .photofig import IMAGE
    out = []
    for ln in text.splitlines():
        st = ln.strip()
        if (m := IMAGE.fullmatch(st)) and m.group(1).startswith("図"):
            no, _, title = m.group(1).partition("　")
            out.append((no, title, f"〔図番号：{m.group(2).removeprefix('figures/')}〕"))
        elif LINE.fullmatch(st):
            no, _, title = st.partition("　")
            out.append((no, title, f"〔表番号：{title}〕"))
    return list(dict.fromkeys(out))


def digest(project: Path) -> str:
    """画面を開いてから保存するまでに、下書きが書き換えられていないかを確かめる印。"""
    from . import locmap
    h = hashlib.sha256()
    for t in locmap.targets(project):
        for f in t.files:
            h.update(f.name.encode() + b"\0" + f.read_bytes() + b"\0")
    return h.hexdigest()


def apply(project: Path, picks: dict[str, str] | None = None, seen: str = "") -> list[str]:
    """題のない表に 〔表題：…〕 を入れる。picks：Table.key → 題（ないもの・空は入れない）。省くと候補のまますべて。"""
    if seen and seen != digest(project):
        raise CaptionError("ほかの人が下書きを書き換えています。画面を開き直してください（保存していません）")
    done = []
    for b in books(project, numbers=False):
        now = Counter((m.group(1) or "").strip() for f in b.files for m in _TITLE.finditer(_read(f)))
        todo: dict[str, list[tuple[Table, str]]] = {}
        for x in b.tables:
            title = _clean_title(x.title if picks is None else picks.get(x.key, ""))
            if title:
                now[title] += 1
                todo.setdefault(x.file, []).append((x, title))
        if twice := [t for t, n in now.items() if n > 1 and any(t == y for xs in todo.values() for _, y in xs)]:
            raise CaptionError(f"{b.name}に同じ題の表があります：{'、'.join(twice)}。題を変えてください（保存していません）")
        for f in b.files:
            if f.name not in todo:
                continue
            raw = f.read_bytes()
            lines = raw.decode("utf-8-sig").splitlines()
            for x, title in reversed(todo[f.name]):
                if x.by_hand:
                    lines[x.line] = f"〔表題：{title}〕"
                else:
                    lines[x.line:x.line] = [f"〔表題：{title}〕", ""]
                done.append(f"{f.name}「{title}」")
            tmp = f.with_name(f".{f.name}.tmp")
            tmp.write_bytes((b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b"") + ("\n".join(lines) + "\n").encode("utf-8"))
            tmp.replace(f)
    return done


# ---- 参考報告書の番号の付け方 ----

_REF = re.compile(r"^\s*[図表]\s*(-?)\s*(\d+(?:\s*[.\-]\s*\d+){0,2})[\s:]+\S")


def ref_styles(projects: Path, kind: str) -> list[tuple[str, list[str]]]:
    """同じ業務区分の参考報告書で、いちばん多く使っている番号の形ごとに（形, 参考業務の名前）。多い形から並べる。文字だけの目安。"""
    from . import references
    out: dict[str, list[str]] = {}
    for k, d in references.ref_dirs(projects):
        if k != kind:
            continue
        c: Counter = Counter()
        for f in sorted((d / references.TEXT_DIR).glob("*.txt")):
            for ln in _read(f).splitlines():
                if ln.lstrip()[:1] in ("図", "表") and (m := _REF.match(_norm(ln))):
                    parts = re.sub(r"\s", "", m.group(2))
                    sep = "-" if "-" in parts else "."
                    n = len(re.split(r"[.\-]", parts))
                    name = "図" + m.group(1) + sep.join(("1",) if n == 1 else ("3", "1") if n == 2 else ("3", "2", "1"))
                    if name in STYLES:
                        c[name] += 1
        if c:
            out.setdefault(c.most_common(1)[0][0], []).append(d.name)
    return sorted(out.items(), key=lambda x: -len(x[1]))
