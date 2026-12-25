"""図・表の番号と題。

- 番号の形（図1・図3.1・図3-1・図-3.1・節ごとの図3.1.1 など）を業務ごとに1つ決める（drafts/図表番号の付け方.txt。なければ通し番号）。
- 〔表題：設計条件の一覧〕：すぐ下の表の上に「表3.1　設計条件の一覧」と出る。〔表番号：設計条件の一覧〕：文の中で「表3.1」になる。
- 番号は、Word にする文の中で出てくる順にプログラムがふる。章ごとの番号は、見出しの「第3章」「3 」から読む。
- 本文に直接書いた番号（「表2-7」「図3」「写真5」）をさがし、選んだ図・表・写真の印に直す。どの図・表のことかは技術者が選ぶ。
- 題のない表（表の差し込みの印・Markdown の表）をさがし、題の候補をつけて 〔表題：…〕 を入れる。題は技術者が確かめる。
"""

from __future__ import annotations

import bisect
import csv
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
_BY_HAND = re.compile(r"^\s*\**\s*表\s*[-－‐ーｰ]?\s*[0-9０-９]+(?:\s*[.．\-－‐ーｰ]\s*[0-9０-９]+)*[\s　:：]+(\S.*?)\**\s*$")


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
    t = re.sub(r"[‐－―]", "-", unicodedata.normalize("NFKC", t)).strip()
    return re.sub(r"(?<=[図表真\d])(\s*)ー(?=\s*\d)", r"\1-", t)      # 「表ー１」（長音でつないだ番号）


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


_NO_TABLE = {"業務フロー", "写真", "写真番号", "位置図", "図", "図番号", "表題", "表番号", "その他の事項"}


def _clean_title(t: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[〔〕|｜\r\n]", " ", t)).strip(" 　")


def _guess(token: str) -> str:
    name, _, arg = token.strip("〔〕").replace(":", "：").partition("：")
    name = {"業務内容の条": "業務内容", "使用する技術基準": "使用する主な図書及び基準", "損傷一覧": "損傷の一覧"}.get(name, name)
    return name + (f"（{arg.strip()}）" if arg.strip() else "")


def _is_table(token: str) -> bool:
    """題をつける表になる印か（〔業務概要：業務名〕 は値だけ、〔現地踏査：写真〕 は写真だけ）。"""
    from . import siteinfo
    name, _, arg = token.strip("〔〕").replace(":", "：").partition("：")
    return name not in _NO_TABLE and not (name == "業務概要" and arg and not re.search("[、,]", arg)) and not (name == "現地踏査" and arg) and (name != "現況" or siteinfo.is_table(arg))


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
        if (token and _is_table(token.group(0))) or table:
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
        # 手で書いた題を印にするとき、その番号を引いている本文も印にする（同じ番号の題が2つあれば、どちらか決められないので直さない）
        hands = Counter(_key(h) for f in b.files for h in _hand_titles(f))
        moved = {_key(x.by_hand): f"〔表番号：{title}〕" for xs in todo.values() for x, title in xs if x.by_hand and hands[_key(x.by_hand)] == 1}
        refs = [r for r in _direct(b) if not r.outside and r.key_no in moved]
        for f in b.files:
            mine = [r for r in refs if r.file == f.name]
            if f.name not in todo and not mine:
                continue
            raw = f.read_bytes()
            lines = raw.decode("utf-8-sig").splitlines()
            _swap(lines, [(r, moved[r.key_no]) for r in mine])
            done += [f"{f.name} {r.line + 1}行目の「{r.text}」→{moved[r.key_no]}" for r in mine]
            for x, title in reversed(todo.get(f.name, [])):
                if x.by_hand:
                    lines[x.line] = f"〔表題：{title}〕"
                else:
                    lines[x.line:x.line] = [f"〔表題：{title}〕", ""]
                done.append(f"{f.name}「{title}」")
            _write(f, raw, lines)
    return done


def _write(f: Path, raw: bytes, lines: list[str]) -> None:
    tmp = f.with_name(f".{f.name}.tmp")
    tmp.write_bytes((b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b"") + ("\n".join(lines) + "\n").encode("utf-8"))
    tmp.replace(f)


# ---- 本文に直接書いた番号 ----

_REFNO = re.compile(r"(?<![一-龥々〔])(図|表|写真)\s*[-－‐ーｰ]?\s*[0-9０-９]+(?:\s*[.．\-－‐ーｰ]\s*[0-9０-９]+)*"
                    r"(?!\s*[.．\-－‐ーｰ]?\s*[0-9０-９]|\s*[/／]\s*[0-9０-９]|\s*(?:枚|つ|面|点|箇所|か所|カ所|件|種|葉|部|案|回|倍|%|％|[a-zA-Z]))")
# 「写真7,8」「図1〜3」の2つ目から
_MORE = re.compile(r"\s*(?:[、,，〜～~・]|及び|と)\s*([0-9０-９]+(?:[.．\-－‐][0-9０-９]+)*)"
                   r"(?!\s*[.．\-－‐/／]?\s*[0-9０-９]|\s*(?:枚|つ|面|点|箇所|か所|カ所|件|種|葉|部|案|回|倍|次|年|月|日|章|節|号|段|人|橋|径間|%|％|[a-zA-Zａ-ｚ]))")
_SKIP = re.compile(r"〔[^〔〕\n]*〕|\[要確認[^\]]*\]|<!--.*?-->|`[^`]*`|!?\[[^\]]*\]\([^)]*\)")
# 「道路構造令の表3」のような、基準・資料の図表らしい言葉（すぐ前の30文字）
_OUTSIDE = re.compile(r"(?:仕様書|要領|基準|指針|示方書|便覧|マニュアル|ﾏﾆｭｱﾙ|公式集|出典|引用|ガイドライン|手引き?|構造令|文献|解説|告示|省令|通達|カタログ|計算書|貸与資料)[^。]{0,30}$")


@dataclass
class Direct:
    file: str
    line: int
    start: int
    end: int
    text: str            # 「表2-7」（「写真7,8」の8は「写真8」）
    shown: str           # 下書きの文字のまま（「8」）
    before: str
    after: str
    outside: bool        # 基準・資料の図表らしい
    guess: str = ""      # いまの番号が同じ図・表の印

    @property
    def key(self) -> str:
        return f"{self.file}|{self.line}|{self.start}"

    @property
    def key_no(self) -> str:
        return _key(self.text)


def _key(text: str) -> str:
    """「表－２．７　題」「表 2-7」→「表2.7」（書き方の違いをそろえて比べる）。"""
    m = re.match(r"(図|表|写真)-?(\d+(?:[.\-]\d+)*)", re.sub(r"[\s*]", "", _norm(re.sub(r"(?<=[0-9０-９])[\s　:：]+(?=[^\s.．\-－‐ーｰ])", "|", text, count=1))))
    return m.group(1) + m.group(2).replace("-", ".") if m else ""


def _hand_titles(f: Path) -> list[str]:
    """下書きに手で書いた図・表・写真の題の行（番号だけで始まる短い行）。"""
    return [ln.strip() for ln in _read(f).splitlines() if len(ln.strip()) <= 60 and _HAND_LINE.match(ln)]


_HAND_LINE = re.compile(r"^\s*\**\s*(?:図|表|写真)\s*[-－‐ーｰ]?\s*[0-9０-９]+(?:\s*[.．\-－‐ーｰ]\s*[0-9０-９]+)*[\s　:：]+[^\s。]+[^。]*$")


def _direct(b: Book) -> list[Direct]:
    out = []
    for f in b.files:
        for i, ln in enumerate(_read(f).splitlines()):
            if _HEAD.match(ln) or (_HAND_LINE.match(ln) and len(ln.strip()) <= 60):
                continue
            shown = _SKIP.sub(lambda m: "〓" * len(m.group(0)), ln)
            for m in _REFNO.finditer(shown):
                outside = bool(_OUTSIDE.search(shown[max(0, m.start() - 45):m.start()]))
                a, z, text = m.start(), m.end(), m.group(0)
                while True:
                    out.append(Direct(f.name, i, a, z, text, shown[a:z], ln[max(0, a - 24):a], ln[z:z + 24], outside))
                    if not (more := _MORE.match(shown, z)):
                        break
                    a, z = more.span(1)
                    text = m.group(1) + more.group(1)
    return out


def _swap(lines: list[str], refs: list[tuple[Direct, str]]) -> None:
    for r, token in sorted(refs, key=lambda x: (x[0].line, x[0].start), reverse=True):
        ln = lines[r.line]
        lines[r.line] = ln[:r.start] + token + ln[r.end:]


def _photos(project: Path) -> list[tuple[str, str, str]]:
    from . import photobook
    f = Path(project) / "photos" / photobook.LIST_NAME
    try:
        photos = photobook.read_list(f) if f.is_file() else []
    except (UnicodeDecodeError, ValueError, csv.Error):
        photos = []
    return [(f"写真{p.number}", p.text or p.file, f"〔写真番号：{p.file}〕") for p in photos if p.number and not p.skip]


@dataclass
class Mentions:
    name: str
    refs: list[Direct]
    choices: list[tuple[str, str, str]]      # 選べる図・表・写真（番号, 題, 印）


def mentions(project: Path, found: list[Book] | None = None) -> list[Mentions]:
    """書類ごとの、本文に直接書いた番号と、選べる図・表・写真。"""
    out, photos = [], _photos(project)
    for b in found if found is not None else books(project):
        refs = _direct(b)
        if not refs:
            continue
        twice = Counter(t for *_, t in b.numbers)
        choices = [x for x in b.numbers if twice[x[2]] == 1] + photos
        now: dict[str, list[str]] = {}
        for no, _, token in choices:
            now.setdefault(_key(no), []).append(token)
        hand = {_key(h) for f in b.files for h in _hand_titles(f)}
        for r in refs:
            hit = now.get(r.key_no, [])
            r.guess = hit[0] if len(hit) == 1 and not r.outside and r.key_no not in hand else ""
        out.append(Mentions(b.name, refs, choices))
    return out


def fix(project: Path, picks: dict[str, str], seen: str = "") -> list[str]:
    """本文に直接書いた番号を、選んだ図・表・写真の印に直す。picks：Direct.key → 印（空なら直さない）。"""
    if seen and seen != digest(project):
        raise CaptionError("ほかの人が下書きを書き換えています。画面を開き直してください（保存していません）")
    todo: dict[str, list[tuple[Direct, str]]] = {}
    files = {}
    found = books(project)
    for b, ms in ((b, m) for b in found for m in mentions(project, [b])):
        files |= {f.name: f for f in b.files}
        tokens = {t for *_, t in ms.choices}
        for r in ms.refs:
            token = picks.get(r.key, "")
            if not token:
                continue
            if token not in tokens:
                raise CaptionError(f"「{r.text}」に選んだ図・表がありません。画面を開き直してください（保存していません）")
            todo.setdefault(r.file, []).append((r, token))
    for name, refs in todo.items():
        raw = files[name].read_bytes()
        lines = raw.decode("utf-8-sig").splitlines()
        _swap(lines, refs)
        _write(files[name], raw, lines)
    return [f"{name} {r.line + 1}行目の「{r.text}」→{token}" for name, refs in todo.items() for r, token in refs]


def problems(project: Path) -> list[tuple[str, int, str]]:
    """整合チェック用（drafts/ からのファイル名, 行, 知らせること）。基準・資料の図表らしいものは除く。"""
    out = []
    found = books(project)
    photos = {_key(n) for n, *_ in _photos(project)}
    for b in found:
        auto = {_key(n) for n, *_ in b.numbers}
        hand = {_key(h) for f in b.files for h in _hand_titles(f)}
        for r in _direct(b):
            word = r.text[:2] if r.text.startswith("写真") else r.text[:1]
            if r.outside or r.key_no in hand or (word == "写真" and (not photos or r.key_no in photos)):
                continue
            if r.key_no in auto:
                out.append((r.file, r.line + 1, f"「{r.text}」の番号が直接書かれています。図・表を足すとずれるので、印（{word}番号）に直してください（画面の「図・表の番号と題」で選べる）"))
            else:
                out.append((r.file, r.line + 1, f"「{r.text}」に当たる{word}が{b.name}にありません。番号の書き間違いか、題のない{word}か、ほかの資料の{word}かを確かめてください（画面の「図・表の番号と題」）"))
    return out


# ---- 参考報告書の番号の付け方 ----

_REF = re.compile(r"^\s*[図表]\s*(-?)\s*(\d+(?:\s*[.\-]\s*\d+){0,2})[\s:]+\S")


def ref_styles(projects: Path, kind: str) -> list[tuple[str, list[str]]]:
    """同じ業務区分の参考報告書で、いちばん多く使っている番号の形ごとに（形, 参考業務の名前）。多い形から並べる。文字だけの目安。"""
    from . import references
    out: dict[str, list[str]] = {}
    for k, d in references.ref_dirs(projects):
        if k != kind:
            continue
        name, _, _ = ref_style(d)
        if name:
            out.setdefault(name, []).append(d.name)
    return sorted(out.items(), key=lambda x: -len(x[1]))


def ref_style(d: Path) -> tuple[str, int, int]:
    """1つの参考報告書の（いちばん多い番号の形, その箇所の数, 表の題の数）。"""
    from . import references
    c: Counter = Counter()
    tables = 0
    for f in sorted((d / references.TEXT_DIR).glob("*.txt")):
        for ln in _read(f).splitlines():
            if ln.lstrip()[:1] in ("図", "表") and (m := _REF.match(_norm(ln))):
                parts = re.sub(r"\s", "", m.group(2))
                sep = "-" if "-" in parts else "."
                n = len(re.split(r"[.\-]", parts))
                name = "図" + m.group(1) + sep.join(("1",) if n == 1 else ("3", "1") if n == 2 else ("3", "2", "1"))
                if name in STYLES:
                    c[name] += 1
                    tables += ln.lstrip()[0] == "表"
    return (*c.most_common(1)[0], tables) if c else ("", 0, 0)


REF_MIN = 4      # 参考報告書にこの数以上あれば、番号の形・表の題を引き継ぐ


def follow_ref(project: Path, d: Path, written: list[Path]) -> list[str]:
    """参考報告書から作ったひな形に、番号の形と表の題を引き継ぐ。形をもう選んでいれば変えない。いま作った下書きだけに題を入れる。"""
    name, n, tables = ref_style(d)
    notes = []
    if n >= REF_MIN and not (Path(project) / STYLE_FILE).exists():
        set_style(project, name)
        notes.append(f"図・表の番号の形を、参考報告書と同じ「{name}」にしました（画面の「図・表の番号と題」で変えられる）")
    if tables >= REF_MIN:
        picks = {t.key: t.title for b in books(project, numbers=False) for t in b.tables if t.file in {f.name for f in written}}
        if picks and (done := apply(project, picks)):
            notes.append(f"参考報告書の表に題があるので、ひな形の表 {len(done)}件に題の候補を入れました（題は技術者が確かめる）")
    return notes
