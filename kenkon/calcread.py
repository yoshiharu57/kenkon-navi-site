"""計算書（PDF）から、計算結果の一覧に写す照査の候補を読み取り、写した値を確かめる。

- candidates：ページの文字から「計算値 ≦ 許容値」の形を拾う。構造物・部位・項目の名前は、計算書の表の組み方しだいで決められないので、
  技術者がページを見て書く（同じ行の記号・すぐ上の見出しを手がかりに出す）。
- verify：一覧の「計算書のページ」に「安定計算書.pdf p.12」と書いてある行の計算値・許容値が、そのページの文字にあるかを確かめる。
ページは PDF の先頭から数えた番号。文字のないスキャンのページは、ocr.py で読み取ってあればその文字を使う（読み違いがある）。大小の比較・照査の合否は決めない。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from . import calcs, locmap, ocr
from .calcs import GE, GT, LE, LT, _number

_NUM = r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|[+-]?\.\d+"
_UNIT = r"N/mm2|kN/m2|kN/m3|kN[・･.]?m(?:/m)?|kN/m|kN|m3/s|m/s|mm|cm|rad|%|m(?![a-zA-Z0-9])"
_PAIR = re.compile(rf"(?<![\w./,*^])(?P<v>{_NUM})\s*\(?\s*(?P<u>{_UNIT})?\s*\)?\s*(?P<s>[≦≧<>])\s*"
                   rf"(?:[^\d\s=≦≧<>][^=≦≧<>]{{0,24}}?\s*=\s*)?(?P<l>{_NUM})(?![\d.,]*\d)\s*\(?\s*(?P<u2>{_UNIT})?\)?(?!\s*(?!O\.?K|N\.?G|o\.?k|n\.?g)[≦≧<>/×A-Za-zΑ-ω])")
_NAME = r"([^\W\d_][^\s=≦≧<>()/×─]{0,14})\s*="
_SIGN = {"≦": LE, "≧": GE, "<": LT, ">": GT}
_HEAD = re.compile(r"照査|検討|安定|応力度|滑動|転倒|支持|せん断|曲げ")
_REF = re.compile(r"p\.?\s*(\d+)", re.I)


@dataclass
class Candidate:
    value: str
    sign: str
    limit: str
    unit: str
    name: str = ""       # 値のすぐ前の記号（e・Fs など）
    line: str = ""       # もとの行
    head: str = ""       # すぐ上の見出しらしい行

    def key(self) -> tuple:
        return _number(self.value), self.sign, _number(self.limit)


def _norm(text: str) -> str:
    t = unicodedata.normalize("NFKC", text).replace("−", "-").replace("㎡", "m2")
    return re.sub(r"<=|=<|≤|⩽", "≦", re.sub(r">=|=>|≥|⩾", "≧", t))


def candidates(text: str) -> list[Candidate]:
    """ページの文字 → 照査の候補（同じ値の組は1つ）。"""
    out: list[Candidate] = []
    seen: set[tuple] = set()
    head = ""
    for raw in text.splitlines():
        line = re.sub(r"\s+", " ", _norm(raw)).strip()
        got = list(_PAIR.finditer(line))
        for m in got:
            before = line[:m.start()]
            if re.search(r"[≦≧<>]\s*$", before):          # 「10 < 280 < 150」のような表の並び・範囲
                continue
            name = re.search(rf"(?<![\w.]){_NAME}\s*$", before) or re.match(_NAME, before)
            c = Candidate(m["v"].replace(",", ""), _SIGN[m["s"]], m["l"].replace(",", ""), (m["u2"] or m["u"] or "").replace("･", "・"),
                          name.group(1) if name else "", line[:120], head)
            if c.key() not in seen:
                seen.add(c.key())
                out.append(c)
        if not got and len(line) <= 40 and _HEAD.search(line) and not re.search(r"[=。]", line):
            head = line
    return out


def pdfs(project: Path) -> list[str]:
    """計算書をさがせる PDF（発注者資料と成果品）。名前に「計算」のあるものを先に。"""
    return sorted(locmap.pdfs(project), key=lambda f: ("計算" not in Path(f).name, f))


def texts(path: Path) -> tuple[str, ...]:
    """ページごとの文字（読めないページは空）。"""
    st = path.stat()
    return _texts(str(path), st.st_mtime_ns, st.st_size)


@lru_cache(maxsize=8)
def _texts(path: str, _mtime: int, _size: int) -> tuple[str, ...]:
    out = []
    with locmap._lock:
        doc = locmap._open(Path(path))
        try:
            for i in range(len(doc)):
                try:
                    page = doc[i]
                    text = page.get_textpage()
                    out.append(text.get_text_bounded())
                    text.close()
                    page.close()
                except Exception:  # noqa: BLE001 - 壊れたページは飛ばす
                    out.append("")
        finally:
            doc.close()
    return tuple(out)


def read(project: Path, path: Path) -> tuple[tuple[str, ...], set[int]]:
    """（ページごとの文字, スキャンの絵から機械で読み取ったページ）。読み取り（ocr.py）をしていないページは空のまま。"""
    out = list(texts(path))
    if all(t.strip() for t in out):
        return tuple(out), set()
    got, used = ocr.load(project, path), set()
    for no, t in enumerate(out, 1):
        if not t.strip() and got.pages.get(no):
            out[no - 1] = got.pages[no]
            used.add(no)
    return tuple(out), used


def pages(path: Path, got_texts: tuple[str, ...] | None = None) -> list[tuple[int, int]]:
    """照査の候補があるページ（ページ, 候補の数）。"""
    return [(no, len(got)) for no, t in enumerate(texts(path) if got_texts is None else got_texts, 1) if (got := candidates(t))]


def ref(path: str | Path, no: int) -> str:
    """「計算書のページ」に書く形。"""
    return f"{Path(path).name} p.{no}"


def source(text: str, files: list[str]) -> tuple[str, int] | None:
    """「安定計算書.pdf p.12」→ (業務フォルダからのパス, 12)。どの PDF か決められなければ None。"""
    t = unicodedata.normalize("NFKC", text)
    m = _REF.search(t)
    if not m:
        return None
    hit = [f for f in files if unicodedata.normalize("NFKC", Path(f).name) in t] or \
          [f for f in files if re.search(re.escape(unicodedata.normalize("NFKC", Path(f).stem)) + r"\s*(?:の|[、,(])?\s*p", t, re.I)]
    return (hit[0], int(m.group(1))) if len(hit) == 1 else None


def verify(project: Path, items: list[calcs.Item]) -> list[str]:
    """一覧の計算値・許容値が、書いてあるページの文字にあるか。PDF とページが決められる行だけを見る。"""
    project = Path(project)
    files = pdfs(project)
    lost: list[str] = []
    beyond: list[str] = []
    blank: list[str] = []
    for n, x in enumerate(items, 1):
        at = source(x.page, files) if files else None
        if at is None:
            continue
        try:
            pages_, scans = read(project, project / at[0])
        except (locmap.LocmapError, OSError):
            continue
        if not 1 <= at[1] <= len(pages_):
            beyond.append(f"No.{n}（{x.page}。全{len(pages_)}ページ）")
            continue
        t = _norm(pages_[at[1] - 1])
        if not t.strip():
            blank.append(f"No.{n}")
            continue
        have = {_number(v) for v in re.findall(rf"(?<![\d.])(?:{_NUM})", t)}
        have |= {-v for v in have if v is not None and v < 0}          # 「3-5.2」のような書き方の「-」は符号と限らない
        bad = [f"{what} {v}" for what, v, nums in (("計算値", x.value, [_number(x.value)]), ("許容値", x.limit, x.limits))
               if nums and None not in nums and any(d not in have for d in nums)]
        if bad:
            lost.append(f"No.{n} の{'・'.join(bad)}（{x.page}{'。スキャンの読み取りなので、読み違いのこともある' if at[1] in scans else ''}）")
    out = []
    if lost:
        out.append(f"計算書のそのページに見当たらない値があります（写し間違いか、ページの違い。ページは PDF の先頭から数える）：{calcs._more(lost)}")
    if beyond:
        out.append(f"計算書にないページです：{calcs._more(beyond)}")
    if blank:
        out.append(f"計算書のそのページに文字がないので、値を確かめられません（スキャンのページは目で確かめる）：{calcs._more(blank)}")
    return out
