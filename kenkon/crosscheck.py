"""記録どうし・記録と報告書の本文の、値の食い違いを探す（整合チェック（check）の一部）。

- 設計条件の一覧の設定値と、設計諸元の一覧の採用値（同じ項目の名前）を比べる。
- 下書きの本文に「最小曲線半径は 200m」のように書いてある値を、上の記録と比べる。記録のない項目は、章どうしで比べる。
- 本文に「第2案を採用」と書いてある案を、比較検討の記録の採用と比べる。

言葉と数字だけを見る目安で、どちらが正しいかは技術者が決める。1つの数字に読めない値、「以上」「程度」の値、
現況・既設・規定値・比較案のことを書いた文は比べない（表の行も比べない）。
"""

from __future__ import annotations

import csv
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from .estimate import _flat

KIND = "値の食い違い"
# 記録がなくても、本文どうしで比べる項目（1つの業務に1つの値のことが多いもの）
_WORDS = ("設計速度", "計画交通量", "計画高水位", "計画堤防高", "計画河床勾配", "許容放流量", "舗装計画交通量", "堤防天端幅")
_MANY = 3             # 記録のない項目で、これより多くの値があれば場所ごとの値とみて比べない
_NUM = r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[+-]?\d+(?:\.\d+)?"
_UNIT = r"km/h|m3/s|m2|m3|台/日|台|mm/h|mm|cm|km|kN/m2|N/mm2|kN|%|度|年|m"
_VALUE = re.compile(rf"({_NUM})\s*({_UNIT})?")
_RANGE = r"\s*(?:以上|以下|未満|以内|程度|前後|[~〜]|から|×|/|：|:|を超え|を上回|を下回)"
_OTHER = re.compile(r"現況|既設|既存|規定|標準値|基準値|最小値|最大値|限界|特例|望ましい|案|過年度|予備設計|概略設計|変更前|従来|例えば|\[要確認|暫定|将来")
_LENGTH = {"mm": Decimal("0.001"), "cm": Decimal("0.01"), "m": Decimal(1), "km": Decimal(1000)}
_WORDCHAR = re.compile(r"[一-龥々ァ-ヶーA-Za-z0-9]")
_ADOPT = re.compile(r"(第[0-9]+案)(?:\([^()]*\)|「[^」]*」)?(?:の[^、。を]{1,20})?を(?:採用|選定)(?:す|し|と)")
_NEGATIVE = re.compile(r"しない|しなかった|せず|した場合|すると|すれば|する場合")


@dataclass(frozen=True)
class Fact:
    """記録か本文に書いてある1つの値。"""
    key: str            # 比べる名前（「車線の幅員」「車線幅員」は同じ）
    name: str
    value: str
    file: str
    line: int
    place: str = ""


@dataclass
class Clash:
    file: str
    line: int
    message: str


def _norm(text: str) -> str:
    t = unicodedata.normalize("NFKC", text or "").replace("㎥", "m3").replace("−", "-")
    return re.sub(r"(?<=\d),(?=\d{3})", "", t)


def _key(name: str) -> str:
    return re.sub(r"\([^()]*\)|の|等$", "", unicodedata.normalize("NFKC", _flat(name)))


def _measure(value: str) -> tuple[Decimal, str] | None:
    """「200m」→ (200, "m")。長さは m にそろえる。1つの数字と単位だけでなければ None。"""
    m = _VALUE.fullmatch(_norm(value).strip().replace("パーセント", "%"))
    if not m:
        return None
    v, unit = Decimal(m.group(1).replace(",", "")), m.group(2) or ""
    return (v * _LENGTH[unit], "m") if unit in _LENGTH else (v, unit)


def same(a: str, b: str) -> bool | None:
    """2つの値が同じか。比べられなければ None。"""
    x, y = _measure(a), _measure(b)
    if x is None and y is None:
        s, t = _flat(_norm(a)), _flat(_norm(b))
        return None if not s or not t or re.search(r"\d", s + t) and not (s in t or t in s) else s in t or t in s
    if x is None or y is None:
        return None
    if x[1] != y[1]:                      # 片方に単位がなければ、同じ数字のときだけ同じとみる（14400 と 14.4m は比べない）
        return True if x[0] == y[0] and not (x[1] and y[1]) else None
    return x[0] == y[0]


def _line(n: int) -> int:
    return n + 1          # CSV の見出しの行を数える


def _records(project: Path) -> tuple[list[Fact], list[Fact]]:
    """(設計条件の設定値, 設計諸元の採用値)。読めない記録は、それぞれのコマンドで知らせる。"""
    from . import conditions, specs
    conds: list[Fact] = []
    f = project / "drafts" / conditions.DESIGN.list_name
    try:
        rows = conditions.read_list(f) if f.is_file() else []
        conds = [Fact(_key(x.item), x.item, x.value, f"drafts/{f.name}", _line(n)) for n, x in enumerate(rows, 1) if x.item and x.value]
    except (ValueError, OSError, csv.Error):
        pass
    try:
        made = [Fact(_key(x.name), x.name, f"{x.value}{x.unit}" if _measure(x.value) and not _measure(x.value)[1] else x.value,
                     f"drafts/{specs.LIST_NAME}", _line(n), x.place) for n, x in enumerate(specs.load(project), 1) if x.name and x.value]
    except (ValueError, OSError, csv.Error):
        made = []
    return conds, made


def _sentences(text: str):
    """下書きの本文の文（行番号, 文）。表・見出し・印の行は除く。"""
    for no, line in enumerate(text.splitlines(), 1):
        if line.lstrip().startswith(("|", "#", "〔", "（Word", ">")):
            continue
        for s in re.split(r"。", _norm(line)):
            if s.strip():
                yield no, s


_WHOSE = re.compile(r"(?:本線|本路線|本橋|当該区間|設計区間|本業務|今回)の$")


def _qualified(before: str) -> bool:
    """「No.3地点の計画流量」のように、ほかと分けて書いてある（どの記録のことか決められない）。"""
    return before.endswith("の") and not _WHOSE.search(before)


def _sayings(docs: list[tuple[str, str]]) -> list[tuple[str, int, str]]:
    """値を比べる文（ファイル, 行, 文）。数字のない文、現況・既設・規定値・比較案などの文は除く。"""
    return [(f, no, s) for f, text in docs for no, s in _sentences(text) if re.search(r"\d", s) and not _OTHER.search(s)]


def _said(name: str, key: str, sayings: list[tuple[str, int, str]]) -> list[Fact]:
    """本文に「<項目>は <数字><単位>」と書いてあるところ。"""
    pat = re.compile("の?".join(re.escape(c) for c in key) + rf"(?:\([^()]*\))?\s*(?:については|は|を|が|:|=)?\s*[、,]?\s*(?:V|R|L|B|Q|n|HWL|T\.?P\.?)?\s*=?\s*({_NUM})\s*({_UNIT})?(?![\d.])")
    out = []
    for file, no, s in sayings:
        if key[0] not in s or key[-1] not in s:
            continue
        for m in pat.finditer(s):
            before, after = s[:m.start()], s[m.end():]
            if before and _WORDCHAR.match(before[-1]) or re.match(_RANGE, after) or not m.group(2) and _WORDCHAR.match(after):
                continue                # 長い名前の一部・「以上」などの値・「3径間」のような単位の読めない値
            out.append(Fact(key, name, f"{m.group(1)}{m.group(2) or ''}", file, no, before))
    return out


def find(project: Path, documents: list[tuple[str, str]]) -> list[Clash]:
    """documents は (業務フォルダからのパス, 文字)。drafts/ の Markdown だけを見る。"""
    project = Path(project)
    docs = [(n, t) for n, t in documents if n.startswith("drafts/") and n.endswith(".md")]
    sayings = _sayings(docs)
    conds, made = _records(project)
    out: list[Clash] = []
    for s in made:                       # 設計条件 と 設計諸元
        mine = [c for c in conds if c.key == s.key]
        got = [same(c.value, s.value) for c in mine]
        if not s.place and False in got and True not in got:
            c = mine[got.index(False)]
            out.append(Clash(s.file, s.line, f"「{s.name}」の採用値 {s.value} が、設計条件の一覧（{c.line}行目）の設定値 {c.value} と違います"))
    known: dict[str, list[Fact]] = defaultdict(list)
    for x in [*made, *conds]:
        if _measure(x.value) and len(x.key) >= 2:
            known[x.key].append(x)
    for key, facts in known.items():      # 記録 と 本文
        for b in _said(facts[0].name, key, sayings):
            mine = [x for x in facts if x.place and x.place in b.place]      # 「交差点の…」と書いてあれば、その箇所の行と比べる
            if not mine:
                if _qualified(b.place):
                    continue
                mine = facts
            got = [same(x.value, b.value) for x in mine]
            if False in got and True not in got:
                x = mine[got.index(False)]
                out.append(Clash(b.file, b.line, f"本文の「{b.name}」{b.value} が、記録（{x.file} {x.line}行目）の {x.value} と違います"))
    for word in _WORDS:                   # 記録のない項目は、本文どうし
        if _key(word) in known:
            continue
        said = [b for b in _said(word, _key(word), sayings) if not _qualified(b.place)]
        if len({_measure(b.value) for b in said}) > _MANY:
            continue
        for b in said[1:]:
            if same(said[0].value, b.value) is False:
                out.append(Clash(b.file, b.line, f"本文の「{word}」{b.value} が、{said[0].file} {said[0].line}行目の {said[0].value} と違います"))
    return _once(out) + _adopted(project, docs)


def _once(clashes: list[Clash]) -> list[Clash]:
    """同じファイルの同じ食い違いは、最初の1か所にまとめる。"""
    groups: dict[tuple[str, str], list[Clash]] = defaultdict(list)
    for c in clashes:
        groups[(c.file, c.message)].append(c)
    return [Clash(g[0].file, g[0].line, g[0].message + (f"（同じ値がほか {len(g) - 1}か所）" if len(g) > 1 else "")) for g in groups.values()]


def _adopted(project: Path, docs: list[tuple[str, str]]) -> list[Clash]:
    """本文の「第n案を採用」と、比較検討の記録の採用。"""
    from . import compare
    try:
        _, rows = compare.load(project)
    except (ValueError, OSError, csv.Error):
        return []
    chosen = {m.group() for r in rows if r.get(compare.ADOPT) == compare.YES
              and (m := re.match(r"第[0-9]+案", re.sub(r"\s", "", _norm(r.get(compare.PLAN, "")))))}
    if not chosen:
        return []
    return [Clash(file, no, f"本文に「{m.group(1)}」を採用と書いてありますが、比較検討の記録（drafts/{compare.LIST_NAME}）で採用になっているのは {'・'.join(sorted(chosen))} です")
            for file, text in docs for no, s in _sentences(text) for m in _ADOPT.finditer(re.sub(r"\s", "", s))
            if m.group(1) not in chosen and not _NEGATIVE.search(s) and "[要確認" not in s]
