"""言葉でさがす：業務の資料・下書き・記録と、基準の要点・原本、参考報告書のどこに書いてあるか。

- 発注者資料は `extract` で取り出した文字（input/_text/）をページごと、下書き・データは行ごと、記録の表は1行ごとに見る。
- 言葉を空白で区切ると、すべてが同じページ・同じ行にあるところだけを出す。
- 全角と半角、大文字と小文字、言葉の途中の改行・空白（PDF の折り返し）の違いは同じとみる。用語統一表（terms.csv）の
  言い換え（打合せ・打ち合わせ）もさがす。それ以外の言い換え・意味の近い言葉はさがさない。
- 基準の原本（共通仕様書などの PDF）の文字は、先に取り出したもの（standards/原本の文字.json.gz。python -m kenkon.search で作り直す）を使う。
- 作った Word・Excel・PDF も、ページ（Word は目安）・シートの行ごとに見る。
- 文字のないスキャンのページは、ocr.py で読み取ってあればさがせる（読み違いで当たらないことがある）。さがさなかったファイルは知らせる。
"""

from __future__ import annotations

import csv
import gzip
import hashlib
import io
import json
import re
import unicodedata
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from . import keep, ocr, pdftext, references

ROOT = Path(__file__).resolve().parent.parent
STANDARDS = ROOT / "standards"
ORIGINALS_FILE = STANDARDS / "原本の文字.json.gz"
TERMS = STANDARDS / "company" / "terms.csv"
PAPER, LEDGER, DRAFT, RECORD, DATA, OFFICE, POINTS, ORIGINAL, REFERENCE = (
    "発注者資料", "業務台帳", "下書き", "記録の表", "工程・数量・点検などのデータ", "作った書類（Word・Excel・PDF）", "基準の要点", "基準の原本", "参考報告書")
PER_DOC = 5          # 1つの文書で見せる件数（残りは件数だけ）
MAX_DOCS = 60        # 1つのまとまりで見せる文書の数
AROUND = 45          # 前後に見せる文字数

# 原本の PDF（standards/ からの場所, 名前）
ORIGINALS = (
    ("tochigi/原本/sekkeikyoutuuhen2020.pdf", "設計業務等共通仕様書（令和2年度版）共通編"),
    ("tochigi/原本/sekkeidouro2020.pdf", "設計業務等共通仕様書（令和2年度版）道路編"),
    ("tochigi/原本/sekkeikasen2020.pdf", "設計業務等共通仕様書（令和2年度版）河川編"),
    ("tochigi/原本/sekkeisabou2020.pdf", "設計業務等共通仕様書（令和2年度版）砂防編"),
    ("tochigi/原本/sekkeidamu2020.pdf", "設計業務等共通仕様書（令和2年度版）ダム編"),
    ("tochigi/原本/sekkeikaigann2020.pdf", "設計業務等共通仕様書（令和2年度版）海岸編"),
    ("tochigi/原本/sekkeimokuzi2020.pdf", "設計業務等共通仕様書（令和2年度版）目次"),
    ("tochigi/原本/sokuryou2020.pdf", "測量業務共通仕様書（令和2年度版）"),
    ("tochigi/原本/tisitudositu2021.pdf", "地質・土質調査業務共通仕様書（令和3年4月一部改訂）"),
    ("tochigi/原本/tisitudositu2020.pdf", "地質・土質調査業務共通仕様書（令和2年度版。改訂前）"),
    ("tochigi/原本/電子納品/電子納品運用ガイドライン第11版.pdf", "電子納品運用ガイドライン（第11版）"),
    ("tochigi/原本/電子納品/dennou-guide11-gaiyou.pdf", "電子納品運用ガイドライン（第11版）改定の概要"),
    ("tochigi/原本/電子納品/dennou-cadguide-r0604.pdf", "栃木県CAD製図基準運用ガイドライン（令和6年4月版）"),
    ("bridge/原本/yobo7_6.pdf", "道路橋定期点検要領（令和6年3月）"),
)
POINT_FILES = (
    ("tochigi/common-spec.md", "栃木県業務委託共通仕様書（令和2年度版）要点"),
    ("tochigi/electronic-delivery.md", "電子納品運用ガイドライン（第11版）要点"),
    ("design/design-work.md", "設計業務の要点"),
    ("bridge/road-bridge-inspection.md", "道路橋定期点検要領（令和6年3月）要点"),
    ("environment/environmental-survey.md", "環境調査の要点"),
)


class SearchError(ValueError):
    pass


@dataclass
class Hit:
    where: str                # 「p.3」「12行目」「第2章 …」
    before: str
    word: str
    after: str
    page: int = 0


@dataclass
class Doc:
    group: str
    label: str                # 見せる名前
    path: str                 # 業務フォルダ（基準は standards/、参考報告書は「種類/参考業務/ファイル」）からの場所
    hits: list[Hit] = field(default_factory=list)
    total: int = 0            # 当たったページ・行の数
    folder: str = ""          # 業務フォルダの名前


@dataclass
class Result:
    words: list[str]
    docs: list[Doc] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    skipped: list[str] = field(default_factory=list)   # さがしていないファイル

    @property
    def total(self) -> int:
        return sum(d.total for d in self.docs)

    def groups(self) -> list[tuple[str, list[Doc]]]:
        names = list(dict.fromkeys(d.group for d in self.docs))
        return [(g, [d for d in self.docs if d.group == g]) for g in names]


# ---- 言葉 → さがす形 ----

@lru_cache(maxsize=1)
def _same_chars() -> dict[str, str]:
    """NFKC で同じになる1文字（Ａ と A、㎡ などの1文字にならないものは除く）。"""
    out: dict[str, str] = {}
    for c in map(chr, [*range(0xFF01, 0xFFEF), *range(0x2460, 0x2474)]):
        n = unicodedata.normalize("NFKC", c)
        if len(n) == 1 and n != c:
            out[n] = out.get(n, "") + c
    for group in ("-‐‑–—−ー－ｰ", "~〜～", "・･", "ヶケヵ"):      # 横棒・波線などの書き方の違い
        for c in group:
            out[c] = out.get(c, "") + group
    return out


def _terms() -> list[tuple[str, str]]:
    try:
        rows = list(csv.reader(TERMS.read_text(encoding="utf-8-sig").splitlines()))[1:]
    except OSError:
        return []
    return [(r[0].strip(), r[1].strip()) for r in rows if len(r) > 1 and len(r[0].strip()) > 1 and r[1].strip()]


def _spellings(word: str) -> list[str]:
    out = [word]
    for a, b in _terms():
        same = [x for x, y in _terms() if y == b] + [b]
        for w in list(out):
            for x in same:
                if x in w:
                    out += [w.replace(x, y) for y in same if w.replace(x, y) not in out]
    return out


def pattern(word: str) -> re.Pattern:
    """途中の空白・改行、全角と半角の違いを許す形。"""
    same = _same_chars()

    def one(c: str) -> str:
        cs = {c, *same.get(c, "")}
        for x in list(cs):
            cs |= {x.lower(), x.upper()} if len(x.lower()) == len(x.upper()) == 1 else set()
        for x in list(cs):
            cs |= set(same.get(x, ""))
        return re.escape(c) if cs == {c} else "[" + "".join(map(re.escape, sorted(cs))) + "]"

    alts = []
    for w in _spellings(re.sub(r"\s", "", unicodedata.normalize("NFKC", word))):
        if w:
            body = r"\s{0,6}".join(one(c) for c in w)
            # 数字の言葉は、別の数の途中（「20」で「2020」）に当てない
            if w[0].isdigit():
                body = r"(?<![0-9０-９.．])" + body
            if w[-1].isdigit():
                body += r"(?![0-9０-９])"
            alts.append(body)
    return re.compile("|".join(alts))


def split(query: str) -> list[str]:
    words = [w for w in re.split(r"[\s　]+", str(query or "").strip()) if w]
    if not words:
        raise SearchError("さがす言葉を書いてください")
    if len(words) > 6 or any(len(w) > 60 for w in words):
        raise SearchError("言葉は6つまで、1つ60文字までにしてください")
    if any(re.fullmatch(r"[ぁ-ん0-9０-９A-Za-zＡ-Ｚａ-ｚ\W_]", w) for w in words):
        raise SearchError("ひらがな・数字・英字の1文字だけではさがせません。2文字以上にしてください")
    return words


def _tidy(t: str) -> str:
    """改行と、PDF から取り出した文字の間の空白（「協 議 す る」）をつめる。"""
    return re.sub(r"(?<=[^\x00-\x7f]) (?=[^\x00-\x7f])", "", re.sub(r"\s+", " ", t))


def _hit(text: str, pats: list[re.Pattern], where: str, page: int = 0) -> Hit | None:
    found = [p.search(text) for p in pats]
    if not all(found):
        return None
    m = found[0]
    before, after = _tidy(text[max(0, m.start() - AROUND * 4):m.start()]).lstrip(), _tidy(text[m.end():m.end() + AROUND * 4]).rstrip()
    return Hit(where, ("…" if len(before) > AROUND else "") + before[-AROUND:], _tidy(m.group(0)),
               after[:AROUND] + ("…" if len(after) > AROUND else ""), page)


def _scan(group: str, label: str, path: str, units, pats: list[re.Pattern]) -> Doc | None:
    """units は（どこ, ページ, 文字）の並び。"""
    d = Doc(group, label, path)
    for where, page, text in units:
        if h := _hit(text, pats, where, page):
            d.total += 1
            if len(d.hits) < PER_DOC:
                d.hits.append(h)
    return d if d.total else None


# ---- 文書を、さがす単位に分ける ----

def _md(text: str):
    head = ""
    for i, ln in enumerate(text.splitlines(), 1):
        if m := re.match(r"^#{1,6}\s+(.+?)\s*$", ln):
            head = m.group(1)
        if ln.strip():
            yield (f"{i}行目" + (f"（{head[:30]}）" if head and not m else "")), 0, re.sub(r"^#+\s*|\*\*", "", ln)


def _csv(text: str):
    rows = list(csv.reader(io.StringIO(text)))
    head = rows[0] if rows else []
    for i, r in enumerate(rows[1:], 1):
        if cells := [f"{head[k]}：{c}" if k < len(head) and head[k] else c for k, c in enumerate(r) if c.strip()]:
            yield f"{i}件目", 0, "｜".join(cells)


def _json(data, at: str = ""):
    if isinstance(data, dict):
        if data and not any(isinstance(v, (dict, list)) for v in data.values()):
            if t := "｜".join(f"{k}：{v}" for k, v in data.items() if v not in (None, "")):
                yield at, 0, t
            return
        for k, v in data.items():
            yield from _json(v, f"{at}・{k}" if at else str(k))
    elif isinstance(data, list):
        for v in data:
            yield from _json(v, at)
    elif data not in (None, ""):
        yield at, 0, str(data)


_PAGE = re.compile(r"^===== .+ p\.(\d+) =====\n", re.M)


def _pages(text: str):
    parts = _PAGE.split(text)
    for no, body in zip(parts[1::2], parts[2::2]):
        yield f"p.{no}", int(no), body


def _read(path: Path) -> str:
    raw = path.read_bytes().replace(b"\r\n", b"\n")      # Windows で書いたファイルの改行
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp932", errors="replace")


def office(path: Path) -> list[tuple[str, int, str]]:
    """作った Word・Excel・PDF を、さがす単位（ページの目安・シートの行・ページ）に分ける。"""
    st = path.stat()
    return _offices.get(str(path), (st.st_mtime_ns, st.st_size), lambda: _office(path))


_offices = keep.Keep(128 * 1024 * 1024)


def _office(f: Path) -> list[tuple[str, int, str]]:
    if f.suffix.lower() == ".pdf":
        from . import calcread
        return [(f"p.{i}", i, t) for i, t in enumerate(calcread.texts(f), 1) if t.strip()]
    text, _ = pdftext.extract(f)
    if f.suffix.lower() == ".docx":
        return [(where + "（目安）", no, body) for where, no, body in _pages(text) if body.strip()]
    out = []
    for _, no, body in _pages(text):
        first, _, rest = body.partition("\n")
        out += [(f"シート「{first.strip('［］')}」", no, re.sub(r"\t+", "｜", ln).strip("｜")) for ln in rest.splitlines() if ln.strip()]
    return out


_AREAS = (("drafts", DRAFT), ("schedule", DATA), ("quantities", DATA), ("bridge", DATA), ("env", RECORD), ("photos", RECORD),
          ("figures", RECORD), ("delivery", DATA), ("forms", DATA), ("review", DATA), ("output", OFFICE))


def made_files(p: Path) -> list[Path]:
    """作った Word・Excel・PDF（さがすもの）。"""
    return [f for area, _ in _AREAS if (p / area).is_dir() for f in sorted((p / area).rglob("*"))
            if f.is_file() and f.suffix.lower() in (".docx", ".xlsx", ".pdf") and not any(x.startswith((".", "~$", "_")) for x in f.relative_to(p).parts)]


def _project_docs(p: Path, pats, res: Result) -> list[Doc]:
    out = []
    scans = missing = read = 0
    for f in pdftext.sources(p / "input") if (p / "input").is_dir() else []:
        rel = f.relative_to(p).as_posix()
        t = p / "input" / "_text" / f"{pdftext.text_stem(f)}.txt"
        if not t.is_file():
            missing += 1
            res.skipped.append(rel)
            continue
        text = _read(t)
        blank = {no for _, no, body in _pages(text) if not body.strip()}
        got = ocr.load(p, f).pages if f.suffix.lower() == ".pdf" else {}
        scans += len(blank - set(got))
        read += sum(1 for no in got if got[no])
        out.append(_scan(PAPER, rel.removeprefix("input/"), rel, ((f"{w}（機械の読み取り）" if no in got else w, no, body) for w, no, body in _pages(text)), pats))
    if missing:
        res.notes.append(f"文字をまだ取り出していない発注者資料が{missing}件ある（「発注者資料から文字を取り出す」を使うとさがせる）")
    if scans:
        res.notes.append(f"発注者資料に文字のないページ（スキャン）が{scans}ページある。そのページはさがせない（「スキャンのページの文字を読み取る」を使うとさがせる）")
    if read:
        res.notes.append(f"発注者資料の{read}ページは、スキャンから機械で読み取った文字でさがした。読み違いで見つからないことがある")
    ledger = p / "ledger.json"
    if ledger.is_file():
        try:
            out.append(_scan(LEDGER, "業務台帳", "ledger.json", _json(json.loads(_read(ledger))), pats))
        except ValueError:
            res.skipped.append("ledger.json")
    for area, group in _AREAS:
        for f in sorted((p / area).rglob("*")) if (p / area).is_dir() else []:
            rel = f.relative_to(p)
            if not f.is_file() or any(x.startswith((".", "~$", "_")) for x in rel.parts):
                continue
            suffix, name = f.suffix.lower(), rel.as_posix()
            if suffix in (".docx", ".xlsx", ".pdf"):
                try:
                    out.append(_scan(OFFICE, name, name, office(f), pats))
                except Exception:  # noqa: BLE001 - 壊れたファイル・パスワードのついたファイル
                    res.skipped.append(name)
            elif suffix in (".doc", ".xls"):
                res.skipped.append(name)
            elif suffix == ".csv":
                try:
                    out.append(_scan(RECORD, name, name, _csv(_read(f)), pats))
                except csv.Error:
                    res.skipped.append(name)
            elif suffix in (".md", ".txt", ".yaml", ".yml"):
                out.append(_scan(group, name, name, _md(_read(f)) if suffix == ".md" else
                                 ((f"{i}行目", 0, ln) for i, ln in enumerate(_read(f).splitlines(), 1) if ln.strip()), pats))
    found = [d for d in out if d]
    return [d for d in found if d.group != OFFICE] + [d for d in found if d.group == OFFICE]


# ---- 基準の原本 ----

def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def build() -> Path:
    """原本の PDF の文字を取り出して1つのファイルにする（原本を差し替えたら作り直す）。"""
    out = {}
    for rel, _ in ORIGINALS:
        text, _empty = pdftext.extract(STANDARDS / rel)
        out[rel] = {"sha256": _sha(STANDARDS / rel), "ページ": [body.strip() for _, _, body in _pages(text)]}
    raw = json.dumps(out, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ORIGINALS_FILE.write_bytes(gzip.compress(raw, 9, mtime=0))
    return ORIGINALS_FILE


@lru_cache(maxsize=1)
def originals() -> dict:
    try:
        return json.loads(gzip.decompress(ORIGINALS_FILE.read_bytes()).decode("utf-8"))
    except (OSError, ValueError):
        return {}


def printed(text: str) -> str:
    """紙面に刷ってあるページ（「3-1-7」。最初か最後の行）。"""
    lines = [x.strip() for x in text.splitlines() if x.strip()]
    return next((x for x in (lines[-1:] + lines[:1]) if re.fullmatch(r"\d{1,2}\s*[-－]\s*\d{1,2}(?:\s*[-－]\s*\d{1,3})?", x)), "")


def _standards(pats) -> list[Doc]:
    out = [_scan(POINTS, label, rel, _md(_read(STANDARDS / rel)), pats) for rel, label in POINT_FILES if (STANDARDS / rel).is_file()]
    for rel, label in ORIGINALS:
        pages = originals().get(rel, {}).get("ページ", [])
        out.append(_scan(ORIGINAL, label, rel, ((f"p.{i}" + (f"（紙面 {q}）" if (q := printed(t)) else ""), i, t) for i, t in enumerate(pages, 1)), pats))
    return [d for d in out if d]


def _references(projects: Path, kind: str, pats) -> list[Doc]:
    out = []
    for k, d in references.ref_dirs(projects):
        if kind and k != kind:
            continue
        for src in pdftext.sources(d, references.TEXT_DIR):
            t = d / references.TEXT_DIR / f"{pdftext.text_stem(src)}.txt"
            if t.is_file():
                out.append(_scan(REFERENCE, f"{d.name}「{src.name}」", f"{k}/{d.name}/{src.name}", _pages(_read(t)), pats))
    return [d for d in out if d]


def run(query: str, project_dir: str | Path | None = None, standards: bool = True, projects: str | Path | None = None, kind: str = "") -> Result:
    """project_dir：業務フォルダ（なければ基準だけ）。projects：参考報告書もさがすとき、projects/ のフォルダ。"""
    words = split(query)
    pats = [pattern(w) for w in words]
    res = Result(words)
    if project_dir is not None:
        res.docs += _project_docs(Path(project_dir), pats, res)
    if standards:
        res.docs += _standards(pats)
        if not originals():
            res.notes.append("基準の原本の文字のファイルがないので、原本はさがしていない")
    if projects is not None:
        res.docs += _references(Path(projects), kind, pats)
    return res


def mark(text: str, query: str) -> list[tuple[str, bool]]:
    """ページの文字を（文字, 当たったか）に分ける（画面で色をつける）。"""
    try:
        pats = [pattern(w) for w in split(query)]
    except SearchError:
        return [(text, False)]
    out, at = [], 0
    for m in re.finditer("|".join(f"(?:{p.pattern})" for p in pats), text):
        out += [(text[at:m.start()], False), (m.group(0), True)]
        at = m.end()
    return [x for x in out + [(text[at:], False)] if x[0]]


if __name__ == "__main__":
    print(build())
