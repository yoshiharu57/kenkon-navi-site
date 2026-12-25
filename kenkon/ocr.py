"""文字のないページ（スキャンした設計書・計算書など）の絵から、文字を機械で読み取る。

読み取りには、このパソコン・サーバーに入れた Tesseract（無料のソフト）を使う。ページの絵はそのプログラムに直接渡すだけで、
インターネットには送らない（発注者の資料を外に出さない）。入っていなければ使えないが、ほかの機能はこれまでどおり動く。

- 読み取るのは、`extract` で文字が取れなかったページだけ。数ページごとに業務フォルダの `.ocr/` に残すので、途中で止まっても続きから読む。
- 汚れ・傾き・横向きを直してから読む。罫線の表は、罫線を消して列ごとに読み、1行をタブでつなぐ（Excel と同じ形）。
- 読み違いがある（似た漢字、小数点、消えかけた文字、手書き）。`extract` の文字のファイルの先頭に、どのページが機械の読み取りかを書く。
  台帳の候補・計算書の確かめ・検索でもそのことを示す。値は必ずページの絵と見比べて使う。
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Callable

from PIL import Image, ImageFilter

from . import grid, locmap

DIR = ".ocr"
HEAD = "（スキャンの読み取り：p."      # 文字のファイルの先頭の断りの始まり
ENV = "KENKON_TESSERACT"          # 決まった場所にないときの、tesseract の場所
DPI = 300
TIMEOUT = 180                     # 1回の読み取りの秒数の上限
DRAWING = 40                      # これより低いページは図面・地図とみる
LOW = 60                          # 確かさの平均がこれより低いページは、読み違いが多いとみる
NOTE = "機械で読み取った文字です。読み違いがあるので、ページの絵と見比べてください"
_CREATE = getattr(subprocess, "CREATE_NO_WINDOW", 0)      # Windows で黒い画面を出さない


class OcrError(ValueError):
    pass


# ---- 読み取りソフト ----

def program() -> str:
    """tesseract の場所。なければ空。"""
    if at := os.environ.get(ENV, "").strip().strip('"'):
        p = Path(at)
        p = p / "tesseract.exe" if p.is_dir() else p
        return str(p) if p.is_file() else ""
    if found := shutil.which("tesseract"):
        return found
    for base in filter(None, (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"), os.environ.get("LOCALAPPDATA"))):
        for p in (Path(base) / "Tesseract-OCR" / "tesseract.exe", Path(base) / "Programs" / "Tesseract-OCR" / "tesseract.exe"):
            if p.is_file():
                return str(p)
    return ""


def _run(args: list[str], data: bytes | None = None) -> str:
    exe = program()
    if not exe:
        raise OcrError(missing())
    try:
        got = subprocess.run([exe, *args], input=data, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=TIMEOUT,
                             env={**os.environ, "OMP_THREAD_LIMIT": "1"}, creationflags=_CREATE)
    except subprocess.TimeoutExpired:
        raise OcrError("読み取りに時間がかかりすぎたため、このページを止めました") from None
    except OSError as e:
        raise OcrError(f"読み取りソフトを動かせません（{type(e).__name__}）") from None
    if got.returncode:
        raise OcrError(f"読み取りソフトがエラーを返しました：{got.stderr.decode('utf-8', 'replace').strip()[:200]}")
    return got.stdout.decode("utf-8", "replace")


def missing() -> str:
    """使えない理由（使えれば空）。"""
    if not program():
        return "文字の読み取りソフト（Tesseract）が入っていません。導入手順（deploy/windows/README.md の「スキャンした資料の文字の読み取り」）を見て、このサーバーに入れてください"
    try:
        langs = _run(["--list-langs"]).split()
    except OcrError as e:
        return str(e)
    return "" if "jpn" in langs else "文字の読み取りソフト（Tesseract）に日本語のデータ（jpn）が入っていません。導入手順を見て足してください"


# ---- 1ページを読む ----

@dataclass
class _Word:
    x: int
    y: int
    w: int
    h: int
    conf: float
    text: str
    line: tuple = ()


def _png(im: Image.Image) -> bytes:
    b = io.BytesIO()
    im.save(b, "PNG", dpi=(DPI, DPI))
    return b.getvalue()


def _words(im: Image.Image, psm: int, dx: int = 0, dy: int = 0) -> list[_Word]:
    if im.width < 8 or im.height < 8:
        return []
    out = []
    for r in csv.DictReader(io.StringIO(_run(["-", "-", "-l", "jpn", "--psm", str(psm), "--dpi", str(DPI), "tsv"], _png(im))),
                            delimiter="\t", quoting=csv.QUOTE_NONE):
        text = (r.get("text") or "").strip()
        if r.get("level") == "5" and text:
            out.append(_Word(int(r["left"]) + dx, int(r["top"]) + dy, int(r["width"]), int(r["height"]), float(r["conf"]), text,
                             (r["block_num"], r["par_num"], r["line_num"])))
    return out


_ASCII = re.compile(r"[!-~]")


def _join(words: list[_Word]) -> str:
    """1行の言葉をつなぐ。読み取りソフトは漢字の間にも空白を入れるので、文字の大きさに比べて広く空いたところだけ空白にする。"""
    out = ""
    for a, b in zip([None, *words], words):
        if a is not None:
            gap = b.x - (a.x + a.w)
            both = _ASCII.match(a.text[-1]) and _ASCII.match(b.text[0])
            if gap > max(a.h, b.h) * (0.9 if a.text[-1].isdigit() and b.text[0].isdigit() else 0.35 if both else 0.75):
                out += " "
        out += b.text
    return out


_NOISE = re.compile(r"[\s'\"`´‘’“”.,:;・。、_\-ー‐―—~|｜\\/]*")


def _lines(words: list[_Word]) -> list[tuple[int, str, float]]:
    """（高さ, 文字, 確かさ）の並び。汚れを読んだらしい、記号だけの行は除く。"""
    rows: dict[tuple, list[_Word]] = {}
    for w in words:
        rows.setdefault(w.line, []).append(w)
    out = []
    for ws in rows.values():
        ws = [w for w in ws if w.conf >= 20 or not _NOISE.fullmatch(w.text)]
        text = _join(ws)
        if text and not _NOISE.fullmatch(text):
            out.append((min(w.y for w in ws), text, sum(w.conf for w in ws) / len(ws)))
    return out


def _trim(text: str) -> str:
    """マスの文字の前後の、汚れ・点線のかけらを読んだ記号を除く。"""
    parts = text.split()
    while parts and _NOISE.fullmatch(parts[-1]):
        parts.pop()
    while parts and _NOISE.fullmatch(parts[0]):
        parts.pop(0)
    return " ".join(parts)


def _column(im: Image.Image, g: grid.Grid, col: int, scale: float = 1.0) -> list[tuple[str, float]]:
    """表の1列を読み、行ごとに（文字, 確かさ）。"""
    x0, x1 = min(r[col][1] for r in g.xs), max(r[col + 1][0] for r in g.xs)
    y0 = g.ys[0][0]
    part = im.crop((x0, y0, x1, g.ys[-1][1]))
    if scale != 1:
        part = part.resize((round(part.width * scale), round(part.height * scale)), Image.LANCZOS)
    got: list[list[_Word]] = [[] for _ in range(g.rows)]
    for w in _words(part, 6):
        mid = y0 + (w.y + w.h / 2) / scale
        row = next((r for r in range(g.rows) if g.ys[r][0] <= mid <= g.ys[r + 1][1]), None)
        if row is not None:
            got[row].append(w)
    out = []
    for words in got:
        text = _trim(" ".join(t for _, t, _ in _lines(words)))
        kept = [w.conf for w in words if _CJK.search(w.text)] or [w.conf for w in words]       # 汚れ・記号の行に引かれないように
        out.append((text, sum(kept) / len(kept) if text and kept else 0.0))
    return out


_CJK = re.compile(r"[一-龥ぁ-んァ-ヶ]")
SURE = 80                         # 表のマスの確かさがこれより低ければ、読み方を変えてもう一度読む


def _table(im: Image.Image, g: grid.Grid) -> tuple[list[tuple[int, str]], list[float]]:
    """表を列ごとに読み、行ごとにタブでつなぐ。"""
    raw = grid.without_lines(im, g)
    clean = raw.filter(ImageFilter.MedianFilter(3))
    ink = grid.black(clean)
    cells = [["" for _ in range(g.cols)] for _ in range(g.rows)]
    confs: list[float] = []
    for col in range(g.cols):
        best = _column(clean, g, col)
        if any(t and c < SURE and _CJK.search(t) for t, c in best):
            for other in (_column(clean.filter(ImageFilter.GaussianBlur(1)), g, col, 0.75), _column(raw, g, col)):
                best = [b if c <= a_c or len(t) < len(a_t) * 0.6 else (t, c) for (a_t, a_c), (t, c), b in zip(best, other, best)]
        for row, (text, conf) in enumerate(best):
            box = g.cell(row, col)
            if (not text or conf < SURE and len(text) <= 12) and box[2] - box[0] > 8 and box[3] - box[1] > 8 and (spot := _spot(ink, box)):
                words = _words(clean.crop(spot), 7)      # 列で読むと落ちたり崩れたりしやすい短いマス（「1」「0」「km」など）を、1つだけで読む
                one, sure = _join(words), sum(w.conf for w in words) / len(words) if words else 0.0
                one = "" if _NOISE.fullmatch(one) and one not in ("-", "ー", "―", "—") else one
                if one and (not text or sure > conf):
                    text, conf = one, sure
            cells[row][col] = re.sub(r"\s+", " ", text).strip()
            if text:
                confs.append(conf)
    out = [(g.ys[r][0], "\t".join(c).rstrip("\t")) for r, c in enumerate(cells) if any(c)]
    return out, confs


def _spot(ink: Image.Image, box: tuple[int, int, int, int]) -> tuple[int, int, int, int] | None:
    """マスの中の文字らしい黒いところ（汚れの点だけなら None）。"""
    part = ink.crop(box).filter(ImageFilter.MinFilter(3))
    at = part.getbbox()
    if not at or at[3] - at[1] < 14 or part.histogram()[255] < 14:          # 細い「1」は幅が1〜2点しか残らない
        return None
    pad = 14
    return (max(box[0], box[0] + at[0] - pad), max(box[1], box[1] + at[1] - pad),
            min(box[2], box[0] + at[2] + pad), min(box[3], box[1] + at[3] + pad))


def _upright(im: Image.Image) -> Image.Image:
    """横向き・さかさのページを起こす（向きがわからなければそのまま）。"""
    try:
        got = _run(["-", "-", "--psm", "0", "--dpi", str(DPI)], _png(im))
    except OcrError:                 # 文字の少ないページ・向きのデータ（osd）がないとき
        return im
    turn = re.search(r"^Rotate:\s*(\d+)", got, re.M)
    sure = re.search(r"^Orientation confidence:\s*([\d.]+)", got, re.M)
    if not turn or not sure or float(sure[1]) < 2 or int(turn[1]) % 360 == 0:
        return im
    return im.rotate(-int(turn[1]), expand=True)


def read_image(im: Image.Image) -> tuple[str, float]:
    """ページの絵 → （文字, 確かさの平均 0〜100）。"""
    im = grid.straight(_upright(im.convert("L")))
    found = grid.tables(im)
    lines: list[tuple[int, str]] = []
    confs: list[float] = []
    rest = im.copy()
    for g in found:
        got, c = _table(im, g)
        lines += got
        confs += c
        x0, y0, x1, y1 = g.box
        rest.paste(255, (max(0, x0 - 4), max(0, y0 - 4), x1 + 4, y1 + 4))
    words = _words(rest.filter(ImageFilter.MedianFilter(3)), 6 if found else 4)
    confs += [w.conf for w in words]
    mean = sum(confs) / len(confs) if confs else 0.0
    # 図面・地図のページは線を文字と取り違えた並びになるので、確かな行だけを残す
    lines += [(y, t) for y, t, c in _lines(words) if mean >= DRAWING or (c >= 70 and len(t) >= 3)]
    lines.sort(key=lambda x: x[0])
    return "\n".join(t for _, t in lines).strip(), round(mean, 1)


def read_page(path: Path, no: int) -> tuple[str, float]:
    return read_image(locmap.render(path, no, _size(path, no)))


def _size(path: Path, no: int) -> int:
    """300dpi になる画像の長いほうの辺（大きな図面は 5000 点まで）。"""
    with locmap._lock:
        doc = locmap._open(path)
        try:
            page = doc[no - 1]
            w, h = page.get_size()
            page.close()
        finally:
            doc.close()
    return min(5000, max(1200, round(max(w, h) / 72 * DPI)))


# ---- 読み取った文字を残す（業務フォルダの .ocr/） ----

@dataclass
class Saved:
    pages: dict[int, str] = field(default_factory=dict)
    conf: dict[int, float] = field(default_factory=dict)


@lru_cache(maxsize=512)
def _sha_of(path: str, _mtime: int, _size: int) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for part in iter(lambda: f.read(1 << 20), b""):
            h.update(part)
    return h.hexdigest()


def _sha(path: Path) -> str:
    st = path.stat()
    return _sha_of(str(path), st.st_mtime_ns, st.st_size)


def _rel(project: Path, path: Path) -> str:
    return Path(path).resolve().relative_to(Path(project).resolve()).as_posix()


def store(project: Path, path: Path) -> Path:
    """読み取った文字のファイル（業務フォルダの中での場所ごと）。"""
    return Path(project) / DIR / f"{_rel(project, path).replace('/', '__')}.json"


def load(project: Path, path: Path) -> Saved:
    """この PDF から前に読み取った文字（なければ、または PDF が差し替わっていれば空）。"""
    f = store(project, path)
    if not f.is_file():
        return Saved()
    try:
        d = json.loads(f.read_text(encoding="utf-8"))
        if d["sha"] != _sha(Path(path)):
            return Saved()
        return Saved({int(k): v["text"] for k, v in d["pages"].items()}, {int(k): v["conf"] for k, v in d["pages"].items()})
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return Saved()


def _save(project: Path, path: Path, got: Saved, sha: str) -> None:
    f = store(project, path)
    f.parent.mkdir(parents=True, exist_ok=True)
    tmp = f.with_name(f"{f.name}.tmp")
    tmp.write_text(json.dumps({"sha": sha, "pages": {str(k): {"text": got.pages[k], "conf": got.conf[k]} for k in sorted(got.pages)}},
                              ensure_ascii=False), encoding="utf-8")
    tmp.replace(f)


def head(nos) -> str:
    """文字のファイルの先頭に書く断り。"""
    return f"{HEAD}{ranges(nos)} はスキャンの絵から機械で読み取った文字。読み違いがあるので、値は元のページと見比べる）\n" if nos else ""


def without_head(text: str) -> str:
    return text.split("\n", 1)[1] if text.startswith(HEAD) and "\n" in text else text


def ranges(nos) -> str:
    out: list[list[int]] = []
    for n in sorted(nos):
        if out and n == out[-1][1] + 1:
            out[-1][1] = n
        else:
            out.append([n, n])
    return "、".join(str(a) if a == b else f"{a}〜{b}" for a, b in out)


# ---- 業務の資料をまとめて読む ----

@dataclass
class Result:
    done: dict[str, list[int]] = field(default_factory=dict)      # 今回読んだページ
    low: dict[str, list[int]] = field(default_factory=dict)       # 確かさの低いページ
    blank: dict[str, list[int]] = field(default_factory=dict)     # 読んでも文字のなかったページ
    notes: list[str] = field(default_factory=list)
    stopped: bool = False

    @property
    def count(self) -> int:
        return sum(map(len, self.done.values()))


def _papers(project: Path) -> list[Path]:
    """読む資料：発注者資料の PDF と、成果品の計算書（名前に「計算」の入る PDF）。図面などの成果品は読まない。"""
    from . import calcread, pdftext
    p = Path(project)
    out = [f for f in pdftext.sources(p / "input") if f.suffix.lower() == ".pdf"] if (p / "input").is_dir() else []
    return out + [p / f for f in calcread.pdfs(p) if not f.startswith("input/") and "計算" in Path(f).name]


def scanned(path: Path) -> list[int]:
    """文字のないページ。"""
    from . import calcread
    return [i for i, t in enumerate(calcread.texts(path), 1) if not t.strip()]


def todo(project: Path, only: str = "", again: bool = False) -> dict[Path, list[int]]:
    """文字がなく、まだ読み取っていないページ（資料ごと）。again なら読み取り済みのページも。"""
    p = Path(project)
    out = {}
    for f in [p / only] if only else _papers(p):
        try:
            empty = scanned(f)
        except (locmap.LocmapError, OSError):
            continue
        have = {} if again or not empty else load(p, f).pages
        if left := [i for i in empty if i not in have]:
            out[f] = left
    return out


def run(project: Path, only: str = "", nos: list[int] | None = None, again: bool = False,
        tell: Callable[[int, int, str], None] = lambda done, total, name: None, stop: Callable[[], bool] = lambda: False) -> Result:
    """文字のないページを読み取って残し、発注者資料は文字のファイル（input/_text/）にも入れる。

    only：資料の場所（業務フォルダから）。nos：ページ。again：読み取り済みのページも読み直す。tell：進み具合。stop：止めるか。
    """
    from . import pdftext
    p = Path(project)
    if why := missing():
        raise OcrError(why)
    res = Result()
    jobs = todo(p, only, again)
    if nos:
        jobs = {f: [i for i in n if i in nos] for f, n in jobs.items()}
    total, done = sum(map(len, jobs.values())), 0
    workers = max(1, min(3, (os.cpu_count() or 2) - 1))          # 画面の動きを妨げないように、1つは空けておく
    for f, left in jobs.items():
        name, got, sha = _rel(p, f).removeprefix("input/"), load(p, f), _sha(f)
        for start in range(0, len(left), workers):
            if stop():
                res.stopped = True
                break
            part = left[start:start + workers]
            tell(done, total, name)
            with ThreadPoolExecutor(workers) as ex:
                for no, one in zip(part, ex.map(lambda no: _try(f, no), part)):
                    done += 1
                    if isinstance(one, str):
                        res.notes.append(f"{name} p.{no}：{one}")
                        continue
                    got.pages[no], got.conf[no] = one
                    res.done.setdefault(name, []).append(no)
                    if not one[0]:
                        res.blank.setdefault(name, []).append(no)
                    elif one[1] < LOW:
                        res.low.setdefault(name, []).append(no)
            if not f.is_file() or _sha(f) != sha:                # 読んでいる間に消された・差し替わった資料の文字は残さない
                res.notes.append(f"{name}：読み取りの途中で資料が変わったので、残していません")
                break
            _save(p, f, got, sha)
        if f.is_file() and (p / "input") in f.parents:
            pdftext.extract_dir(p / "input", p / "input" / "_text", [f])
    tell(done, total, "")
    return res


def _try(path: Path, no: int):
    try:
        return read_page(path, no)
    except (OcrError, locmap.LocmapError) as e:
        return str(e)
    except Exception as e:  # noqa: BLE001 - 1ページの失敗で、ほかのページを止めない
        return f"読み取れません（{type(e).__name__}）"


def forget(project: Path, path: Path) -> None:
    """消した資料から取り出した文字も消す（返却・消去した資料の写しを残さない）。"""
    from . import pdftext
    p, path = Path(project), Path(path)
    store(p, path).unlink(missing_ok=True)
    stem, d = pdftext.text_stem(path), p / "input"
    if d.resolve() in path.resolve().parents and not any(pdftext.text_stem(f) == stem for f in pdftext.sources(d)):
        (d / "_text" / f"{stem}.txt").unlink(missing_ok=True)


def message(res: Result) -> str:
    def say(d: dict[str, list[int]]) -> str:
        return "、".join(f"{k} p.{ranges(v)}" for k, v in list(d.items())[:4]) + (" ほか" if len(d) > 4 else "")
    out = f"スキャンのページを{res.count}ページ読み取りました。{NOTE}" if res.count else "新しく読み取ったページはありません"
    if res.stopped:
        out += "。途中で止めました（もう一度押すと続きから読みます）"
    if res.low:
        out += f"。読み違いが多そうなページ（図面・表・汚れ）：{say(res.low)}"
    if res.blank:
        out += f"。文字が見つからなかったページ：{say(res.blank)}"
    if res.notes:
        out += f"。読めなかったページ：{'／'.join(res.notes[:3])}{' ほか' if len(res.notes) > 3 else ''}"
    return out
