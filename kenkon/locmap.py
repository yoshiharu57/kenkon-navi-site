"""業務の位置図：設計書の PDF のページから切り出し（または画像を入れ）、業務計画書・報告書などの下書きに入れる。

- 位置図は figures/位置図.png（.jpg）の1つ。下書きの 〔位置図〕 が、Word にするときこの図と「図1　業務位置図」になる。
  位置図を差し替えれば、Word を作り直したときにどの書類も新しい図になる。
- 下書きに入れる節は見出しの言葉で選ぶ目安（位置図・業務箇所・業務概要の順）。画面で選び直せる。
- ページは「位置図」などの言葉と、絵（色のついた大きな図があるか）で探す。スキャンした設計書には文字がないので絵だけで見る。
  範囲は、見出しやページ番号を除いた大きな図のところを初めの案にする。どちらも目安で、画面で直せる。
- 切り出したもとの資料とページは figures/図の出典.csv に残す。PDF の処理はこのパソコン（サーバー）の中だけで行う。
"""

from __future__ import annotations

import csv
import re
import threading
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

NAME = "位置図"
TOKEN = "〔位置図〕"
TITLE = "業務位置図"
SOURCES = "図の出典.csv"
PDF_AREAS = ("input", "delivery")
MAX_SCAN = 400          # 言葉をさがすページ数の上限
MAX_LOOK = 60           # 絵を見て地図らしいか確かめるページ数の上限
_WORDS = ("位置図", "案内図", "見取図", "見取り図", "箇所図")
_IN = re.compile(r"〔位置図〕|〔図[：:](?:[^〔〕\n]*[、,，])?\s*(?:figures/)?位置図(?:\.\w+)?\s*[｜|〕、,，]")
_RANKS = (("位置図", "業務位置図", "調査位置図", "施工位置図", "案内図"),
          ("業務箇所", "業務箇所の概要", "業務位置", "対象箇所", "調査箇所", "調査位置", "調査範囲", "点検箇所", "設計箇所", "業務対象箇所", "業務範囲", "対象範囲"),
          ("業務概要", "業務の概要", "業務内容", "調査概要", "点検概要", "設計概要", "踏査概要", "概要"))
TITLES = _RANKS[0]
_lock = threading.Lock()         # PDF の部品は同時に使えない


class LocmapError(ValueError):
    pass


# ---- 位置図の画像 ----

def current(project: Path) -> str:
    """いまの位置図（figures/ のファイル名）。なければ空。"""
    from .photobook import IMAGE_SUFFIX
    d = Path(project) / "figures"
    hit = [f for f in d.iterdir() if f.is_file() and f.stem == NAME and f.suffix.lower() in IMAGE_SUFFIX] if d.is_dir() else []
    return max(hit, key=lambda f: f.stat().st_mtime).name if hit else ""


def store(project: Path, name: str, data: bytes, suffix: str, source: str = "") -> str:
    """図を figures/ に置く。前の位置図は「位置図_前」にして残す。"""
    from .photofig import _readable
    if not name or re.search(r'[\\/:*?"<>|｜、，,〔〕\x00-\x1f]', name) or name.startswith("."):
        raise LocmapError(f"図の名前「{name}」は使えません（記号や「、」を除く）")
    d = Path(project) / "figures"
    d.mkdir(parents=True, exist_ok=True)
    tmp = d / f".{name}.tmp"
    tmp.write_bytes(data)
    out = d / f"{name}{suffix}"
    if not _readable(tmp):
        tmp.unlink()
        raise LocmapError("画像を読めません（PNG か JPEG にしてください）")
    if name == NAME:
        while old := current(project):
            (d / old).replace(d / f"{NAME}_前{Path(old).suffix}")
    elif out.exists():
        tmp.unlink()
        raise LocmapError(f"figures/{out.name} がもうあります。別の名前にしてください")
    tmp.replace(out)
    rec = d / SOURCES
    new = not rec.exists()
    with rec.open("a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["図", "もとの資料", "入れた日"])
        w.writerow([out.name, source, date.today().isoformat()])
    return out.name


# ---- PDF ----

def pdfs(project: Path) -> list[str]:
    """位置図をさがせる PDF（発注者資料と成果品）。"""
    out = []
    for area in PDF_AREAS:
        d = Path(project) / area
        out += [f.relative_to(project).as_posix() for f in sorted(d.rglob("*")) if f.is_file() and f.suffix.lower() == ".pdf"
                and not any(x.startswith((".", "~$")) for x in f.relative_to(d).parts)] if d.is_dir() else []
    return out


def _open(path: Path):
    try:
        import pypdfium2
    except ImportError:
        raise LocmapError("PDF を画像にする部品（pypdfium2）が入っていません。「pip install -r requirements.txt」を行ってください") from None
    try:
        return pypdfium2.PdfDocument(path)
    except pypdfium2.PdfiumError:
        raise LocmapError(f"{path.name} を開けません（パスワードつきか、壊れている PDF）") from None


@dataclass
class Page:
    no: int
    word: str = ""       # ページにある「位置図」などの言葉
    chars: int = 0
    picture: bool = False    # 色のついた図があるページ（地図らしい）

    @property
    def likely(self) -> bool:
        """位置図の候補。言葉があるか、文字のない（スキャンした）ページに色のついた図がある。"""
        return bool(self.word) or (self.picture and not self.chars)


def pages(path: Path) -> list[Page]:
    """ページの一覧。位置図の候補（言葉・色のついた図）を先に並べる。"""
    out = []
    with _lock:
        doc = _open(path)
        try:
            for i in range(len(doc)):
                pg = Page(i + 1)
                if i < MAX_SCAN:
                    try:
                        page = doc[i]
                        text = page.get_textpage()
                        t = re.sub(r"\s", "", unicodedata.normalize("NFKC", text.get_text_bounded()))
                        text.close()
                        page.close()
                    except Exception:  # noqa: BLE001 - 壊れたページは飛ばす
                        t = ""
                    pg.word, pg.chars = next((w for w in _WORDS if w in t), ""), len(t)
                out.append(pg)
            for pg in [x for x in out[:MAX_SCAN] if x.word or not x.chars][:MAX_LOOK]:
                try:
                    page = doc[pg.no - 1]
                    pg.picture = _coloured(page.render(scale=200 / max(*page.get_size(), 1)).to_pil().convert("RGB"))
                    page.close()
                except Exception:  # noqa: BLE001 - 壊れたページは飛ばす
                    pass
        finally:
            doc.close()
    return sorted(out, key=lambda x: (0 if x.word and x.picture else 1 if x.likely and x.picture else 2 if x.word else 3, x.chars if x.word else 0, x.no))


def count(path: Path) -> int:
    """ページ数。"""
    with _lock:
        doc = _open(path)
        try:
            return len(doc)
        finally:
            doc.close()


def _coloured(im) -> bool:
    """色のついたところが 0.3% 以上あるか（地図・着色した図面。白黒の文章・表と見分ける目安）。"""
    from PIL import ImageChops
    r, g, b = im.split()
    d = ImageChops.subtract(ImageChops.lighter(ImageChops.lighter(r, g), b), ImageChops.darker(ImageChops.darker(r, g), b))
    return sum(d.histogram()[41:]) >= im.width * im.height * 0.003


def _bands(line: list[int], least: int) -> list[tuple[int, int]]:
    """何かが描いてあるところの並び（始まり・終わり）。least より小さいすき間はつなぐ。"""
    out: list[list[int]] = []
    for i, v in enumerate(line):
        if v:
            if out and i - out[-1][1] < least:
                out[-1][1] = i + 1
            else:
                out.append([i, i + 1])
    return [(a, b) for a, b in out]


def figure_area(path: Path, no: int, rotate: int = 0) -> tuple[float, float, float, float] | None:
    """ページの中の大きな図の範囲（左・上・右・下。％）の案。まわりの見出し・ページ番号など細い行を外す。図が見当たらなければ None。"""
    from PIL import Image
    im = render(path, no, 1000, rotate).convert("L").point(lambda v: 255 if v < 215 else 0)
    w, h = im.size
    x1, y1, x2, y2 = 0, 0, w, h
    for side in (False, True, False):       # 上下 → 左右 → もう一度上下（横向きのページは見出しが左右に来る）
        part = im.crop((x1, y1, x2, y2))
        full, size = (w, part.width) if side else (h, part.height)
        # 行（列）ごとに、描いてあるところが幅の 0.4% 以上あれば「ある」とする（スキャンのごみを拾わない）
        line = part.resize((size, 1) if side else (1, size), Image.Resampling.BOX).tobytes()
        big = [b for b in _bands([v >= 1 for v in line], max(2, full // 200)) if b[1] - b[0] >= full * 0.06]
        if not big or max(b - a for a, b in big) < full * 0.15:
            return None
        if side:
            x1, x2 = x1 + big[0][0], x1 + big[-1][1]
        else:
            y1, y2 = y1 + big[0][0], y1 + big[-1][1]
    m = 4       # 図の縁の線を切らないように、少し広くとる
    box = max(0, x1 - m) / w, max(0, y1 - m) / h, min(w, x2 + m) / w, min(h, y2 + m) / h
    return tuple(round(v * 100, 1) for v in box)


def render(path: Path, no: int, size: int, rotate: int = 0):
    """PDF の1ページを画像（長いほうの辺が size）にする。"""
    with _lock:
        doc = _open(path)
        try:
            if not 1 <= no <= len(doc):
                raise LocmapError(f"{path.name} に p.{no} はありません（全{len(doc)}ページ）")
            page = doc[no - 1]
            w, h = page.get_size()
            im = page.render(scale=size / max(w, h, 1), rotation=rotate % 360 // 90 * 90).to_pil().convert("RGB")
            page.close()
            return im
        except LocmapError:
            raise
        except Exception as e:  # noqa: BLE001 - 壊れたページ
            raise LocmapError(f"{path.name} の p.{no} を画像にできません（{type(e).__name__}）") from None
        finally:
            doc.close()


def cut(path: Path, no: int, box=(0, 0, 100, 100), rotate: int = 0, trim: bool = True) -> bytes:
    """ページの範囲（左・上・右・下。％）を、報告書に入れる PNG にする。trim：まわりの白いところを除く。"""
    from io import BytesIO
    from PIL import ImageOps
    x1, y1, x2, y2 = (min(100.0, max(0.0, float(v))) for v in box)
    if x2 - x1 < 1 or y2 - y1 < 1:
        raise LocmapError("切り出す範囲が小さすぎます。図の上をドラッグして選び直してください")
    im = render(path, no, int(min(6000, 2400 * 100 / max(x2 - x1, y2 - y1))), rotate)
    w, h = im.size
    im = im.crop((round(w * x1 / 100), round(h * y1 / 100), round(w * x2 / 100), round(h * y2 / 100)))
    if trim:
        b = ImageOps.invert(im.convert("L")).point(lambda v: 255 if v > 12 else 0).getbbox()
        if b is None:
            raise LocmapError("選んだ範囲に何もありません（白いところだけ）")
        im = im.crop((max(0, b[0] - 12), max(0, b[1] - 12), min(im.width, b[2] + 12), min(im.height, b[3] + 12)))
    buf = BytesIO()
    im.save(buf, "PNG", optimize=True)
    return buf.getvalue()


# ---- 下書きに入れる ----

@dataclass
class Head:
    file: str            # drafts/ のファイル名
    line: int
    title: str

    @property
    def key(self) -> str:
        return f"{self.file}|{self.line}|{self.title}"


@dataclass
class Target:
    name: str
    files: list[Path]
    heads: list[Head] = field(default_factory=list)
    best: str = ""       # 入れる節（Head.key）。合う見出しがなければ空
    has: bool = False


def _plain(title: str) -> str:
    t = unicodedata.normalize("NFKC", title)
    t = re.sub(r"^\s*(?:第\s*[\d\-]+\s*[章編節]|§\s*\d+|[(]\s*\d+\s*[)]|\d+(?:\s*[.\-]\s*\d+)*\s*[.)]?)\s*", "", t)
    return re.sub(r"\s", "", t)


def targets(project: Path) -> list[Target]:
    """位置図を入れる書類：業務計画書などの計画書と、報告書（章ごとの下書きはまとめて1つ）。"""
    from . import report
    d = Path(project) / "drafts"
    if not d.is_dir():
        return []
    chs = [c.path for c in report.chapters(project)]
    out = []
    for f in sorted(d.glob("*.md")):
        n = f.name
        if f in chs or n.startswith((".", "~$")) or any(w in n for w in ("章立て", "参考にした", "照査", "履行状況", "打合せ")) \
                or not ("計画書" in n or "報告書" in n):
            continue
        out.append(Target(f.stem, [f]))
    if chs:
        out.append(Target("報告書", chs))
    for t in out:
        ranked = []
        for f in t.files:
            try:
                text = f.read_text(encoding="utf-8-sig")
            except (OSError, UnicodeDecodeError):
                continue
            t.has = t.has or bool(_IN.search(text))
            for i, ln in enumerate(text.splitlines()):
                if m := re.match(r"^#{1,6}\s+(.+?)\s*$", ln):
                    h = Head(f.name, i, m.group(1))
                    t.heads.append(h)
                    p = _plain(h.title)
                    ranked += [(k, len(t.heads), h.key) for k, ws in enumerate(_RANKS) if p in ws][:1]
        t.best = min(ranked)[2] if ranked else ""
    return out


def _insert(path: Path, line: int, title: str) -> bool:
    raw = path.read_bytes()
    text = raw.decode("utf-8-sig")
    lines = text.splitlines()
    m = re.match(r"^#{1,6}\s+(.+?)\s*$", lines[line]) if 0 <= line < len(lines) else None
    if not m or m.group(1) != title:
        return False
    end = next((i for i in range(line + 1, len(lines)) if re.match(r"^#{1,6}\s", lines[i])), len(lines))
    blank = next((i for i in range(line + 1, end) if lines[i].startswith("[要確認：この節の本文")), None)
    if blank is not None and _plain(title) in TITLES:       # 「位置図」の節のひな形の空欄は、位置図に置き換える
        lines[blank] = TOKEN
    else:
        while end > line + 1 and (not lines[end - 1].strip() or lines[end - 1].strip() == "<!-- pagebreak -->"):
            end -= 1
        lines[end:end] = ["", TOKEN]
        if end + 2 < len(lines) and lines[end + 2].strip():
            lines.insert(end + 2, "")
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_bytes((b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b"") + ("\n".join(lines) + "\n").encode("utf-8"))
    tmp.replace(path)
    return True


def place(project: Path, picks: dict[str, str] | None = None, only: list[Path] | None = None) -> tuple[list[str], list[str]]:
    """下書きに 〔位置図〕 を入れる。(入れたところ, 知らせること)。もう入っている書類には入れない。
    picks：書類の名前 → 節（Head.key。空なら入れない）。省くと、合う見出しのある書類すべて。only：この下書きだけ。"""
    done, notes = [], []
    for t in targets(project):
        if t.has or only is not None and not set(t.files) & set(only):
            continue
        key = t.best if picks is None else picks.get(t.name, "")
        if not key:
            if picks is None:
                notes.append(f"{t.name}：位置図を入れる節（業務箇所・業務概要など）が見つからない。節を選んで入れる")
            continue
        h = next((h for h in t.heads if h.key == key), None)
        f = next((f for f in t.files if h and f.name == h.file), None)
        if only is not None and f not in only:
            continue
        if f is None or not _insert(f, h.line, h.title):
            notes.append(f"{t.name}：下書きが書き換えられている。画面を開き直して選ぶ")
            continue
        done.append(f"{f.name}「{h.title}」")
    return done, notes


def missing(project: Path) -> list[str]:
    """位置図があるのに、まだ入れていない書類。"""
    return [t.name for t in targets(project) if not t.has] if current(project) else []
