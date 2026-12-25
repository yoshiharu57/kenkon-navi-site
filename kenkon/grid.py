"""ページの絵から、罫線で区切った表のマスを見つける（文字のある PDF・スキャンのどちらも同じ見方で読むため）。

横の罫線（ページの幅の4割より長い線）を縦に並べ、その間を縦の罫線がつないでいるところを1つの表とみる。
点線は区切りとみない（栃木県の数量総括表の「工事区分・工種・種別・細別」の列の中にある字下げの目印）。
"""

from __future__ import annotations

import statistics
from dataclasses import dataclass

from PIL import Image

DARK = 150            # これより暗い点を黒とみる


@dataclass
class Grid:
    """表の罫線の位置（画像の点。線の始まりと終わり）。スキャンは少しゆがむので、縦の線は行ごとに持つ。"""
    ys: list[tuple[int, int]]                    # 横の線
    xs: list[list[tuple[int, int]]]              # 行ごとの縦の線

    @property
    def box(self) -> tuple[int, int, int, int]:
        return (min(r[0][0] for r in self.xs), self.ys[0][0], max(r[-1][1] for r in self.xs) + 1, self.ys[-1][1] + 1)

    @property
    def rows(self) -> int:
        return len(self.ys) - 1

    @property
    def cols(self) -> int:
        return len(self.xs[0]) - 1

    def cell(self, row: int, col: int) -> tuple[int, int, int, int]:
        x = self.xs[row]
        return x[col][1] + 1, self.ys[row][1] + 1, x[col + 1][0], self.ys[row + 1][0]


def black(im: Image.Image) -> Image.Image:
    """黒い点を 255、ほかを 0 にした絵。"""
    return im.convert("L").point(lambda v: 255 if v < DARK else 0)


def _means(im: Image.Image, axis: str) -> list[int]:
    size = (1, im.height) if axis == "y" else (im.width, 1)
    return list(im.resize(size, Image.BOX).tobytes())


def _runs(values: list[int], least: float, gap: int) -> list[tuple[int, int]]:
    """least（0〜1）より黒い並び。gap 点までの切れ目はつなぐ。"""
    out: list[tuple[int, int]] = []
    for i, v in enumerate(values):
        if v >= least * 255:
            if out and i - out[-1][1] <= gap:
                out[-1] = (out[-1][0], i)
            else:
                out.append((i, i))
    return out


def skew(im: Image.Image) -> float:
    """スキャンの傾き（度。±1.5度まで）。横の線・行がいちばんそろう向き。"""
    small = black(im)
    small.thumbnail((1400, 1400), Image.BOX)

    def score(step: int) -> int:
        rows = _means(small.rotate(step / 10, Image.BILINEAR) if step else small, "y")
        return sum((a - b) ** 2 for a, b in zip(rows, rows[1:]))

    seen = {0: score(0) * 1.02}                   # ほとんど変わらなければ回さない
    for s in range(-15, 16, 5):
        seen.setdefault(s, score(s))
    near = max(seen, key=seen.get)
    for s in range(near - 4, near + 5):
        seen.setdefault(s, score(s))
    return max(seen, key=seen.get) / 10


def straight(im: Image.Image) -> Image.Image:
    angle = skew(im)
    return im.rotate(angle, Image.BICUBIC, fillcolor=255 if im.mode == "L" else "white") if abs(angle) >= 0.1 else im


def _verticals(ink: Image.Image, top: tuple[int, int], bottom: tuple[int, int]) -> list[tuple[int, int]]:
    if bottom[0] - top[1] < 12:
        return []
    band = ink.crop((0, top[1] + 1, ink.width, bottom[0]))
    return [r for r in _runs(_means(band, "x"), 0.8, max(2, ink.width // 700)) if r[1] - r[0] <= ink.width // 100]


def tables(im: Image.Image, rows: int = 3, cols: int = 3) -> list[Grid]:
    """罫線の表。rows・cols はマスの数の下限（枠だけの図を除く）。"""
    ink = black(im)
    w, h = ink.size
    lines = [r for r in _runs(_means(ink, "y"), 0.4, max(2, h // 700)) if r[1] - r[0] <= h // 100]
    out, i, near = [], 0, w // 60
    while i < len(lines) - 1:
        band = [_verticals(ink, lines[i], lines[i + 1])]
        j = i + 1
        while len(band[0]) >= 2 and j < len(lines) - 1:
            more = _verticals(ink, lines[j], lines[j + 1])
            if len(more) < 2 or abs(more[0][0] - band[-1][0][0]) > near or abs(more[-1][1] - band[-1][-1][1]) > near:
                break
            band.append(more)
            j += 1
        if len(band) >= rows and (g := _columns(lines[i:j + 1], band, near)) and g.cols >= cols:
            out.append(g)
        i = j
    return out


def _columns(ys: list[tuple[int, int]], band: list[list[tuple[int, int]]], near: int) -> Grid | None:
    """行の半分より多くにある縦の線を、表の列の区切りとする。"""
    groups: list[list[tuple[int, int, int]]] = []           # （行, 始まり, 終わり）
    for row, found in enumerate(band):
        for a, b in found:
            g = min(groups, key=lambda g: abs(g[-1][1] - a), default=None)
            if g is not None and abs(g[-1][1] - a) <= near and g[-1][0] != row:
                g.append((row, a, b))
            else:
                groups.append([(row, a, b)])
    keep = sorted((g for g in groups if len(g) > len(band) / 2), key=lambda g: g[0][1])
    if len(keep) < 2:
        return None
    xs = []
    for row in range(len(band)):
        line = []
        for g in keep:
            here = next(((a, b) for r, a, b in g if r == row), None)
            line.append(here or (int(statistics.median(a for _, a, _ in g)), int(statistics.median(b for _, _, b in g))))
        if any(line[k + 1][0] <= line[k][1] for k in range(len(line) - 1)):
            return None
        xs.append(line)
    return Grid(ys, xs)


def without_lines(im: Image.Image, g: Grid, pad: int = 3) -> Image.Image:
    """罫線を白く塗った絵（位置は元のまま）。"""
    out = _without_dots(im, g)
    white = 255 if im.mode == "L" else (255, 255, 255)
    for row, line in enumerate(g.xs):
        for a, b in line:
            out.paste(white, (max(0, a - pad), g.ys[row][0], b + pad + 1, g.ys[row + 1][1] + 1))
    for a, b in g.ys:
        out.paste(white, (max(0, g.box[0] - pad), max(0, a - pad), g.box[2] + pad, b + pad + 1))
    return out


def _without_dots(im: Image.Image, g: Grid) -> Image.Image:
    """マスの中の縦の点線を消す。点の左右が白いところだけ消し、点線に重なった文字は残す。"""
    out, whole = im.copy(), black(im)
    white = 255 if im.mode == "L" else (255, 255, 255)
    for row in range(g.rows):
        top, bottom = g.ys[row][1] + 4, g.ys[row + 1][0] - 3
        x0, x1 = g.xs[row][0][1] + 6, g.xs[row][-1][0] - 6
        if bottom - top < 20 or x1 <= x0:
            continue
        band = whole.crop((x0, top, x1, bottom))
        means = _means(band, "x")
        for a, b in _runs(means, 0.25, 1):
            high = max(means[a:b + 1])
            side = means[max(0, a - 12):max(0, a - 3)] + means[b + 4:b + 13]
            if b - a > 4 or a < 4 or band.width - b < 5 or high > 0.8 * 255 or not side or max(side) * 2 > high:
                continue
            left, right = (band.crop((c, 0, c + 2, band.height)).resize((1, band.height), Image.BOX).tobytes() for c in (a - 3, b + 2))
            for y in range(band.height):
                if not left[y] and not right[y]:
                    out.paste(white, (x0 + a - 1, top + y, x0 + b + 2, top + y + 1))
    return out
