"""図面データ（SXF の SFC・SFZ）の中身の確認（栃木県CAD製図基準運用ガイドライン 令和6年4月版）。

SFC はテキストの形式なので、レイヤの定義・文字列・線色の番号を読み取れる。
ガイドラインのうち、機械的に確かめられる事項だけを調べる（電子納品チェックシステムは SFC・SFZ の
レイヤ名称をチェックしない。ガイドライン 5-1（2））。
- 3-6 レイヤ名：責任主体（S・D・C・M）－図面オブジェクト（TTL・BGD など10種）－作図要素（4文字以下）－ユーザ定義、
  256バイト以下
- 3-4（3）禁則文字（機種依存文字）：丸囲み数字・ローマ数字・㍉㎡㈱ などを使っていないか
- 3-2 表題欄：工事名・図面名・作成年月日・縮尺・図面番号・会社名・事務所名の言葉があるか（目安）
線色・線種・文字の大きさ・データの欠落・紙図面との整合は SXF ブラウザで目視する（ガイドライン 5-1（1））。
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

CAD_GUIDE = "栃木県CAD製図基準運用ガイドライン（令和6年4月版）"
OBJECTS = {"TTL": "図枠", "BGD": "背景", "BMK": "基準", "STR": "主構造物", "BYP": "副構造物", "MTR": "材料表",
           "DCR": "説明、着色", "DOC": "文章", "SUV": "測量", "ORD": "発注用"}
LAYER_NAME = re.compile(r"^([SDCM])-(" + "|".join(OBJECTS) + r")(?:-([0-9A-Z]{1,4})(?:-(.+))?)?$")
LAYER_MAX = 256  # バイト（半角1・全角2）
# ガイドライン 3-4（3）に挙げる禁則文字（機種依存文字）
FORBIDDEN = ("①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
             "㍉㌔㌢㍍㌘㌧㌃㌶㍑㍗㌍㌦㌣㌫㍊㌻㎜㎝㎞㎎㎏㏄㎡〝〟№㏍℡"
             "㊤㊥㊦㊧㊨㈱㈲㈹㍾㍽㍼㍻≒≡∫∮∑√⊥∠∟⊿∵∩∪")
# 表題欄の項目（3-2）。工事名は業務委託では業務名と書くこともある
TITLE_ITEMS = (("工事名", ("工事名", "業務名", "委託名")), ("図面名", ("図面名",)), ("作成年月日", ("作成年月日",)),
               ("縮尺", ("縮尺", "尺度")), ("図面番号", ("図面番号",)), ("会社名", ("会社名",)), ("事務所名", ("事務所名",)))
# SXF の既定義色（番号 1〜16）。17 以降はユーザ定義色
COLOURS = ("黒", "赤", "緑", "青", "黄", "マゼンタ", "シアン", "白", "濃いピンク", "茶", "橙", "薄緑", "薄青", "ラベンダー",
           "薄灰", "濃灰")
# 定義のためのフィーチャ（最初の引数がレイヤ番号でないもの）
_DEFS = {"layer_feature", "pre_defined_font_feature", "user_defined_font_feature", "pre_defined_colour_feature",
         "user_defined_colour_feature", "width_feature", "text_font_feature", "drawing_sheet_feature", "sfig_org_feature",
         "composite_curve_org_feature", "drawing_attribute_feature", "attribute_feature"}
# 2番目の引数が線色の番号のフィーチャ
_COLOURED = {"line_feature", "polyline_feature", "circle_feature", "arc_feature", "ellipse_feature", "ellipse_arc_feature",
             "text_string_feature", "spline_feature", "clothoid_feature", "point_marker_feature", "linear_dim_feature",
             "curve_dim_feature", "angular_dim_feature", "radius_dim_feature", "diameter_dim_feature", "label_feature",
             "balloon_feature"}
_INSTANCE = re.compile(r"#\d+\s*=\s*([A-Za-z_]\w*)\s*\((.*)\)\s*;?\s*$", re.S)
_BLOCK = re.compile(r"/\*SXF(.*?)SXF\*/", re.S)


class CadError(ValueError):
    pass


@dataclass
class Layer:
    name: str
    count: int = 0
    colours: set[int] = field(default_factory=set)

    @property
    def valid(self) -> bool:
        return bool(LAYER_NAME.match(self.name)) and nbytes(self.name) <= LAYER_MAX


@dataclass
class Sfc:
    layers: list[Layer]
    texts: list[str]          # 文字列（text_string_feature などの文字）
    strings: list[str]        # すべての文字列の引数（禁則文字を調べる）
    encoding: str


def nbytes(s: str) -> int:
    return sum(1 if ord(c) < 0x80 or 0xFF61 <= ord(c) <= 0xFF9F else 2 for c in s)


def colour_name(n: int) -> str:
    return COLOURS[n - 1] if 1 <= n <= len(COLOURS) else f"ユーザ定義色{n}"


def _args(s: str) -> list[tuple[str, bool]]:
    """引数を (値, 文字列か) に分ける。文字列は '...'（'' は ' 1文字）。かっこの中は分けない。"""
    out, buf, depth, i, quoted = [], [], 0, 0, False
    while i < len(s):
        c = s[i]
        if c == "'":
            j, part = i + 1, []
            while j < len(s):
                if s[j] == "'":
                    if j + 1 < len(s) and s[j + 1] == "'":
                        part.append("'")
                        j += 2
                        continue
                    break
                part.append(s[j])
                j += 1
            if depth == 0 and not "".join(buf).strip():
                buf, quoted = list("".join(part)), True
            else:
                buf.append("'" + "".join(part) + "'")
            i = j + 1
            continue
        if c == "(":
            depth += 1
        elif c == ")":
            depth -= 1
        if c == "," and depth == 0:
            out.append(("".join(buf) if quoted else "".join(buf).strip(), quoted))
            buf, quoted = [], False
        else:
            if not (quoted and c.isspace()):
                buf.append(c)
        i += 1
    if buf or out:
        out.append(("".join(buf) if quoted else "".join(buf).strip(), quoted))
    return out


def _decode(data: bytes) -> tuple[str, str]:
    try:
        return data.decode("ascii"), "ascii"
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("cp932"), "Shift_JIS"
    except UnicodeDecodeError:
        raise CadError("文字コードを読み取れません（SFC は Shift_JIS）") from None


def read_bytes(path: Path) -> bytes:
    if path.suffix.lower() == ".sfz":
        try:
            with zipfile.ZipFile(path) as z:
                names = [n for n in z.namelist() if n.lower().endswith(".sfc")]
                if not names:
                    raise CadError("SFZ の中に SFC がありません")
                return z.read(names[0])
        except zipfile.BadZipFile:
            raise CadError("SFZ（SFC を ZIP で圧縮したもの）として開けません") from None
    return path.read_bytes()


def parse(path: Path) -> Sfc:
    text, enc = _decode(read_bytes(path))
    if "ISO-10303-21" not in text[:200] or "/*SXF" not in text:
        raise CadError("SFC（SXF の簡易形式）として読めません")
    layers: list[Layer] = []
    texts, strings = [], []
    for block in _BLOCK.findall(text):
        m = _INSTANCE.search(block.strip())
        if not m:
            continue
        name, args = m.group(1).lower(), _args(m.group(2))
        if name == "layer_feature":
            layers.append(Layer(args[0][0] if args else ""))
            continue
        strings += [v for v, q in args if q and v]
        if name in _DEFS or not args or not args[0][0].isdigit():
            continue
        n = int(args[0][0])
        if 1 <= n <= len(layers):
            layers[n - 1].count += 1
            if name in _COLOURED and len(args) > 1 and args[1][0].isdigit():
                layers[n - 1].colours.add(int(args[1][0]))
        if name == "text_string_feature" and len(args) > 3:
            texts.append(args[3][0])
        elif name in ("label_feature", "balloon_feature") or name.endswith("_dim_feature"):
            texts += [v for v, q in args if q and v]
    return Sfc(layers, texts, strings, enc)


def _plain(s: str) -> str:
    return re.sub(r"[\s　]", "", s)


def check(rel: str, path: Path, led: dict | None = None) -> tuple[list[tuple[str, str, str]], Sfc | None]:
    """1つの図面の確認。[(結果, 内容, 根拠)] と読み取ったデータを返す（結果は OK・要修正・要確認）。"""
    led = led or {}
    out: list[tuple[str, str, str]] = []
    try:
        sfc = parse(path)
    except (CadError, OSError) as e:
        return [("要修正", f"{e}。SXF Ver3.1 の SFC・SFZ に変換し、SXF ブラウザで確かめる", f"{CAD_GUIDE} 3-1（p.1）")], None
    if sfc.encoding == "utf-8":
        out.append(("要確認", "文字コードが Shift_JIS ではありません（UTF-8）。ほかの CAD で文字化けしないか SXF ブラウザで確かめる",
                    f"{CAD_GUIDE} 5-1（1）（p.13）"))
    basis = f"{CAD_GUIDE} 3-6（p.6）"
    if not sfc.layers:
        out.append(("要修正", "レイヤの定義がありません", basis))
    bad = [ly.name for ly in sfc.layers if not ly.valid]
    if bad:
        out.append(("要修正", f"レイヤ名が規則に合いません {len(bad)}個：" + "、".join(f"「{n}」" for n in bad[:6])
                    + ("ほか" if len(bad) > 6 else "")
                    + "（責任主体 S・D・C・M－図面オブジェクト TTL・BGD・BMK・STR・BYP・MTR・DCR・DOC・SUV・ORD"
                      "－作図要素（半角英数大文字4文字以下）－ユーザ定義。256バイト以下）", basis))
    kind = str(led.get("業務区分") or "")
    names = [LAYER_NAME.match(ly.name) for ly in sfc.layers]
    ord_ = sorted({m.group(0) for m in names if m and m.group(2) == "ORD"})
    if ord_:
        out.append(("要確認", "発注用（ORD）のレイヤは発注図のみで使える：" + "、".join(ord_[:6]), basis))
    if kind == "設計":
        other = sorted({m.group(0) for m in names if m and m.group(1) in "CM"})
        if other:
            out.append(("要確認", "設計の図面に責任主体 C（施工）・M（維持管理）のレイヤがあります：" + "、".join(other[:6])
                        + "（設計は D、測量成果をそのまま使うレイヤは S）", basis))
    if sfc.layers and not any(m and m.group(2) == "TTL" for m in names):
        out.append(("要確認", "図枠・表題欄のレイヤ（TTL）が見当たりません", basis))

    basis = f"{CAD_GUIDE} 3-4（3）（p.4）"
    found = sorted({c for s in sfc.strings for c in s if c in FORBIDDEN}, key=FORBIDDEN.index)
    if found:
        where = [s for s in sfc.strings if any(c in FORBIDDEN for c in s)]
        out.append(("要修正", "禁則文字（機種依存文字）を使っています：" + "".join(found) + "（例："
                    + "、".join(f"「{s[:20]}」" for s in where[:3]) + "）。製図に用いる文字に類似した文字にする（例 ㎡→m2）", basis))

    basis = f"{CAD_GUIDE} 3-2（p.2）"
    joined = _plain("".join(sfc.texts or sfc.strings))
    if joined:
        missing = [item for item, words in TITLE_ITEMS if not any(w in joined for w in words)]
        if missing:
            out.append(("要確認", "表題欄の項目の言葉が見当たりません：" + "、".join(missing)
                        + "（工事名は2段書きで路河川名・箇所名もあわせて記入。会社名は作成責任者の会社名）", basis))
        name = _plain(str(led.get("業務名") or ""))
        if name and name not in joined:
            out.append(("要確認", f"表題欄の工事名に業務台帳の業務名「{led.get('業務名')}」が見当たりません", basis))
        m = re.match(r"^[^-]{8}-(.+)\.(SFC|SFZ)$", path.name, re.I)
        if m and _plain(m.group(1)) not in joined:
            out.append(("要確認", f"ファイル名のユーザ定義領域「{m.group(1)}」が図面の文字に見当たりません"
                        "（原則として表題欄の図面名を入れる）", f"{CAD_GUIDE} 3-5（p.5）"))
    else:
        out.append(("要確認", "文字がありません（表題欄を確かめる）", basis))
    if not any(s == "要修正" for s, _, _ in out):
        out.append(("OK", f"レイヤ {len(sfc.layers)}個・文字 {len(sfc.texts)}個を読み取り、レイヤ名・禁則文字・表題欄の言葉を確かめた。"
                    "線色・線種・文字の大きさ・データの欠落・紙図面との整合は SXF ブラウザで目視する", f"{CAD_GUIDE} 5-1（p.13）"))
    return out, sfc


# 縮尺の文字（S=1:500、縮尺 1/500、V=1:100 H=1:500 など）。文字列全体が縮尺の書き方のものだけを見る
# （法勾配 1:1.5 などを拾わないよう、分母は 5 以上の整数）
_SCALE = re.compile(r"(?:(V|H)\s*=?\s*)?1\s*[:/]\s*(\d[\d,]*)")
_SCALE_ONLY = re.compile(r"^(?:(?:縮尺|尺度|S|V|H)?\s*[=:]?\s*1\s*[:/]\s*\d[\d,]*\s*[,、]?\s*)+$")


def scales(sfc: Sfc) -> list[tuple[str, int]]:
    """図面の文字から縮尺を読む。[(V・H・空, 分母)]（重なりは除く、出てきた順）。"""
    import unicodedata
    out: list[tuple[str, int]] = []
    for t in sfc.texts:
        s = re.sub(r"[\s　]", "", unicodedata.normalize("NFKC", t)).upper()
        if not _SCALE_ONLY.match(s):
            continue
        for vh, n in _SCALE.findall(s):
            d = int(n.replace(",", ""))
            if d >= 5 and (vh, d) not in out:
                out.append((vh, d))
    return out


def scale_text(items: list[tuple[str, int]]) -> str:
    return "、".join(f"{vh}={'1:'}{d}" if vh else f"1:{d}" for vh, d in items)


def allowed_scales(spec: str) -> list[tuple[str, int, int]]:
    """成果品一覧表の縮尺（1:50～1:100、V=1:100 H=1:500、1:500 または 1:1000 など）を [(V・H・空, 下限, 上限)] にする。
    適宜・－ などで縮尺の定めがなければ空。"""
    import unicodedata
    s = unicodedata.normalize("NFKC", spec or "").replace(",", "").replace("~", "～")
    out = []
    for vh, a, b in re.findall(r"(?:(V|H)\s*=\s*)?1:(\d+)(?:\s*～\s*(?:1:)?(\d+))?", s):
        lo, hi = int(a), int(b or a)
        out.append((vh, min(lo, hi), max(lo, hi)))
    return out


def scale_fits(items: list[tuple[str, int]], spec: str) -> list[tuple[str, int]]:
    """表の縮尺の範囲に入らない縮尺。範囲の定めがなければ空。"""
    rng = allowed_scales(spec)
    if not rng:
        return []
    bad = []
    for vh, d in items:
        cand = [r for r in rng if r[0] in (vh, "")] or rng
        if not any(lo <= d <= hi for _, lo, hi in cand):
            bad.append((vh, d))
    return bad
