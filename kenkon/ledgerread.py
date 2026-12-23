"""設計書・特記仕様書・契約書の文字から、業務台帳に入れる値の候補を読み取る（読み取った場所つき）。

`input/_text/` の文字（`extract` で取り出したもの）を条ごとに分け、業務名・業務番号・業務箇所・履行期間・業務内容・打合せ・
適用基準・貸与資料・成果品などの候補を、資料名・ページ・条と並べる。書いてあるとおりに写すだけで、推測で補わない。
業務台帳は書き換えない。どれを使うかは技術者が資料と見比べて決める（画面では「欄に入れる」を押し、保存して初めて変わる）。
すでに台帳に書いてあれば、読み取った値と同じか違うかも示す（写し間違いの見直し）。
設計書の数量総括表は表の列にそって読み（qtytable.py）、業務内容の候補にする。
文字のないスキャンのページは、ocr.py で読み取ってあればその文字を使う（読み違いがあるので注意をつける）。言葉と形だけで拾うので、拾えないもの・余分なものがある。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from . import ocr, pdftext, qtytable, references

SAME, DIFF, BLANK = "同じ", "違う", "空欄"
# 台帳の欄の順（画面の並びと同じ）。値の形：文字／行の並び／業務内容の表
FIELDS = ("業務番号", "業務名", "発注者", "業務箇所", "契約日", "契約金額", "着手", "完了", "業務内容", "適用基準",
          "打合せ回数", "打合せ時期", "貸与資料", "成果品", "特記事項")
LISTS = ("適用基準", "打合せ時期", "貸与資料", "成果品", "特記事項")
_SOURCE = {"着手": "履行期間", "完了": "履行期間", "打合せ回数": "打合せ", "打合せ時期": "打合せ"}   # 出典に書く項目の名前


@dataclass
class Candidate:
    field: str
    value: object                 # 文字・数・行の並び・業務内容の行（項目・数量・単位・備考）の並び
    source: str                   # 「特記仕様書 p.1 第5条」
    file: str = ""                # input/ からの場所（画面でそのページを開く）
    page: int = 1
    note: str = ""                # 気をつけること
    state: str = BLANK            # いまの台帳の欄（空欄・同じ・違う）
    now: str = ""                 # いまの台帳の値（違うときに見せる）

    @property
    def key(self) -> str:
        return _SOURCE.get(self.field, self.field)

    @property
    def lines(self) -> list[str]:
        """見せるための行。"""
        return show(self.field, self.value)


@dataclass
class Result:
    items: list[Candidate] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    files: list[str] = field(default_factory=list)   # 読んだ資料


@dataclass
class _Section:
    label: str                    # 「第5条」「3」「第3章」（前書きは空）
    title: str
    page: int
    lines: list[tuple[int, str]] = field(default_factory=list)
    chapter: str = ""

    @property
    def text(self) -> str:
        return _join([x for _, x in self.lines])


def _n(t: str) -> str:
    return unicodedata.normalize("NFKC", t)


def _join(lines: list[str]) -> str:
    return "".join(x.strip() for x in lines)


def _tidy(t: str) -> str:
    """PDF の文字の余分な空白を詰める（「その 24（」→「その24（」、点線は空白に）。文字は変えない。"""
    t = re.sub(r"[.．…・]{3,}|…+", " ", t)
    t = re.sub(r"(?<=その)\s+(?=[0-9０-９])", "", t)
    t = re.sub(r"\s+(?=[）)」])|(?<=[（(「])\s+", "", t)
    t = re.sub(r"(?<=[0-9０-９])\s+(?=[部式枚箇年月日版回])|(?<=[年第成和])\s+(?=[0-9０-９])", "", t)
    return re.sub(r"[\s　]+", " ", t).strip()


def show(name: str, value) -> list[str]:
    if name == "業務内容":
        return [" ".join(str(x) for x in (r["項目"], "" if r["数量"] is None else r["数量"], r["単位"], f"（{r['備考']}）" if r["備考"] else "") if x != "")
                for r in value or [] if any(v not in (None, "") for v in r.values())]
    if isinstance(value, (list, tuple)):
        return [str(x) for x in value if str(x).strip()]
    if name == "契約金額" and isinstance(value, (int, float)):
        return [f"{value:,}"]
    return [str(value)] if value not in (None, "") else []


# ---- 資料をページと条に分ける ----
_PAGE = re.compile(r"^===== (?P<name>.+) p\.(?P<no>\d+) =====$")
_FOOT = re.compile(r"^\s*(?:【\s*[0-9０-９]{3}\s*[-－ー]\s*[0-9０-９]{5,6}\s*】|[-－]?\s*[0-9０-９]{1,3}\s*[-－]?)\s*$")
_ART = re.compile(r"^\s*第\s*(?P<no>[0-9０-９一二三四五六七八九十]+)\s*条(?P<rest>.*)$")
_CHAP = re.compile(r"^\s*第\s*(?P<no>[0-9０-９一二三四五六七八九十]+)\s*章[\s　]*(?P<rest>.*)$")
_CAPTION = re.compile(r"^\s*[（(](?P<t>[^）)、。]{2,20})[）)]\s*$")
_PLAIN = re.compile(r"^\s*(?P<no>[0-9０-９]{1,2})[.．\s　]+(?P<t>[^\s　、。（(0-9０-９][^、。]{1,14}?)\s*$")


def _pages(text: str) -> list[tuple[int, str]]:
    """（ページ, 行）の並び。欄外の契約番号・ページ番号の行は除く。"""
    out, no = [], 1
    for ln in ocr.without_head(text).splitlines():
        if m := _PAGE.match(ln):
            no = int(m.group("no"))
            if no > MAX_PAGES:
                break
        elif ln.strip() and not _FOOT.match(ln):
            out.append((no, ln.rstrip()))
    return out


def _sections(rows: list[tuple[int, str]]) -> list[_Section]:
    plain = not any(_ART.match(x) for _, x in rows)
    out, chapter, caption, before = [_Section("", "", rows[0][0] if rows else 1)], "", "", 0
    for page, ln in rows:
        if m := _CHAP.match(ln):
            chapter = re.sub(r"\s", "", m.group("rest"))
            out.append(_Section(f"第{references._num(m.group('no'))}章", chapter, page, chapter=chapter))
            caption = ""
            continue
        m = _ART.match(ln)
        if m and not re.match(r"\s*(?:第|の|に|及び|、|（[0-9０-９])", m.group("rest")):   # 「第1112条に…」のような文の途中は除く
            rest = m.group("rest").strip()
            title = caption
            if t := re.match(r"^[（(]\s*(?P<t>[^）)]{1,24})[）)]\s*(?P<r>.*)$", rest):
                title, rest = t.group("t"), t.group("r")
            elif not caption and rest and len(rest) <= 24 and not re.search(r"[。、]", rest):
                title, rest = rest, ""
            if caption and title == caption and len(out[-1].lines) and _CAPTION.match(out[-1].lines[-1][1]):
                out[-1].lines.pop()          # 見出しの行は、前の条のものではない
            out.append(_Section(f"第{references._num(m.group('no'))}条", re.sub(r"\s", "", title), page, chapter=chapter))
            if rest:
                out[-1].lines.append((page, rest))
            caption = ""
            continue
        if m := _CAPTION.match(ln):      # 条の前の行の見出し「（業務内容）」。次の行が条でなければ、ただの行
            caption = re.sub(r"\s", "", m.group("t"))
        else:
            caption = ""
            if plain and (m := _PLAIN.match(ln)) and references._num(m.group("no")) == before + 1 and _known(m.group("t")):
                before += 1
                out.append(_Section(str(before), re.sub(r"\s", "", m.group("t")), page))
                continue
        out[-1].lines.append((page, ln))
    return out


_KNOWN = re.compile("適用|定義|総則|目的|内容|箇所|場所|範囲|期間|打合せ|打ち合わせ|成果|貸与|カルテ|TECRIS|テクリス|その他|疑義|基準|資格|技術者|照査")


def _known(title: str) -> bool:
    return bool(_KNOWN.search(_n(title)))


# ---- 項目ごとの読み取り ----
_LEAD = re.compile(r"^\s*(?:[（(][0-9０-９]{1,2}[）)]|[0-9０-９]{1,2}[)）.．]|[0-9０-９]{1,2}(?=[\s　])|[①-⑳]|[・･○◯●■□◆◇※])[\s　]*")
_BULLET = re.compile(r"^\s*(?:[（(][0-9０-９]{1,2}[）)]|[0-9０-９]{1,2}[)）.．]|[0-9０-９]{1,2}(?=[\s　]\D)|[①-⑳]|[・･○◯●■□◆◇])[\s　]*")
_UNIT = r"km2|km|m2|m3|ha|m|t|橋|基|箇所|か所|ヶ所|業務|式|件|回|本|日|断面|地点|路線|工区|枚|部"
_QTY = re.compile(rf"(?:[\s　]+|(?<=[^\s0-9]))(?:[LＬ]\s*[=＝]\s*)?(?P<n>[0-9][0-9,]*(?:\.[0-9]+)?)\s*(?P<u>{_UNIT})(?P<rest>\s*【[^】]*】)?\s*$")
_WAREKI = r"(?P<{0}e>令和|平成)\s*(?P<{0}y>元|[0-9]{{1,2}})\s*年\s*(?P<{0}m>[0-9]{{1,2}})\s*月\s*(?P<{0}d>[0-9]{{1,2}})\s*日"
_D1, _D2 = _WAREKI.format("a"), _WAREKI.format("b")


def _date(m: re.Match, k: str) -> str:
    y = 1 if m.group(k + "y") == "元" else int(m.group(k + "y"))
    try:
        return date((2018 if m.group(k + "e") == "令和" else 1988) + y, int(m.group(k + "m")), int(m.group(k + "d"))).isoformat()
    except ValueError:
        return ""


def _name(t: str) -> str:
    """文の中の業務名（「…業務委託 ○○線その３１（快安道補）」。その番号がなければかっこの中・行の全体）。"""
    t = re.sub(r"[\s　]+", " ", t)
    m = (re.search(r"[^\s「」【】『』、。]*業務委託\s*[^「」【】『』、。]{0,40}?その\s*[0-9０-９]+(?:\s*[（(][^（）()、。]{1,16}[）)])?", t)
         or re.search(r"(?<=[「『【])[^「」『』【】、。]{0,60}業務(?:委託)?[^「」『』【】、。]{0,40}(?=[」』】])", t))
    if not m or "仕様" in m.group(0):
        return ""
    name = re.sub(r"^.*?(?:における|において|とする|である|は、)(?=.*業務委託)", "", m.group(0))
    return _tidy(name)


_ROAD = re.compile(r"(?:一般国道|主要地方道|一般県道|県道|市道|町道|都市計画道路)\s?[^\s、。「」（）()のはにをが]{1,14}?(?:線|号)"
                   r"|(?:一級河川|二級河川|準用河川|普通河川|砂防河川)\s?[^\s、。「」（）()のはにをが]{1,10}?(?:川(?:（[^（）]{1,6}）)?|沢)")
_TOWN = re.compile(r"(?<![一-龥])(?!都市|号)[一-龥々ヶ]{1,4}[市町村][^\s、。「」（）()［］\[\]にをのはでがと]{1,12}|(?<=[のるは川線号])[一-龥々ヶ]{2,4}[市町村][^\s、。「」（）()［］\[\]にをのはでがと]{1,12}")


def _place(sections: list[_Section], name: str) -> tuple[str, _Section, int, str] | None:
    for s in sections:
        if re.search(r"対象地|業務箇所|業務場所|委託箇所|履行場所|施工箇所|業務範囲|業務位置", s.title):
            got = []
            for page, x in s.lines:
                x = _tidy(re.sub(r"(?<=[0-9０-９])\s+(?=号)", "", x))
                if not x or re.search(r"による|別紙|とする|。", x):
                    break
                got.append((page, x))
                if len(got) == 2:
                    break
            if got:
                return re.sub(r"[（(]位置図参照[）)]", "", " ".join(x for _, x in got)).strip(), s, got[0][0], ""
    head = sections[0]                                  # 表題の業務名の次の行（「上三川町しらさぎ」）
    for (p, a), (q, b) in zip(head.lines, head.lines[1:]):
        if name and _key(name) in _key(a) and len(b.strip()) <= 40 and re.search(r"[市町村川線号]", b) and not re.search(r"仕様書|業務|[。、]", re.sub(r"\s", "", b)):
            return _tidy(b), head, q, ""
    road = town = None                                  # 適用範囲・目的・対象河川の文の中の、路線・河川の名前と市町村
    for s in sorted((s for s in sections if re.search(r"目的|対象|適用|総則", s.title)), key=lambda s: "目的" not in s.title and "対象" not in s.title):
        t = re.sub(r"[\s　]+", " ", s.text)
        if name:
            t = t.replace(name, "")
        if not road and (m := _ROAD.search(t)):
            road = (m.group(0), s)
        if not town and (m := _TOWN.search(t)):
            town = (re.sub(r"(?:地[内先])?(?:にお|に係).*$|工区$", "", m.group(0)), s)
    if road or town:
        return " ".join(_tidy(x[0]) for x in (road, town) if x), (road or town)[1], (road or town)[1].page, "文の中から拾った目安。箇所の書き方は契約書・設計書で確かめる"
    return None


_CIRCLE = {c: i for i, c in enumerate("①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳", 1)}


def _numbered(x: str) -> tuple[str, int, str] | None:
    """（番号の形, 番号, 残りの文字）。「（１）」「１ 」「１）」「①」「○」「ア．」。"""
    for kind, pat in (("(1)", r"^\s*[（(]\s*([0-9０-９]{1,2})\s*[）)]"), ("1)", r"^\s*([0-9０-９]{1,2})\s*[）)]"),
                      ("1", r"^\s*([0-9０-９]{1,2})(?:[.．]|(?=[\s　]))")):
        if m := re.match(pat, x):
            return kind, references._num(m.group(1)), x[m.end():].strip()
    s = x.strip()
    if s[:1] in _CIRCLE:
        return "①", _CIRCLE[s[0]], s[1:].strip()
    if s[:1] and s[0] in "○◯●■□◆◇":
        return "○", 0, s[1:].strip()
    return None


def _tight(x: str) -> tuple[str, int, str] | None:
    """番号のあとの空白が落ちた行（「１橋梁詳細設計 １橋」）。「１箇所」「２名で行う」のような数と単位は番号とみない。"""
    m = re.match(r"^\s*([0-9０-９]{1,2})(?=[一-龥ァ-ヶ])(?!橋(?!梁)|基(?!本|礎)|本(?!体)|地点|地区|点(?!検)|断面|[年月日回部式件枚箇号級種社者名案人ヶ])", x)
    body = x[m.end():].strip() if m else ""
    return ("1", references._num(m.group(1)), body) if body and _work_row(body) and not re.search("[をにではが]", body) else None


def _work_row(t: str) -> dict | None:
    """「橋梁詳細設計   １橋」→ 項目・数量・単位。文は None。"""
    body = _n(t).replace("㎡", "m2").strip()
    qty = _QTY.search(body)
    title, note = body, ""
    if qty:
        title, note = body[:qty.start()], (qty.group("rest") or "").strip(" 【】")
    title = re.sub(r"\s+", "", re.sub(r"\s*[LＬ]\s*=.*$", "", title)) if len(title) <= 24 else title
    title = title.rstrip("：:")
    if not 2 <= len(title) <= 24 or re.search(r"[、。]", re.sub(r"^平面、", "", title)) or not re.match(r"[一-龥ぁ-んァ-ヶA-Za-zＰＣ]", title):
        return None
    num = None
    if qty:
        num = float(qty.group("n").replace(",", ""))
        num = int(num) if num == int(num) else num
    orig = re.split(r"[\s　]*(?:[LＬ]\s*[=＝]|[0-9０-９,.]+\s*\S{1,3}(?:【[^】]*】)?\s*$)", t.strip())[0] if qty else t.strip()
    return {"項目": re.sub(r"[\s　]+", "", orig) or title, "数量": num, "単位": qty.group("u").replace("か所", "箇所").replace("ヶ所", "箇所") if qty else "", "備考": note}


_SKIP_WORK = re.compile("打合せ協議|打ち合わせ協議|^協議打合せ|^打合せ$|^その他")
_BOX = re.compile("^(?:設計|業務の?|作業の?|調査)内容$|^業務項目$")      # 中に項目を並べるための見出し


def _work(sections: list[_Section]) -> list[tuple[list[dict], _Section, int]]:
    out = []
    inside = [s for s in sections if s.label.endswith("条") and "業務内容" in s.chapter]
    if inside:                              # 「第２章 業務内容」の中の各条の題名
        rows = [r for s in inside if (r := _work_row(s.title)) and not re.search("既存資料|貸与|打合せ", s.title)]
        if rows:
            return [(rows, _Section(f"第2章（{inside[0].chapter}）".replace("第2章", _chapter_no(sections, inside[0])), "", inside[0].page), inside[0].page)]
    for s in sections:
        if not re.search(r"業務の?内容|業務項目|作業内容", s.title):
            continue
        rows, top, last, header, boxed, page = [], "", 0, True, "", s.page
        for p, x in s.lines:
            if re.match(r"^\s*[【○◯■□]", x) and not _numbered(x):
                header = True
                continue
            got = _numbered(x) or _tight(x)
            if not got:
                continue
            kind, no, body = got
            if boxed and kind != top and not rows:          # 「１ 設計内容」の中の「１）砂防堰堤 １基」
                top, last = kind, 0
            if not top:
                row = _work_row(body)
                if row and _BOX.match(row["項目"]):
                    top, boxed, last = kind, row["項目"], no
                    continue
                if not row or no > 1:                      # 「２ 共通仕様書第○条に基づき…」のような文は項目でない
                    continue
                top = kind
            if boxed and kind != top and rows:
                break
            if kind != top or (kind != "○" and no != last + 1 and not (no == 1 and header)):
                if kind == top and no == 1 and rows:
                    break                                   # 番号が振り直された：書く事項の説明などに移った
                continue
            last, header = no, False
            row = _work_row(body)
            if row and not _SKIP_WORK.search(row["項目"]):
                page = page if rows else p
                rows.append(row)
        if rows:
            out.append((rows, s, page))
    return out


def _chapter_no(sections: list[_Section], s: _Section) -> str:
    return next((x.label for x in sections if x.label.endswith("章") and x.title == s.chapter), "")


_BASIS = re.compile(r"[「『](?P<q>[^「」『』]{3,60}(?:基準書?(?:[（(]案[）)])?|要領|マニュアル(?:[（(]案[）)])?|手引き?|ガイドライン|指針|示方書|仕様書|解説)[^「」『』]{0,16})(?=[」』]|[（(]\s*以下)"
                    r"|(?P<g>栃木県[^\s、。「」]{2,20}(?:手引き|要領|マニュアル|ガイドライン))"
                    r"|(?P<p>(?:栃木県[^\s、。「」]{0,8}\s*)?業務委託(?:作業)?共通仕様書(?:\s*[（(][^（）()]*(?:[（(][^（）()]*[）)][^（）()]*)?[）)])?)")


def _basis(rows: list[tuple[int, str]]) -> list[tuple[str, int]]:
    """（基準の名前, 初めて出てくるページ）。"""
    out: dict[str, tuple[str, int]] = {}
    by_page: dict[int, list[str]] = {}
    for p, x in rows:
        by_page.setdefault(p, []).append(x)
    for p, xs in by_page.items():
        for m in _BASIS.finditer(_join(xs)):
            t = _tidy(m.group("q") or m.group("g") or m.group("p"))
            t = re.sub(r"[（(]\s*以下.*$", "", t).strip()
            if "特記仕様書" in t or re.search(r"別添|登録|本業務", t):
                continue
            core = re.sub(r"\s|栃木県|県土整備部|作業", "", _n(t)).split("(")[0]
            if core not in out or ("(" in _n(t) and "(" not in _n(out[core][0]) and re.search("[0-9]年", _n(t))):
                out[core] = (t, out.get(core, ("", p))[1])
    return list(out.values())


def _meetings(sections: list[_Section]) -> tuple[int | None, list[str], _Section, int, str] | None:
    for s in sections:
        lines = s.lines
        if not re.search(r"打合せ|打ち合わせ|^協議等?$|連絡", s.title) or "関係機関" in s.title:
            # 業務内容の条の中の「（５）打合せ協議」
            at = next((i for i, (_, x) in enumerate(lines) if _numbered(x) and re.search("^(?:打合せ|打ち合わせ|協議打合せ)", _numbered(x)[2])
                       and "関係" not in x and len(x.strip()) < 16), None)
            if at is None:
                continue
            lines = lines[at + 1:at + 6]
        t = re.sub(r"[\s　]", "", _n(_join([x for _, x in lines])))
        t = t.replace("打ち合わせ", "打合せ")
        total = re.search(r"(?<!設)計([0-9]+)回", t)
        first = re.search(r"(?:業務)?(?:着手|開始)(?:時点?|時)", t)
        mid = re.search(r"中間(?:打合せ|時|時点)?[はに]?[（(]?[^0-9。]{0,10}?([0-9]+)回|中間時[（(]([0-9]+)回", t)
        after = t[mid.end():] if mid else ""             # 「中間（基本事項の決定完了時）」の完了時を、最後の打合せと取り違えない
        done = r"(?:業務)?(?:完了|完成)時"
        end = re.search(r"(?:最終)?(?:成果品?物?)納[入品]時", t) or re.search(done, after) or re.search(done, t)
        if not (first or mid or total):
            continue
        n_mid = int(next(g for g in mid.groups() if g)) if mid else 0
        when = ([first.group(0)] if first else []) + ([f"中間（{n_mid}回）"] if mid else []) + ([end.group(0)] if end else [])
        note = ""
        added = bool(first) + n_mid + bool(end)
        if total:
            n = int(total.group(1))
            if added != n and len(when) == 3:
                note = f"資料の「計{n}回」と、時期を足した回数（{added}回）が違う"
        else:
            n = added if len(when) == 3 else None
            note = "「計○回」の記載がないので、着手時1回・中間・納入時1回を足した" if n else ""
        page = next((p for p, x in lines if re.search("回|着手時", _n(x))), s.page)
        return n, when, s, page, note
    return None


def _wide(x: str) -> int:
    """見た目の長さ（全角は2、半角は1）。"""
    return sum(2 if unicodedata.east_asian_width(c) in "WFA" else 1 for c in x.strip())


def _bullets(lines: list[tuple[int, str]], width: int, keep) -> list[tuple[int, str]]:
    """箇条書きの行。長い行が折り返していれば次の行をつなぐ。keep で残す行を選ぶ。"""
    out: list[tuple[int, str]] = []
    for i, (p, x) in enumerate(lines):
        bullet = bool(_BULLET.match(x))
        if not bullet and i and out and _BULLET.match(lines[i - 1][1]) and _wide(lines[i - 1][1]) >= width * 0.88 \
                and not re.search(r"。\s*$", lines[i - 1][1]) and not re.match(r"\s*(?:このほか|その他|なお|また|ただし|本業務|貸与|電子)", x):
            out[-1] = (out[-1][0], out[-1][1] + x.strip())
            continue
        t = _tidy(_BULLET.sub("", x, count=1))
        if t and keep(t, bullet):
            out.append((p, t))
    return out


def _loans(sections: list[_Section], width: int) -> tuple[list[str], _Section, int] | None:
    for s in sections:
        if re.search(r"貸与|既存資料|既往資料", s.title):
            got = _bullets(s.lines, width, lambda t, b: (b or re.search(r"業務委託|報告書|成果品|図面|台帳", t)) and not re.search(r"。|とおり|次の資料|貸与す|本業務", t))
            if got:
                return [re.sub(r"[。]$", "", x) for _, x in got], s, got[0][0]
    return None


def _products(sections: list[_Section], width: int) -> tuple[list[str], _Section, int] | None:
    for s in sections:
        if re.search(r"成果", s.title) and not re.search(r"帰属|契約不適合|瑕疵|使用|公表", s.title):
            got = _bullets(s.lines, width, lambda t, b: (b or re.search(r"[0-9]\s*(?:部|式|枚|冊)", _n(t))) and "。" not in t and not re.search(r"は、?\s*「正」|に提出する|とする$|定めるもの$", t))
            if got:
                return [x.rstrip("※ ") for _, x in got], s, got[0][0]
    return None


_USUAL = re.compile("適用|総則|定義|目的|対象|箇所|場所|範囲|期間|内容|項目|打合せ|打ち合わせ|連絡|成果|貸与|資料|疑義|瑕疵|契約不適合|その他|カルテ|TECRIS|テクリス|協議等?$|記載されていない|定めのない|現地立入|立入|かし")


def _labelled(rows: list[tuple[int, str]], words: str, value: str) -> tuple[re.Match, int] | None:
    """設計書・契約書の「業務名  ○○」のような見出しつきの行。"""
    pat = re.compile(rf"^[\s|｜]*(?:[0-9]{{1,2}}[\s.．]*)?(?:{words})[\s:：|｜]*{value}")
    for p, x in rows:
        if m := pat.search(x) or pat.search(_n(x)):      # 名前は、もとの字（全角の数字・かっこ）のまま写す
            return m, p
    return None


def _spaced(words: str) -> str:
    """「業務名」→「業\\s*務\\s*名」（字の間をあけた見出し）。"""
    return "|".join(r"\s*".join(w) for w in words.split("|"))


def _read(name: str, file: str, text: str, start: str) -> list[Candidate]:
    rows = _pages(text)
    if not rows:
        return []
    stem = re.sub(r"\.[^.]+$", "", name)
    sections = _sections(rows)
    spec = any(s.label for s in sections[1:]) and ("仕様書" in name or any("仕様書" in re.sub(r"\s", "", x) for _, x in rows[:4])
                                                   or any(re.fullmatch(r"特記仕様書", re.sub(r"\s", "", x)) for _, x in rows))      # 設計書に綴じた特記仕様書
    width = max(_wide(x) for _, x in rows)       # 本文の1行の長さ（箇条書きの折り返しを見分ける）
    out: list[Candidate] = []

    def add(key: str, value, page: int, where: str = "", note: str = "") -> None:
        if value not in (None, "", []):
            out.append(Candidate(key, value, f"{stem} p.{page}" + (f" {where}" if where else ""), file, page, note))

    # 契約番号（欄外の【207-050094】・設計書の「契約番号」）
    if m := re.search(r"^===== .* p\.(\d+) =====\n(?:(?!=====).*\n)*?\s*【\s*([0-9０-９]{3}\s*[-－ー]\s*[0-9０-９]{5,6})\s*】", text, re.M):
        add("業務番号", re.sub(r"[－ー]", "-", _n(re.sub(r"\s", "", m.group(2)))), int(m.group(1)), "欄外", "欄外の契約番号。業務番号に使うかは社内の決まりによる")
    elif got := _labelled(rows, _spaced("契約番号|業務番号|委託番号"), r"(?:第\s*)?(?P<v>[0-9A-Za-z][0-9A-Za-z\-]{2,20})"):
        add("業務番号", got[0].group("v"), got[1])

    title = ""
    if spec:
        for s in sections[:4]:
            tries = [s.text] if s.label else [x for _, x in s.lines[:5]] + [" ".join(x.strip() for _, x in s.lines[:4])]
            if title := next((t for x in tries if (t := _name(x))), ""):
                add("業務名", title, s.page, s.label)
                break
    if not title and (got := _labelled(rows, _spaced("業務委託名|委託業務の名称|委託業務名|業務の名称|業務名称|業務名|委託名|件名"), r"(?P<v>\S.{3,70}?)\s*$")):
        title = _tidy(got[0].group("v"))
        add("業務名", title, got[1])

    client = re.search(r"栃木県\s*[一-龥]{2,6}\s*(?:土木|農業振興|環境森林)事務所", _n(text))
    if client:
        page = next((p for p, x in rows if _key(client.group(0)) in _key(x)), 1)
        add("発注者", re.sub(r"\s", "", client.group(0)), page)
    elif m := re.search(r"「?正」?を\s*(?P<v>[一-龥]{2,5}土木事務所)", re.sub(r"[\s　]", "", text)):
        page = next((p for p, x in rows if m.group("v") in re.sub(r"\s", "", x)), 1)
        add("発注者", m.group("v"), page, "成果品の提出先", "成果品の提出先から拾った。発注者の名称は契約書で確かめる")

    if spec:
        if got := _place(sections, title):
            add("業務箇所", got[0], got[2], got[1].label, got[3])
    elif got := _labelled(rows, _spaced("業務箇所|業務場所|委託箇所|履行場所|施工箇所|施行箇所|箇所名"), r"(?P<v>\S.{2,60}?)\s*$"):
        add("業務箇所", _tidy(got[0].group("v")), got[1])

    flat = [(p, _n(x)) for p, x in rows]
    pair = " ".join(x for _, x in flat)
    if m := re.search(rf"契\s*約\s*(?:締\s*結\s*)?(?:年\s*月\s*)?日[\s:：|｜]*{_D1}", pair):
        add("契約日", _date(m, "a"), _page_of(flat, m.group(0)))
    if m := re.search(r"(?:契\s*約\s*金\s*額|業\s*務\s*委\s*託\s*料|契\s*約\s*額)[\s:：|｜]*(?:金|[¥\\])?\s*(?P<v>[0-9]{1,3}(?:,[0-9]{3})+|[0-9]{6,})\s*円?", pair):
        add("契約金額", int(m.group("v").replace(",", "")), _page_of(flat, m.group(0)), "", "消費税を含む金額か確かめる")
    if m := re.search(rf"(?:履\s*行\s*期\s*間|委\s*託\s*期\s*間|業\s*務\s*期\s*間)[^。]{{0,20}}?{_D1}\s*(?:から|～|~|〜|-)?\s*{_D2}", pair):
        page = _page_of(flat, m.group(0))
        add("着手", _date(m, "a"), page)
        add("完了", _date(m, "b"), page)
    else:
        for s in sections:
            if re.search(r"期間|期限|工期", s.title):
                t = re.sub(r"\s", "", _n(s.text))
                if m := re.search(_D1 + r"(?:まで|限り)?", t):
                    add("完了", _date(m, "a"), s.page, s.label)
                elif m := re.search(r"([0-9]{2,4})日間", t):
                    n = int(m.group(1))
                    if start:
                        add("完了", (date.fromisoformat(start) + timedelta(days=n - 1)).isoformat(), s.page, s.label,
                            f"資料は「{n}日間」。台帳の契約日・着手（{start}）を1日目として数えた。契約書の履行期限で確かめる")
                    else:
                        out.append(Candidate("完了", "", f"{stem} p.{s.page} {s.label}", file, s.page,
                                             f"資料は「{n}日間」。契約日か着手の日を台帳に書くと、終わりの日を数えて示す"))
                break

    if spec:
        for work, s, page in _work(sections)[:1]:
            blank = sum(r["数量"] is None for r in work)
            add("業務内容", work, page, s.label, f"数量・単位の書いていない項目が{blank}件ある。設計書の数量総括表で確かめる" if blank else "")
        basis = _basis(rows)
        if basis:
            add("適用基準", [t for t, _ in basis], basis[0][1], "", "資料に名前が出てくる基準。版（年月）は原本で確かめる")
        if got := _meetings(sections):
            n, when, s, page, note = got
            add("打合せ回数", n, page, s.label, note)
            add("打合せ時期", when, page, s.label)
        if got := _loans(sections, width):
            add("貸与資料", got[0], got[2], got[1].label)
        if got := _products(sections, width):
            add("成果品", got[0], got[2], got[1].label)
        special = [s for s in sections if s.label.endswith("条") or (s.label.isdigit() and s.title)]
        special = [s for s in special if s.title and not _USUAL.search(_n(s.title)) and "業務内容" not in s.chapter]
        if special:
            add("特記事項", [f"{s.title}（{stem} {s.label}{'' if s.label.endswith('条') else ' の節'}）" for s in special], special[0].page, "",
                "どの業務にもある条を除いた、条の題名だけ。中身は特記仕様書を読む")
    return out


def _quantities(path: Path, file: str, text: str, scans: set[int]) -> list[Candidate]:
    """設計書の数量総括表から、業務内容の候補。"""
    t = qtytable.from_text(text, scans)
    if path.suffix.lower() == ".pdf":
        parts = re.split(r"^===== .+ p\.(\d+) =====\n", text, flags=re.M)
        real = qtytable.from_pdf(path, [(int(a), b) for a, b in zip(parts[1::2], parts[2::2]) if int(a) not in scans and int(a) <= MAX_PAGES])
        t = real if len(real.rows) >= len(t.rows) else t
    if not t.rows:
        return []
    where = f"p.{t.pages[0]}" if len(t.pages) == 1 else f"p.{t.pages[0]}〜{t.pages[-1]}"
    return [Candidate("業務内容", [r.ledger() for r in t.rows], f"{path.stem} {where} {TABLE}", file, t.pages[0], qtytable.note(t))]


def _page_of(rows: list[tuple[int, str]], hit: str) -> int:
    head = re.sub(r"\s", "", hit)[:6]
    return next((p for p, x in rows if head in re.sub(r"\s", "", x)), next((p for p, x in rows if head[:3] in re.sub(r"\s", "", x)), 1))


# ---- 台帳と比べる ----

def _key(v) -> str:
    """比べるための形（全角・半角と空白の違いは同じとみる）。"""
    return re.sub(r"[\s　,、・]", "", _n(str(v))).lower()


def current(data: dict, name: str):
    """いまの台帳の、その欄の値。"""
    period, meet = data.get("履行期間") or {}, data.get("打合せ") or {}
    v = {"着手": period.get("着手"), "完了": period.get("完了"), "打合せ回数": meet.get("回数"), "打合せ時期": meet.get("時期")}.get(name, data.get(name))
    if isinstance(v, str) and v.startswith("[要確認"):
        return None
    return v


def _compare(c: Candidate, data: dict) -> None:
    now = show(c.field, current(data, c.field))
    if not now or not c.lines:
        return
    c.now = "、".join(now)
    if c.field == "業務内容":
        def rows(rs):
            return {(_key(r.get("項目") or ""), "" if r.get("数量") in (None, "") else str(r["数量"]).removesuffix(".0"), _key(r.get("単位") or "")) for r in rs}
        same = rows(c.value) == rows(data.get("業務内容") or [])
    elif c.field == "打合せ時期":      # 「中間打合せ（3回）」と「中間（3回：…）」は同じとみる（回数は打合せ回数で比べる）
        def core(xs):
            return [re.sub(r"時点?$", "", re.sub(r"[(（].*$|打合せ", "", _key(x))) for x in xs]
        same = core(c.lines) == core(now)
    elif c.field == "特記事項":        # 条の番号が台帳の特記事項に出てくるか
        same = all((m := re.search(r"第\d+条", x)) and m.group(0) in _n(c.now) for x in c.lines)
    elif c.field in LISTS:            # 読み取ったものが、どれも台帳にあるか（台帳のほうが多いのはよい）
        keys = [_key(x) for x in now]
        same = all(any(k in x or x in k for x in keys) for k in map(_key, c.lines))
    elif c.field in ("発注者", "業務箇所"):
        same = _key(c.lines[0]) in _key(now[0])
    else:
        same = _key(c.lines[0]) == _key(now[0])
    c.state = SAME if same else DIFF


_PAPERS = re.compile("特記|仕様書|設計書|契約|注文書|見積")      # 読む資料の名前。貸与資料の過去の報告書などから、別の業務の値を拾わない
MAX_PAGES = 60
TABLE = "数量の表"


def _targets(files: list[Path]) -> tuple[list[Path], list[Path]]:
    """（読む資料, 名前から業務の設計書・特記仕様書ではないとみて読まない資料）。"""
    yes = [f for f in files if _PAPERS.search(_n(f.stem)) and "共通仕様書" not in _n(f.stem)]
    yes.sort(key=lambda f: (0 if "変更" in f.stem else 1 if "契約" in f.stem else 2, f.name))      # 新しいと思われるものを先に
    return yes, [f for f in files if f not in yes]


def run(project_dir: str | Path, data: dict | None = None) -> Result:
    """資料を読み、欄の順に候補を並べる。変更の資料も並べる（どちらを使うかは技術者が決める）。"""
    p = Path(project_dir)
    if data is None:
        from . import ledger
        data = ledger.load(p).data
    res = Result()
    src = p / "input"
    files, others = _targets(pdftext.sources(src) if src.is_dir() else [])
    if others:
        res.notes.append(f"読んでいない資料：{'、'.join(f.name for f in others[:5])}{f' ほか{len(others) - 5}件' if len(others) > 5 else ''}"
                         "（名前に「設計書」「特記」「仕様書」「契約」のどれかが入る資料だけを読む）")
    if not files:
        res.notes.append("発注者資料（input/）に設計書・特記仕様書・契約書がありません")
        return res
    start = str(current(data, "契約日") or current(data, "着手") or "")
    try:
        date.fromisoformat(start)
    except ValueError:
        start = ""
    missing, scans, old = [], [], []
    for f in files:
        t = src / "_text" / f"{pdftext.text_stem(f)}.txt"
        if not t.is_file():
            missing.append(f.name)
            continue
        text = t.read_text(encoding="utf-8")
        if t.stat().st_mtime + 1 < f.stat().st_mtime:
            old.append(f.name)
        if not _pages(text):
            scans.append(f.name)
            continue
        res.files.append(f.name)
        rel, conf = f.relative_to(p).as_posix(), ocr.load(p, f).conf
        got = _read(f.name, rel, text, start) + _quantities(f, rel, text, set(conf))
        for c in got:
            if c.page in conf:
                c.note = f"{ocr.NOTE}{f'。{c.note}' if c.note else ''}"
        res.items += got
    if missing:
        res.notes.append(f"文字をまだ取り出していない資料：{'、'.join(missing)}（「発注者資料から文字を取り出す」を先に使う）")
    if old:
        res.notes.append(f"文字を取り出した後に変わった資料：{'、'.join(old)}（取り出し直す）")
    if scans:
        res.notes.append(f"文字のない資料（スキャン）は読めない：{'、'.join(scans)}（「スキャンのページの文字を読み取る」を使うか、ページの絵を見て書く）")
    order = {k: i for i, k in enumerate(FIELDS)}
    seen, items = set(), []
    for c in sorted(res.items, key=lambda c: order[c.field]):     # 同じ値を2つの資料から拾ったら1つにまとめる
        k = (c.field, "|".join(map(_key, c.lines)) or c.note)
        if k in seen:
            continue
        seen.add(k)
        _compare(c, data)
        items.append(c)
    res.items = items
    many = [k for k in FIELDS if sum(c.field == k and not c.source.endswith(TABLE) for c in items) > 1]
    if many:
        res.notes.append(f"資料によって値が違う欄：{'、'.join(many)}（変更の特記仕様書・契約書など、新しいものかを確かめて選ぶ）")
    return res
