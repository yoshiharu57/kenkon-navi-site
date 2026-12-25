"""参考報告書の章立てから報告書の下書きのひな形を作る（python -m kenkon outline、画面の「参考報告書の章立てから報告書のひな形を作る」）。

参考報告書（projects/_参考報告書/<業務区分>/<参考業務>/。references.py で読み込んだもの）の章（第n章）と
節（n.1、n.1.1 …）の見出しだけを取り出し、今回の業務の
- drafts/報告書_章立て.md（章と節の一覧。report が章の抜けを確かめる）
- drafts/報告書_第n章_<題名>.md（「# 第n章 題名」「## n.1 …」の見出しと、見出しごとの [要確認：…]）
を作る。本文・数値・表の中身は写さない。Word の参考報告書の表は、見出しの行（列の名前）だけを「参考の表の形」として
見出しの下に入れ、中身の行は [要確認：今回の値] にする（数値・年・長い文を含む行は見出しの行として使わない。1つの見出しに3個まで）。見出しにある参考報告書の「写さない言葉」（業務名・橋梁名・地名など）は
[要確認：今回の名称] に置き換える。AI 担当（report-drafter など）は、このひな形の [要確認] を今回の業務台帳と
資料から書いて埋め、書き方・表の形は参考報告書の同じ節（ひな形に書いたページ）を参考にする。
章・節の構成を今回の業務に合わせて足し引きするのは技術者が決める。
既にある下書きは書き換えない（--force のときだけ作り直す）。参考にした章は drafts/参考にした報告書.md に書き足す。

--doc 業務計画書 のときは、参考の業務計画書（名前に「計画書」を含むファイル。「1. 業務概要」の番号でもよい）の見出しから
drafts/業務計画書.md の1ファイルを作り、共通仕様書 第1112条の記載事項（plancheck.ITEMS）が見出しになければ
章として補う（[要確認] つき）。書いたら plancheck で記載事項・台帳と同じ氏名などを確かめる。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from . import calcs, compare, construction, estimate, handover, improve, method, obstacles, recycling, references, siteinfo, specs, survey
from .report import OUTLINE

RECORD = "参考にした報告書.md"
PLAN_NAME = "業務計画書.md"
OLD_DIR = "_前のひな形"   # 作り直したときに新しい章立てにない前の章の下書きを移すフォルダ
KINDS = ("報告書", "業務計画書")
_PAGE = re.compile(r"^===== p\.(\d+) =====$")
_SECTION = re.compile(r"^\s*(?P<nums>[0-9０-９]{1,2}(?:\s*[.．\-－]\s*[0-9０-９]{1,2}){1,2})[.．]?[\s　]*(?P<title>[^\s0-9０-９.．].{0,34}?)\s*$")
_NUM_ONLY = re.compile(r"^\s*[0-9０-９]{1,2}\s*[.．\-－]\s*[0-9０-９]{1,2}\s*$")
_SPACED = re.compile(r"^\s*(?P<no>[0-9０-９]{1,2})[ 　]+(?P<title>[^\s0-9０-９.．\-－].{1,24}?)\s*$")   # 「1 業務の目的」（点のない番号）
_UNIT_HEAD = re.compile(r"^(?:月|日|年|時|分|秒|回|名|人|箇所|個所|台|枚|本|基|橋|地点|km|m|％|%|割|件|部|章|節|号|期|～|〜|:|：)")
_PAREN = re.compile(r"^\s*[（(](?P<n>[0-9０-９]{1,2})[）)][\s　]*(?P<title>[^\s0-9０-９].{0,29}?)\s*$")
_JP = re.compile(r"[ぁ-んァ-ヶ一-龥々]")
_ROUTE = re.compile(r"(?:一般)?(?:国道|県道|主要地方道|市道|町道|村道)\s*[0-9]+\s*号(?:線)?")
_VALUE = re.compile(r"\d+(?:\.\d+)?\s*(?:km|m3/s|m2|m|個所|箇所|門|基|本|径間|t)(?![a-zA-Z])")
_STATION = re.compile(r"(?i)(?:No\.?\s*)?\d+\s*[kK]\s*\+?\s*\d+(?:\.\d+)?|No\.?\s*\d+(?:\s*\+\s*\d+(?:\.\d+)?)?")


class OutlineError(ValueError):
    pass


@dataclass
class Heading:
    level: int        # 1 章・2 節・3 項
    number: str       # 「第1章」「1.1」「1.1.1」
    title: str
    page: int
    tables: list[tuple[int, list[str]]] = field(default_factory=list)  # 参考の表の見出しの行（ページ, セル）


@dataclass
class Result:
    ref: str                       # 種類/参考業務/ファイル名
    headings: list[Heading]
    written: list[Path] = field(default_factory=list)
    skipped: list[Path] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    filled: int = 0                # 特記仕様書・業務台帳から写して埋めた節の数
    hinted: int = 0                # 今回の資料の手がかりをつけた節の数
    bound: int = 0                 # 本文を書かずに綴じる章の数
    split: int = 0                 # 橋ごとに繰り返した節の数（複数の橋の点検）


def _nums(text: str) -> list[int]:
    return [int(x) for x in re.split(r"\s*[.．\-－]\s*", unicodedata.normalize("NFKC", text).strip())]


def sections(no: int, body: list[str]) -> list[Heading]:
    """章の本文から節（n.m）と項（n.m.k）の見出しを、番号が順に並ぶものだけ拾う。"""
    return scan(no, body)[0]


def table_head(line: str) -> list[str] | None:
    """Word の表の行（pdftext が「｜」でつないだもの）を見出しの行として使えるならセルの一覧。
    数値・年・長い文を含む行は表の中身なので使わない。"""
    if "｜" not in line:
        return None
    cells = [c.strip() for c in line.split("｜")]
    if sum(1 for c in cells if c) < 2 or len(cells) > 12:
        return None
    for c in cells:
        n = unicodedata.normalize("NFKC", c)
        if len(c) > 20 or re.search(r"\d{2,}|\d+\.\d|[。、]", n) or re.search(r"(令和|平成|昭和)\s*\d", n):
            return None
    return cells


def scan(no: int, body: list[str]) -> tuple[list[Heading], list[tuple[int, int, list[str]]]]:
    """節・項の見出し（Heading。tables に、その見出しの下にある表の見出しの行）と、章の最初の節より前の表。"""
    page, found, tables, prev_table, singles, marks, spaced, restarts = 0, [], [], False, [], [], [], []
    for idx, ln in enumerate(body):
        if "｜" in ln:
            if not prev_table:
                cells = table_head(ln)
                if cells:
                    tables.append((idx, page, cells))
            prev_table = True
            continue
        prev_table = False
        m = _PAGE.match(ln.strip())
        if m:
            page = int(m.group(1))
            continue
        if references._TOC_LINE.search(ln):
            continue
        if re.match(r"^\s*第\s*[1１]\s*章\s*\S", ln):
            restarts.append(idx)   # 節の後ろに綴じた計算書などの「第 1 章 設計条件」（ここから先は別の資料）
        mm = references._SECTION_MARK.match(ln)
        if not mm and re.match(r"^\s*§\s*[0-9０-９]{1,2}\s*[.．、]?\s*$", ln):
            # 「§１．」だけの行の次の行が題名（「大座標」）
            nxt = next((x for x in body[idx + 1:idx + 3] if x.strip()), "")
            if nxt and not _PAGE.match(nxt.strip()) and len(nxt.strip()) <= 30 and "。" not in nxt and not re.match(r"^\s*[§0-9０-９]", nxt):
                mm = references._SECTION_MARK.match(ln.rstrip() + " " + nxt.strip())
        if mm:   # 編の中の「§１．設計条件」
            marks.append((references._num(mm.group("no")), mm.group("title").strip(), page, idx))
            continue
        m = _SECTION.match(ln)
        if not m and _NUM_ONLY.match(ln):
            # 「２－１」だけの行の次の行が題名（「計画路線の位置づけ」）
            nxt = next((x for x in body[idx + 1:idx + 3] if x.strip()), "")
            if nxt and not _PAGE.match(nxt.strip()) and len(nxt.strip()) <= 30 and "。" not in nxt:
                m = _SECTION.match(ln.rstrip() + " " + nxt.strip())
        if not m:
            mp = _PAREN.match(ln)
            if mp:
                title = mp.group("title").strip()
                # 表の中の「（１）業務名…」のような行（字間に空白・「＝」を含むもの）は見出しにしない
                if (_JP.match(title[0]) or title[0] in "「【") and not re.search(r"[、。=＝]|\S[\s　]+\S", title):
                    found.append(([int(unicodedata.normalize("NFKC", mp.group("n")))], title, page, idx))
                continue
            mn = references._NUMBERED.match(ln)
            if not mn:
                ms = _SPACED.match(ln)   # 「1 業務の目的」「3 オオタカ調査」（数字の後に単位の字が続く「3 月中に…」は除く）
                t_ = ms.group("title").strip() if ms else ""
                if ms and not _UNIT_HEAD.match(t_) and len(t_) >= 3 and "、" not in t_ and _JP.match(t_[0]) \
                        and not re.search(r"[0-9=]", unicodedata.normalize("NFKC", t_)):
                    spaced.append((references._num(ms.group("no")), t_, page, idx))
                continue
            if mn:   # 「１．業務概要」「1. 橋梁緒元」
                title = mn.group("title").strip()
                # 数量計算書の「1. 裏込砕石(RC40) t=20cm」のような材料の行（数字・「=」を含む）は見出しにしない
                if (_JP.match(title[0]) and "。" not in title and not ("、" in title and len(title) > 15)
                        and not re.search(r"[0-9=]", unicodedata.normalize("NFKC", title))):
                    singles.append((references._num(mn.group("no")), title, page, idx))
            continue
        title = m.group("title").strip()
        if re.search(r"(?:の|及び|および|と|・|、)$", re.sub(r"[\s　]", "", title)):
            # 「２－１ 計画路線の」「位置づけ」のように題名が2行に分かれたとき
            nxt = next((x for x in body[idx + 1:idx + 3] if x.strip()), "").strip()
            if nxt and len(nxt) <= 12 and _JP.match(nxt[0]) and not re.search(r"[。、0-9０-９]", nxt):
                title = title + nxt
        if not (_JP.match(title[0]) or title[0] in "（(「【") or "。" in title or ("、" in title and len(title) > 15):
            continue
        found.append((_nums(m.group("nums")), title, page, idx))
    if not singles:   # 「１．業務概要」の形の見出しがない章だけ、「1 業務の目的」の形を使う
        singles = spaced
    mchain, want = [], 1
    for item in marks:
        if item[0] == want or (mchain and item[0] == want + 1):   # 本文にない「§４」を1つ飛ばしてもよい
            mchain.append(item)
            want = item[0] + 1
    first_sec = next((i for n, _, _, i in found if len(n) == 2 and n[0] == no), None)
    if len(mchain) >= 2 and (first_sec is None or mchain[0][3] < first_sec):
        return _marked(mchain, found, singles, tables, body, [(m[0], m[3]) for m in marks] + [(0, i) for i in restarts])
    chain, want = [], 1
    for item in singles:
        if item[0] == want:
            chain.append(item)
            want += 1
    first_sec = next((i for n, _, _, i in found if n == [no, 1]), None)
    if len(chain) >= 2 and (first_sec is None or chain[0][3] < first_sec) and (any(
            n == [chain[1][0], 1] and i > chain[1][3] for n, _, _, i in found) or (len(chain) >= 3 and any(
            n == [chain[0][0], 1] and chain[0][3] < i < chain[1][3] for n, _, _, i in found) and not any(
            len(n) == 2 and n[0] == chain[0][0] and i > chain[1][3] for n, _, _, i in found))):
        # 「１．業務概要」の下の「１-１…１-３」がすべて「２．位置図」より前にあるときも（「２．」以下に項がない報告書）
        # 節の番号が章の番号でなく「１．業務概要」の番号のとき（「１．業務概要」の下に「１-１ 業務の目的」）：
        # 「１．」を節、「１-１」を項にする
        return _numbered(chain, found, tables, body)
    out, at, sec, sub, paren, lost = [], [], 0, 0, 0, False
    for nums, title, page, idx in found:
        if len(nums) == 2 and nums[0] == no and (nums[1] == sec + 1 or (
                sec and nums[1] == sec + 2 and not any(n == [no, sec + 1] and i > idx for n, _, _, i in found))):
            # 本文にない節が1つあっても（目次にだけある「３－６」）、後に出てこなければ次の節から続ける
            sec, sub, paren, lost = nums[1], 0, 0, False
            out.append(Heading(2, f"{no}.{sec}", title, page))
            at.append(idx)
        elif len(nums) == 3 and nums[0] == no and sec and nums[1] == sec and nums[2] == sub + 1 and not paren:
            sub = nums[2]
            out.append(Heading(3, f"{no}.{sec}.{sub}", title, page))
            at.append(idx)
        elif len(nums) > 1 and nums not in ([no, sec], [no, sec, sub]):  # 同じ見出しの繰り返し（ページの頭）は除く
            lost = True   # 番号の続かない節の見出し：その下の「（１）…」は今の節のものではない
        elif len(nums) == 1 and sec and not sub and not lost and nums[0] == paren + 1:
            # 節の下の「（１）…」の項（n.m.k の項がない節だけ。番号が 1 から順に並ぶもの）
            paren = nums[0]
            out.append(Heading(3, f"（{paren}）", title, page))
            at.append(idx)
    if not out and len(chain) >= 2:
        return _numbered(chain, found, tables, body)
    if out and len(chain) >= 2:
        # 節の下の「1. 橋梁緒元」「2. 点検・調査履歴」…（項がない節で、1 から順に2つ以上並ぶものだけ）
        secs = [(i, h) for i, h in zip(at, out) if h.level == 2]
        for n, (start, h) in enumerate(secs):
            end = secs[n + 1][0] if n + 1 < len(secs) else 10 ** 9
            if any(x.level == 3 for x, i in zip(out, at) if start < i < end):
                continue
            run, want = [], 1
            for k, title, page, idx in singles:
                if start < idx < end and k == want:
                    run.append((k, title, page, idx))
                    want += 1
            if len(run) < 2:
                continue
            pos = out.index(h) + 1
            for k, title, page, idx in reversed(run):
                out.insert(pos, Heading(3, f"{k}.", title, page))
                at.insert(pos, idx)
    return out, _owners(out, at, tables)


def _owners(out: list[Heading], at: list[int], tables) -> list:
    first = []
    for idx, page, cells in tables:
        owner = next((h for h, i in zip(reversed(out), reversed(at)) if i < idx), None)
        target = owner.tables if owner else first
        if len(target) < 3 and cells not in [c for _, c in target]:
            target.append((page, cells))
    return first


def _run(items, lo, hi):
    """lo〜hi の間で 1, 2, 3 … と順に並ぶものを前から拾う。"""
    out, want = [], 1
    for k, title, page, idx in items:
        if lo < idx < hi and k == want:
            out.append((k, title, page, idx))
            want += 1
    return out


def _sep(body: list[str] | None, idxs: list[int]) -> str:
    """「3.1 縦断設計」「１-１ 業務の目的」の番号の区切り（参考報告書と同じにする。点があれば「.」、なければ「-」）。"""
    for i in idxs:
        m = re.match(r"^\s*[0-9０-９]{1,2}\s*([.．\-－])", body[i]) if body and 0 <= i < len(body) else None
        if m and m.group(1) in ".．":
            return "."
    return "-"


def _marked(mchain, found, singles, tables, body=None, all_marks=None):
    """「§１．設計条件」を節（「§1」）、その下の「（１）…」か「１．…」（先に出てくる方）を項にする。"""
    parens = [(n[0], t, pg, i) for n, t, pg, i in found if len(n) == 1]
    out, at = [], []
    bounds = [idx for _, _, _, idx in mchain] + [10 ** 9]
    # 節の後ろに綴じた別の資料の「§1.積算用鋼材数量」（続かない番号の§）から先は、その節の項にしない
    # （ページの頭にくり返す同じ番号の「§2 設計条件」では切らない。番号が戻る§だけ）
    ends = [next((i for n, i in sorted(all_marks or [], key=lambda m: m[1]) if bounds[j] < i < bounds[j + 1] and n < mchain[j][0]),
                 bounds[j + 1]) for j in range(len(mchain))]
    for j, (k, title, page, idx) in enumerate(mchain):
        out.append(Heading(2, f"§{k}", title, page))
        at.append(idx)
        lo, hi = bounds[j], ends[j]
        a, b = _run(parens, lo, hi), _run(singles, lo, hi)
        # 「§１ 業務概要及び適用基準」の下の「１-１ 業務の目的」「１-２ 業務概要」（§の番号-項の番号）
        c = _run([(n[1], t, pg, i) for n, t, pg, i in found if len(n) == 2 and n[0] == k], lo, hi)
        runs = [(x, f) for x, f in ((a, "（{}）"), (b, "{}."), (c, f"{k}{_sep(body, [i for *_, i in c])}{{}}")) if len(x) >= 2]
        use, fmt = min(runs, key=lambda r: r[0][0][3]) if runs else ([], "")
        if len(use) < 2:
            continue
        for n, t, pg, i in use:
            out.append(Heading(3, fmt.format(n), t, pg))
            at.append(i)
    return out, _owners(out, at, tables)


def _numbered(chain, found, tables, body=None):
    """「１．業務概要」を節（「1.」）、その下の「１-１ 業務の目的」を項（「1-1」）にする。"""
    out, at = [], []
    bounds = [idx for _, _, _, idx in chain] + [10 ** 9]
    for j, (k, title, page, idx) in enumerate(chain):
        out.append(Heading(2, f"{k}.", title, page))
        at.append(idx)
        sub, items = 0, []
        for nums, t, pg, i in found:
            if bounds[j] < i < bounds[j + 1] and len(nums) == 2 and nums[0] == k and nums[1] == sub + 1:
                sub = nums[1]
                items.append((sub, t, pg, i))
        sep = _sep(body, [i for *_, i in items])
        for sub, t, pg, i in items:
            out.append(Heading(3, f"{k}{sep}{sub}", t, pg))
            at.append(i)
    return out, _owners(out, at, tables)


# ---- 特記仕様書の業務内容との対比（目安） ----
_ARTICLE = re.compile(r"^\s*第\s*[0-9０-９]+\s*条")
_ITEM = re.compile(r"^\s*(?:[0-9０-９]{1,2}[\s　.．]|[（(][0-9０-９]{1,2}[）)]|[0-9０-９]{1,2}[）)]|[①-⑳]|[ア-ン][.．])[\s　]*(?P<title>[^\s　0-9０-９].*)$")
_SKIP_ITEMS = ("報告書作成", "図面作成", "打合せ協議", "既存資料", "照査・報告書作成")
# どの業務にもある章（業務内容の項目と言葉が合わなくても対比に出さない）
_COMMON_CHAPTERS = ("設計計画", "資料調査", "現地", "施工計画", "数量計算", "照査", "打合せ", "チェックリスト", "概算工事費", "用地", "その他", "参考資料", "業務概要", "記録簿")


def _flatn(text: str) -> str:
    """比べるための形（空白と「の」を除く。「護岸の配置計画」と「護岸配置計画」を同じにする）。"""
    text = unicodedata.normalize("NFKC", text).replace("打ち合わせ", "打合せ").replace("打合わせ", "打合せ")
    return re.sub(r"[\s　の]+", "", text)


_CH_SPEC = re.compile(r"^\s*第\s*[0-9０-９]+\s*章[\s　]*(?P<title>.*)$")
_ART_TITLE = re.compile(r"^\s*第\s*[0-9０-９]+\s*条[\s　]*[（(]?(?P<title>[^）)\s　]{2,20})[）)]?\s*$")


def work_items(project: Path) -> tuple[list[str], str]:
    """特記仕様書（input/_text の名前に「特記」を含むもの）の業務内容の項目名と、読んだファイル名。
    「第n条（業務内容）」の中の「１ 設計計画」「（１）計画準備」と、「第n章 業務内容」の中の各条の題名（「第１条（計画準備）」）。"""
    t = Path(project) / "input" / "_text"
    # 変更の特記仕様書があればそれを先に読む（変更で業務内容が増えることがある）
    files = sorted(t.glob("*特記*.txt"), key=lambda f: (0 if "変更" in f.name else 1, f.name)) if t.is_dir() else []
    for f in files:
        lines = f.read_text(encoding="utf-8").splitlines()
        items, inside, in_chapter = [], False, False

        def add(title: str) -> None:
            title = re.sub(r"[ＬL]\s*[＝=].*$", "", title)
            if 2 <= len(title) <= 20 and _JP.match(title[0]) and not re.search(r"[、。]", title):
                if title not in items and title not in _SKIP_ITEMS and title not in ("設計内容", "業務の内容", "業務内容"):
                    items.append(title)

        caption, art = "", ""
        # 「第n条」のない特記仕様書は「３ 業務内容」「４ 打合せ協議」のような番号つきの行を条とみなす
        plain = not any(_ARTICLE.match(x) for x in lines)
        for ln in lines:
            if plain:
                mp = re.match(r"^\s*[0-9０-９]{1,2}[\s　]+(?P<t>[^\s　、。（(].{1,11})\s*$", ln)
                if mp:
                    art = re.sub(r"[\s　]", "", mp.group("t"))
                    inside = "業務内容" in art
                    continue
                mg = re.match(r"^\s*[○◯●■□◆◇]\s*(?P<t>[^\s　].{1,19}?)\s*$", ln)
                if mg and inside:   # 「○歩道詳細設計」「○電線共同溝予備設計」
                    if not re.search(r"[、。]", mg.group("t")):
                        add(mg.group("t"))
                    continue
            mc = _CH_SPEC.match(ln)
            if mc:
                in_chapter = "業務内容" in mc.group("title")
                inside = False
                continue
            mcap = re.match(r"^\s*[（(]([^）)]{2,12})[）)]\s*$", ln)
            if mcap and not re.match(r"^\s*[（(][0-9０-９]", ln):
                caption = re.sub(r"[\s　]", "", mcap.group(1))   # 条の前の行の見出し「（業務内容）」
                continue
            if _ARTICLE.match(ln):
                inside = bool(re.search(r"業務の?内容", ln + caption)) or in_chapter   # 「第３条（業務の内容）」も
                caption = ""
                ma = _ART_TITLE.match(ln)
                art = ma.group("title") if ma else ""
                if in_chapter and ma:
                    add(art)
                continue
            if not inside:
                continue
            mb = re.match(r"^\s*[・･]\s*(?P<title>[^\s　].{1,19}?)\s*$", ln)
            if mb and items and art not in _SKIP_ITEMS:   # 「（１）電線共同溝詳細設計」の下の「・設計計画」「・管路部設計」…
                add(mb.group("title"))
                continue
            m = _ITEM.match(ln)
            if m:
                body = m.group("title").strip()
                if (items and re.search(r"[、。]", body) and len(body) > 20
                        and re.match(r"^\s*[0-9０-９][\s　]", ln)):
                    inside = False     # 「２ 整備計画書の作成については、次の事項を…」から後は書く事項の説明
                    continue
                add(re.split(r"[\s　]", body)[0])
        if items:
            return items, f.name
    return [], ""


def _core(t: str) -> str:
    """「下部工詳細設計」「下部工設計計算書」の「下部工」（詳細・設計・計算書などの言葉を除いた芯）。"""
    return re.sub(r"詳細|予備|概略|設計|計算書|計算|の検討|検討|書$", "", t)


def _near(a: str, b: str, n: int = 4) -> bool:
    """どちらかがもう一方を含むか、n 文字以上続けて同じところがあるか（「新技術等の活用の検討」と「新技術の活用の検討」）。
    「下部工詳細設計」と「下部工設計計算書」のように、詳細・設計・計算書などを除いた芯（3文字以上）が同じときも近いとする。"""
    if a in b or (len(b) >= 3 and b in a):
        return True
    ca, cb = _core(a), _core(b)
    if len(ca) >= 3 and ca == cb:
        return True
    short, long_ = (a, b) if len(a) <= len(b) else (b, a)
    return len(short) >= n and any(short[i:i + n] in long_ for i in range(len(short) - n + 1))


STANDARD = "標準の業務内容"   # 特記仕様書がないときに比べる、共通仕様書の各条の業務内容（contrast の名前の頭）
# 標準の業務内容のうち、どの報告書にも章として立てない項目（打合せ・照査・報告書作成など）
_STANDARD_SKIP = ("設計計画", "現地踏査", "照査", "報告書作成", "打合せ", "資料収集", "関係機関", "協議資料")


def standard_items(project: Path) -> tuple[list[str], str]:
    """特記仕様書がないとき、業務台帳の業務内容に当たる設計種別・調査種別の条の業務内容の項目（条件つきは除く）と、
    「標準の業務内容（道路編 第6420条ほか）」。当たらなければ ([], "")。"""
    from . import ledger, roadwork
    try:
        matched = roadwork.matched_kinds(ledger.load(Path(project)))
    except Exception:  # noqa: BLE001  台帳を読めないときは比べない
        return [], ""
    items, arts = [], []
    for _, k, _ in matched:
        arts.append(f"{k.part} {k.article}".strip())
        for it in k.works:
            if it in k.conditional or any(w in it for w in _STANDARD_SKIP) or it in items:
                continue
            items.append(it)
    if not items:
        return [], ""
    arts = list(dict.fromkeys(arts))
    return items, f"{STANDARD}（{arts[0]}" + ("ほか" if len(arts) > 1 else "") + "。特記仕様書がないので共通仕様書の各条の業務内容と比べた）"


def contrast(project: Path, heads: list[Heading]) -> tuple[list[str], list[str], str]:
    """（特記仕様書の業務内容にない章, 章・節・項の見出しにない業務内容の項目, 特記仕様書のファイル名）。言葉だけの目安。"""
    items, name = work_items(project)
    if not items:
        items, name = standard_items(project)
        if not items:
            return [], [], ""
        titles = [_flatn(h.title) for h in heads]
        # 標準の業務内容は種別に共通の書き方なので、見出しにない項目だけを示す（業務内容にない章は出さない）
        return [], [i for i in items if not any(_near(_flatn(i), t) for t in titles)], name
    titles = [_flatn(h.title) for h in heads]
    flat_items = [_flatn(i) for i in items]
    missing = [i for i, fi in zip(items, flat_items) if not any(_near(fi, t) for t in titles)]
    extra = []
    for h in heads:
        if h.level != 1 or h.number.endswith("編"):   # 「第n編」は業務内容よりまとまりが大きいので比べない
            continue
        t = _flatn(h.title)
        if any(c in h.title or c in t for c in _COMMON_CHAPTERS) or "要確認" in h.title:
            continue
        if not any(_near(fi, t) for fi in flat_items):
            extra.append(f"{h.number} {h.title}")
    return extra, missing, name


# ---- 特記仕様書・業務台帳から写せる節（目的・業務概要・業務項目・貸与資料・成果品・打合せ・基準） ----

def spec_purpose(project: Path) -> tuple[str, str]:
    """特記仕様書の「目的」の条の文と、出典（「特記仕様書 第2条」）。なければ ("", "")。"""
    t = Path(project) / "input" / "_text"
    files = sorted(t.glob("*特記*.txt"), key=lambda f: (0 if "変更" in f.name else 1, f.name)) if t.is_dir() else []
    head = re.compile(r"^\s*(?:第\s*(?P<no>[0-9０-９]+)\s*条|(?P<n2>[0-9０-９]{1,2}))[\s　]*[（(]?[^。、]{0,6}目[\s　]*的[）)]?\s*$")
    cap = re.compile(r"^\s*[（(][^）)]{0,6}目的[）)]\s*$")
    for f in files:
        lines = f.read_text(encoding="utf-8").splitlines()
        for i, ln in enumerate(lines):
            m = head.match(ln)
            label = ""
            if m:
                label = f"第{references._num(m.group('no'))}条" if m.group("no") else f"{references._num(m.group('n2'))} 業務目的"
                body_from = i + 1
            elif cap.match(ln) and i + 1 < len(lines) and _ARTICLE.match(lines[i + 1]):
                label = "第" + str(references._num(re.search(r"[0-9０-９]+", lines[i + 1]).group(0))) + "条"
                body_from = i + 1
            else:
                continue
            body = []
            for x in lines[body_from:]:
                if body and (_ARTICLE.match(x) or cap.match(x) or re.match(r"^\s*[（(][^）)]{2,8}[）)]\s*$", x)
                             or re.match(r"^\s*[0-9０-９]{1,2}[\s　]+[^\s　、。]{2,12}\s*$", x) or x.startswith("=====")):
                    break
                x = re.sub(r"【[0-9\-－]+】", "", x).strip()
                if x.startswith("====="):
                    continue
                x = re.sub(r"^第\s*[0-9０-９]+\s*条[\s　]*", "", x) if not body else x
                if x:
                    body.append(x)
            text = re.sub(r"\s+", "", "".join(body))
            if text:
                return text, f"特記仕様書 {label}（{f.stem}）" if "変更" in f.stem else f"特記仕様書 {label}"
        # 「目的」の条がなくても、業務内容の条などに「…を作成することを目的とし、業務内容は次のとおりとする。」とあれば、その文
        label, text = "", ""
        for ln in lines:
            m = _ARTICLE.match(ln)
            if m:
                if re.search("本業務は[^。]*を目的と", text):
                    break
                label, text = "第" + str(references._num(re.search(r"[0-9０-９]+", ln).group(0))) + "条", ln[m.end():]
            elif label and not ln.startswith("====="):
                text += re.sub(r"【[0-9\-－]+】", "", ln)
        text = re.sub(r"\s+", "", text)
        if m := re.search(r"本業務は[^。]*?を目的と(?:する|し)", text):
            return re.sub("と(?:する|し)$", "とする。", m.group(0)), f"特記仕様書 {label}"
    return "", ""


_SUMMARY_CHAPTER = re.compile(r"設計概要書|総括|総合検討|とりまとめ|取りまとめ|まとめ$")


def _without_items(heads: list) -> list:
    """「申し送り事項」の節の下の見出し（参考業務の申し送りの1件ずつ）を除く。今回の申し送りは一覧の表にする。"""
    out, under = [], None
    for h in heads:
        if under is not None and h.level > under:
            continue
        under = h.level if h.level > 1 and handover.TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)) else None
        out.append(h)
    return out


def summary_checklist(title: str, led) -> list[str]:
    """「設計概要書」「総合検討」「総括」の章の頭に入れる、業務台帳の業務内容に当たる設計種別の条の
    設計概要書の項目（報告書作成：以下の項目について解説し、取りまとめて記載した設計概要書を作成する）。当たらなければ空。"""
    if led is None or not _SUMMARY_CHAPTER.search(re.sub(r"[\s　]+", "", title)):
        return []
    from . import roadwork
    out, seen = [], set()
    for _, k, _ in roadwork.matched_kinds(led):
        key = (k.part, k.article)
        if key in seen or not k.summary:
            continue
        seen.add(key)
        out += [f"[要確認：設計概要書の項目（{k.part} {k.article} {k.name} 報告書作成：以下の項目について解説し、取りまとめて記載する）。"
                "項目ごとに今回の設計の結果を書く（どの章・節に書くかは技術者が決める）。書いたらこの行と下の一覧を消す]", ""]
        out += [f"- {x}：[要確認]" for x in k.summary] + [""]
    return out


# 業務台帳の値を1つだけ書く節 → 〔業務概要：…〕 の項目
_FIELDS = {"業務名": "業務名", "業務名称": "業務名", "委託業務名": "業務名", "件名": "業務名", "業務番号": "業務番号", "委託番号": "業務番号",
           "業務箇所": "業務箇所", "業務範囲": "業務箇所", "調査範囲": "業務箇所", "点検範囲": "業務箇所", "履行期間": "履行期間", "業務期間": "履行期間",
           "委託期間": "履行期間", "履行期限": "履行期間", "発注者": "発注者", "発注者名": "発注者", "委託者": "発注者",
           "受注者": "受注者", "受注者名": "受注者", "受託者": "受注者"}


def _parents(heads: list, i: int) -> tuple[str, ...]:
    """上の見出しの題名（近い順）。"""
    level, out = heads[i].level, []
    for h in reversed(heads[:i]):
        if h.level < level:
            out.append(h.title)
            level = h.level
    return tuple(out)


def _in_method(heads: list, i: int) -> bool:
    """「実施方法」の見出しの下にある節か。"""
    return any(method.TITLES.fullmatch(re.sub(r"[\s　]+", "", t)) for t in _parents(heads, i))


def prefill(title: str, project: Path, led) -> list[str] | None:
    """見出しの題名が業務の目的・業務概要・業務項目などなら、特記仕様書・業務台帳から写した本文。当たらなければ None。
    写すだけ（判断しない）。資料にない値は [要確認]。"""
    t = re.sub(r"[\s　]+", "", title)
    get = (lambda k: led.get(k)) if led is not None else (lambda k: None)
    if re.fullmatch(r"(?:業務の?)?目的", t):
        text, src = spec_purpose(project)
        if not text:
            return (method.aims(project, led) or None) if led is not None and t != "目的" else None
        return [text + f"（{src}）", "", "[要確認：特記仕様書の文をそのまま写した。業務の目的として足りるか技術者が確かめる]", ""]
    one = _FIELDS.get(t)
    if one:
        return [f"〔業務概要：{one}〕", "", "（Word にするとき、業務台帳・会社情報の値に置き換わる）", ""] + (
            ["[要確認：業務台帳の業務箇所を入れた。業務範囲として足りなければ、起終点・延長などを書く。確かめたらこの行を消す]", ""] if t in ("業務範囲", "調査範囲", "点検範囲") else [])
    if t in ("業務概要", "業務の概要"):
        return ["〔業務概要〕", "", "（Word にするとき、業務台帳の業務名・業務番号・業務箇所・履行期間・業務内容・発注者と会社名の表に置き換わる。"
                "変更契約で台帳を直せば表も変わる）", ""]
    if t in ("業務項目", "業務内容", "実施項目"):
        items, name = work_items(project)
        if any(isinstance(x, dict) and str(x.get("項目") or "").strip() for x in get("業務内容") or []):
            out = ["〔業務項目〕", "", "（Word にするとき、業務台帳の業務内容（項目・数量・単位）の表に置き換わる）", ""]
            if items:
                out += [f"[要確認：特記仕様書（{Path(name).stem}）の業務内容の項目：{'、'.join(items)}。"
                        "表にない項目を本文に書くか、業務台帳に足すかは技術者が決める。決めたらこの行を消す]", ""]
            return out
        if not items:
            return None
        return (["| No. | 業務項目 | 単位 | 数量 |", "|---|---|---|---|"]
                + [f"| {i} | {x} | [要確認] | [要確認] |" for i, x in enumerate(items, 1)]
                + ["", f"（業務項目は特記仕様書（{Path(name).stem}）の業務内容の項目。単位・数量は設計書で確かめる）", ""])
    if t in ("貸与資料", "借用資料", "貸与資料一覧"):
        return ["〔貸与資料〕", "",
                "（Word にするとき、貸与資料管理簿（drafts/貸与資料管理簿.csv）、なければ業務台帳の貸与資料の表に置き換わる）", ""]
    if re.fullmatch(r"(?:業務の?|業務実施の?|調査の?|点検の?)?(?:実施)?(?:フロー?チャート|フロー図?|の?流れ|作業手順)|作業(?:手順|フロー)", t):
        return ["〔業務フロー〕", "",
                "[要確認：作業の順番、照査と打合せの時期が今回の業務に合っているか技術者が確かめる（直すときは、画面の「記録の表に書く」の「業務のフローチャート」）。確かめたらこの行を消す]", ""]
    if method.TITLES.fullmatch(t):
        return (method.markdown(project, led) or None) if led is not None else None
    if t == "業務方針" and led is not None:
        return method.policy(project, led)
    if re.fullmatch(r"(?:業務の?)?(?:実施|基本|業務)方針|実施方針及び業務フロー|業務の実施方針", t):
        from . import roadwork
        if led is not None and roadwork.matched_kinds(led):
            return ["〔業務内容の条〕", "",
                    "（Word にするとき、業務台帳の業務内容に当たる設計種別・調査種別の条と業務内容の項目の表に置き換わる）", "",
                    "[要確認：業務内容の項目ごとに、何を・どの基準で・どう進めるかを書く。条件つきの項目を行うかは技術者が決める]", ""]
        return None
    if t in ("成果品の内容、部数", "成果品の内容・部数", "成果品", "成果品の内容", "成果品一覧", "提出成果品"):
        return ["〔成果品〕", "",
                "（Word にするとき、成果品の構成（delivery/成果品.yaml）、なければ業務台帳の成果品の表に置き換わる。部数は特記仕様書による）", ""]
    if t in ("使用する主な機器", "使用機器", "主な使用機器", "使用する機器"):
        return ["〔使用する主な機器〕", "",
                "（Word にするとき、行政情報の流出防止対策の機器の一覧（パソコン・記録媒体）と設計条件・調査条件の一覧の計算プログラムの表に置き換わる）", "",
                "[要確認：現地作業で使う機器（橋梁点検車・測量機器・計測器など）があれば書き、なければこの行を消す]", ""]
    if t in ("使用する主な図書及び基準", "使用する主な図書および基準", "使用した主な図書及び基準", "使用する主な図書基準",
             "使用する技術基準", "適用基準", "使用基準", "準拠基準", "参考図書及び基準"):
        return ["〔使用する技術基準〕", "",
                "（Word にするとき、使用する技術基準の一覧（drafts/使用する技術基準.csv。なければ業務台帳の適用基準）の表に置き換わる。"
                "使用にあたっては事前に監督職員の承諾を得る（共通仕様書 第1201条）。どの基準・版を使うかは技術者が決める）", ""]
    if t in ("業務工程", "業務工程表", "工程計画"):
        return ["〔業務工程表〕", "", "（Word にするとき、工程データ（schedule/工程表.yaml。「業務工程表を作る」で作る）から作った工程表に置き換わる）", ""]
    if "品質" in t and ("確保" in t or "計画" in t or "管理" in t):
        team = get("体制") or {}
        who = "〔照査技術者〕" if str(team.get("照査技術者") or "").strip() else "[要確認：照査技術者]"
        return ["成果品の品質を確保するため、主任技術者が業務の技術上の管理を行い、照査技術者"
                f"（{who}）が照査チェックリストにより段階ごとに照査を行う（栃木県業務委託共通仕様書 第1107条・第1108条）。", "",
                "〔照査計画〕", "",
                "（Word にするとき、照査チェックリストと工程データから作った照査計画の表に置き換わる）", "",
                "[要確認：照査のほかに品質を確保するための取組み（社内の検討会・二重チェックなど）があれば書き、なければこの行を消す]", ""]
    if t in ("照査計画", "照査の計画"):
        team = get("体制") or {}
        who = "〔照査技術者〕" if str(team.get("照査技術者") or "").strip() else "[要確認：照査技術者]"
        return [f"照査は照査技術者（{who}）が、照査チェックリストにより段階ごとに行う。", "", "〔照査計画〕", "",
                "（Word にするとき、照査チェックリストと工程データから作った照査計画の表（段階・時期・主な照査項目）に置き換わる）", ""]
    if t in ("業務組織計画", "担当技術者", "実施体制", "業務組織", "技術者", "業務組織計画・担当技術者"):
        return ["〔業務組織計画〕", "",
                "（Word にするとき、業務台帳の体制（氏名）と技術者名簿（資格）から作った表に置き換わる）", ""]
    spec = "栃木県業務委託共通仕様書（令和2年度版、令和3年4月一部改訂）"
    if t in ("安全管理", "安全等の確保", "安全対策", "安全管理計画"):
        return [f"屋外で行う作業は、{spec} 第1132条により、次のとおり安全を確保する。", "",
                "- 第三者の安全の確保（土木工事安全施工技術指針を参考にする）",
                "- 関係機関との連絡、作業員への安全教育、関係法令に基づく措置",
                "- 建設工事公衆災害防止対策要綱の遵守と防災体制の確立",
                "- 事故等が発生したときは直ちに監督職員に報告し、監督職員が指示する様式で事故報告書を速やかに提出する（第1132条第8項）",
                "", "現地作業の予定は次のとおりである。", "", "〔現地作業〕", "",
                "[要確認：この業務の現地作業に応じた安全対策（交通規制・高所作業・水辺の作業など）を書く]", "",
                "（共通仕様書 第1132条の要点（standards/tochigi/common-spec.md）から写した。〔現地作業〕は Word にするとき現地作業の記録の表になる）", ""]
    urgent = ["〔緊急連絡体制〕", "", "（Word にするとき、緊急連絡先の一覧（drafts/緊急連絡先.csv。「緊急時の連絡体制を作る」で作る）の表と、連絡の順番の図に置き換わる）", ""]
    if re.fullmatch(r"(?:緊急時の?|緊急)連絡(?:体制|先|網|系統)?(?:図|表)?|緊急時の?(?:対応|体制)", t):
        return urgent
    if re.fullmatch(r"連絡体制(?:（緊急時を?含む）)?|連絡体制(?:図|表)|業務連絡体制", t):
        return ["〔連絡体制〕", "", "（Word にするとき、業務台帳の発注者・監督職員・主任技術者と会社情報の表に置き換わる）", "", *urgent]
    if t == "その他":
        return ["〔その他の事項〕", "", "（Word にするとき、個人情報の取扱い・安全等の確保・行政情報流出防止対策・再委託を、"
                "業務台帳の体制・個人情報管理台帳・再委託の管理表から書いた文に置き換わる）", ""]
    bridge_job = get("業務区分") == "橋梁点検"
    if bridge_job and re.search(r"点検結果(?:一覧|総括)|診断結果(?:一覧|総括)|健全性の診断(?:結果)?一覧", t):
        return ["〔橋梁点検結果一覧〕", "",
                "（Word にするとき、点検データ（bridge/*.yaml）から作った橋ごとの一覧（健全性の診断の区分は技術者が確定したものだけ）に置き換わる）", ""]
    if bridge_job and re.fullmatch(r"(?:点検)?対象橋梁(?:の)?(?:一覧表?|概要|位置)?|橋梁一覧表?|点検対象橋梁?一覧表?", t):
        return ["〔点検対象橋梁一覧〕", "", "（Word にするとき、橋梁一覧（bridge/橋梁一覧.csv）の表に置き換わる）", ""]
    for words, token, what in ((r"橋梁[諸緒]元|^[諸緒]元$|橋梁の概要", "〔橋梁諸元〕", "点検データの諸元（様式1と同じ値）の表"),
                               (r"点検・?調査履歴|点検履歴", "〔点検・調査履歴〕", "点検データの「前回点検」と「履歴」（点検・調査）の表"),
                               (r"補修・?補強履歴|補修履歴", "〔補修・補強履歴〕", "点検データの「履歴」（補修・補強。台帳・貸与資料から写す）の表")):
        if bridge_job and re.search(words, t):
            return [token, "", f"（Word にするとき、{what}に置き換わる）", ""]
    if re.fullmatch(r"(?:打合せ)?協議(?:・指示)?事項(?:の(?:整理|一覧|処理))?|協議・指示事項(?:の(?:整理|一覧|処理))?|指示事項(?:一覧)?", t):
        return ["〔協議事項〕", "", "（Word にするとき、協議・指示事項の処理一覧（drafts/協議事項一覧.csv）の表に置き換わる。対応状況は技術者が書く）", ""]
    if re.fullmatch(r"(?:関係機関|関係官公庁|関係者|地元)(?:との)?協議(?:の(?:経緯|記録|結果|状況))?|関係機関協議(?:経緯|記録|結果)|(?:関係|関連)機関(?:との|協議・)調整", t):
        return ["〔関係機関協議〕", "", "（Word にするとき、関係者との協議の記録（drafts/関係者との協議.csv）の表に置き換わる）", ""]
    if get("業務区分") == "設計" and (m := re.fullmatch(r"概算数量計算書|(?:概算)?数量計算書?(?:及び|・|と)(概算(?:工事|事業|工)費)", t)):
        from . import estimate
        return ["〔数量集計表〕", "", *([estimate.TOKEN, ""] if m[1] else []),
                "（Word にするとき、数量計算データ（quantities/*.yaml）からプログラムで集計した数量集計表" + ("と、概算工事費の表" if m[1] else "") + "に置き換わる）", "",
                "[要確認：数量計算書そのものは「数量計算書を作る」の Excel を綴じる。ほかに書くこと（算出の範囲・基準など）があれば書き、なければこの行を消す]", ""]
    if re.fullmatch(r"テクリス(?:登録|への登録|の登録)?", t):
        return ["業務実績情報システム（テクリス）に基づき作成した「登録のための確認のお願い」について監督職員の確認を受け、次の期限までに登録機関に登録申請する"
                "（栃木県業務委託共通仕様書 第1110条第3項）。", "",
                "- 受注時：契約締結後15日（休日等を除く）以内", "- 登録内容の変更時：変更があった日から15日（休日等を除く）以内",
                "- 完了時：業務完了後15日（休日等を除く）以内", "", "[要確認：契約金額100万円以上の業務が対象。特記仕様書に別の定めがないか確かめる。確かめたらこの行を消す]", ""]
    if re.search(r"数量(?:総括|集計)表?|工事数量|概算数量|数量表$", t) and not binder_of(t):
        return ["〔数量集計表〕", "",
                "（Word にするとき、数量計算データ（quantities/*.yaml）からプログラムで集計した数量集計表に置き換わる。"
                "数量を本文に書き写さない）", ""]
    env_job = get("業務区分") == "環境調査"
    for words, token, what in ((r"^確認種(?:一覧|リスト|目録)$|^確認種の一覧$|^出現種(?:一覧|リスト)$", "〔確認種一覧〕", "確認記録の確認種の一覧（地点は出さない）"),
                               (r"確認種数|出現種数", "〔確認種数〕", "確認記録から数えた分類群・時期ごとの確認種数"),
                               (r"^重要種(?:一覧|リスト|の確認状況|の確認結果)?$|重要な種", "〔重要種一覧〕", "確認記録と重要種リストを照合した重要種の一覧（確認位置は出さない）"),
                               (r"^調査(?:計画|工程|日程|実施状況|実施日)$|^調査時期(?:及び|・)?(?:調査)?(?:地点|手法)?$|^(?:現地)?調査実施(?:概要|状況)$|^実施日$",
                                "〔調査計画〕", "調査計画の一覧の表（分類群・調査時期・期間・地点・手法・実施日）"),
                               (r"^調査(?:箇所|地点|位置)(?:・範囲|及び範囲|一覧)?$", "〔調査計画：地点〕", "調査計画の一覧の地点の表"),
                               (r"^調査(?:方法|手法)(?:及び(?:調査)?努力量)?$", "〔調査計画：手法、調査努力量〕", "調査計画の一覧の手法・調査努力量の表"),
                               (r"^調査項目$", "〔調査計画：期間〕", "調査計画の一覧の分類群・調査時期・期間の表")):
        if env_job and re.search(words, t):
            return [token, "", f"（Word にするとき、{what}に置き換わる）", ""] + (
                ["[要確認：表のほかに書くこと（地点の選び方・調査のしかたなど）があれば書き、なければこの行を消す]", ""] if "：" in token else [])
    if bridge_job and re.search(r"損傷(?:状況)?一覧|損傷の(?:状況|一覧)|変状一覧|変状の状況", t):
        return ["〔損傷一覧〕", "", "（Word にするとき、点検データの状態の記録（様式2）の表に置き換わる）", ""]
    cond = "設計条件" if get("業務区分") in ("設計", None, "") else "調査条件"
    if re.fullmatch(rf"{cond}(?:の(?:整理|設定|一覧)|一覧)?", t):
        return [f"〔{cond}〕", "", f"（Word にするとき、{cond}の一覧（drafts/{cond}.csv。「{cond}の一覧を作る」で作る）の表に置き換わる）", "",
                f"[要確認：この章の構造物の条件だけにするときは 〔{cond}：樋管〕 のように言葉をつける（区分・項目・根拠・備考にその言葉がある行だけになる）。"
                f"表のほかに書くこと（条件の考え方など）があれば書き、なければこの行を消す]", ""]
    if cond == "設計条件" and led is not None:
        from . import conditions
        words = conditions.section_words(t)
        if words is not None:
            return [f"〔設計条件{'：' + '、'.join(words) if words else ''}〕", "",
                    "（Word にするとき、設計条件の一覧（drafts/設計条件.csv）のうち" + (f"「{'」「'.join(words)}」の" if words else "") + "行の表に置き換わる。"
                    "「設計条件の一覧を作る」を押すと、一覧にない項目の行が足される）", "",
                    "[要確認：値の決め方（使った基準の表・計算、比べた案など）を書く。表だけでよければこの行を消す。この節の内容が設計条件でなければ、上の印も消して本文を書く]", ""]
    if bridge_job and re.search(r"緊急的な?対策|緊急対応", t):
        return ["[要確認：緊急的な対策が必要と判断される損傷があれば、橋梁名・部位・状態・監督職員への報告日を書く。"
                "なければ「なし」と書く（区分（案）IV や技術的な評価（案）C の橋は「第三者被害・応急措置の記録を作る」の"
                "「報告の要否を確かめる橋」に並ぶ。対策の要否は技術者が判断する）]", ""]
    if bridge_job and re.search(r"応急措置|第三者被害", t):
        return ["〔第三者被害の記録〕", "",
                "（Word にするとき、第三者被害の記録（drafts/第三者被害の記録.csv。「第三者被害・応急措置の記録を作る」で作る）の表に置き換わる）", "",
                "[要確認：表のほかに書くこと（緊急的な対策が必要と判断した損傷とその報告など）があれば書き、なければこの行を消す]", ""]
    if any(w in t for w in ("点検調書", "点検調査資料", "点検記録様式")):
        return [x.replace("この章は", "この節は") for x in binder(title)]
    from .locmap import TITLES, TOKEN
    if t in TITLES:
        return [TOKEN, "", "（Word にするとき、画面の「位置図」で入れた業務の位置図に置き換わる）", ""]
    if t in ("業務場所", "作業場所"):
        from .docx_writer import company_info
        info = company_info()
        if not info.get("会社名"):
            return None
        return ["| 項目 | 内容 |", "|---|---|", f"| 会社名 | {info.get('会社名')} |",
                f"| 住所 | {info.get('住所') or '[要確認：住所]'} |", "", "（会社情報（standards/company/company.json）から写した）", ""]
    if t in ("打合せ計画", "打合せ協議", "打合せ協議計画"):
        return ["〔打合せ計画〕", "",
                "（Word にするとき、工程データの打合せ（なければ業務台帳の打合せの回数・時期）から作った表に置き換わる）", ""]
    return None


_HINT_STOP = ("の", "及び", "および", "等", "・")


def hints(title: str, project: Path, limit: int = 2) -> list[str]:
    """節の見出しの言葉が今回の資料（input/_text の特記仕様書・設計書など）に出てくるところ（「資料名 p.n「…」」）。"""
    t = re.sub(r"[\s　]+", "", re.sub(r"[（(].*?[）)]|\[要確認[^\]]*\]", "", title))
    if len(t) < 2:
        return []
    keys = [t] + [k for k in re.split("|".join(map(re.escape, _HINT_STOP)), t) if len(k) >= 3 and k != t]
    d = Path(project) / "input" / "_text"
    out: list[str] = []
    for f in sorted(d.glob("*.txt")) if d.is_dir() else []:
        try:
            pages_ = references.pages(f.read_text(encoding="utf-8"))
        except OSError:
            continue
        for page, lines in pages_:
            for i, ln in enumerate(lines):
                flat = re.sub(r"[\s　]+", "", ln)
                if any(k in flat for k in keys):
                    snip = flat + re.sub(r"[\s　]+", "", "".join(lines[i + 1:i + 3]))
                    snip = snip[:45] + ("…" if len(snip) > 45 else "")
                    out.append(f"{f.stem} p.{page}「{snip}」")
                    break
            if len(out) >= limit:
                return out
    return out


# 本文を書かずに建コンナビの成果を綴じる章（題名の言葉, 綴じるもの）
BINDERS = (
    (("数量計算",), "数量計算書（「数量計算書を作る」で作る output/数量計算書*.xlsx・数量集計表.xlsx）",
     ("output/数量計算書*.xlsx", "output/数量集計表.xlsx")),
    (("打合せ記録", "打合せ議事録", "打合せ簿", "打ち合わせ記録", "協議記録"),
     "打合せ記録簿（drafts/ の打合せ記録簿の下書きを Word にしたもの）と協議事項処理一覧（output/協議事項処理一覧.xlsx）",
     ("output/*打合せ*.docx", "output/*打合せ*.xlsx", "output/協議事項処理一覧.xlsx")),
    (("照査記録", "照査報告", "チェックリスト"), "照査報告書（「照査報告書を作る」で作る output/照査報告書*.docx）と照査チェックリスト（review/ の記入済みのもの）",
     ("output/照査報告書*.docx",)),
    (("テクリス", "業務カルテ"), "テクリスの登録内容確認書（提出書類管理簿の記録）", ()),
    (("点検調書", "点検調査資料", "点検記録様式"),
     "点検調書（「点検調書と国交省の点検記録様式1〜3を作る」で作る output/点検調書_*.xlsx）と国交省の点検記録様式（output/点検記録様式_*.xlsx）",
     ("output/点検調書_*.xlsx", "output/点検記録様式_*.xlsx")),
    (("写真",), "写真台帳（「写真台帳を作る」で作る output/写真台帳.xlsx）", ("output/写真台帳.xlsx",)),
    (("参考資料",), "参考資料（業務計画書・関係機関との協議資料・貸与資料の写しなど、技術者が選んだもの）", ()),
)


def binder(title: str) -> list[str] | None:
    """本文を書かずに綴じる章（数量計算書・打合せ記録簿・照査記録簿など）なら、綴じるものの説明。当たらなければ None。"""
    b = binder_of(title)   # 「第9章 照査」「打合せ」だけの章も綴じる章
    return [f"[要確認：この章は本文を書かず、{b[1]}を綴じる。綴じるものを確かめてこの行を消す]", ""] if b else None


def binder_of(title: str):
    """綴じる章なら BINDERS の組（言葉, 綴じるもの, 成果のファイルの型）。当たらなければ None。"""
    t = re.sub(r"[\s　]+", "", title)
    if t in ("照査", "打合せ", "打合せ協議"):
        t += "記録"
    for b in BINDERS:
        if any(w in t for w in b[0]):
            return b
    return None


def _wareki(iso: str | None) -> str:
    from datetime import date
    from .docx_writer import wareki_month
    try:
        d = date.fromisoformat(str(iso))
    except (TypeError, ValueError):
        return "[要確認：日付]"
    return wareki_month(d).replace("月", f"月{d.day}日")


def _item_text(x: dict) -> str:
    q, u = x.get("数量"), x.get("単位") or ""
    if isinstance(q, float) and q.is_integer():
        q = int(q)
    return f"{x.get('項目')}" + (f" {q}{u}" if q not in (None, "") else "")


def table_md(h: Heading, unit: str) -> list[str]:
    """参考の表の形（見出しの行だけ）。中身の行は [要確認]。"""
    out = []
    for page, cells in h.tables:
        where = f"p.{page}" if unit == "p." else f"{page}枚目のシート"
        out += [f"参考の表の形（{where}。見出しの行だけ。列は今回の業務に合わせて足し引きする）：", "",
                "| " + " | ".join(c or " " for c in cells) + " |",
                "|" + "---|" * len(cells),
                "| [要確認：今回の値] |" + "  |" * (len(cells) - 1), ""]
    return out


def _tidy(title: str) -> str:
    """「照　　査」のような字間の空白を詰める（1〜2文字ずつ空白で区切られた見出し）。"""
    parts = [x for x in re.split(r"[\s　]+", title) if x]
    if len(parts) > 1 and all(len(x) <= 2 for x in parts):
        return "".join(parts)
    # PDF の文字の取り出しで入った語の途中の空白（「及 び」「整備 、開発」）
    return re.sub(r"(?<=[ぁ-んァ-ヶ一-龥々])[ 　](?=[ぁ-んァ-ヶ一-龥々、])", "", title)


def _mask(title: str, words: list[str]) -> str:
    title = _tidy(title)
    # 測点（2K348.2・No.12+5.0 など）は参考報告書の業務のもの
    title = _STATION.sub("[要確認：今回の測点]", unicodedata.normalize("NFKC", title)) if _STATION.search(
        unicodedata.normalize("NFKC", title)) else title
    # 路線（一般国道 293 号など）も参考報告書の業務のもの
    if _ROUTE.search(unicodedata.normalize("NFKC", title)):
        title = _ROUTE.sub("[要確認：今回の路線]", unicodedata.normalize("NFKC", title))
    # 値（100m・2083.0m・2個所など）も参考報告書の業務のもの
    if _VALUE.search(unicodedata.normalize("NFKC", title)):
        title = _VALUE.sub("[要確認：今回の値]", unicodedata.normalize("NFKC", title))
    # 日付（令和8年9月25日・2026年9月など。協議日・調査日の見出し）も参考報告書の業務のもの
    _date = re.compile(r"(?:令和|平成|R|H)\s*[0-9元]+\s*(?:\([0-9]{4}\))?\s*年\s*[0-9]+\s*月(?:\s*[0-9]+\s*日)?|[0-9]{4}\s*年\s*[0-9]+\s*月(?:\s*[0-9]+\s*日)?")
    if _date.search(unicodedata.normalize("NFKC", title)):
        title = _date.sub("[要確認：今回の日付]", unicodedata.normalize("NFKC", title))
    for w in sorted(words, key=len, reverse=True):
        if w and w in title:
            title = title.replace(w, "[要確認：今回の名称]")
        else:
            flat = re.sub(r"\s+", "", w)
            if flat and flat in re.sub(r"\s+", "", title) and flat != w:
                title = re.sub(r"\s*".join(map(re.escape, flat)), "[要確認：今回の名称]", title)
    return title


def _safe(text: str) -> str:
    text = re.sub(r"\[要確認[^\]]*\]", "", text)
    return re.sub(r'[\\/:*?"<>|\s　()（）]+', "", text)[:20]


# ---- 今回の業務に近い参考報告書を選ぶ ----

def job_type(name: str) -> str:
    """業務名の種別（「道路詳細設計業務委託 ○○線その32」→「道路詳細設計」）。"""
    flat = re.sub(r"[\s　]+", "", unicodedata.normalize("NFKC", name or ""))
    m = re.search(r"([^\s（(、。]{2,20}?)(?:業務委託|業務)", flat)
    t = m.group(1) if m else ""
    return re.sub(r"^(?:令和|平成)[0-9元]+年度|^(?:県単|国庫)", "", t)


_GENERIC_BIGRAMS = {"設計", "詳細", "細設", "予備", "備設", "概略", "略設", "計画", "画策", "策定", "調査", "点検", "作成", "業務"}


def _bigrams(t: str) -> set[str]:
    """2文字ずつの組（「設計」「詳細」のような種別に共通の組は除く）。"""
    return {t[i:i + 2] for i in range(len(t) - 1)} - _GENERIC_BIGRAMS


def _likeness(a: str, b: str) -> float:
    """種別の近さ（0〜1）。同じなら1、2文字ずつの重なりの割合。"""
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    x, y = _bigrams(a), _bigrams(b)
    return len(x & y) / len(x | y) if x | y else 0.0


def _ref_title(r, d) -> str:
    """参考報告書の表紙（最初のページ）の業務名。"""
    txt = r.path / references.TEXT_DIR / (__import__("kenkon.pdftext", fromlist=["text_stem"]).text_stem(d.pdf) + ".txt")
    try:
        first = references.pages(txt.read_text(encoding="utf-8"))[0][1]
    except (OSError, IndexError):
        return ""
    for ln in first:
        flat = re.sub(r"[\s　]+", "", ln)
        if "業務委託" in flat or "業務" in flat and "報告" not in flat:
            return flat
    return ""


def _ref_flat(r, d) -> str:
    txt = r.path / references.TEXT_DIR / (__import__("kenkon.pdftext", fromlist=["text_stem"]).text_stem(d.pdf) + ".txt")
    try:
        return _flatn(txt.read_text(encoding="utf-8"))
    except OSError:
        return ""


def score(project: Path | None, r, d) -> tuple[float, str]:
    """今回の業務への近さ（点数, 説明）。業務名の種別の近さ ×2 ＋ 特記仕様書の業務内容の項目が本文にある割合。"""
    if project is None:
        return 0.0, ""
    from . import ledger
    try:
        mine = job_type(str(ledger.load(project).get("業務名") or ""))
    except Exception:  # noqa: BLE001
        mine = ""
    theirs = job_type(_ref_title(r, d))
    # 表紙の業務名に工種がないとき（「予備設計業務委託 ○○線その22」）は、参考業務の名前（「道路予備設計_サンプル1」）の種別とも比べる
    folder = re.sub(r"_[^_]*$", "", r.path.name) if "_" in r.path.name else ""
    items, _ = work_items(project)
    # 業務名に種別がないとき（「設計業務委託 ○○号その31」）は、業務内容の大きな項目（「電線共同溝予備設計」）とも比べる
    kinds = [mine] + [i for i in items if len(i) >= 4 and i.endswith(("設計", "計画", "調査", "点検"))]
    like = max((_likeness(_flatn(k), _flatn(t)) for k in kinds for t in (theirs, folder) if t), default=0.0)
    if folder and theirs and _likeness(_flatn(mine), _flatn(folder)) > _likeness(_flatn(mine), _flatn(theirs)):
        theirs = folder
    body = _ref_flat(r, d) if items else ""
    hit = sum(1 for i in items if _flatn(i) in body)
    cover = hit / len(items) if items else 0.0
    why = (f"業務名の種別「{mine or '不明'}」と「{theirs or '不明'}」" + (f"、特記仕様書の業務内容 {hit}/{len(items)}件が本文にある" if items else ""))
    return 2 * like + cover, why


_RANK_CACHE: dict = {}


def ranking(project: Path, kind: str = "") -> list[tuple[str, str, float, str]]:
    """同じ業務区分の参考報告書を今回の業務に近い順に（"種類/参考業務", ファイル名, 点数, 説明）。
    取り出した文字（_text）があるものだけ。画面の選択肢に使う（取り出し・章分けはしないので軽い）。"""
    from types import SimpleNamespace
    from . import ledger, pdftext
    project = Path(project)
    kind = kind or str(ledger.load(project).get("業務区分") or "")
    out = []
    for k, d in references.ref_dirs(project.parent):
        if kind and k != kind:
            continue
        for src in pdftext.sources(d, references.TEXT_DIR):
            txt = d / references.TEXT_DIR / (pdftext.text_stem(src) + ".txt")
            if not txt.exists():
                continue
            key = (str(project), str(txt), txt.stat().st_mtime, _project_stamp(project))
            if key not in _RANK_CACHE:
                _RANK_CACHE[key] = score(project, SimpleNamespace(path=d), SimpleNamespace(pdf=src))
            pt, why = _RANK_CACHE[key]
            out.append((f"{k}/{d.name}", src.name, pt, why))
    out.sort(key=lambda x: (-x[2], "報告書" not in x[1], x[0]))
    return out


def _project_stamp(project: Path) -> float:
    """業務台帳と特記仕様書の文字の更新日時（変われば点数を計算し直す）。"""
    files = [project / "ledger.json"] + sorted((project / "input" / "_text").glob("*特記*.txt"))
    return max((f.stat().st_mtime for f in files if f.exists()), default=0.0)


def choose(projects: Path, kind: str, ref: str = "", file: str = "", plan: bool = False,
           project: Path | None = None, why: list[str] | None = None,
           ranked: list | None = None, prepared: bool = False) -> tuple[references.Ref, references.Doc, list[str]]:
    """使う参考報告書と文書を選ぶ。ref は「種類/参考業務」か参考業務の名前、file はファイル名。
    ref を指定しなければ、同じ業務区分の参考報告書のうち、今回の業務（project）に近いものを選ぶ（score）。
    prepared：参考報告書をすべて読み込んだ直後なら、ref（種類/参考業務）だけを読む。"""
    res = references.prepare(projects, only=ref if prepared else "")
    refs = res.refs
    if ref:
        k, _, n = ref.rpartition("/")
        refs = [r for r in refs if r.name == n and (not k or r.kind == k)]
        if not refs:
            raise OutlineError(f"参考報告書「{ref}」が見つかりません（projects/{references.ROOT_NAME}/<種類>/<参考業務>/）")
    else:
        refs = [r for r in refs if r.kind == kind] or []
        if not refs:
            raise OutlineError(f"{kind or '業務区分'}の参考報告書がありません。画面の「参考報告書」で過去の業務の報告書（PDF・Word・Excel）を入れて読み込んでください")
    cands = []
    for r in refs:
        for d in r.docs:
            if file and d.pdf.name != file:
                continue
            if d.chapters:
                cands.append((r, d))
    if not cands:
        raise OutlineError("章（「第1章 …」）が見つかる参考報告書のファイルがありません" + (f"（{file}）" if file else "")
                           + "。目次.md で章が分かれているか確かめてください")
    if plan and not file:
        plans = [c for c in cands if _is_plan(c[1].pdf.stem)]
        if plans:
            cands = plans
        elif why is not None:
            # 業務計画書のファイルがなければ、報告書の中の業務計画書に当たる章（業務概要・実施方針・業務工程…）を使う
            why.append("参考の業務計画書のファイルがないので、参考報告書の中の業務計画書に当たる章（第1112条の記載事項の見出しが多い章）を使いました")
        else:
            raise OutlineError("章（「第1章 …」「1. …」）が見つかる参考の業務計画書（名前に「計画書」を含むファイル）がありません")
    # 報告書を先に（業務計画書・数量計算書などは後）。業務計画書のときは業務計画書を先に。同じなら章の多いもの
    scores = {id(d): score(project, r, d) for r, d in cands} if project is not None and not ref else {}
    pt = lambda d: scores.get(id(d), (0.0, ""))[0]  # noqa: E731
    if plan:
        cands.sort(key=lambda x: ("業務計画書" not in x[1].pdf.stem, -pt(x[1]), -len(x[1].chapters)))
    else:
        cands.sort(key=lambda x: ("報告書" not in x[1].pdf.stem or "計画書" in x[1].pdf.stem, -pt(x[1]), -len(x[1].chapters)))
    if why is not None and scores and len(cands) > 1:
        why.append(f"参考報告書は今回の業務に近いものを選びました（{scores[id(cands[0][1])][1]}）")
    others = [f"{r.kind}/{r.name}/{d.pdf.name}" for r, d in cands[1:]]
    if ranked is not None:
        ranked[:] = cands
    return cands[0][0], cands[0][1], others


def plan_part(heads: list[Heading]) -> list[Heading]:
    """報告書の中の業務計画書に当たる章（第1112条の記載事項の見出しがいちばん多い章。3つ以上）の節・項を、
    業務計画書の章・節にした見出し。見つからなければ空。"""
    from . import plancheck
    groups: list[list[Heading]] = []
    for h in heads:
        if h.level == 1:
            groups.append([h])
        elif groups:
            groups[-1].append(h)
    best, best_n = None, 0
    for g in groups:
        titles = [h.title for h in g if h.level == 2]
        n = sum(1 for _, words, nots in plancheck.ITEMS if plancheck._match(titles, words, nots))
        if n > best_n:
            best, best_n = g, n
    if not best or best_n < 3:
        return []
    out, k, j = [], 0, 0
    for h in best[1:]:
        if h.level == 2:
            k, j = k + 1, 0
            out.append(Heading(1, f"第{k}章", h.title, h.page, h.tables))
        elif k:
            j += 1
            out.append(Heading(2, f"{k}.{j}", h.title, h.page, h.tables))
    return out


def _is_plan(stem: str) -> bool:
    return "計画書" in stem and not any(w in stem for w in ("変更", "照査"))


_BRIDGE_TOKENS = ("〔橋梁諸元〕", "〔点検・調査履歴〕", "〔補修・補強履歴〕", "〔損傷一覧〕", "〔第三者被害の記録〕", "〔橋梁点検結果一覧〕")


def bridge_names(project: Path) -> list[str]:
    """点検データの橋梁名（なければ橋梁一覧の橋梁名）。記入前のひな形は除く。"""
    from . import bridge
    from .bridgetables import _bridges
    names = [str(i.bridge.get("橋梁名")) for i in _bridges(Path(project))[0]]
    if not names:
        listing = Path(project) / "bridge" / bridge.LIST_NAME
        if listing.is_file():
            names = [r["橋梁名"] for r in bridge.read_list(listing) if r.get("橋梁名")]
    return list(dict.fromkeys(n for n in names if n and n != bridge.PLACEHOLDER))


def per_bridge(lines: list[str], names: list[str]) -> tuple[list[str], int]:
    """橋ごとの節（橋梁諸元・点検履歴・損傷などの印が2つ以上ある節の子の節）を橋の数だけ繰り返し、印に橋梁名をつける。"""
    def level(ln: str) -> int:
        m = re.match(r"^(#{1,6})\s", ln)
        return len(m.group(1)) if m else 0
    out, i, n = [], 0, 0
    while i < len(lines):
        lv = level(lines[i])
        if lv:
            j = i + 1
            while j < len(lines) and not (level(lines[j]) and level(lines[j]) <= lv):
                j += 1
            block = lines[i + 1:j]
            kids = [k for k, ln in enumerate(block) if level(ln) == lv + 1]

            def many(part: list[str]) -> bool:
                text = "\n".join(part)
                return sum(t in text for t in _BRIDGE_TOKENS) >= 2

            def sub(k: int) -> list[str]:   # 子の節 k の中身（次の同じ深さ以上の見出しまで）
                e = k + 1
                while e < len(block) and not (level(block[e]) and level(block[e]) <= level(block[k])):
                    e += 1
                return block[k:e]
            deeper = any(level(ln) > lv and many(sub(k)[1:]) for k, ln in enumerate(block) if level(ln))
            if kids and lv < 5 and many(block) and not deeper and not any("〔橋梁点検結果一覧〕" in ln for ln in block):
                head, rest = block[:kids[0]], block[kids[0]:]
                out += [lines[i]] + head
                for name in names:
                    out += ["#" * (lv + 1) + f" {name}", ""]
                    for ln in rest:
                        if level(ln):
                            ln = "#" + ln
                        for t in _BRIDGE_TOKENS:
                            ln = ln.replace(t, t[:-1] + f"：{name}〕")
                        out.append(ln)
                n += 1
                i = j
                continue
        out.append(lines[i])
        i += 1
    return out, n


def _ref_headings(r, doc) -> list[Heading]:
    """参考報告書の章・節・項の見出し（写さない言葉は伏せる）。"""
    words = r.words
    heads: list[Heading] = []
    for ch in doc.chapters:
        heads.append(Heading(1, f"第{ch.no}{ch.unit}", _mask(ch.title, words), ch.first_page))
        body_path = r.path / ch.file
        body = body_path.read_text(encoding="utf-8").splitlines() if body_path.exists() else []
        secs, first = scan(ch.no, body)
        heads[-1].tables = [(pg, [_mask(c, words) for c in cells]) for pg, cells in first]
        for h in secs:
            heads.append(Heading(h.level, h.number, _mask(h.title, words), h.page,
                                 [(pg, [_mask(c, words) for c in cells]) for pg, cells in h.tables]))
    return heads


def toc_binders(r, doc) -> list:
    """参考報告書の目次にあって、PDF に入っていない後ろの綴じる章（「第５編 打合せ記録簿」「第６編 照査記録」）。
    本文の最後の章より後の番号で、綴じる章（binder_of）に当たるものだけ（ほかの章は中身がわからないので足さない）。"""
    from . import pdftext
    if not doc.chapters:
        return []
    last, unit = doc.chapters[-1].no, doc.chapters[-1].unit
    pattern = references._HEN if unit == "編" else references._CHAPTER
    txt = r.path / references.TEXT_DIR / (pdftext.text_stem(doc.pdf) + ".txt")
    try:
        pg = references.pages(txt.read_text(encoding="utf-8"))
    except OSError:
        return []
    tocs = references._toc_pages(pg)
    found: dict[int, str] = {}
    for page, lines in pg:
        if page not in tocs:
            continue
        for ln in lines:
            head = references._TOC_LINE.split(ln)[0].rstrip(" -－‐…・.") if references._TOC_LINE.search(ln) else ln
            m = pattern.match(head)
            if m and (m.group("title") or "").strip() and ("sub" not in pattern.groupindex or not m.group("sub")):
                n = references._num(m.group("no"))
                found.setdefault(n, references._tidy_title(m.group("title").strip()))
    out, n = [], last + 1
    while n in found and binder_of(found[n]) is not None:
        out.append(references.Chapter(n, found[n], 0, 0, "", unit))
        n += 1
    return out


def _flat(title: str) -> str:
    return re.sub(r"[\s　・、（）()]+", "", re.sub(r"\[要確認[^\]]*\]", "", title))


def sibling(project: Path, kind: str, used: str, heads: list[Heading]) -> tuple[str, list[str]]:
    """同じ種別（業務名の種別が同じ）のもう1つの参考報告書と、その章・節のうち今回の章立てにないもの（言葉だけの目安）。"""
    try:
        ranked = ranking(project, kind)
    except Exception:  # 参考報告書を読めないときは比べない
        return "", []
    mine = next((x for x in ranked if f"{x[0]}/{x[1]}" == used), None)
    if mine is None:
        return "", []
    kind_of = lambda rid: Path(rid).name.split("_")[0]   # noqa: E731  参考業務の名前の種別（「道路詳細設計_サンプル1」→「道路詳細設計」）
    jt = kind_of(mine[0])
    other = next((x for x in ranked if x[0] != mine[0] and jt and kind_of(x[0]) == jt
                  and not _is_plan(Path(x[1]).stem)), None)
    if other is None:
        return "", []
    try:
        r2, doc2, _ = choose(project.parent, kind, other[0], other[1], False, project=project, prepared=True)
    except Exception:
        return "", []
    from .docx_writer import company_info
    company = str(company_info().get("会社名") or "")
    have = [_flat(h.title) for h in heads if _flat(h.title)]
    bound = {binder_of(h.title)[1] for h in heads if h.level == 1 and binder_of(h.title)}   # 今回の章立てにある綴じる章
    out, chapter, skip = [], "", False
    for h in _ref_headings(r2, doc2):
        t = _flat(h.title)
        if h.level == 1:
            chapter, skip = f"{h.number} {h.title}", binder(h.title) is not None   # 綴じる章の中の見出しは比べない
        if h.level > 2 or len(t) < 2 or (skip and h.level > 1):
            continue
        if h.level == 1 and skip and binder_of(h.title)[1] in bound:   # 同じものを綴じる章がある（チェックリスト・照査記録簿など）
            continue
        if re.search(r"[：:]", h.title) or (company and company in h.title):   # 表紙・奥付の「受託者：…」などは見出しでない
            continue
        if not any(_near(t, x) for x in have):
            out.append(f"{h.number} {h.title}" if h.level == 1 else f"{chapter} の {h.number} {h.title}")
    return f"{other[0]}/{other[1]}", out


def run(project_dir: str | Path, ref: str = "", file: str = "", force: bool = False, doc_kind: str = "報告書") -> Result:
    from . import locmap
    res = _build(project_dir, ref, file, force, doc_kind)
    if locmap.current(Path(project_dir)):       # もう位置図があれば、いま作ったひな形にも入れる
        done, _ = locmap.place(Path(project_dir), only=res.written)
        if done:
            res.notes.append(f"位置図を入れました：{'、'.join(done)}")
    from . import captions
    parts = res.ref.split("/")
    d = references.root(Path(project_dir).parent) / parts[0] / parts[1] if len(parts) >= 3 else None
    if d is not None and d.is_dir() and res.written:
        res.notes += captions.follow_ref(Path(project_dir), d, res.written)
    return res


def _build(project_dir: str | Path, ref: str = "", file: str = "", force: bool = False, doc_kind: str = "報告書") -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    kind = str(led.get("業務区分") or "")
    if doc_kind not in KINDS:
        raise OutlineError(f"作る書類は {'・'.join(KINDS)} のどれかです：{doc_kind}")
    plan = doc_kind == "業務計画書"
    why: list[str] = []
    ranked: list = []
    r, doc, others = choose(project.parent, kind, ref, file, plan, project=project, why=why, ranked=ranked)
    heads = _ref_headings(r, doc)
    name = f"{r.kind}/{r.name}/{doc.pdf.name}"
    res = Result(name, heads)
    res.notes += why
    rv = references.review_status(r.path)
    if (r.path / references.WORDS_NAME).exists() and not rv["reviewed"]:
        res.notes.append(f"参考報告書（{r.kind}/{r.name}）の写さない言葉は" + ("見直した後に変わり、まだ見直していません" if rv["changed"] else "まだ技術者が見直していません")
                         + "。見出しを伏せる言葉（業務名・地名・氏名）が足りないことがあります（管理者が画面の「参考報告書」で見直す）")
    _style(project, r, doc, name, doc_kind, force, res)
    drafts = project / "drafts"
    drafts.mkdir(exist_ok=True)
    unit = "シート" if doc.pdf.suffix.lower() == ".xlsx" else "p."
    if plan:
        if not _is_plan(doc.pdf.stem):
            part = plan_part(heads)
            if not part and not (ref or file):
                # 近い参考報告書に業務計画書に当たる章がなければ、同じ業務区分のほかの参考報告書（近い順）から探す
                for r2, d2 in ranked[1:]:
                    part = plan_part(_ref_headings(r2, d2))
                    if part:
                        res.notes.append(f"参考報告書（{name}）に業務計画書に当たる章がないので、"
                                         f"{r2.kind}/{r2.name}/{d2.pdf.name} の業務計画書に当たる章を使いました")
                        r, doc, name = r2, d2, f"{r2.kind}/{r2.name}/{d2.pdf.name}"
                        res.ref = name
                        break
            if not part:
                if ref or file:
                    raise OutlineError(f"参考報告書（{name}）に業務計画書に当たる章（業務概要・実施方針・業務工程などの見出しのある章）が見つかりません。"
                                       "名前に「計画書」を含む業務計画書のファイルを参考報告書に入れるか、ほかの参考報告書を選んでください")
                res.notes.append(f"参考報告書に業務計画書に当たる章が見つからないので、{name} の見出しは使わず、"
                                 "共通仕様書 第1112条の記載事項を章にした標準のひな形にしました")
            heads = part
            res.headings = heads
            if heads:
                res.notes.append(f"業務計画書の章立ては、参考報告書の「{heads[0].number} {heads[0].title}」から始まる見出しを使いました")
        _plan(project, led, r, doc, name, heads, force, res, unit)
        _finish(drafts, res, name, doc, others, "業務計画書の章立て")
        return res

    # 本文を書かずに綴じる章（数量計算書・打合せ記録簿・照査記録簿など）は、中に綴じた資料の見出しを使わない
    kept, skip = [], False
    for h in heads:
        if h.level == 1:
            skip = binder(h.title) is not None
            kept.append(h)
        elif not skip:
            kept.append(h)
    if len(kept) != len(heads):
        res.notes.append(f"綴じる章の中の見出し {len(heads) - len(kept)}個（綴じた資料の見出し）は使いませんでした")
        heads[:] = kept
        res.headings = heads
    extra_chs = toc_binders(r, doc)
    if extra_chs:
        heads += [Heading(1, f"第{c.no}{c.unit}", c.title, 0) for c in extra_chs]
        res.headings = heads
        res.notes.append("参考報告書の目次にあって PDF に入っていない綴じる章（"
                         + "・".join(f"第{c.no}{c.unit} {c.title}" for c in extra_chs) + "）を章立てに足しました")

    # 章立て
    lines = ["# 報告書の章立て（案）", "",
             f"【下書き】参考報告書（{name}）の章・節の見出しを基にした案。章・節の構成は、特記仕様書の業務内容に合わせて技術者が足し引きする。",
             "本文・数値・表の中身は参考報告書から写さず、今回の業務台帳と資料から書く。", ""]
    for h in heads:
        lines.append(("  " * (h.level - 1)) + f"- {h.number} {h.title}")
    extra, missing, spec = contrast(project, heads)
    if (extra or missing) and spec.startswith(STANDARD):
        lines += ["", f"## 業務内容の条との対比（目安。{spec}。項目名と見出しの言葉だけを比べた。実際の業務内容は特記仕様書による）", ""]
        lines.append("- 見出しにない業務内容の項目（章・節を足すか、どの章に書くかを決める）：" + "、".join(missing))
        res.notes.append(f"特記仕様書がないので、業務台帳の業務内容に当たる共通仕様書の条（{spec.split('（')[1].split('。')[0]}）の業務内容と章立てを比べました。"
                         f"見出しにない業務内容の項目：{'、'.join(missing)}。章立て（drafts/{OUTLINE}）の最後に書きました。足し引きは技術者が決める")
    elif extra or missing:
        lines += ["", f"## 特記仕様書の業務内容との対比（目安。{spec} の業務内容の条の項目名と見出しの言葉だけを比べた）", ""]
        if extra:
            lines.append("- 業務内容の項目にない章（今回の業務にあるか確かめ、なければ消す）：" + "、".join(extra))
        if missing:
            lines.append("- 見出しにない業務内容の項目（章・節を足すか、どの章に書くかを決める）：" + "、".join(missing))
        res.notes.append(f"特記仕様書（{spec}）の業務内容と章立てを比べました。"
                         + (f"業務内容の項目にない章：{'、'.join(extra)}。" if extra else "")
                         + (f"見出しにない業務内容の項目：{'、'.join(missing)}。" if missing else "")
                         + "章立て（drafts/" + OUTLINE + "）の最後に書きました。足し引きは技術者が決める")
    other, more = sibling(project, kind, name, heads)
    if more:
        lines += ["", f"## もう1つの参考報告書（{other}）にあって、この章立てにない章・節（目安。見出しの言葉だけを比べた）", "",
                  "今回の業務に要るかを技術者が確かめ、要る章・節は足す。", ""]
        lines += [f"- {x}" for x in more]
        res.notes.append(f"同じ種別のもう1つの参考報告書（{other}）にあって、この章立てにない章・節 {len(more)}個を章立ての最後に書きました")
    _write(drafts / OUTLINE, "\n".join(lines) + "\n", force, res)

    # 章ごとのひな形
    bridges = bridge_names(project) if str(led.get("業務区分") or "") == "橋梁点検" else []
    bridges = bridges if len(bridges) > 1 else []
    groups: dict[str, list[Heading]] = {}
    current: list[Heading] = []
    for h in heads:                      # 章の見出しの後に続く節・項（「（１）」の項も）をその章のものにする
        if h.level == 1:
            current = groups.setdefault(h.number, [])
        current.append(h)
    shown: set[str] = set()          # もう入れた 〔設計諸元〕 の印
    for ch in list(doc.chapters) + extra_chs:
        mine = _without_items(groups.get(f"第{ch.no}{ch.unit}", []))
        title = mine[0].title
        out = [f"# 第{ch.no}{ch.unit} {title}", ""]
        if binder(title) is None:
            out += summary_checklist(title, led)
        for i, h in enumerate(mine):
            if h.level > 1:
                out += ["#" * h.level + f" {h.number} {h.title}", ""]
            out += table_md(h, unit)
            nxt = mine[i + 1] if i + 1 < len(mine) else None
            if nxt is None or nxt.level <= h.level:
                ref_page = f"p.{h.page}" if unit == "p." else f"{h.page}枚目のシート"
                pf = prefill(h.title, project, led) if h.level > 1 else binder(h.title)
                if pf is None and led is not None and _in_method(mine, i):
                    pf = method.section(h.title, project, led) or None
                bound = h.level == 1 and pf is not None
                if h.level == 1 and pf is None:   # 節のない章でも、表の差し込み（〔設計条件〕など）になる題名なら使う
                    pf2 = prefill(h.title, project, led)
                    pf = pf2 if pf2 and pf2[0].startswith("〔") and pf2[0] != "〔その他の事項〕" else None   # 報告書の「その他」の章は計画書の事項にしない
                if pf is None and survey.TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)):
                    g = method.guide("現地踏査", project, led) if led is not None else ""
                    pf = [survey.TOKEN, "", "（Word にするとき、現地踏査の記録（drafts/現地踏査の記録.csv）の表と写真に置き換わる）", "",
                          f"[要確認：表のほかに書くこと（地形・周辺の状況のまとめ、設計上の課題など）を書く{'。目安（' + g + '）' if g else ''}。"
                          f"書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（内容は写さない）。踏査の予定を書く節なら、上の印を消して本文を書く]", ""]
                if pf is None and survey.PHOTO_TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)) and survey.TOKEN not in out:
                    pf = [survey.PHOTOS, "", "（Word にするとき、現地踏査の記録（drafts/現地踏査の記録.csv）の写真と題に置き換わる。踏査の写真でなければ、上の印を消して〔写真：ファイル名〕を書く）", ""]
                if pf is None and led is not None and led.get("業務区分") == "設計" and (mark := siteinfo.token(h.title)):
                    pf = [mark, "", f"（Word にするとき、現況の整理（drafts/{siteinfo.LIST_NAME}）の{'表' if siteinfo.is_table(mark[4:-1]) else '文・図・出典'}に置き換わる）", "",
                          f"[要確認：ほかに書くことがあれば書く。書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（内容は写さない）。確かめたらこの行を消す]", ""]
                if pf is None and handover.TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)):
                    pf = [handover.TOKEN, "", "（Word にするとき、申し送り事項の一覧（drafts/申し送り事項.csv）の表に置き換わる。申し送り先で絞るときは〔申し送り事項：施工〕のように書く）", "",
                          f"[要確認：表のほかに書くこと（課題の背景など）があれば書く。書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（内容は写さない）。確かめたらこの行を消す]", ""]
                if pf is None and led is not None and led.get("業務区分") == "設計" and estimate.TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)):
                    pf = [estimate.TOKEN, "", "（Word にするとき、概算工事費の一覧（drafts/概算工事費.csv）と数量計算データから計算した表に置き換わる。案・工区で絞るときは〔概算工事費：第1案〕のように書く）", "",
                          f"[要確認：表のほかに書くこと（単価の出どころ、含めていない費用など）を書く。書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（数値は写さない）。確かめたらこの行を消す]", ""]
                if pf:
                    out += pf
                    if pf[0].startswith("〔設計条件：") or pf[0] == "〔設計条件〕" and "値の決め方" in "".join(pf):
                        out += [f"[要確認：書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（数値・名称・結論は写さない）。書いたらこの行を消す]", ""]
                    if bound:
                        res.bound += 1
                    else:
                        res.filled += 1
                    continue
                if led is not None and led.get("業務区分") == "設計" and (marks := construction.tokens(h.title, title, tuple(x.title for x in mine if x is not h))):
                    out += ["\n\n".join(marks), "", "（Word にするとき、施工計画の記録（drafts/施工計画.csv・施工計画_工程.csv）の表に置き換わる）", ""]
                if led is not None and led.get("業務区分") == "設計" and (mark := obstacles.token(h.title)):
                    out += [mark, "", "（Word にするとき、支障物件・埋設物の一覧（drafts/支障物件一覧.csv）の表に置き換わる）", ""]
                if led is not None and led.get("業務区分") == "設計" and recycling.TITLES.fullmatch(re.sub(r"[\s　]+", "", h.title)):
                    out += [recycling.TOKEN, "", "（Word にするとき、リサイクル計画の記録（drafts/リサイクル計画_資材.csv・リサイクル計画_副産物.csv）の表に置き換わる）", ""]
                if led is not None and led.get("業務区分") == "設計" and (mark := improve.token(h.title)):
                    out += [mark, "", f"（Word にするとき、検討の記録（drafts/{improve.LIST_NAME}）の表に置き換わる）", ""]
                if led is not None and led.get("業務区分") == "設計" and (mark := specs.token(h.title, (*_parents(mine, i), title))) and mark not in shown:
                    shown.add(mark)          # 同じ表を報告書の中で繰り返さない
                    out += [mark, "", f"（Word にするとき、設計諸元の一覧（drafts/{specs.LIST_NAME}）の表に置き換わる）", ""]
                mark, main = calcs.token(h.title, _parents(mine, i)) if led is not None and led.get("業務区分") == "設計" else ("", False)
                if mark:
                    out += [mark, "", f"（Word にするとき、計算結果の一覧（drafts/{calcs.LIST_NAME}）の表に置き換わる。構造物も絞るときは〔計算結果：A1橋台＋竪壁〕のように書く）", ""]
                if main:
                    out += [f"[要確認：表のほかに書くこと（結果のまとめなど）があれば書く。書き方は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にする（数値は写さない）。"
                            "この節に入れる行だけに絞られているか確かめたらこの行を消す]", ""]
                    res.filled += 1
                    continue
                what = compare.subject(h.title) if led is not None and led.get("業務区分") == "設計" else ""
                if what:
                    out += [f"〔比較検討：{what}〕", "", "（Word にするとき、比較検討の記録（drafts/比較検討.csv）の比較表と採用した案に置き換わる）", "",
                            f"[要確認：「{what}」の案を比べる節なら、画面の「比較検討」の表に案を書く。比べる案がない節なら上の印を消す。確かめたらこの行を消す]", ""]
                out += [f"[要確認：この{'章' if h.level == 1 else '節'}の本文を今回の業務台帳と資料から書く。"
                        f"書き方・表の形は参考報告書 {r.name}「{doc.pdf.name}」{ref_page} を参考にし、数値・名称・結論は写さない]", ""]
                g = method.guide(h.title, project, led) if led is not None else ""
                if g:
                    out += [f"[要確認：この{'章' if h.level == 1 else '節'}に書くことの目安（{g}）。書いたらこの行を消す]", ""]
                hs = [] if g.startswith("特記仕様書") else hints(h.title, project)   # 特記仕様書の同じ所を2度示さない
                if hs:
                    out += ["[要確認：今回の資料の手がかり：" + "／".join(h_.replace("]", "）") for h_ in hs) + "（書いたらこの行を消す）]", ""]
                    res.hinted += 1
        if bridges:
            out, n_split = per_bridge(out, bridges)
            res.split += n_split
        fname = f"報告書_第{ch.no}章" + (f"_{_safe(title)}" if _safe(title) else "") + ".md"
        existing = sorted(drafts.glob(f"報告書_第{ch.no}章*.md"))
        target = drafts / fname
        if existing and not force:
            res.skipped += existing
            continue
        for e in existing:
            if e != target:
                e.unlink()
        _write(target, "\n".join(out).rstrip() + "\n", True, res)

    if force:
        # 作り直したとき、新しい章立てにない古い章の下書き（前の参考報告書の第6章など）は drafts/_前のひな形/ に移す
        from .report import chapters as _chs
        now = {ch.no for ch in list(doc.chapters) + extra_chs}
        old = [c.path for c in _chs(project) if c.no not in now]
        if old:
            keep = drafts / OLD_DIR
            keep.mkdir(exist_ok=True)
            for f in old:
                f.replace(keep / f.name)
            res.notes.append(f"新しい章立てにない前の章の下書き {len(old)}件（{'、'.join(f.name for f in old[:3])}）を "
                             f"drafts/{OLD_DIR}/ に移しました（消していません。要らなければ技術者が消す）")
    _finish(drafts, res, name, doc, others, "報告書の章立て")
    return res


def _finish(drafts: Path, res: Result, name: str, doc, others: list[str], what: str) -> None:
    heads = res.headings
    # 参考にした報告書の記録
    rec = drafts / RECORD
    entry = f"- {what}（kenkon outline）：参考報告書 {name} 第1章〜第{doc.chapters[-1].no}章の章・節の見出し（本文は写していない）"
    text = rec.read_text(encoding="utf-8") if rec.exists() else "# 参考にした報告書\n\n（成果品に入れない）\n\n"
    if entry not in text:
        rec.write_text(text.rstrip() + "\n" + entry + "\n", encoding="utf-8")

    if res.filled:
        res.notes.append(f"業務の目的・業務概要・業務項目・貸与資料・成果品・打合せ・基準・工程・照査計画・体制などの {res.filled}節を、"
                         "特記仕様書と業務台帳から写して埋めました（写しただけ。技術者が確かめる）")
    if res.bound:
        res.notes.append(f"数量計算書・打合せ記録簿・照査記録簿など {res.bound}章は、本文を書かずに建コンナビの成果を綴じる章として示しました")
    if res.split:
        res.notes.append(f"橋ごとの節（橋梁諸元・点検履歴・損傷など）を点検データの橋の数だけ繰り返し、印に橋梁名をつけました（{res.split}か所）")
    if res.hinted:
        res.notes.append(f"{res.hinted}節に、見出しの言葉が出てくる今回の資料（input/ の特記仕様書・設計書など）のページを「手がかり」としてつけました")
    n_sec = sum(1 for h in heads if h.level > 1)
    if not n_sec:
        res.notes.append("節（n.1 …）の見出しが見つかりませんでした。章だけのひな形です")
    n_tab = sum(len(h.tables) for h in heads)
    if n_tab:
        res.notes.append(f"参考の表 {n_tab}個の見出しの行（列の名前）を表の形として入れました（中身の行は [要確認：今回の値]）")
    masked = sum(1 for h in heads if "[要確認：今回の名称]" in h.title)
    if masked:
        res.notes.append(f"見出しの {masked}か所で、参考報告書の名称（写さない言葉）を [要確認：今回の名称] にしました")
    if res.skipped:
        res.notes.append("既にある下書きは書き換えていません：" + "、".join(p.name for p in res.skipped)
                         + "（作り直すときは --force。書いた本文も消えます）")
    if others:
        res.notes.append("ほかに使える参考報告書：" + "、".join(others[:5]) + "（--ref・--file で選べる）")
    res.notes.append("章・節の構成が今回の業務（特記仕様書の業務内容）に合っているかは技術者が確かめ、足し引きする")


def _plan(project: Path, led, r, doc, name: str, heads: list[Heading], force: bool, res: Result, unit: str) -> None:
    """業務計画書のひな形（drafts/業務計画書.md の1ファイル）。第1112条の記載事項が見出しになければ節を補う。"""
    from . import plancheck
    target = project / "drafts" / PLAN_NAME
    page = lambda h: f"p.{h.page}" if unit == "p." else f"{h.page}枚目のシート"  # noqa: E731
    out = ["# 業務計画書", "",
           f"【下書き】参考の業務計画書（{name}）の章・節の見出しを基にしたひな形。本文・数値・氏名は写さず、"
           f"今回の業務台帳・特記仕様書から書く。章・節の構成は技術者が決める。", "",
           f"業務名：{led.get('業務名') or '[要確認：業務名]'}", ""]
    for i, h in enumerate(heads):
        number = h.number.removeprefix("第").rstrip("章編") + "." if h.level == 1 else h.number
        out += ["#" * (h.level + 1) + f" {number} {h.title}", ""]
        out += table_md(h, unit)
        nxt = heads[i + 1] if i + 1 < len(heads) else None
        if nxt is None or nxt.level <= h.level:
            pf = prefill(h.title, project, led) or (method.section(h.title, project, led) if _in_method(heads, i) else None)
            if pf:
                out += pf
                res.filled += 1
                continue
            out += [f"[要確認：この{'章' if h.level == 1 else '節'}を今回の業務台帳と特記仕様書から書く。"
                    f"書き方・表の形は参考の業務計画書 {r.name}「{doc.pdf.name}」{page(h)} を参考にし、数値・名称・氏名は写さない]", ""]
            hs = hints(h.title, project)
            if hs:
                out += ["[要確認：今回の資料の手がかり：" + "／".join(h_.replace("]", "）") for h_ in hs) + "（書いたらこの行を消す）]", ""]
                res.hinted += 1
    titles = [h.title for h in heads]
    added = []
    for item, words, nots in plancheck.ITEMS:
        if not plancheck._match(titles, words, nots):
            added.append(item)
    if added:
        n = max((int(h.number.removeprefix("第").rstrip("章編")) for h in heads if h.level == 1), default=0)
        for k, item in enumerate(added, n + 1):
            pf = prefill(item.split("（")[0], project, led)   # 業務台帳・記録から埋められる項目（〔成果品〕〔使用する主な機器〕など）
            out += [f"## {k}. {item}", "",
                    f"[要確認：{plancheck.BASIS}の記載事項「{item}」。参考の業務計画書の見出しにないので補った。"
                    + ("下の内容を確かめ、" if pf else "今回の業務台帳・特記仕様書から書くか、")
                    + "ほかの章に含めるなら見出しを合わせる]", ""] + (pf or [])
        res.notes.append("第1112条の記載事項のうち参考の業務計画書の見出しにないものを章として補いました："
                         + "、".join(added))
    if target.exists() and not force:
        res.skipped.append(target)
        return
    target.write_text("\n".join(out).rstrip() + "\n", encoding="utf-8")
    res.written.append(target)
    res.notes.append("書いたら「業務計画書の記載事項を確かめる」（plancheck）で記載事項・台帳と同じ氏名などを確かめる")


def _style(project: Path, r, doc, name: str, doc_kind: str, force: bool, res: Result) -> None:
    """参考報告書が Word なら、本文を消した書式の見本（書式/<書類>.docx）を作る（report・docx がその書式を使う）。"""
    from . import wordstyle
    out = wordstyle.path(project, doc_kind)
    if doc.pdf.suffix.lower() != ".docx":
        if not out.exists():
            res.notes.append(f"参考報告書が Word ではないので、Word にするときは会社の標準の書式を使います"
                             f"（書式をそろえるなら Word の参考報告書を --file で選ぶか、{wordstyle.DIR}/{out.name} に書式の Word を置く）")
        return
    if out.exists() and not force:
        res.notes.append(f"書式の見本（{wordstyle.DIR}/{out.name}）は既にあるので作り直していません")
        return
    try:
        w = wordstyle.make(doc.pdf, out, name, r.words)
    except Exception as e:  # noqa: BLE001  壊れた Word
        res.notes.append(f"書式の見本を作れませんでした（{type(e).__name__}）。Word にするときは会社の標準の書式を使います")
        return
    res.written.append(out)
    res.notes.append(f"参考報告書の書式（{w.notes[0]}）から書式の見本（{wordstyle.DIR}/{out.name}。本文・ヘッダー等の文字は消した）を作りました。"
                     f"{'報告書をまとめる（report）' if doc_kind == '報告書' else '業務計画書を Word にする（docx）'}ときにこの書式を使います")
    if w.cover:
        res.notes.append(w.notes[1])


def _write(path: Path, text: str, force: bool, res: Result) -> None:
    if path.exists() and not force:
        res.skipped.append(path)
        return
    path.write_text(text, encoding="utf-8")
    res.written.append(path)
