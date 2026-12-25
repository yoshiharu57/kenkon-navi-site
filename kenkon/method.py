"""業務計画書・報告書の「実施方法」の下書き（業務内容の項目ごとに、何をどう進めるか）。

- 項目ごとの文は、特記仕様書の業務内容にその項目の説明があればその文、なければ共通仕様書の設計種別・調査種別の条の文
  （spectext.py。原本の写し）。「受注者は、…するものとする。」は「…する。」にする。言い換え・要約はしない。
- 特記仕様書の業務内容に見当たらない項目と、条件つきの項目には、行うかを確かめる [要確認] をつける。
- どちらにも説明がない項目は [要確認]。現場の条件に合わせた進め方・機器・体制は技術者が書く。
表の差し込みではなく、下書きにそのまま書く（技術者が直すため）。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from . import spectext

TITLES = re.compile(r"(?:業務の?|作業の?|設計の?|調査の?|点検の?)?(?:実施|作業)方法(?:及び手順)?|業務の?実施(?:方法|手順)")
_DRAWINGS = re.compile(r"^(?:概略)?設計図$|^図面作成$")
CONFIRM = "技術者が直し、確かめたらこの行を消す"                  # 写したままの節についている案内（消えれば技術者が確かめたもの）
_ALWAYS = ("設計計画", "計画準備", "照査", "報告書作成")      # 特記仕様書の業務内容に書いてなくても行う項目
_ERODE = re.compile(r"砂防|地すべり|急傾斜|雪崩|渓流|土石流|流木対策|山腹")


def plain(text: str) -> str:
    """「受注者は、…するものとする。」→「…する。」（計画書の文の形にするだけで、内容は変えない）。"""
    t = text.translate(str.maketrans("｡､･", "。、・"))
    t = re.sub(r"(^|(?<=[。、）　]))受注者は、?", "", t)
    t = re.sub(r"(?<=[うくすつぬむるい])(?:もの|こと)とする(?=[。（]|$)", "", t)
    t = re.sub(r"(?<=[うくすつぬむるい])こと。", "。", t)
    t = re.sub(r"(?<![書様])第(1\d{3})条", r"共通仕様書第\1条", t)
    return t.strip()


def _no(n: int) -> str:
    return f"（{unicodedata.normalize('NFKC', str(n)).translate(str.maketrans('0123456789', '０１２３４５６７８９'))}）"


def _body(paras: list[str]) -> list[str]:
    """段落 → 下書きの行。「１） 平面図」のような題は次の文とつないで箇条書きにする。"""
    out: list[str] = []
    title = ""
    short = lambda p: bool(re.match(r"^\s*[①-⑳]", p)) and len(p) <= 24 and not re.search(r"[。、]", p)  # noqa: E731
    packed: list[str] = []
    for i, p in enumerate(paras):       # 「① 本堰堤」「② 副堰堤」のような言葉だけの並びは1行にまとめる
        if short(p) and i and short(paras[i - 1]) and packed:
            packed[-1] += "、" + spectext._title(p).strip()
        else:
            packed.append(p)
    for p in packed:
        m = re.match(r"^\s*(?:[１-９0-9]{1,2}[）)]|[①-⑳]|[・･])\s*(.*)$", p)
        t = plain(m.group(1) if m else p)
        if not t:
            continue
        if m:
            if title:
                out.append(f"- {title}")
            title = ""
            if len(t) <= 30 and not re.search(r"[。、]", t):
                title = t
            else:
                out.append(f"- {t}")
        elif title:
            out.append(f"- {title}：{t}")
            title = ""
        else:
            out.append(t)
    if title:
        out.append(f"- {title}")
    lines: list[str] = []
    for x in out:               # 段落の間は1行あける（箇条書きは続ける）
        if lines and not (x.startswith("- ") and lines[-1].startswith("- ")):
            lines.append("")
        lines.append(x)
    return lines


def _drawings(paras: list[str], ref: str) -> list[str] | None:
    """設計図の項目：図面ごとの作図の内容は長いので、図面の名前と条の番号だけにする。"""
    names = [t for p in paras if re.match(r"^\s*[１-９0-9]{1,2}[）)]", p) and len(t := spectext._title(p).strip()) <= 24 and not re.search("[。、]", t)]
    return [f"{'、'.join(names)}を作成する（図面ごとの内容は共通仕様書{ref}による）。"] if len(names) >= 2 else None


# ---- 特記仕様書の項目の説明 ----

_NUM = re.compile(r"^\s*(?:[（(]\s*[0-9０-９]{1,2}\s*[）)]|[0-9０-９]{1,2}\s*[）)．.]|[0-9０-９]{1,2}(?=[\s　])|[・･○●◯■□◆◇](?![○●◯])|[①-⑳])[\s　]*")
_STOP = re.compile(r"^\s*(?:第\s*[0-9０-９]+\s*[条章]|【[^】]*業務】|=====)")


_TABLE = re.compile(r"^\s*(?:[^\s。、]+[ 　]+){2,}[^\s。、]+\s*$|^\s*[^\s。、]{2,12}概要\s*$|^\s*実施概要\s*$")


def _repeated(project: Path, name: str, item: str) -> bool:
    """「・調査時期及び回数」「・調査方法」のように、いくつもの項目の下でくり返す小見出しか（業務内容の項目ではない）。"""
    text = (Path(project) / "input" / "_text" / name).read_text(encoding="utf-8")
    return sum(bool(re.match(r"^\s*[・･]", ln)) and spectext.flat(ln) == spectext.flat(item) for ln in text.splitlines()) >= 2


def _tidy(t: str) -> str:
    return re.sub(r"(?<=[^\x00-\x7f])[ 　]+(?=[^\x00-\x7f])", "", t.strip())


def spec_texts(project: Path, items: list[str], name: str) -> dict[str, list[str]]:
    """特記仕様書の業務内容の項目 → その下に書いてある説明の段落（なければ入れない）。"""
    f = Path(project) / "input" / "_text" / name
    if not name or not f.is_file():
        return {}
    lines = [ln for ln in f.read_text(encoding="utf-8").splitlines()
             if not ln.startswith("=====") and not re.fullmatch(r"\s*【[\d\-ー－]+】\s*", ln)]
    keys = {spectext.flat(i): i for i in items}
    out: dict[str, list[str]] = {}
    for n, ln in enumerate(lines):
        m = _NUM.match(ln)
        key = keys.get(spectext.flat(ln[m.end():])) if m else None
        if key is None or key in out:
            continue
        body: list[str] = []
        for q in lines[n + 1:]:
            mq = _NUM.match(q)
            rest = _tidy(q[mq.end():]) if mq else ""
            said = [b for b in body if b.strip()]
            done = not said or said[-1].rstrip().endswith("。")
            if done and (_TABLE.match(q) or re.match(r"^\s*[0-9０-９][\s　]", q)):      # 次の表・次の条文に入った
                break
            if _STOP.match(q) or mq and (spectext.flat(rest) in keys or not re.match(r"^\s*[・･①-⑳]", q) and len(rest) <= 24 and not re.search("[。、]", rest)):
                break
            body.append(q.replace("※", "", 1) if q.strip().startswith("※") else q)
        paras = [_tidy(p) for p in spectext.join(body)]
        if sum(len(p) for p in paras) >= 15:
            out[key] = paras
    return out


# ---- 業務に当たる条 ----

@dataclass
class _Kind:
    """設計種別・調査種別の一覧（roadwork）にない条（砂防編、河川編の調査・計画、道路編の交通量調査など）。"""
    name: str
    part: str
    article: str
    works: list[str]
    aliases: list[str] = field(default_factory=list)
    conditional: dict = field(default_factory=dict)
    excludes: list[str] = field(default_factory=list)
    follows: str = ""


def _others(led, known: set[tuple[str, str]]) -> list[_Kind]:
    erode = bool(_ERODE.search(str(led.get("業務名") or "") + "、".join(str(x.get("項目") or "") for x in led.get("業務内容") or [] if isinstance(x, dict))))
    out = []
    for part in spectext.SOURCES:
        if part == "砂防編" and not erode:
            continue
        for art, a in spectext.load().get(part, {}).items():
            if (part, art) in known or len(a["名称"]) < 5:
                continue
            m = re.fullmatch(r"(.+?)及び(.+?)(予備設計|詳細設計)", a["名称"])
            out.append(_Kind(a["名称"], part, art, [i["名称"] for i in a["項目"]], [m.group(1) + m.group(3), m.group(2) + m.group(3)] if m else []))
    return out


def kinds_of(led, items: list[str]) -> list[tuple[str, object]]:
    """業務に当たる条（書く名前, 種別）。業務台帳の業務内容、なければ特記仕様書の業務内容の項目・業務名から探す。同じ条は1つにまとめる。"""
    from . import roadwork
    works = roadwork._works(led)
    found = [(w, k) for w, k, _ in roadwork.matched_kinds(led)]
    if not found:
        kinds: list = []
        for mode in ("設計", "環境調査"):
            try:
                kinds += roadwork.pick(roadwork.load(mode=mode)[1], led)
            except roadwork.RoadworkError:
                pass
        extra = _others(led, {(k.part, k.article) for k in kinds})
        name = re.sub(r"業務委託.*$", "", str(led.get("業務名") or ""))
        for source in (works, items, [name]):
            found = [(w, k) for w, k, _ in roadwork.match(source, extra + kinds)[0]]
            if found:
                break
    out: dict = {}
    for w, k in found:
        names, _ = out.setdefault((k.part, k.article), ([], k))
        if w not in names:
            names.append(w)
    return [("・".join(names), k) for names, k in out.values()]


# ---- 業務の目的・業務方針・節に書くこと ----

def aims(project: Path, led) -> list[str]:
    """特記仕様書に目的の文がないとき：業務に当たる条の「業務目的」の文。当たる条がなければ空。"""
    from . import outline
    out = []
    for _, k in kinds_of(led, outline.work_items(project)[0]):
        if t := spectext.aim(k.part, k.article):
            out += [plain(t) + f"（設計業務等共通仕様書 {k.article} {k.name}）", ""]
    if out:
        out += ["[要確認：特記仕様書に業務の目的の文が見つからないので、共通仕様書の標準の業務目的を写した。今回の路線・箇所と、何のための業務かを書いて直し、確かめたらこの行を消す]", ""]
    return out


def policy(project: Path, led) -> list[str]:
    """「業務方針」の下書き：何に基づいて行うか（業務台帳の適用基準）と、監督職員との連絡（共通仕様書 第1111条）。"""
    basis = [str(x).strip() for x in led.get("適用基準") or [] if str(x).strip()]
    out = ["本業務は、設計図書（設計書・特記仕様書など）及び次の基準等に基づいて実施する。", ""]
    out += [f"- {b}" for b in basis] or ["- [要確認：業務で使う基準（業務台帳の適用基準が空欄）]"]
    out += ["", "業務の実施中は、主任技術者が監督職員と常に密接な連絡をとり、業務の方針及び条件等の疑義を正す（共通仕様書第1111条）。", "",
            "[要確認：今回の業務で特に気をつけること（関連する業務との整合・現場の条件・関係者との調整など）を書く。書いたらこの行を消す]", ""]
    return out


_TAIL = re.compile(r"(?:の?(?:計画|設計|検討|選定|確認|整理|決定|作成|策定))+$")


def _cores(name: str) -> set[str]:
    return {c for x in re.split(r"[・、･]|及び|および|並びに", re.sub(r"[（(].*?[）)]", "", name))
            if len(c := _TAIL.sub("", spectext.flat(x))) >= 2}


def guide(title: str, project: Path, led, limit: int = 260) -> str:
    """報告書の節の題名に当たる業務内容の項目があれば、特記仕様書・共通仕様書が求めること（「節に書くこと」の案内）。なければ ""。
    「縦断計画」の節は「平面・縦断設計」の項目に当たる。"""
    from . import outline
    items, name = outline.work_items(project)
    items = [i for i in items if not _repeated(project, name, i)]
    kinds = kinds_of(led, items)
    title = re.sub(r"\[要確認[^\]]*\]", "", title)
    if not spectext.flat(title):
        return ""
    cut = lambda ps: (lambda t: t[:limit] + ("…" if len(t) > limit else ""))(" ".join(x.removeprefix("- ") for x in _body(ps) if x)).replace("]", "］").replace("[", "［")  # noqa: E731
    mine = next((i for i in items if spectext._same(i, title)), None)
    if mine and (text := spec_texts(project, items, name).get(mine)):
        return f"特記仕様書の業務内容「{mine}」：{cut(text)}"
    want = _cores(title)
    for test in (lambda w: spectext._same(w, title), lambda w: bool(want) and want <= _cores(w)):
        for _, k in kinds:
            for w in k.works:
                if test(w) and (got := spectext.find(k.part, k.article, w)):
                    return f"共通仕様書{got.ref}「{w}」：{cut(got.paras)}"
    return ""


def section(title: str, project: Path, led) -> list[str]:
    """「実施方法」の下に並ぶ項目ごとの節（「現地調査」「報告書作成」など）の下書き。特記仕様書の業務内容の説明、なければ
    共通仕様書の条の文を写す。どちらにもなければ空。"""
    from . import outline
    items, name = outline.work_items(project)
    items = [i for i in items if not _repeated(project, name, i)]
    mine = next((i for i in items if spectext._same(i, title)), None) or next(
        (i for i in items if any(spectext._same(x, title) for x in re.split("[・、]", i))), title)      # 「調査計画・計画準備」の項目の「計画準備」
    text, src = spec_texts(project, [*items, mine], name).get(mine), f"特記仕様書（{Path(name).stem}）の業務内容"
    if not text:
        got = next((g for _, k in kinds_of(led, items) for w in k.works
                    if spectext._same(w, title) and (g := spectext.find(k.part, k.article, w))), None)
        if not got:
            return []
        text, src = got.paras, f"共通仕様書{got.ref}"
    return [*_body(text), "", f"[要確認：{src}の「{title}」の文を写した。今回の現場・条件に合わせた進め方に{CONFIRM}]", ""]


# ---- 実施方法 ----

def markdown(project: Path, led) -> list[str]:
    """「実施方法」の節の下書きの行。業務内容がなければ空。"""
    from . import outline
    project = Path(project)
    items, name = outline.work_items(project)
    items = [i for i in items if not _repeated(project, name, i)]
    texts = spec_texts(project, items, name)
    kinds = kinds_of(led, items)
    out: list[str] = []
    used: set[str] = set()
    seen: dict[str, str] = {}          # 同じ文を2つめの設計種別でくり返さない
    from_spec = from_article = 0

    def put(no: int, title: str, lines: list[str], notes: list[str]) -> None:
        out.extend([f"{_no(no)}{title}", "", *lines, ""])
        for x in notes:
            out.extend([x, ""])

    n = 0
    for work, k in kinds:
        # 特記仕様書が項目を細かく並べているときだけ、ない項目を知らせる（種別の名前だけの特記仕様書では分からない）
        detailed = sum(any(spectext._same(i, w) for i in items) for w in k.works) >= 3
        out += [f"**{work}**", ""]
        used |= {i for i in items if spectext._same(i, work) or spectext._same(i, k.name) or spectext.flat(i) in spectext.flat(k.name)}
        for w in k.works:
            mine = next((i for i in items if spectext._same(i, w)), None) or next(
                (i for i in items if len(spectext.flat(w)) >= 4 and outline._near(spectext.flat(i), spectext.flat(w), 5) and i not in used), None)
            follow = re.match(r"第\d+条", k.follows or "")
            got = spectext.find(k.part, k.article, w) or (spectext.find(k.part, follow.group(0), w) if follow else None)
            notes = []
            if mine:
                used.add(mine)
            if w in k.conditional:
                notes.append(f"[要確認：「{w}」は条件つきの項目（{k.conditional[w].replace(']', '）')}）。行わなければ消す]")
            elif detailed and not mine and w not in _ALWAYS and w not in outline._SKIP_ITEMS:
                notes.append(f"[要確認：「{w}」は特記仕様書の業務内容に見当たらない。行わなければ消す]")
            if mine and mine in texts:
                lines = _body(texts[mine])
                from_spec += 1
            elif got:
                lines = (_drawings(got.paras, got.ref) if _DRAWINGS.match(w) else None) or _body(got.paras)
                from_article += 1
            else:
                lines = [f"[要確認：{w}の進め方]"]
            n += 1
            body = "\n".join(lines)
            if body in seen and len(body) > 40:
                lines = [f"{seen[body]}と同じ。"]
            else:
                seen[body] = f"{work}の「{w}」"
            put(n, w, lines, notes)
    rest = [i for i in items if i not in used and not any(spectext._same(i, w) for _, k in kinds for w in k.works)]
    if not items and not kinds:
        rest = [str(x.get("項目") or "").strip() for x in led.get("業務内容") or [] if isinstance(x, dict) and str(x.get("項目") or "").strip()]
    if rest and kinds:
        out += ["**そのほかの業務内容（特記仕様書）**", ""]
    for i in rest:
        n += 1
        if i in texts:
            from_spec += 1
        put(n, i, _body(texts[i]) if i in texts else [f"[要確認：{i}の進め方（特記仕様書に説明がない）]"], [])
    if not n:
        return []
    src = "・".join(x for x, c in ((f"特記仕様書（{Path(name).stem}）の業務内容の説明 {from_spec}項目", from_spec),
                                  (f"設計業務等共通仕様書（令和2年度版）{'・'.join(dict.fromkeys(k.article for _, k in kinds))}の業務内容の文 {from_article}項目", from_article)) if c)
    head = [f"[要確認：{src + 'を写した。' if src else ''}今回の現場・条件に合わせた進め方（使う機器・体制・交通規制など）に{CONFIRM}]", ""]
    return head + out
