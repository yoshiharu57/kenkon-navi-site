"""共通仕様書の各条「２．業務内容」の項目ごとの文（standards/tochigi/業務内容の条文.json）。

- 原本（sekkeidouro2020.pdf・sekkeikasen2020.pdf・sekkeisabou2020.pdf）の文字をそのまま写したもの。原本を正とする。
  `python -m kenkon.spectext` で原本から作り直せる。
- `find(編, 条, 項目)` は、「第○条…第２項の(n)に準ずる」を準じる先の文にして返す。
"""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FILE = ROOT / "standards" / "tochigi" / "業務内容の条文.json"
SOURCES = {"道路編": "sekkeidouro2020.pdf", "河川編": "sekkeikasen2020.pdf", "砂防編": "sekkeisabou2020.pdf"}

_ART = re.compile(r"^第 ?(\d{4}) ?条 +(\S.*?)\s*$")
_SEC = re.compile(r"^([１-９1-9])[．.] *([^\s\d（(、。]{2,14}?)\s*$")
_ITEM = re.compile(r"^ *[(（]([０-９\d]+)[)）] *(\S.*?)\s*$")
_LIST = re.compile(r"^\s*(?:[１-９0-9]{1,2}[）)]|[①-⑳]|[・･])")
_PAGE = re.compile(r"^\s*3[－-]\d+[－-]\d+\s*$")


@dataclass
class Found:
    paras: list[str]      # 段落（準ずる先の文にしたもの）
    ref: str              # 第6408条第2項(1)


def flat(t: str) -> str:
    return re.sub(r"[\s・･]", "", unicodedata.normalize("NFKC", t))


def join(lines: list[str]) -> list[str]:
    """折り返しの行をつなぎ、１）①・ で始まる行で段落を分ける。"""
    out: list[str] = []
    fresh = True
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        # 「１） 平面図」のような題だけの行のあとは、文が始まる
        title = bool(out) and bool(_LIST.match(out[-1])) and len(out[-1]) <= 26 and not re.search(r"[、。]$|[、。]", out[-1])
        if fresh or _LIST.match(ln) or title or out[-1].endswith("。") and s.startswith(("なお、", "また、", "ただし、")):
            out.append(s)
        else:
            out[-1] += ("" if not (out[-1][-1].isascii() and out[-1][-1].isalnum() and s[0].isascii() and s[0].isalnum()) else " ") + s
        fresh = False
    return [re.sub(r"(?<=[^\x00-\x7f]) +(?=[^\x00-\x7f])|(?<=第) (?=\d)|(?<=\d) (?=[条項号])", "", x) for x in out]


def extract(pdf: Path) -> dict:
    """原本の PDF → {第n条: {名称, ページ, 項目: [{番号, 名称, 文: [段落]}]}}。"""
    import pypdf
    out: dict = {}
    art = item = None
    section = ""
    raw: dict[int, list[str]] = {}
    aims: dict[int, list[str]] = {}
    for page in pypdf.PdfReader(str(pdf)).pages:
        label = ""
        for ln in (page.extract_text() or "").splitlines():
            if _PAGE.match(ln):
                label = re.sub(r"\s", "", ln).replace("－", "-")
                continue
            if m := _ART.match(ln):
                if "・・" in ln or "…" in ln:
                    continue
                art = out.setdefault(f"第{m.group(1)}条", {"名称": re.sub(r"\s", "", m.group(2)), "ページ": label, "項目": []})
                section, item = "", None
                continue
            if re.match(r"^第 ?\d+ ?[章節] ", ln):
                section, item = "", None
                continue
            if m := _SEC.match(ln):
                if not _LIST.match(ln):
                    section, item = re.sub(r"\s", "", m.group(2)), None
                    continue
            if art is not None and section.startswith("業務目的"):
                aims.setdefault(id(art), []).append(ln)
                continue
            if art is None or not section.startswith("業務内容"):
                continue
            m = _ITEM.match(ln)
            no = int(unicodedata.normalize("NFKC", m.group(1))) if m else 0
            last = art["項目"][-1]["番号"] if art["項目"] else 0
            name = m.group(2) if m else ""
            # 番号が飛ぶ条（「(２)〜(４)は第2112条に準ずる」のあとの「(５) 室内分析」）は、題らしい短い行のときだけ項目とみる
            if m and name[0] not in "にのをはがと" and (no == last + 1 or last < no <= last + 5 and len(name.strip()) <= 20 and not re.search("[、。]", name)):
                item = {"番号": no, "名称": re.sub(r"\s", "", name), "文": []}
                raw[id(item)] = []
                art["項目"].append(item)
            elif item is not None:
                raw[id(item)].append(ln)
    for a in out.values():
        a["目的"] = join(aims.get(id(a), []))
        for it in a["項目"]:
            it["文"] = join(raw[id(it)])
            if not it["文"] and len(it["名称"]) > 24:      # 題と文が1行のもの（「（５）調査成果のとりまとめについては、…」）
                it["文"], it["名称"] = [it["名称"]], re.split(r"について|は、|、", it["名称"])[0]
            elif "について" in it["名称"] or "、" in it["名称"] and len(it["名称"]) > 20:
                it["文"] = join([it["名称"] + "".join(it["文"][:1])]) + it["文"][1:]
                it["名称"] = re.split(r"について|は、", it["名称"])[0]
    return {k: v for k, v in out.items() if v["項目"]}


def build() -> Path:
    data = {"説明": "栃木県 設計業務等共通仕様書（令和2年度版）の道路編・河川編・砂防編の各条「２．業務内容」の項目ごとの文。"
                  "原本（standards/tochigi/原本/）の文字をプログラムで写したもの（python -m kenkon.spectext）。原本を正とする。手で直さない。"}
    data |= {part: extract(ROOT / "standards" / "tochigi" / "原本" / f) for part, f in SOURCES.items()}
    FILE.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    return FILE


@lru_cache(maxsize=1)
def load() -> dict:
    return json.loads(FILE.read_text(encoding="utf-8")) if FILE.is_file() else {}


def all_text() -> str:
    return "\n".join(p for part in SOURCES for a in load().get(part, {}).values()
                     for p in [*(a.get("目的") or []), *(x for it in a["項目"] for x in it["文"])])


_LIKE = re.compile(r"第(\d{4})条[^。]{0,40}?第[２2]項の?に? ?[（(](\d+|[０-９]+)[)）]に準ずる")
_WHOLE = re.compile(r"第(\d{4})条[^。、]{0,40}に ?準ずる")
_WRONG = {"第2111条": "第2112条"}      # 第2113条の原本は「第2111条魚類調査」と書いている


def aim(part: str, article: str) -> str:
    """条の「１．業務目的」の文。"""
    return "".join(load().get(part, {}).get(article, {}).get("目的") or [])


def _same(a: str, b: str) -> bool:
    if min(len(flat(a)), len(flat(b))) > 20 and (flat(a).startswith(flat(b)) or flat(b).startswith(flat(a))):      # 題が2行に分かれたもの
        return True
    a, b = (re.sub(r"及び|および|並びに|の作成$|作成$|の|用", "", flat(x)) for x in (a, b))
    return a == b


def _title(p: str) -> str:
    return re.sub(r"^\s*(?:[１-９0-9]{1,2}[）)]|[①-⑳])\s*", "", p)


def find(part: str, article: str, name: str, depth: int = 0) -> Found | None:
    """条の業務内容の項目の文。条になければ、その条が準ずる条から探す。"""
    article = _WRONG.get(article, article)
    art = load().get(part, {}).get(article)
    if not art or depth > 4:
        return None
    for it in art["項目"]:
        if _same(it["名称"], name):
            return Found(_resolve(part, article, it, name, depth), f"{article}第2項({it['番号']})")
    for it in art["項目"]:          # 「全体設計」の中の「１） 現地踏査」
        for n, p in enumerate(it["文"]):
            if _LIST.match(p) and _same(_title(p), name):
                body = []
                for q in it["文"][n + 1:]:
                    if re.match(r"^\s*[１-９0-9]{1,2}[）)]", q):
                        break
                    body.append(q)
                if body:
                    return Found(body, f"{article}第2項({it['番号']})")
    for it in art["項目"]:
        text = "".join(it["文"])
        if "照査事項" in text:
            continue
        for m in _WHOLE.finditer(text):
            if f"第{m.group(1)}条" != article and (got := find(part, f"第{m.group(1)}条", name, depth + 1)):
                return got
    return None


def _resolve(part: str, article: str, it: dict, name: str, depth: int) -> list[str]:
    paras = list(it["文"])
    m = _LIKE.search(paras[0]) if paras else None
    if not m or paras[0].index("準ずる") > 80 or "なお" in paras[0][:m.start()]:
        return paras
    target = f"第{m.group(1)}条"
    got = find(part, target, name, depth + 1)
    if got is None:
        no = int(unicodedata.normalize("NFKC", m.group(2)))
        hit = next((x for x in load()[part].get(target, {}).get("項目", []) if x["番号"] == no), None)
        got = Found(_resolve(part, target, hit, hit["名称"], depth + 1), "") if hit and target != article else None
    if got is None:
        return paras
    rest = "".join(re.split(r"(?<=。)", paras[0])[1:])
    out = list(got.paras)
    if "省略" in rest:          # 「なお、現地調査以降の記述については省略するものとする。」
        out = [x for x in (re.sub(r"なお、現地調査.*$", "", p) for p in out) if x]
        rest = re.sub(r"なお、[^。]*省略[^。]*。", "", rest)
    return out + ([rest] if rest else []) + paras[1:]


if __name__ == "__main__":
    print(build())
