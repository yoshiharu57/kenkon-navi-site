"""参考報告書（過去の業務の報告書・業務計画書）の読み込み（python -m kenkon references、画面の「参考報告書」）。

過去の業務の報告書（PDF・Word（.docx）・Excel（.xlsx））を、業務の種類ごとに 1〜2 業務ずつ参考にして、AI 担当（plan-writer・report-drafter・
bridge-inspector など）が業務計画書・報告書の章立て・書き方・検討の流れ・表の形をそろえる。

置き場所（業務フォルダの置き場所の中。projects/ は Git に入れない。発注者の成果品なので外のサービスに送らない）:

    projects/_参考報告書/<設計|橋梁点検|環境調査>/<参考業務の名前>/*.pdf・*.docx・*.xlsx

このコマンドは:
- PDF・Word・Excel から文字を取り出し（_text/<PDF名>.txt、Word は _text/<名前>_docx.txt。ページの区切りつき。
  Word のページは目安、Excel はシートごとに1ページ。pdftext.py）、章（「第1章 …」、なければ「1. …」。Word の自動番号の
  見出し 1 は「第n章」を補う）ごとに分けたファイル（_text/<名前>_第n章.txt）と、章とページの一覧（目次.md）を作る。
  古い形式（.doc・.xls）は読めないので確認事項に出す。
  文字が取れないページ（スキャンした画像の PDF）は目次.md と確認事項に出す。
- 写してはいけない言葉の候補（表紙の業務名、○○橋・○○川・○○市などの名前、土木事務所名、技術者の氏名）を
  写さない言葉.txt に書く（なければ作る。あれば技術者の編集を残す）。
- 業務の整合チェック（python -m kenkon check）は、下書きに写さない言葉が残っていないかを確かめる
  （いまの業務の台帳と input/ の資料にもある言葉は除く）。あわせて、下書きの文が参考報告書の本文と長く同じところ
  （空白を除いて40文字以上。台帳・input/ の資料・基準の要点にもある文は除く）を「参考報告書の写し」として知らせる。

数値・業務名・地名・発注者・氏名・設計条件・診断は参考報告書から写さない。今回の業務台帳と資料から書く。
"""

from __future__ import annotations

import json
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from . import ledger as ledger_mod

ROOT_NAME = "_参考報告書"
KINDS = ledger_mod.BUSINESS_TYPES
TEXT_DIR = "_text"
INDEX_NAME = "目次.md"
WORDS_NAME = "写さない言葉.txt"
REVIEW_NAME = "写さない言葉_見直し.json"   # 写さない言葉を技術者が見直した記録（見直した人・日付・そのときの言葉）
ALLOWED_NAME = "写してよい言葉.txt"   # _参考報告書/ の直下。社内の技術者の氏名など、どの参考報告書でも写さない言葉の候補にしない
README_NAME = "はじめに.txt"

README = """参考報告書の置き場所

業務の種類（設計・橋梁点検・環境調査）のフォルダの中に、参考にする業務ごとのフォルダを作り、
その業務の報告書・業務計画書の PDF・Word（.docx）・Excel（.xlsx）を入れてください（業務の種類ごとに、いろいろな設計種別があってよい。
ひな形を作るときは今回の業務に近いものを選ぶ）。容量が大きい PDF は「報告書_1.pdf」「報告書_2.pdf」…と分けて入れると、
読み込むときに順につないで「報告書.pdf」にします（元のファイルは _分割/ に移します）。
古い形式（.doc・.xls）は、Word・Excel で開いて .docx・.xlsx か PDF で保存し直してください。

  例：設計/令和5年度 道路詳細設計（参考A）/報告書.pdf

入れたら「python -m kenkon references」（画面の「参考報告書」→「読み込む」）を実行すると、
文字を取り出して章ごとに分け、目次.md と 写さない言葉.txt ができます。
写さない言葉.txt は、表紙の業務名や地名・橋梁名・氏名などの候補です。技術者が見直して、
足りない言葉を足し、写してもよい一般的な言葉は消してください。
社内の技術者の氏名など、どの参考報告書でも候補にしない言葉は、このフォルダの 写してよい言葉.txt に1行に1つ書いてください
（技術者名簿（projects/技術者名簿.csv）の氏名も候補にしません）。

発注者の成果品なので、このフォルダをインターネット上のサービスに送らないでください。
"""

_MARK = re.compile(r"^===== (?P<name>.+) p\.(?P<page>\d+) =====$")
_CHAPTER = re.compile(r"^\s*第\s*(?P<no>[0-9０-９一二三四五六七八九十]{1,3})\s*章\s*(?P<title>\S.{0,40}?)?\s*$")
_HEN = re.compile(r"^\s*第\s*(?P<no>[0-9０-９一二三四五六七八九十]{1,2})(?:\s*[-－‐]\s*(?P<sub>[0-9０-９]{1,2}))?\s*編[\s　]*(?P<title>[^\s　0-9０-９第(（｢「].{0,30}?)?\s*$")
_SECTION_MARK = re.compile(r"^\s*§\s*(?P<no>[0-9０-９]{1,2})\s*[.．、]?[\s　]*(?P<title>(?:[0-9０-９](?=次)|[^\s　0-9０-９.．、]).{0,30}?)\s*$")
_NUMBERED = re.compile(r"^\s*(?P<no>[0-9０-９]{1,2})\s*[\.．]\s*(?P<title>[^\d\s.．、。].{0,24}?)\s*$")
_TOC_LINE = re.compile(r"…|‥|\.{3,}|・{3,}|･{3,}|-{3,}|\s\d+\s*[-－]\s*\d+\s*$|\s\d{1,3}\s*$")
_KANJI = {c: i for i, c in enumerate("〇一二三四五六七八九", 0)}

# ○○橋・○○川などの名前の候補（一般的な言葉は除く）
_NAME = re.compile(r"[一-龥々ヶノ]{1,6}(?:大橋|橋(?!梁)|川|沢|堰(?!堤)|市|町|村|地区|トンネル|交差点|土木事務所|事務所)")
_STOP = {
    "道路橋", "歩道橋", "跨線橋", "跨道橋", "横断歩道橋", "鋼橋", "桁橋", "斜張橋", "吊橋", "床版橋", "単純橋", "連続橋",
    "既設橋", "新設橋", "対象橋", "本橋", "当該橋", "各橋", "全橋", "上部橋", "仮橋", "側道橋", "人道橋", "水路橋", "陸橋",
    "鉄道橋", "高架橋", "河川橋", "函渠橋", "床版橋", "箱桁橋", "鈑桁橋", "下路橋", "上路橋", "可動橋", "固定橋",
    "河川", "一級河川", "二級河川", "準用河川", "普通河川", "小河川", "中小河川", "支川", "本川", "派川", "旧河川",
    "都市", "市町", "市町村", "区市町村", "当該地区", "本地区", "各地区", "対象地区", "周辺地区", "同地区", "全地区",
    "事務所", "監督事務所", "現場事務所", "設計事務所", "建築事務所", "当事務所", "本事務所",
    "当該市", "当該町", "当該村", "同市", "同町", "同村", "各市", "各町", "各村", "本市", "本町",
}
# 一般的な言葉（○○河川・左岸橋・無名橋・○○橋橋 など。固有の名前ではない）
_GENERIC = re.compile(r"河川$|^(?:左岸|右岸|左右岸)?(?:上流|下流)?(?:左岸|右岸)?橋$|^無名橋$|橋橋$"
                      r"|式橋$|溶接橋$|^落橋$|^(?:等|号|県|栃木県|都道府県|市|町)橋$|型川$|^用川$|支川$|^水路トンネル$"
                      r"|^(?:版|斜|現|既存|既設|架|管内|各種|他|両|床板|床版|溝|考|当|同|新設|旧)橋$|側橋$|実施橋$|管内橋$"
                      r"|^梁|^土木事務所$|都市$|^(?:町村|郡市|幹川|支沢|本沢|渓流沢|木橋|徒橋|桟道橋|吊橋)$"
                      r"|(?:特別|施設|集中|計画|指定|保全|対象|周辺|上流|下流|流域|危険|警戒)地区$|区域|^[ノ]|^号沢$|^草地区$"
                      r"|(?:側|部|工区|^各|^当該|^前後|^主要|付近|対象)交差点$|^水管橋$|^市[一-龥々ヶ]{3,}$|^(?:発注|管理|担当|所管|関係)(?:土木)?事務所$|業務委託"
                      r"|^(?:平面|立体|起点|終点|計画|既設|新設|信号)交差点$|(?:桁|箱桁|範囲)橋$|農村$|^沿川$|風致地区$|完了地区$"
                      r"|(?:工|床板|床版|方向|架設後|架設|最小|最大|特殊|角|架)橋$|^[直適案本一二三]橋$|市市$|町町$|^農道橋$|^方道|^[A-ZＡ-Ｚ一二三四五六七八九十]?字交差点$|^[一二三四五六七八九十]+丁目交差点$|現橋$|^(?:歩道)?単独橋$|^設橋$|^号線交差点$|^計画範囲$|^合成橋$|^事業.{1,4}町$|土地区$"
                      r"|^(?:年度|横断|縦断|各|全|当|同|本)市$"
                      r"|^管理橋$|(?:出力|積算|東部|西部|南部|北部|中部|市街|周辺|計画|受益)地区$|^本体川$|^(?:取水|頭首|可動|固定|既設|新設|本|子)堰$")
_COVER_PLACE = re.compile(r"^[一-龥々ヶ]{1,4}[市町村][一-龥々ヶノ]{2,6}(?:[ⅠⅡⅢⅣⅤ]期|[0-9０-９]+期)?$")
_HONORIFIC = re.compile(r"(?<![一-龥々])([一-龥々]{2,3})[ 　]?氏(?![ 　\t]*\n?[ 　\t]*[一-龥々])")   # 「遠藤氏、野中氏」（協議の相手の氏名）
_NOT_HONORIFIC = ("同", "両", "各", "上記", "摂", "前記", "後記", "当該")
_CONTRACT_NO = re.compile(r"(?:契約番号|業務番号|工事番号)[ \t　：:]*([0-9０-９A-Za-zＡ-Ｚ][0-9０-９A-Za-zＡ-Ｚ\-－]{4,})")
_CHISAKI = re.compile(r"[市町村]([一-龥々ヶ]{2,6}?)(?:地先|地内|外(?![一-龥々ヶ]))")
_GENERIC_PREFIX = ("既設", "新設", "対象", "当該", "上部", "下部", "本", "各", "全", "同", "仮", "旧", "大", "小", "中小", "その他", "鋼", "単純", "連続", "中空", "箱桁", "合成", "鈑桁", "トラス")


def _proper(prefix: str) -> bool:
    """「前原跨線橋」の「前原」のような固有の名前の部分か（一般的な「既設」「対象」などでないか）。"""
    return len(prefix) >= 2 and prefix not in _GENERIC_PREFIX and not any(prefix.endswith(g) for g in _GENERIC_PREFIX if len(g) >= 2)


_PERSON = re.compile(r"(?:管理技術者|主任技術者|照査技術者|担当技術者)[ \t　：:]*(?P<name>[一-龥々]{1,4}[ 　]?[一-龥々]{1,4})(?![一-龥々])")
_NOT_NAME = ("役割", "氏名", "資格", "所属", "技術", "部門", "登録", "番号", "経歴", "配置", "業務", "担当", "照査", "管理")
_PREFIX = re.compile(r"^(?:既設|新設|現況|計画)?[一-龥々]*?(?:河川|県道|市道|町道|村道|国道|地方道|県|病院|形式|水系)(?=[一-龥々]{2})|^(?:既設|新設|現況|計画)(?=[一-龥々]{2})")


@dataclass
class Chapter:
    no: int
    title: str
    first_page: int
    last_page: int
    file: str = ""
    unit: str = "章"     # 「第n編」で分けたときは「編」


@dataclass
class Doc:
    pdf: Path
    pages: int
    empty: list[int]
    chapters: list[Chapter]
    error: str = ""


@dataclass
class Ref:
    kind: str
    name: str
    path: Path
    docs: list[Doc] = field(default_factory=list)
    words: list[str] = field(default_factory=list)
    words_created: bool = False


@dataclass
class Result:
    root: Path
    refs: list[Ref]
    notes: list[str] = field(default_factory=list)


def root(projects: str | Path) -> Path:
    return Path(projects) / ROOT_NAME


def ensure_root(projects: str | Path) -> Path:
    r = root(projects)
    for k in KINDS:
        (r / k).mkdir(parents=True, exist_ok=True)
    readme = r / README_NAME
    if not readme.exists():
        readme.write_text(README, encoding="utf-8-sig")
    return r


def ref_dirs(projects: str | Path) -> list[tuple[str, Path]]:
    r = root(projects)
    out = []
    for k in KINDS:
        d = r / k
        if d.is_dir():
            out += [(k, p) for p in sorted(d.iterdir()) if p.is_dir() and not p.name.startswith((".", "_"))]
    return out


def _num(text: str) -> int:
    text = text.translate(str.maketrans("０１２３４５６７８９", "0123456789"))
    if text.isdigit():
        return int(text)
    if text == "十":
        return 10
    if "十" in text:
        a, _, b = text.partition("十")
        return (_KANJI.get(a, 1) if a else 1) * 10 + (_KANJI.get(b, 0) if b else 0)
    return _KANJI.get(text, 0)


def pages(text: str) -> list[tuple[int, list[str]]]:
    """pdftext の出力（===== 名前 p.N ===== の区切り）をページごとの行にする。"""
    out: list[tuple[int, list[str]]] = []
    for line in text.splitlines():
        m = _MARK.match(line) if line.startswith("=====") else None
        if m:
            out.append((int(m.group("page")), []))
        elif out:
            out[-1][1].append(line)
    return out


def _is_toc(lines: list[str]) -> bool:
    if any("目次" in ln.replace(" ", "").replace("　", "") for ln in lines[:5]):
        return True
    if not any("次" in ln for ln in lines):      # 先に軽く確かめる（本文のほとんどのページはここで終わる）
        return False
    flat = [ln.replace(" ", "").replace("　", "") for ln in lines]
    # 2段組みの目次で「目　次」がページの途中に出るとき：点線・ページ番号の行が多いページ
    return any(ln in ("目次", "＜目次＞", "<目次>") for ln in flat) and sum(1 for ln in lines if _TOC_LINE.search(ln)) >= 3


def _toc_pages(pg: list[tuple[int, list[str]]]) -> set[int]:
    """目次のページ（「目次」のあるページと、その次に続く、編・章の見出しの行が2つ以上ある目次の続きのページ）。"""
    out, prev = set(), False
    for page, lines in pg:
        if _is_toc(lines):
            out.add(page)
            prev = True
        elif prev and sum(1 for ln in lines if _HEN.match(ln) or _CHAPTER.match(ln)) >= 2 and len(lines) < 60:
            out.add(page)
        elif prev and sum(1 for ln in lines if _TOC_LINE.search(ln)) >= max(5, len([x for x in lines if x.strip()]) // 4):
            out.add(page)   # 題名が画像で点線だけが残った目次の続きのページ
        else:
            prev = False
    return out


def _hen(pg: list[tuple[int, list[str]]], pattern: re.Pattern | None = None, tocs: set[int] | None = None) -> list[tuple[int, int, int, str]]:
    """「第n編」（pattern を渡せば「第n章」など）の見出し。本文に「第１編」の見出しがなく目次にだけあるとき
    （第１編が目次の次から始まる報告書）は補う。"""
    _HEN_ = pattern or _HEN
    tocs = _toc_pages(pg) if tocs is None else tocs
    heads = _headings(pg, _HEN_, None, tocs)
    if not heads or heads[0][2] == 1:
        chain = _headings(pg, _HEN_, tocs=tocs)
        return chain if len(chain) >= 2 else []
    if heads[0][2] != 2 or len(heads) < 2:
        return []
    # 目次の「第１編 …」の題名と、目次の後の最初の本文の行
    title, k, first = "", 0, None
    for page, lines in pg:
        toc = page in tocs
        for ln in lines:
            k += 1
            if toc:
                m = _HEN_.match(_TOC_LINE.split(ln)[0].rstrip(" -－‐…・.")) if _TOC_LINE.search(ln) else _HEN_.match(ln)
                if m and _num(m.group("no")) == 1 and not title:
                    title = (m.group("title") or "").strip()
            elif first is None and ln.strip() and k < heads[0][0] and tocs and page > min(tocs):
                first = (k, page)
    if first is None or not title:
        return []
    return [(first[0], first[1], 1, title)] + heads


def _divider(pg: list[tuple[int, list[str]]]) -> list[tuple[int, list[str]]]:
    """章の扉のページの行だけを残したページの一覧（ほかのページは空にする。行の数え方は変えない）。"""
    out = []
    for page, lines in pg:
        n = sum(1 for ln in lines if ln.strip())
        out.append((page, lines if n <= 3 else [""] * len(lines)))
    return out


def _tidy_title(title: str) -> str:
    """「業  務  概  要」「照 査 記 録 簿」のような字間の空白を詰める。"""
    parts = [x for x in re.split(r"[\s　]+", title) if x]
    return "".join(parts) if len(parts) > 1 and all(len(x) <= 2 for x in parts) else title


def _headings(pg: list[tuple[int, list[str]]], pattern: re.Pattern, start: int | None = 1,
              tocs: set[int] | None = None) -> list[tuple[int, int, int, str]]:
    """見出しの候補 (通し行番号, ページ, 番号, 題名)。目次のページと、ページ番号つきの目次の行は除く。
    start：1, 2, 3 … と順に並ぶものを start から拾う（None なら最初に見つかった番号から）。tocs：目次のページ（もう調べてあれば渡す）。"""
    found, k = [], 0
    tocs = _toc_pages(pg) if tocs is None else tocs
    for page, lines in pg:
        toc = page in tocs
        for ln in lines:
            k += 1
            m = None if toc else pattern.match(ln)
            if m and not _TOC_LINE.search(ln):
                n = _num(m.group("no"))
                title = (m.group("title") or "").strip()
                if "sub" in pattern.groupindex and m.group("sub"):
                    # 「第2-1編 線形計算書（上部工）」「第2-2編 線形計算書（下部工）」は1つの編（第2編 線形計算書）にする
                    title = re.sub(r"[\s　]*[（(][^）)]*[）)]?\s*$", "", title) or title
                if title and re.match(r"[0-9０-９.．第]", title):
                    continue  # 「第 5 章 2.2.3」「第5章 第2節」のような本文中の引用は見出しではない
                if n and "。" not in title and not ("、" in title and len(title) > 20):  # 「成果品の内容、部数」「付替用、管理用及び工事用道路計画」のような見出しはよい
                    found.append((k, page, n, title))
    # 1, 2, 3 … と順に並ぶものを前から拾う
    chain, want = [], (start if start is not None else (found[0][2] if found else 1))
    for j, h in enumerate(found):
        if h[2] == want:
            chain.append(h)
            want += 1
        elif chain and h[2] == want + 1 and not any(x[2] == want for x in found[j + 1:]):
            chain.append(h)        # 扉のページが画像で本文に見出しのない「第５編」を1つ飛ばす
            want += 2
    return chain


def chapters(text: str) -> tuple[list[Chapter], list[list[str]]]:
    """章の一覧と、章ごとの本文（ページの区切りつき）。「第n章」がなければ「n. 題名」で分ける。"""
    pg = pages(text)
    tocs = _toc_pages(pg)
    total = len(pg) or 1
    early = max(pg[0][0] if pg else 1, 1) + total * 0.3
    # 分け方の候補（上から順に優先）。報告書の終わりに綴じた概要書などにだけある「第n章」に引っぱられないよう、
    # 最初の見出しが報告書の前の3割にある分け方を先に使う
    tries = [("編", False, lambda: _hen(pg, tocs=tocs)),                                   # 「第１編 …」
             ("章", False, lambda: _hen(pg, _CHAPTER, tocs)),                         # 「第１章 …」（第１章が目次にだけあるときは補う）
             ("章", False, lambda: _headings(pg, _SECTION_MARK, tocs=tocs)),                # 「§１．計画準備」
             ("章", True, lambda: _headings(_divider(pg), _NUMBERED))]           # 章の扉のページの「１．業務概要」
    found = []
    for unit_, div_, fn in tries:
        h = fn()
        if len(h) >= 2:
            found.append((unit_, div_, h))
    pick = next((f for f in found if f[2][0][1] <= early), found[0] if found else None)
    if pick is None:
        unit, divider, heads = "章", False, _headings(pg, _NUMBERED, tocs=tocs)
        # 「1.業務概要」が報告書の前の方から始まるなら、それで分ける
    else:
        unit, divider, heads = pick
        if heads[0][1] > early:
            num = _headings(pg, _NUMBERED, tocs=tocs)
            if len(num) >= 2 and num[0][1] <= early:
                unit, divider, heads = "章", False, num
    if len(heads) < 2:
        return [], []
    flat: list[tuple[int, str]] = []  # (ページ, 行)。ページの区切りも行として残す
    for page, lines in pg:
        flat.append((page, f"===== p.{page} ====="))
        flat += [(page, ln) for ln in lines]
    # 見出しの通し行番号（区切りを除いた数え方）を flat の位置に直す
    pos, k = {}, 0
    for i, (page, ln) in enumerate(flat):
        if ln.startswith("===== p."):
            continue
        k += 1
        pos[k] = i
    out, bodies = [], []
    for j, (k, page, n, title) in enumerate(heads):
        start = pos[k]
        if divider:   # 扉のページで題名が2行に分かれているとき（「５．…電線共同溝」「整備計画について（回答）」）
            nxt = next((ln for p_, ln in flat[start + 1:start + 4] if ln.strip() and p_ == page and not ln.startswith("===== p.")), "")
            n_lines = sum(1 for p_, ln in flat if p_ == page and ln.strip() and not ln.startswith("===== p."))
            if (nxt and n_lines == 2 and not _NUMBERED.match(nxt) and not re.search(r"[、。…]|は", nxt)
                    and len(nxt.strip()) <= 30 and len(title) + len(nxt.strip()) <= 50):
                title = title + nxt.strip()
        end = pos[heads[j + 1][0]] if j + 1 < len(heads) else len(flat)
        while end > start + 1 and flat[end - 1][1].startswith("===== p."):  # 次の章の前のページの区切りは入れない
            end -= 1
        body = [ln for _, ln in flat[start:end]]
        last = flat[end - 1][0]
        out.append(Chapter(n, _tidy_title(title), page, last, unit=unit))
        bodies.append([f"===== p.{page} ====="] + body)
    return out, bodies


_ALLOWED_HEAD = ("# 写してよい言葉（どの参考報告書でも「写さない言葉」の候補にしない言葉。1行に1つ。# で始まる行は説明）\n"
                 "# 社内の技術者の氏名など。技術者名簿（projects/技術者名簿.csv）の氏名も候補にしない。\n")


def _norm(w: str) -> str:
    return re.sub(r"[\s　]+", "", w)


def drop_allowed(projects: str | Path, words: list[str]) -> dict[str, list[str]]:
    """写してよい言葉を、各参考報告書の写さない言葉から消す（言葉がまったく同じ行だけ。「高橋」を消しても「高橋東堰」は残す）。
    {"種類/参考業務": 消した言葉} を返す。"""
    keys = {_norm(w) for w in words if _norm(w)}
    out: dict[str, list[str]] = {}
    for kind, d in ref_dirs(projects):
        path = d / WORDS_NAME
        if not path.exists() or not keys:
            continue
        lines = path.read_text(encoding="utf-8-sig").splitlines()
        keep, gone = [], []
        for ln in lines:
            if ln.strip() and not ln.strip().startswith("#") and _norm(ln) in keys:
                gone.append(ln.strip())
            else:
                keep.append(ln)
        if gone:
            path.write_text("\n".join(keep).rstrip("\n") + "\n", encoding="utf-8-sig")
            out[f"{kind}/{d.name}"] = gone
    return out


def add_allowed(projects: str | Path, words: list[str]) -> tuple[list[str], dict[str, list[str]]]:
    """写してよい言葉（_参考報告書/写してよい言葉.txt）に足し、各参考報告書の写さない言葉から消す。（足した言葉, 消した言葉）。"""
    path = ensure_root(projects) / ALLOWED_NAME
    text = path.read_text(encoding="utf-8-sig") if path.exists() else _ALLOWED_HEAD
    have = {_norm(w) for w in read_words(path)}
    added = []
    for w in words:
        w = re.sub(r"[\s　]+", " ", str(w)).strip()
        if w and not w.startswith("#") and _norm(w) not in have:
            added.append(w)
            have.add(_norm(w))
    if added:
        path.write_text(text.rstrip("\n") + "\n" + "\n".join(added) + "\n", encoding="utf-8-sig")
    return added, drop_allowed(projects, words)


def allowed_words(projects: str | Path) -> list[str]:
    """写さない言葉の候補にしない言葉：_参考報告書/写してよい言葉.txt と、技術者名簿（projects/技術者名簿.csv）の氏名・姓。"""
    out = list(read_words(Path(projects) / ROOT_NAME / ALLOWED_NAME))
    roster = Path(projects) / "技術者名簿.csv"
    if roster.exists():
        import csv
        try:
            with roster.open(encoding="utf-8-sig", newline="") as f:
                for r in csv.DictReader(f):
                    name = (r.get("氏名") or "").strip()
                    if name:
                        out.append(name)
                        out.append(re.split(r"[\s　]+", name)[0])
        except (OSError, UnicodeDecodeError, csv.Error):
            pass
    return out


def candidates(text: str, first_page: str = "", allowed: list[str] | None = None) -> list[str]:
    """写さない言葉の候補：表紙の業務名、○○橋・○○川などの名前、技術者の氏名。"""
    words: list[str] = []
    cover = []
    for ln in first_page.splitlines():  # 表紙（最初の章の見出しより前）
        if _CHAPTER.match(ln) or _SECTION_MARK.match(ln):
            break
        cover.append(re.sub(r"\s+", "", ln))
    for i, s in enumerate(cover):
        s = re.sub(r"(?<=[)）])一般$", "", s)   # 「…（道路調査）一般」（次の行の「一般県道」のかけら）
        s = re.sub(r"(?:業務)?報告書$|業務計画書$", "", s) if s.endswith(("委託報告書", "委託業務報告書", "委託業務計画書")) else s
        if 6 <= len(s) <= 60 and (s.endswith(("業務委託", "業務")) or "業務委託" in s):
            nxt = cover[i + 1] if i + 1 < len(cover) else ""
            if s.endswith("業務委託") and re.search(r"その[0-9０-９]+", nxt):
                s += nxt          # 業務名が2行に分かれた表紙（「…業務委託」「○○沢その３２（砂防調査）」）
            words.append(s)
        if re.search(r"その[0-9０-９]+", s) and "業務委託" not in s and 4 <= len(s) <= 40:
            words.append(re.split(r"その[0-9０-９]+", s)[0] or s)   # 「熊ノ草一号沢その３２…」の「熊ノ草一号沢」
        elif _COVER_PLACE.match(s):
            words.append(s)       # 表紙の業務箇所（「塩谷町上寺島」）
        mr = re.search(r"(?:国道|県道|地方道|市道|町道|村道)([一-龥々ヶ]{2,10}線)", s)
        if mr:
            words.append(mr.group(1))   # 表紙の路線名（「一般県道 佐川野友沼線」の「佐川野友沼線」）
    count = Counter(_PREFIX.sub("", m.group(0)) for m in _NAME.finditer(text))
    for w, c in count.most_common():
        if len(w) < 2 or w in _STOP or _GENERIC.search(w) or (not w.endswith("土木事務所") and any(len(s) >= 3 and w.endswith(s) and not _proper(w[:-len(s)]) for s in _STOP)):
            continue
        if c >= 2 or w.endswith(("土木事務所", "大橋")):
            words.append(w)
    for m in _CHISAKI.finditer(text):  # 「○○市□□地先」の□□（地先の名前）
        if m.group(1) not in _STOP and not _GENERIC.search(m.group(1)):
            words.append(m.group(1))
    for m in _CONTRACT_NO.finditer("\n".join(cover) + "\n" + text[:3000]):
        words.append(m.group(1))   # 表紙の契約番号・業務番号
    for m in _HONORIFIC.finditer(text):
        if not m.group(1).startswith(_NOT_HONORIFIC):
            words.append(m.group(1))   # 専門家・関係者の氏名（「○○氏」）
    for m in _PERSON.finditer(text):
        name = re.sub(r"\s+", " ", m.group("name"))
        if " " in name and min(len(x) for x in name.split(" ")) < 2 and len(name.replace(" ", "")) < 4:
            continue   # 「渡 部」のような1文字ずつの切れ端
        if not any(x in name for x in _NOT_NAME):
            words.append(name)
    from .docx_writer import company_info
    own = re.sub(r"\s+", "", "".join(str(v) for v in company_info().values()))  # 自社の名前・住所は写してよい
    seen, out = set(), []
    pool = set(words)
    ok = {re.sub(r"\s+", "", a) for a in (allowed or [])}
    # 写してよい氏名の名（「江田 一之」の「一之」）から始まる候補は、氏名と次の言葉がつながったかけら（「一之那珂川」）
    given = {a.split()[-1] for a in (allowed or []) if len(a.split()) == 2 and len(a.split()[-1]) >= 2}
    for w in words:
        if re.sub(r"\s+", "", w) in own or re.sub(r"\s+", "", w) in ok:
            continue
        if any(w.startswith(g) and len(w) > len(g) for g in given):
            continue
        if len(w) > 2 and w[0] in "地現各同本当号管" and w[1:] in pool:
            continue      # 「（現）地熊ノ草一号沢」のような前の字がついたかけら
        if len(w) <= 3 and any(len(x) > len(w) and x.endswith(w) and 1 <= len(x) - len(w) <= 2 for x in pool):
            continue      # 「真岡市」の「岡市」、「加茂内川」の「内川」のような名前の後ろのかけら
        if w not in seen:
            seen.add(w)
            out.append(w)
    return out


def read_words(path: Path) -> list[str]:
    if not path.exists():
        return []
    out = []
    for ln in path.read_text(encoding="utf-8-sig").splitlines():
        s = ln.strip()
        if s and not s.startswith("#"):
            out.append(s)
    return out


def _write_words(path: Path, ref_name: str, words: list[str]) -> None:
    head = [f"# 写さない言葉（参考報告書「{ref_name}」）",
            "# 下書きにこの言葉が残っていたら、整合チェック（check）が知らせます。1行に1つ。# で始まる行は説明です。",
            "# プログラムが表紙・本文から拾った候補です。技術者が見直して、足りない言葉（地名・施設名・氏名・業務番号など）を足し、",
            "# 写してもよい一般的な言葉は消してください。"]
    path.write_text("\n".join(head + words) + "\n", encoding="utf-8-sig")


def _safe(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", text).strip("_")[:40]


_PART = re.compile(r"^(?P<base>.+?)[_\-－ 　]?(?:その|part|Part|PART)?(?P<n>[0-9０-９]{1,2})$")


def merge_parts(d: Path) -> list[str]:
    """「報告書_1.pdf」「報告書_2.pdf」…（容量のため分けて入れた PDF）を順につないで「報告書.pdf」にし、
    元のファイルは _分割/ に移す。つないだときの説明の一覧。"""
    from .pdftext import PARTS_DIR
    groups: dict[str, list[tuple[int, Path]]] = {}
    # Windows では「*.pdf」と「*.PDF」が同じファイルに当たるので、拡張子を小文字にして1回だけ見る
    for f in sorted(x for x in d.iterdir() if x.is_file() and x.suffix.lower() == ".pdf"):
        m = _PART.match(f.stem)
        if m:
            groups.setdefault(m.group("base").rstrip("_-－ 　"), []).append((_num(m.group("n")), f))
    notes = []
    for base, parts in groups.items():
        parts.sort()
        nums = [n for n, _ in parts]
        if len(parts) < 2 or nums != list(range(1, len(parts) + 1)):
            continue          # 1 から順にそろっていなければつながない（足りない分を待つ）
        out = d / f"{base}.pdf"
        if out.exists():
            notes.append(f"{base}.pdf が既にあるので、分けたファイル（{'・'.join(f.name for _, f in parts)}）はつないでいません")
            continue
        from pypdf import PdfWriter
        w = PdfWriter()
        for _, f in parts:
            w.append(str(f))
        with out.open("wb") as fp:
            w.write(fp)
        (d / PARTS_DIR).mkdir(exist_ok=True)
        for _, f in parts:
            f.replace(d / PARTS_DIR / f.name)
        notes.append(f"分けて入れた {'・'.join(f.name for _, f in parts)} を順につないで {out.name} にしました"
                     f"（元のファイルは {PARTS_DIR}/ に移しました）")
    return notes


def _words_key(d: Path) -> str:
    import hashlib
    return hashlib.sha256("\n".join(read_words(d / WORDS_NAME)).encode("utf-8")).hexdigest()


# よくある姓（地図・名簿の氏名らしい言葉を拾う手がかり。写さない言葉の見直しの画面に候補として出す）
SURNAMES = frozenset((
    "佐藤", "鈴木", "高橋", "田中", "伊藤", "渡辺", "渡邊", "渡部", "山本", "中村", "小林", "加藤", "吉田", "山田", "佐々木", "山口", "松本", "井上", "木村", "林",
    "斎藤", "斉藤", "齋藤", "齊藤", "清水", "山崎", "森", "池田", "橋本", "阿部", "石川", "山下", "中島", "石井", "小川", "前田", "岡田", "長谷川", "藤田", "後藤",
    "近藤", "村上", "遠藤", "青木", "坂本", "福田", "太田", "西村", "藤井", "金子", "岡本", "藤原", "中野", "三浦", "原田", "中川", "松田", "竹内", "小野", "田村",
    "中山", "和田", "石田", "森田", "上田", "原", "柴田", "酒井", "工藤", "横山", "宮崎", "宮本", "内田", "高木", "安藤", "島田", "谷口", "大野", "高田", "丸山",
    "今井", "河野", "藤本", "村田", "武田", "上野", "杉山", "増田", "小山", "大塚", "平野", "菅原", "久保", "松井", "千葉", "岩崎", "桜井", "木下", "野口", "松尾",
    "菊地", "菊池", "野村", "新井", "佐野", "杉本", "古川", "大西", "浜田", "市川", "小島", "水野", "桑原", "吉川", "星野", "荒井", "荒木", "関", "大橋", "平田",
    "須藤", "西田", "片山", "吉村", "本田", "久保田", "服部", "中田", "川口", "北村", "篠原", "熊谷", "根本", "大久保", "飯田", "小松", "永井", "秋山", "野中", "片岡",
    "馬場", "冨田", "富田", "大森", "福島", "小池", "早川", "黒田", "内藤", "吉野", "中西", "辻", "松浦", "福井", "北川", "大島", "平井", "川上", "岩田", "栗原",
    "中沢", "中澤", "小西", "堀", "宮田", "松岡", "西川", "五十嵐", "本間", "関口", "堀内", "田口", "大石", "安田", "川村", "宮下", "小沢", "小澤", "飯島", "吉岡",
    "北野", "小田", "石原", "大谷", "坂口", "須田", "細川", "市村", "塚本", "大竹", "中谷", "椎名", "福本", "阿久津", "手塚", "君島", "印南", "薄井", "篠崎", "見目",
    "大貫", "小堀", "落合", "舘野", "人見", "磯", "増渕", "増淵", "半田", "沼尾", "益子", "鯉沼", "粂川", "枝", "星", "室井", "生井", "阿久沢", "神山", "小倉",
    "青柳", "荒川", "浅野", "浅見", "新田", "和気", "赤羽", "荻原", "大和田", "黒川", "茂木", "茂呂", "天谷", "湯沢", "渋江", "江連", "栗田", "増山",
))
# 先読みで重なりも拾う（「地図 佐藤 試郎」の「地図 佐藤」で「佐藤 試郎」を見落とさない）
_PERSON_LIKE = re.compile(r"(?<![一-龥々])(?=(?P<sei>[一-龥々]{1,3})[ 　](?P<mei>[一-龥々]{1,3})(?![一-龥々]))")
_NOT_GIVEN = re.compile(r"[図橋堰市町村区第係連法氏井品課部線川工表書所長地道路面様殿署防察]")


def person_like(d: str | Path, existing: list[str], allowed: list[str], limit: int = 60) -> list[dict]:
    """参考報告書の本文の「姓 名」の形の言葉（よくある姓で始まるもの）のうち、写さない言葉・写してよい言葉にないもの。
    地図の住民名・関係者・社内の技術者の氏名が混ざるので、自動では足さず、見直しの画面に候補として出す。"""
    from . import pdftext
    d = Path(d)
    have = {re.sub(r"[\s　]+", "", w) for w in list(existing) + list(allowed)}
    found: dict[str, dict] = {}
    for src in pdftext.sources(d, TEXT_DIR):
        txt = d / TEXT_DIR / (pdftext.text_stem(src) + ".txt")
        try:
            pg = pages(txt.read_text(encoding="utf-8"))
        except OSError:
            continue
        for page, lines in pg:
            for ln in lines:
                for m in _PERSON_LIKE.finditer(ln):
                    sei, mei = m.group("sei"), m.group("mei")
                    if sei not in SURNAMES or _NOT_GIVEN.search(mei) or (len(sei) == 1 and len(mei) < 2):
                        continue
                    name = f"{sei} {mei}"
                    if sei + mei in have:
                        continue
                    hit = found.setdefault(name, {"word": name, "count": 0, "context": f"{src.name} p.{page}：{ln.strip()[:40]}"})
                    hit["count"] += 1
    return sorted(found.values(), key=lambda x: -x["count"])[:limit]


def page_text(projects: str | Path, kind: str, name: str, file: str, page: int) -> tuple[list[str], list[int]]:
    """参考報告書の1ページの文字（行）と、その文書のページ番号の一覧。見つからなければ ([], [])。
    ひな形の「参考報告書 ○○「報告書.pdf」p.9 を参考に」のページを画面で読むために使う。"""
    from . import pdftext
    if kind not in KINDS or "/" in name or "\\" in name or name.startswith(("_", ".")):
        return [], []
    d = root(projects) / kind / name
    src = next((f for f in pdftext.sources(d, TEXT_DIR) if f.name == file), None) if d.is_dir() else None
    if src is None:
        return [], []
    try:
        pg = pages((d / TEXT_DIR / (pdftext.text_stem(src) + ".txt")).read_text(encoding="utf-8"))
    except OSError:
        return [], []
    return next((lines for n, lines in pg if n == page), []), [n for n, _ in pg]


def kind_of_ref(projects: str | Path, name: str) -> str:
    """参考業務の名前から種類（設計・橋梁点検・環境調査）。見つからなければ空。"""
    return next((k for k, d in ref_dirs(projects) if d.name == name), "")


def word_contexts(d: str | Path, words: list[str], per_word: int = 2) -> dict[str, dict]:
    """写さない言葉の見直し用：言葉ごとに、参考報告書の本文（_text の全文）に出てくる回数と、ページつきの前後の文字（per_word 件まで）。
    空白の入り方が違っても見つける（「田村 潤一」「田村　潤一」）。"""
    from . import pdftext
    d = Path(d)
    docs = []
    for src in pdftext.sources(d, TEXT_DIR):
        txt = d / TEXT_DIR / (pdftext.text_stem(src) + ".txt")
        try:
            docs.append((src.name, pages(txt.read_text(encoding="utf-8"))))
        except OSError:
            continue
    out: dict[str, dict] = {}
    for w in words:
        key = re.sub(r"[\s　]+", "", w)
        if not key:
            continue
        pat = re.compile(r"[\s　]*".join(map(re.escape, key)))
        n, seen = 0, []
        for name, pg in docs:
            for page, lines in pg:
                flat = " ".join(x.strip() for x in lines if x.strip())
                for m in pat.finditer(flat):
                    n += 1
                    if len(seen) < per_word:
                        a, b = max(0, m.start() - 15), min(len(flat), m.end() + 15)
                        seen.append(f"{name} p.{page}：{'…' if a else ''}{flat[a:b]}{'…' if b < len(flat) else ''}")
        out[w] = {"count": n, "contexts": seen}
    return out


def mark_reviewed(d: str | Path, by: str, day: str | None = None) -> dict:
    """写さない言葉を技術者が見直したことを記録する（見直した人・日付・そのときの言葉）。"""
    from datetime import date
    d = Path(d)
    if not (d / WORDS_NAME).exists():
        raise FileNotFoundError(f"{d.name}：{WORDS_NAME} がありません（先に読み込む）")
    if not str(by or "").strip():
        raise ValueError("見直した人の氏名を書いてください")
    rec = {"見直した人": str(by).strip(), "日付": day or date.today().isoformat(),
           "言葉の数": len(read_words(d / WORDS_NAME)), "言葉": _words_key(d)}
    (d / REVIEW_NAME).write_text(json.dumps(rec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return rec


def review_status(d: str | Path) -> dict:
    """写さない言葉の見直しの状態。reviewed：見直した後に言葉が変わっていない。changed：見直した後に言葉が変わった。"""
    d = Path(d)
    try:
        rec = json.loads((d / REVIEW_NAME).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"reviewed": False, "changed": False, "by": "", "date": ""}
    same = (d / WORDS_NAME).exists() and rec.get("言葉") == _words_key(d)
    return {"reviewed": same, "changed": not same, "by": str(rec.get("見直した人") or ""), "date": str(rec.get("日付") or "")}


def prepare(projects: str | Path, force: bool = False, only: str = "") -> Result:
    """参考報告書を読み込む（文字の取り出し・章分け・目次）。only：この「種類/参考業務」だけ。"""
    from . import pdftext
    r = ensure_root(projects)
    res = Result(r, [])
    for kind, d in ref_dirs(projects):
        if only and only != f"{kind}/{d.name}":
            continue
        res.notes += [f"{kind}/{d.name}：{n}" for n in merge_parts(d)]
        ref = Ref(kind, d.name, d)
        pdfs = pdftext.sources(d, TEXT_DIR)
        for old in pdftext.old_formats(d, TEXT_DIR):
            res.notes.append(f"{kind}/{d.name}/{old.name}：古い形式（{old.suffix}）は読めません。"
                             "Word・Excel で開いて .docx・.xlsx か PDF で保存し直してください")
        if not pdfs:
            res.notes.append(f"{kind}/{d.name}：報告書・業務計画書のファイルがありません（PDF・Word・Excel を入れてください）")
        out_dir = d / TEXT_DIR
        all_text, firsts = [], []
        for pdf in pdfs:
            stem = pdftext.text_stem(pdf)
            is_pdf = pdf.suffix.lower() == ".pdf"
            txt = out_dir / (stem + ".txt")
            meta = out_dir / (stem + ".json")
            try:
                if force or not txt.exists() or not meta.exists() or txt.stat().st_mtime < pdf.stat().st_mtime:
                    text, empty = pdftext.extract(pdf)
                    out_dir.mkdir(exist_ok=True)
                    for old in out_dir.glob(f"{stem}_第*章.txt"):
                        old.unlink()
                    txt.write_text(text, encoding="utf-8")
                    meta.write_text(json.dumps({"empty": empty}, ensure_ascii=False), encoding="utf-8")
                else:
                    text = txt.read_text(encoding="utf-8")
                    empty = json.loads(meta.read_text(encoding="utf-8")).get("empty", [])
            except Exception as e:  # noqa: BLE001  壊れた PDF・暗号化 PDF
                ref.docs.append(Doc(pdf, 0, [], [], f"読めませんでした（{type(e).__name__}）"))
                res.notes.append(f"{kind}/{d.name}/{pdf.name}：読めませんでした（{type(e).__name__}）。ファイルを開けるか確かめてください")
                continue
            pg = pages(text)
            chs, bodies = chapters(text)
            for ch, body in zip(chs, bodies):
                ch.file = f"{TEXT_DIR}/{stem}_第{ch.no}章.txt"
                (d / ch.file).write_text("\n".join(body) + "\n", encoding="utf-8")
            ref.docs.append(Doc(pdf, len(pg), empty, chs))
            if pg and len(empty) == len(pg):
                res.notes.append(f"{kind}/{d.name}/{pdf.name}：文字が取れません（スキャンした画像の PDF）。"
                                 "文字の入った PDF にするか、OCR をかけてください" if is_pdf else
                                 f"{kind}/{d.name}/{pdf.name}：文字がありません（図・画像だけのファイル）")
            elif empty and is_pdf:
                res.notes.append(f"{kind}/{d.name}/{pdf.name}：文字が取れないページがあります（{_pages(empty)}。図面・写真のページなら問題ありません）")
            if pg and len(empty) < len(pg) and not chs:
                res.notes.append(f"{kind}/{d.name}/{pdf.name}：章（「第1章 …」「1. …」）が見つかりません。全文（{TEXT_DIR}/{stem}.txt）を参考にします")
            if len(empty) < len(pg):
                all_text.append(text)
            if pg:
                firsts.append("\n".join(pg[0][1]))
        words_path = d / WORDS_NAME
        if not words_path.exists() and all_text:
            _write_words(words_path, d.name, candidates("\n".join(all_text), "\n".join(firsts), allowed_words(projects)))
            ref.words_created = True
        ref.words = read_words(words_path)
        (d / INDEX_NAME).write_text(_index(ref), encoding="utf-8")
        res.refs.append(ref)
    allowed = allowed_words(projects)
    people = [(x, len(person_like(x.path, x.words, allowed))) for x in res.refs if (x.path / WORDS_NAME).exists()]
    people = [f"{x.kind}/{x.name}（{n}件）" for x, n in people if n]
    if people:
        res.notes.append("氏名らしい言葉（本文の「姓 名」の形）で、写さない言葉にも写してよい言葉にもないものがある参考報告書：" + "、".join(people)
                         + "（画面の「写さない言葉を見直す」の「氏名らしい言葉（候補）」で、住民・関係者の氏名は写さない言葉に、社内の人の氏名は写してよい言葉に足す）")
    todo = [f"{x.kind}/{x.name}" + ("（見直した後に言葉が変わった）" if review_status(x.path)["changed"] else "")
            for x in res.refs if (x.path / WORDS_NAME).exists() and not review_status(x.path)["reviewed"]]
    if todo:
        res.notes.append("写さない言葉をまだ見直していない参考報告書：" + "、".join(todo)
                         + "（技術者が見直して、画面の「写さない言葉を見直す」で「見直した」にして保存する。"
                         "コマンドは kenkon references --reviewed <種類/参考業務> --by <氏名>）")
    for k in KINDS:
        n = sum(1 for x in res.refs if x.kind == k)
        if n > 2:
            res.notes.append(f"{k}：参考報告書が {n}業務あります（ひな形を作るときは、業務名の種別と特記仕様書の業務内容が今回の業務に近いものを選びます）")
    return res


def _pages(nums: list[int]) -> str:
    if len(nums) > 8:
        return "p." + ", ".join(map(str, nums[:8])) + f" ほか {len(nums) - 8}ページ"
    return "p." + ", ".join(map(str, nums))


def _index(ref: Ref) -> str:
    lines = [f"# 参考報告書：{ref.name}（{ref.kind}）", "",
             "AI 担当は、この一覧から今回の書類に近い章を選び、章のファイルを読んで、章立て・書き方・検討の流れ・表の形を参考にする。",
             f"数値・業務名・地名・発注者・氏名・設計条件・診断は写さない（{WORDS_NAME} の言葉は整合チェックが知らせる）。", ""]
    for doc in ref.docs:
        lines.append(f"## {doc.pdf.name}")
        if doc.error:
            lines += [f"- {doc.error}", ""]
            continue
        from .pdftext import text_stem
        suffix = doc.pdf.suffix.lower()
        unit = "シート" if suffix == ".xlsx" else "ページ" + ("（Word のページは目安）" if suffix == ".docx" else "")
        lines.append(f"- 全文：{TEXT_DIR}/{text_stem(doc.pdf)}.txt（{doc.pages}{unit}）")
        if doc.empty and suffix == ".pdf":
            lines.append(f"- 文字が取れないページ：{_pages(doc.empty)}" + ("（すべて。スキャンした画像の PDF）" if len(doc.empty) == doc.pages else ""))
        if doc.chapters:
            lines += ["", "| 章 | 題名 | ページ | ファイル |", "|---|---|---|---|"]
            for ch in doc.chapters:
                pg = f"p.{ch.first_page}" + (f"〜{ch.last_page}" if ch.last_page != ch.first_page else "")
                lines.append(f"| 第{ch.no}{ch.unit} | {ch.title} | {pg} | {ch.file} |")
        else:
            lines.append("- 章が見つかりません（全文を参考にする）")
        lines.append("")
    return "\n".join(lines)


@dataclass
class Leftover:
    file: str
    line: int
    word: str
    ref: str


def _own_text(project: Path, led) -> str:
    """いまの業務の台帳と input/ の資料の文字（そこにもある言葉は写し残しとしない）。"""
    parts = [json.dumps(getattr(led, "data", {}) or {}, ensure_ascii=False)]
    t = project / "input" / "_text"
    if t.is_dir():
        for p in sorted(t.glob("*.txt")):
            try:
                parts.append(p.read_text(encoding="utf-8"))
            except (OSError, UnicodeDecodeError):
                pass
    return "\n".join(parts)


def leftovers(project: str | Path, led, documents: list[tuple[str, str]] | None = None) -> list[Leftover]:
    """下書きに残った参考報告書の言葉（写さない言葉.txt）。参考報告書がなければ空。"""
    project = Path(project)
    refs = ref_dirs(project.parent)
    if not refs:
        return []
    own_flat = re.sub(r"\s+", "", _own_text(project, led))
    ok = {re.sub(r"\s+", "", a) for a in allowed_words(project.parent)}
    words: list[tuple[str, str]] = []
    for kind, d in refs:
        for w in read_words(d / WORDS_NAME):
            if re.sub(r"\s+", "", w) not in own_flat and re.sub(r"\s+", "", w) not in ok:
                words.append((w, f"{kind}/{d.name}"))
    if not words:
        return []
    if documents is None:
        documents = [(p.relative_to(project).as_posix(), p.read_text(encoding="utf-8"))
                     for p in sorted((project / "drafts").glob("*.md"))]
    out = []
    squeeze = [(re.sub(r"\s+", "", w), w, ref) for w, ref in words]  # PDF の文字は空白が抜けたり入ったりするので空白を無視して比べる
    for name, text in documents:
        for no, line in enumerate(text.splitlines(), 1):
            flat = re.sub(r"\s+", "", line)
            for key, w, ref in squeeze:
                if key and key in flat:
                    out.append(Leftover(name, no, w, ref))
    return out


@dataclass
class Copy:
    file: str
    line: int
    length: int
    excerpt: str
    ref: str
    source: str
    page: int


COPY_MIN = 40   # 空白を除いてこの文字数以上が参考報告書と同じなら「写し」として知らせる
_SHINGLE = 16   # 照合の目印の文字数
_STEP = 8       # 目印をとる間隔（COPY_MIN >= _SHINGLE + _STEP - 1）
_PLACE = re.compile(r"\[要確認[^\]]*\]")


def _flat(text: str) -> str:
    return re.sub(r"\s+", "", text)


def _standards_text() -> str:
    """基準の要点（standards/ の md・yaml・csv）。基準の文の引用は写しとしない。"""
    base = Path(__file__).resolve().parent.parent / "standards"
    parts = []
    if base.is_dir():
        for p in sorted(base.rglob("*")):
            if p.suffix.lower() in (".md", ".yaml", ".yml", ".csv", ".txt") and "原本" not in p.parts:
                try:
                    parts.append(p.read_text(encoding="utf-8"))
                except (OSError, UnicodeDecodeError):
                    pass
    from . import spectext
    return "\n".join([*parts, spectext.all_text()])


def _quoted(span: str, own: str, slack: int = 10) -> bool:
    """span が、前後あわせて slack 文字までを除けば今回の資料（台帳・input/・基準の要点）にある文か。
    （特記仕様書の文を「…を行う。」→「…を行うものである。」のように少し変えて書いたとき）"""
    n = len(span)
    for t in range(0, min(slack, n // 4) + 1):
        for a in range(t + 1):
            if span[a:n - (t - a)] in own:
                return True
    return False


def copies(project: str | Path, led, documents: list[tuple[str, str]] | None = None,
           minimum: int = COPY_MIN) -> list[Copy]:
    """下書きの文が参考報告書の文と長く同じところ（空白を除いて minimum 文字以上）。参考報告書がなければ空。

    章立て・書き方は参考にしてよいが、本文をそのまま写すと前の業務の内容・数値・結論が残るおそれがある。
    いまの業務の台帳・input/ の資料・基準の要点（standards/）にもある文は除く（台帳の引用・基準の引用）。
    """
    from . import pdftext
    project = Path(project)
    refs = ref_dirs(project.parent)
    if not refs:
        return []
    # 参考報告書の本文（空白を除いたもの）と、_STEP 文字おきの _SHINGLE 文字の目印。minimum >= _SHINGLE + _STEP - 1 なら
    # minimum 文字以上の一致は必ず目印を1つ含むので、目印で見つけてから前後に伸ばして長さを測る
    texts: list[tuple[str, str, str, list[tuple[int, int]]]] = []  # (参考業務, ファイル名, 本文, [(始まりの位置, ページ)])
    index: dict[str, tuple[int, int]] = {}
    for kind, d in refs:
        for src in pdftext.sources(d, TEXT_DIR):
            txt = d / TEXT_DIR / (pdftext.text_stem(src) + ".txt")
            if not txt.exists():
                continue
            parts, starts, pos = [], [], 0
            for page, lines in pages(txt.read_text(encoding="utf-8")):
                flat = _flat("".join(lines))
                starts.append((pos, page))
                parts.append(flat)
                pos += len(flat)
            body = "".join(parts)
            k = len(texts)
            texts.append((f"{kind}/{d.name}", src.name, body, starts))
            for i in range(0, len(body) - _SHINGLE + 1, _STEP):
                index.setdefault(body[i:i + _SHINGLE], (k, i))
    if not index:
        return []
    own = _flat(_own_text(project, led)) + "\x00" + _flat(_standards_text())
    if documents is None:
        documents = [(p.relative_to(project).as_posix(), p.read_text(encoding="utf-8"))
                     for p in sorted((project / "drafts").glob("*.md"))]
    out: list[Copy] = []
    for name, text in documents:
        for no, line in enumerate(text.splitlines(), 1):
            flat = _flat(_PLACE.sub("\x00", line))  # [要確認] をまたいだ一致は数えない（参考報告書に \x00 はない）
            i, done, n = 0, 0, len(flat)
            while i <= n - _SHINGLE:
                hit = index.get(flat[i:i + _SHINGLE])
                if not hit:
                    i += 1
                    continue
                k, off = hit
                body = texts[k][2]
                left = 0
                while i - left > done and off - left > 0 and flat[i - left - 1] == body[off - left - 1]:
                    left += 1
                right = _SHINGLE
                while i + right < n and off + right < len(body) and flat[i + right] == body[off + right]:
                    right += 1
                span = flat[i - left:i + right]
                if len(span) >= minimum and not _quoted(span, own):
                    page = max((pg for st, pg in texts[k][3] if st <= off - left), default=1)
                    excerpt = span if len(span) <= 30 else span[:30] + "…"
                    out.append(Copy(name, no, len(span), excerpt, texts[k][0], texts[k][1], page))
                    done = i = i + right
                else:
                    i += 1
    return out


def summary(projects: str | Path) -> list[dict]:
    """画面に出す一覧（種類・業務・ファイル（PDF・Word・Excel）・章の数・写さない言葉の数・目次）。"""
    out = []
    for kind, d in ref_dirs(projects):
        from . import pdftext
        srcs = pdftext.sources(d, TEXT_DIR)
        pdfs = [p.name for p in srcs]
        idx = d / INDEX_NAME
        stale = not idx.exists() or any(p.stat().st_mtime > idx.stat().st_mtime for p in srcs)
        out.append({"kind": kind, "name": d.name, "pdfs": pdfs, "words": len(read_words(d / WORDS_NAME)),
                    "index": idx.read_text(encoding="utf-8") if idx.exists() else "", "stale": stale,
                    "has_words": (d / WORDS_NAME).exists(), "review": review_status(d)})
    return out
