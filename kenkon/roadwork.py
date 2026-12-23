"""設計種別の業務内容と標準の貸与資料の確認（python -m kenkon roadwork、画面の「設計種別の業務内容と貸与資料を確かめる」）。

栃木県 設計業務等共通仕様書（令和2年度版）第2編 河川編 第3章 河川構造物設計 第2303条〜第2322条：築堤・護岸・樋門・床止め・
堰・水門・排水機場の予備設計・詳細設計の業務内容と貸与資料の標準（原本 p.3-2-56〜97。設計概要書の項目の定めはない）。
栃木県 設計業務等共通仕様書（令和2年度版）第6編 道路編 第4章 道路設計 第6403条〜第6432条・第8章 橋梁設計 第6803条〜
第6810条・第5章 地下構造物設計 第6503条〜第6516条（地下横断歩道等・共同溝・電線共同溝）・
第6章 地下駐車場計画・設計 第6603条〜第6610条・第7章 トンネル設計 第6703条〜第6715条（山岳・シールド・開削トンネル、立坑、トンネル設備）：設計種別ごとに「２．業務内容」
（設計計画・現地踏査・…・照査・報告書作成）、報告書作成で取りまとめる「設計概要書」の項目、「３．貸与資料」の標準を定めている
（原本 p.3-6-24〜63・p.3-6-71〜103・p.3-6-112〜123・p.3-6-127〜159・p.3-6-167〜181）。
景観検討・動的照査・仮橋設計・復元設計など、定めがあるとき・条件のときだけ行う項目は「条件つき」として、
見当たらなくても抜けとは数えず、要否を確かめるよう示す。橋梁の補修設計は道路編にない（特記仕様書による）。

- 写しは standards/design/道路設計_業務内容.yaml・河川構造物設計_業務内容.yaml（社内の整理。原本を正とする）。
- 業務台帳の業務内容の項目名から設計種別を探し（成果品一覧表との照合と同じ考え方。修正設計を予備設計より先に見る）、
  その種別の業務内容の項目名が下書き（drafts/*.md）にあるか、設計概要書の項目が報告書・設計業務成果概要書の下書きに
  あるかを、言葉の有無で確かめる（業務計画書は予定なので見ない。「設計図書」は「設計図」と見ない）。設計計画・数量計算・
  照査・報告書作成は記録のファイル（業務計画書・数量計算データ・記入済みの照査チェックリスト・報告書の章）で、
  現地踏査・設計図は言葉と記録のファイル（踏査報告・現地作業の管理表・drawings/）で確かめる。
- 標準の貸与資料が、貸与資料管理簿（drafts/貸与資料管理簿.csv）と業務台帳の貸与資料にあるかを見る。
  標準にあって受け取っていない資料は、特記仕様書で貸与しないこともあるので、要否を技術者が確かめる（第1113条）。
- 業務内容・貸与資料は標準であり、実際は設計図書（特記仕様書）による。内容が足りているかは照査で確かめる。
- 環境調査の業務では、河川編 第1章 第3節 河川水辺環境調査（第2111条〜第2121条。原本 p.3-2-8〜14）の調査種別
  （魚類調査・底生動物調査・植物調査・鳥類調査・両生類・爬虫類・哺乳類調査・陸上昆虫類等調査・河川環境基図作成調査・
  河川空間利用実態調査・河川水辺総括資料作成調査）の業務内容と、条文が求めること（マニュアルに基づく・学識経験者の助言・
  現地調査計画の承諾・入出力システムによるデータの入力・標本）を確かめる（standards/environment/河川水辺環境調査_業務内容.yaml。
  出力は output/調査種別の業務内容の確認.xlsx）。成果品は報告書で、設計図書の指示により標本を提出する（第2121条第2項）。
- 環境調査の業務の環境影響評価（道路編 第1章 第6101条〜第6110条、河川編 第1章 第2節 第2102条〜第2110条・第2121条第1項）は、
  計画段階配慮書（案）・方法書（案）・項目と手法の選定・調査・予測及び評価並びに環境保全措置の検討・準備書（案）・評価書（案）・
  評価書の補正等の業務内容と、技術指針省令への準拠・要約書・成果品（表6.1.1・表2.1.1）を確かめる
  （standards/environment/環境影響評価_道路編_業務内容.yaml・環境影響評価_河川編_業務内容.yaml）。両編の業務内容は同じで、
  技術指針省令（道路事業／堰・湖沼水位調節施設・放水路事業）が違う。業務名・業務内容に河川・堰・放水路・湖沼の言葉があれば
  河川編、なければ道路編の条として見る（違うときは技術者が判断する）。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import stdyaml

ROOT = Path(__file__).resolve().parent.parent
FILES = (ROOT / "standards" / "design" / "道路設計_業務内容.yaml", ROOT / "standards" / "design" / "河川構造物設計_業務内容.yaml")
FILE = FILES[0]
OUT_NAME = "設計種別の業務内容の確認.xlsx"
ENV_FILES = (ROOT / "standards" / "environment" / "河川水辺環境調査_業務内容.yaml",
             ROOT / "standards" / "environment" / "環境影響評価_道路編_業務内容.yaml",
             ROOT / "standards" / "environment" / "環境影響評価_河川編_業務内容.yaml")
EIA, RIVERSIDE = "環境影響評価", "河川水辺環境調査"
_RIVER_WORDS = re.compile("河川|堰|放水路|湖沼|水門|ダム湖")
ENV_OUT_NAME = "調査種別の業務内容の確認.xlsx"
DESIGN, ENV = "設計", "環境調査"


@dataclass(frozen=True)
class Mode:
    kind: str        # 業務区分
    files: tuple
    out: str
    what: str        # 設計種別／調査種別
    title: str
    basis: str


MODES = {
    DESIGN: Mode(DESIGN, FILES, OUT_NAME, "設計種別", "設計種別の業務内容と貸与資料",
                 "道路編 第6403条〜第6432条・第6503条〜第6516条・第6603条〜第6610条・第6703条〜第6715条・第6803条〜第6810条、河川編 第2303条〜第2322条（各条の第2項 業務内容・第3項 貸与資料）"),
    ENV: Mode(ENV, ENV_FILES, ENV_OUT_NAME, "調査種別", "調査種別の業務内容（環境影響評価・河川水辺環境調査）",
              "環境影響評価：道路編 第6101条〜第6110条・河川編 第2102条〜第2110条、河川水辺環境調査：河川編 第2111条〜第2121条"
              "（各条の第2項 業務内容・成果品）"),
}


def mode_of(led) -> Mode | None:
    """業務区分から見る種別（設計：道路編・河川編の設計種別、環境調査：河川水辺環境調査）。ほかは None。"""
    return MODES.get(str(led.get("業務区分") or "") or DESIGN)

WORK, SUMMARY, LOAN, CHECK = "業務内容", "設計概要書", "貸与資料", "確かめること"
FOUND, MISSING, OPTIONAL = "あり", "見当たらない", "条件つき（要否を確かめる）"
GOT, NOT_GOT = "受領の記録あり", "記録なし（要否を確かめる）"


class RoadworkError(ValueError):
    pass


@dataclass
class Check:
    item: str
    groups: list[list[str]]   # どれかの組の言葉がすべてあれば「あり」
    cond: str = ""            # 条件があるときだけ行うもの


@dataclass
class Kind:
    name: str
    aliases: list[str]
    article: str
    page: str
    works: list[str]
    summary: list[str]
    loans: list[str]
    follows: str = ""
    part: str = ""     # 編（道路編・河川編）
    conditional: dict[str, str] = field(default_factory=dict)   # 項目 → 行う条件
    checks: list[Check] = field(default_factory=list)            # 条文が求めること（河川水辺環境調査）
    excludes: list[str] = field(default_factory=list)            # この言葉を含む項目名はこの種別と見ない（動植物調査 ≠ 植物調査）
    source: str = ""   # 出典
    series: str = ""   # 区分（環境影響評価・河川水辺環境調査）。同じ区分が両編にあるときは業務台帳から編を選ぶ


@dataclass
class Row:
    work: str        # 業務台帳の業務内容の項目名
    kind: Kind
    group: str       # 業務内容／設計概要書／貸与資料
    item: str
    state: str
    where: str = ""

    @property
    def open(self) -> bool:
        return self.state in (MISSING, NOT_GOT, OPTIONAL)


@dataclass
class Result:
    path: Path
    kinds: list[tuple[str, Kind, str]]   # (業務内容, 種別, 別名)
    rows: list[Row]
    unmatched: list[str]
    notes: list[str] = field(default_factory=list)
    mode: Mode = MODES[DESIGN]

    @property
    def missing(self) -> list[Row]:
        return [r for r in self.rows if r.state == MISSING]

    @property
    def optional(self) -> list[Row]:
        return [r for r in self.rows if r.state == OPTIONAL]

    @property
    def not_received(self) -> list[Row]:
        return [r for r in self.rows if r.state == NOT_GOT]


def _norm(text: str) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(text or "")))


def load(path: Path | None = None, mode: str = DESIGN) -> tuple[str, list[Kind]]:
    """写しを読む。path を省くとその業務区分のすべて（設計：道路編・河川編。出典は「；」でつなぐ）。"""
    if path is None:
        parts = [load(f) for f in MODES[mode].files]
        return "；".join(s for s, _ in parts), [k for _, ks in parts for k in ks]
    try:
        raw = stdyaml.read(path)
    except (OSError, yaml.YAMLError) as e:
        raise RoadworkError(f"{Path(path).name} を読み込めません: {e}") from None
    kinds = []
    part, series = str(raw.get("編") or ""), str(raw.get("区分") or "")
    for k in raw.get("種別") or []:
        lst = lambda key: [str(x) for x in k.get(key) or []]  # noqa: E731
        kinds.append(Kind(str(k["名称"]), lst("別名"), str(k.get("条") or ""), str(k.get("ページ") or ""),
                          lst("業務内容"), lst("設計概要書"), lst("貸与資料"), follows=str(k.get("準ずる") or ""), part=part,
                          conditional={str(a): str(b or "") for a, b in (k.get("条件つき") or {}).items()},
                          checks=[Check(str(c["項目"]), [[str(w) for w in g] for g in c.get("言葉") or []], str(c.get("条件") or ""))
                                  for c in k.get("確かめること") or []],
                          excludes=lst("見ない名前"), series=series, source=str(raw.get("出典") or "")))
    return str(raw.get("出典") or ""), kinds


def match(works: list[str], kinds: list[Kind]) -> tuple[list[tuple[str, Kind, str]], list[str]]:
    """業務内容の項目名から設計種別を探す（長い名前を先に見る：修正設計・詳細設計を取り違えない）。"""
    keys = sorted(((_norm(n), k, "" if n == k.name else n) for k in kinds for n in [k.name, *k.aliases]),
                  key=lambda x: -len(x[0]))
    out, rest = [], []
    for w in works:
        nw = _norm(w)
        hit = next(((k, alias) for key, k, alias in keys
                    if key and key in nw and not any(_norm(x) in nw for x in k.excludes)), None)
        if hit:
            out.append((w, hit[0], hit[1]))
        else:
            rest.append(w)
    return out, rest


def words(item: str) -> list[list[str]]:
    """項目名から探す言葉の組。項目名そのもの、または「・」「、」「及び」などで分けた言葉のすべて。"""
    full = _norm(item)
    full = re.sub(r"[（(][^）)]*[）)]", "", full)
    parts = [re.sub(r"(の説明|の作成)$", "", re.sub(r"^(その他|当該|各種)", "", p))
             for p in re.split(r"[・、]|及び|および|など|とその", full)]
    parts = [p for p in parts if len(p) >= 2]
    out = [[full]]
    if len(parts) > 1 or (parts and parts[0] != full):
        out.append(parts)
    return out


def _texts(project: Path, summary_only: bool = False, plan: bool = False) -> list[tuple[str, str]]:
    d = Path(project) / "drafts"
    if not d.is_dir():
        return []
    # 業務計画書は予定を書くもの、参考にした報告書は成果品に入れないものなので、言葉を探さない
    # （確かめること：使うマニュアル・助言を得る学識経験者などは業務計画書に書くので、plan=True のときは見る）
    files = sorted(f for f in d.glob("*.md") if not f.name.startswith((".", "~$"))
                   and (plan or "業務計画書" not in f.name) and f.name != "参考にした報告書.md")
    if summary_only:
        files = [f for f in files if f.name.startswith("報告書") or "概要書" in f.name]
    out = []
    for f in files:
        try:
            # 「設計図書」（発注者の図書）を「設計図」と取り違えない
            # まだ書いていないところ（ひな形の「- 設計条件：[要確認]」の一覧・[要確認：…] の案内）の言葉は、書いたものに数えない
            # 「実施方法」の節の進め方も、設計の結果を書いたものに数えない
            from .report import without_method, written
            out.append((f.name, _norm(written(without_method(f.read_text(encoding="utf-8", errors="replace"), unconfirmed="業務計画書" in f.name))).replace("設計図書", "")))
        except OSError:
            continue
    return out


def _glob(project: Path, *patterns: str) -> list[str]:
    from .quantity import is_blank
    p = Path(project)
    hits = []
    for pat in patterns:
        hits += [f.relative_to(p).as_posix() for f in sorted(p.glob(pat)) if f.is_file() and not f.name.startswith((".", "~$"))
                 and not (f.parent.name == "quantities" and is_blank(f))]   # 記入前の数量計算のひな形は記録に数えない
    return hits


# 言葉のほかに、記録のファイルで確かめる項目
_RECORDS = {
    "設計図": ("drawings/**/*", "delivery/**/*図*"),
    "設計計画": ("drafts/業務計画書*.md", "output/業務計画書*.docx"),
    "計画準備": ("drafts/業務計画書*.md", "output/業務計画書*.docx"),
    "現地調査": ("env/observations.csv", "drafts/現地作業.csv"),
    "現地調査計画策定": ("drafts/調査計画.csv",),
    "調査": ("env/observations.csv", "drafts/調査計画.csv", "drafts/現地作業.csv"),
    "現地踏査": ("drafts/*踏査*.md", "output/*踏査*.docx", "drafts/現地作業.csv"),
    "数量計算": ("quantities/*.yaml", "output/数量計算書*.xlsx"),
    "照査": ("review/*.xlsx", "output/照査報告書*.docx"),
    "報告書作成": ("drafts/報告書_第*章*.md", "output/報告書*.docx"),
}


# 下書きの言葉では見ず、記録のファイルだけで確かめる項目（業務の手順の名前で、本文にはよく出てくる）
_RECORD_ONLY = ("設計計画", "計画準備", "照査", "報告書作成", "数量計算", "現地調査")

# 項目名そのものは本文に出にくい項目の、探す言葉の組
_SYNONYMS = {
    "事前調査": [["事前調査"], ["文献調査"], ["聞き取り"]],
    "資料調査": [["資料調査"], ["文献調査"]],
    "現地調査計画策定": [["調査計画"]],
    "室内分析": [["室内分析"], ["同定"]],
    "調査成果のとりまとめ": [["調査成果"], ["調査結果"]],
    "データの入力": [["入出力システム"], ["データ入力"], ["データの入力"]],
    # 環境影響評価（道路編 第6102条〜第6109条・河川編 第2103条〜第2110条）
    "対象事業内容(事業特性)の把握": [["事業特性"]],
    "事業特性の把握": [["事業特性"]],
    "対象事業実施区域及びその周囲の自然的社会的状況(地域特性)の把握": [["地域特性"]],
    "地域特性の把握": [["地域特性"]],
    "計画段階配慮事項の選定": [["計画段階配慮事項"]],
    "調査、予測及び評価の手法の選定": [["予測及び評価の手法"], ["手法の選定"], ["手法を選定"]],
    "配慮書(案)の作成": [["配慮書"]],
    "位置等に関する複数案の設定": [["複数案"]],
    "環境影響評価の項目の選定": [["評価の項目"], ["項目の選定"], ["選定項目"]],
    "環境影響評価の選定": [["評価の項目"], ["項目の選定"], ["選定項目"]],
    "方法書(案)の作成": [["方法書"]],
    "環境影響を受ける範囲であると認められる地域の設定": [["環境影響を受ける範囲"], ["関係地域"]],
    "調査": [["調査計画"], ["調査の計画"], ["調査結果"], ["調査の結果"]],
    "調査結果の解析": [["調査結果", "解析"], ["現状を解析"], ["現状の解析"]],
    "予測": [["予測地域"], ["予測地点"], ["予測の手法"], ["予測結果"], ["予測の結果"]],
    "環境保全措置の検討": [["環境保全措置"]],
    "事後調査の検討": [["事後調査"]],
    "評価": [["評価の結果"], ["評価結果"]],
    "準備書(案)の作成": [["準備書"]],
    "要約書(案)の作成": [["要約書"]],
    "評価書(案)の作成": [["評価書"]],
    "評価書の補正等": [["評価書", "補正"]],
    "要約書の修正等": [["要約書", "修正"]],
}


def _find(item: str, texts: list[tuple[str, str]], groups: list[list[str]] | None = None) -> list[str]:
    groups = groups or _SYNONYMS.get(_norm(item)) or words(item)
    return [n for n, t in texts if any(all(w in t for w in g) for g in groups)]


def _few(names: list[str], n: int = 3) -> str:
    return "、".join(names[:n]) + (f" ほか{len(names) - n}件" if len(names) > n else "")


def _core(name: str) -> list[str]:
    """貸与資料の名前の芯：（縮尺…）や「成果一式」「報告書」などを除いた言葉。「・」で分けたものはどれか。"""
    n = re.sub(r"[（(][^）)]*[）)]", "", _norm(name))
    out = []
    for p in re.split(r"[・、]", n):
        p = re.sub(r"(成果品一式|成果一式|報告書成果一式|成果品|成果|報告書|関係の資料|関連資料|資料|一式)+$", "", p)
        if len(p) >= 2:
            out.append(p)
    return out


def received(standard: str, names: list[str]) -> list[str]:
    no = lambda t: t.replace("の", "")  # noqa: E731  「護岸の予備設計報告書」と「護岸予備設計報告書」を同じに見る
    cores = [no(c) for c in _core(standard)]
    hits = []
    for n in names:
        nn, nc = no(_norm(n)), [no(c) for c in _core(n)]
        if any(c in nn for c in cores) or any(c and any(c in s for s in cores) for c in nc):
            hits.append(n)
    return hits


def loan_names(project: Path, led) -> list[str]:
    from . import loans
    names = loans.ledger_names(led)
    f = Path(project) / "drafts" / loans.LIST_NAME
    if f.is_file():
        try:
            names += [x.name for x in loans.read_list(f)]
        except (OSError, UnicodeDecodeError, ValueError):
            pass
    return list(dict.fromkeys(n for n in names if n))


def _works(led) -> list[str]:
    return [w for w in (str(x.get("項目") or "").strip() for x in led.get("業務内容") or [] if isinstance(x, dict)) if w]


def eia_part(led) -> str:
    """環境影響評価を見る編：業務名・業務内容に河川・堰・放水路・湖沼などの言葉があれば河川編、なければ道路編。"""
    text = _norm(str(led.get("業務名") or "") + "、".join(_works(led)))
    return "河川編" if _RIVER_WORDS.search(text) else "道路編"


def pick(kinds: list[Kind], led) -> list[Kind]:
    """同じ区分が両編にある種別（環境影響評価）は、業務台帳から選んだ編のものだけを残す。"""
    part = eia_part(led)
    return [k for k in kinds if k.series != EIA or k.part == part]


def build(project: Path, led, kinds: list[Kind]) -> tuple[list[Row], list[tuple[str, Kind, str]], list[str]]:
    matched, rest = match(_works(led), pick(kinds, led))
    texts, summary = _texts(project), _texts(project, summary_only=True)
    names = loan_names(project, led)
    basis = [("業務台帳の適用基準", _norm("、".join(str(x) for x in led.get("適用基準") or []))),
             ("業務台帳の成果品", _norm("、".join(str(x.get("名称") if isinstance(x, dict) else x) for x in led.get("成果品") or [])))]
    with_plan = _texts(project, plan=True) + basis
    rows = []
    for work, k, _ in matched:
        for it in k.works:
            hits = ([] if it in _RECORD_ONLY else _find(it, texts)) + _glob(project, *_RECORDS.get(it, ()))
            if hits:
                rows.append(Row(work, k, WORK, it, FOUND, _few(list(dict.fromkeys(hits)))))
            elif it in k.conditional:
                rows.append(Row(work, k, WORK, it, OPTIONAL, f"行う条件：{k.conditional[it]}"))
            else:
                rows.append(Row(work, k, WORK, it, MISSING))
        for it in k.summary:
            hits = _find(it, summary)
            rows.append(Row(work, k, SUMMARY, it, FOUND if hits else MISSING, _few(hits)))
        for it in k.loans:
            hits = received(it, names)
            rows.append(Row(work, k, LOAN, it, GOT if hits else NOT_GOT, _few(hits)))
        for c in k.checks:
            hits = _find(c.item, with_plan, c.groups)
            if hits:
                rows.append(Row(work, k, CHECK, c.item, FOUND, _few(hits)))
            elif c.cond:
                rows.append(Row(work, k, CHECK, c.item, OPTIONAL, f"行う条件：{c.cond}"))
            else:
                rows.append(Row(work, k, CHECK, c.item, MISSING, "言葉：" + "／".join("・".join(g) for g in c.groups)))
    return rows, matched, rest


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger, loans
    project = Path(project_dir)
    led = ledger.load(project)
    mode = mode_of(led)
    if mode is None:
        raise RoadworkError("業務内容の確認は、設計業務（道路編 第6403条〜第6432条・第6503条〜第6516条・第6603条〜第6610条・第6703条〜第6715条・第6803条〜第6810条、河川編 第2303条〜第2322条）と"
                            "環境調査（道路編 第6101条〜・河川編 第2102条〜 環境影響評価、河川編 第2111条〜第2121条 河川水辺環境調査）のものです")
    source, kinds = load(mode=mode.kind)
    rows, matched, rest = build(project, led, kinds)
    notes = []
    if mode.kind == ENV:
        notes += _env_notes(rows, matched, rest, led)
        used = "；".join(dict.fromkeys(k.source for _, k, _ in matched if k.source)) or source
        notes.append(f"言葉の有無だけを見る目安です。調査の時期・地点・手法と内容は特記仕様書による。内容は照査で確かめる（{used}）")
        res = Result(project / "output" / mode.out, matched, rows, rest, notes, mode)
        write_excel(res, led, res.path, draft)
        return res
    if not matched:
        notes.append("業務台帳の業務内容に、道路編・河川編の設計種別（道路詳細設計・一般構造物詳細設計・電線共同溝詳細設計・橋梁詳細設計・護岸詳細設計・樋門詳細設計など）が見当たりません。"
                     "それ以外の設計は対象外です（特記仕様書の業務内容に従う）")
    for work, k, alias in matched:
        if alias:
            notes.append(f"業務内容「{work}」を「{k.name}」（{k.part} {k.article}）として見ました（{alias}）。違うときは技術者が判断してください")
        if k.follows:
            notes.append(f"「{k.name}」（{k.part} {k.article}）の業務内容は {k.follows} に準ずる")
    repair = [w for w in rest if "補修設計" in _norm(w)]
    if repair:
        notes.append("橋梁などの補修設計（" + "、".join(repair) + "）は道路編の設計種別にありません。業務内容・貸与資料は特記仕様書による"
                     "（補強設計は第6809条・第6810条）")
    if rest and matched:
        notes.append("設計種別として見ていない業務内容：" + "、".join(rest) + "（現地踏査など、種別の条がないもの）")
    miss = [r for r in rows if r.state == MISSING and r.group == WORK]
    if miss:
        notes.append(f"下書き・記録に名前が見当たらない業務内容が {len(miss)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in miss)), 8)
                     + "。報告書の章に検討の過程を書くか、特記仕様書で業務内容に含まれないときは対象外と技術者が判断してください")
    opt = [r for r in rows if r.state == OPTIONAL]
    if opt:
        notes.append(f"条件つきの業務内容で、下書き・記録に見当たらないものが {len(opt)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in opt)), 6)
                     + "。景観検討は特記仕様書又は数量総括表に定めのある場合、動的照査・仮橋設計などは設計図書に基づき、"
                       "復元設計は既設橋梁の竣工図書がない場合、共同溝の特殊検討・諸設備検討は設計図書に基づき、仮設備計画は必要に応じて、"
                       "トンネルの換気坑等設計・立坑上部建屋・換気塔・遠方監視制御・ITV・再放送設備は設計図書に基づき行う。公益事業者との相互打合せは監督職員が指示した場合に行う。行うときは報告書の章（打合せは打合せ記録簿）に書き、"
                       "行わないときは技術者が対象外と判断する")
    smiss = [r for r in rows if r.state == MISSING and r.group == SUMMARY]
    if smiss:
        notes.append(f"設計概要書の項目で、報告書・設計業務成果概要書の下書きに言葉が見当たらないものが {len(smiss)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in smiss)), 6)
                     + "（報告書作成：以下の項目について解説し、取りまとめて記載した設計概要書を作成する）")
    nr = [r for r in rows if r.state == NOT_GOT]
    if nr:
        notes.append(f"標準の貸与資料で、貸与資料管理簿・業務台帳に受け取った記録がないものが {len(nr)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in nr)), 6)
                     + "。特記仕様書で貸与しないこともあります。設計に必要なら監督職員に確かめる"
                       "（貸与は業務着手時が原則。これによらないときは貸与時期を協議する。第1113条）")
    if matched and not (project / "drafts" / loans.LIST_NAME).is_file():
        notes.append("貸与資料管理簿（drafts/貸与資料管理簿.csv）がまだありません。「貸与資料の管理簿を作る」で作ると、受け取った資料と照らし合わせる")
    if matched:
        notes.append("現地調査（測量・地質調査・交通量調査）が必要なときは、理由を明らかにして調査内容を監督職員に報告し、指示を受ける"
                     "（第6403条第2項(2)など）。設計図書の疑義の記録（「質疑応答の記録を作る」）に書く")
    notes.append(f"言葉の有無だけを見る目安です。業務内容・貸与資料は標準で、実際は特記仕様書による。内容は照査で確かめる（{source}）")
    res = Result(project / "output" / OUT_NAME, matched, rows, rest, notes, mode)
    write_excel(res, led, res.path, draft)
    return res


def _env_notes(rows: list[Row], matched, rest: list[str], led) -> list[str]:
    notes = []
    if not matched:
        notes.append("業務台帳の業務内容に、環境影響評価の調査種別（計画段階配慮書（案）の作成・方法書（案）の作成・環境影響評価の調査・"
                     "予測及び評価並びに環境保全措置の検討・準備書（案）の作成・評価書（案）の作成など）や、河川水辺環境調査の調査種別"
                     "（魚類調査・底生動物調査・植物調査・鳥類調査・両生類・爬虫類・哺乳類調査・陸上昆虫類等調査・河川環境基図作成調査など）が"
                     "見当たりません。それ以外の環境調査は対象外です（特記仕様書の業務内容に従う）")
        return notes
    series = {k.series for _, k, _ in matched}
    if EIA in series:
        part = eia_part(led)
        why = "業務名・業務内容に河川・堰・放水路・湖沼などの言葉がある" if part == "河川編" else "業務名・業務内容に河川・堰・放水路・湖沼などの言葉がない"
        other = "道路編 第6101条〜（道路事業）" if part == "河川編" else "河川編 第2102条〜（堰・湖沼水位調節施設・放水路事業）"
        notes.append(f"環境影響評価は{part}の条として見ました（{why}ため）。業務内容は両編で同じで、技術指針省令が違います。"
                     f"{other}の事業のときは技術者が判断してください")
    if RIVERSIDE in series:
        notes.append("河川水辺の国勢調査（河川編 第2111条）の調査種別として見ています。河川以外の動植物調査のときは、特記仕様書の業務内容に従い、"
                     "この一覧は使わないと技術者が判断してください")
    for work, k, alias in matched:
        if alias:
            notes.append(f"業務内容「{work}」を「{k.name}」（{k.part} {k.article}）として見ました（{alias}）。違うときは技術者が判断してください")
    if rest:
        notes.append("調査種別として見ていない業務内容：" + "、".join(rest))
    miss = [r for r in rows if r.state == MISSING and r.group == WORK]
    if miss:
        notes.append(f"下書き・記録に名前が見当たらない業務内容が {len(miss)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in miss)), 8)
                     + "。現地調査・調査は確認記録（env/observations.csv）・調査計画・現地作業の管理表、現地調査計画策定は調査計画"
                       "（drafts/調査計画.csv）、計画準備は業務計画書でも確かめています")
    cmiss = [r for r in rows if r.state == MISSING and r.group == CHECK]
    if cmiss:
        notes.append(f"条文が求めることで、下書き（業務計画書を含む）・業務台帳の適用基準・成果品に言葉が見当たらないものが {len(cmiss)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in cmiss)), 4)
                     + "。助言・承諾は打合せ記録簿・業務計画書・報告書に記録する")
    opt = [r for r in rows if r.state == OPTIONAL]
    if opt:
        notes.append(f"条件つきの項目で、下書き・記録に見当たらないものが {len(opt)}件 あります："
                     + _few(list(dict.fromkeys(r.item for r in opt)), 6)
                     + "。行うかどうかを特記仕様書・設計図書で確かめ、行わないときは技術者が対象外と判断する")
        if any("標本" in r.item for r in opt):
            notes.append("標本の提出は設計図書の指示があるとき（第2121条第2項）。指示の有無を特記仕様書で確かめる")
    if EIA in series:
        table = "表2.1.1（河川編 第2121条第1項）" if eia_part(led) == "河川編" else "表6.1.1（道路編 第6110条）"
        notes.append(f"環境影響評価の成果品は{table}：環境影響評価報告書一式・方法書（案）・準備書（案）・評価書（案）"
                     "（準備書・評価書は要約書（案）を含む）。提出部数は特記仕様書による")
    if RIVERSIDE in series:
        notes.append("河川水辺環境調査の成果品は報告書（第2121条第2項）。「調査業務の成果を確かめる」もあわせて使う。重要種の確認位置は取扱注意")
    return notes


def missing_count(project: Path, led) -> int | None:
    """下書き・記録に見当たらない項目の件数。業務区分の種別（設計：道路編・河川編、環境調査：河川水辺環境調査）がなければ None。"""
    mode = mode_of(led)
    if mode is None:
        return None
    try:
        _, kinds = load(mode=mode.kind)
    except RoadworkError:
        return None
    rows, matched, _ = build(Path(project), led, kinds)
    if not matched:
        return None
    return sum(1 for r in rows if r.state == MISSING)


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_ASK = PatternFill("solid", fgColor="FFF2CC")
_OK = PatternFill("solid", fgColor="E2F0D9")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    m = res.mode
    ws.title = "業務内容と貸与資料" if m.kind == DESIGN else "業務内容と確かめること"
    ws["A1"] = f"{led.get('業務名') or ''}　{m.title}"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    loans = f"、受領の記録がない標準の貸与資料 {len(res.not_received)}件" if m.kind == DESIGN else ""
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{m.what} {len(res.kinds)}件、" \
        f"見当たらない項目 {len(res.missing)}件、条件つき {len(res.optional)}件{loans}。" \
        f"栃木県 設計業務等共通仕様書 {m.basis}。言葉の有無だけを見る目安で、業務内容は特記仕様書による"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:H2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 44
    heads = [("No.", 5), ("業務内容（台帳）", 18), (f"{m.what}（条・ページ）", 26), ("区分", 13), ("項目", 34),
             ("状態", 15), ("見つかったところ", 44), ("技術者の確認", 20)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    for n, r in enumerate(res.rows, 1):
        vals = [n, r.work, f"{r.kind.name}\n{r.kind.part} {r.kind.article}（p.{r.kind.page}）", r.group, r.item, r.state, r.where, ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=4 + n, column=6).fill = _NG if r.state == MISSING else _ASK if r.state in (NOT_GOT, OPTIONAL) else _OK
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 110
        for i, t in enumerate(res.notes, 2):
            ns.cell(row=i, column=1, value=t).alignment = Alignment(wrap_text=True)
        ns.page_setup.paperSize = ns.PAPERSIZE_A4
        ns.page_setup.orientation = "landscape"
        ns.page_setup.fitToWidth, ns.page_setup.fitToHeight = 1, 0
        ns.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


# ---- 業務計画書の 〔業務内容の条〕 ----

TOKEN = "〔業務内容の条〕"


def articles_markdown(project: Path, led=None) -> str:
    """業務台帳の業務内容に当たる設計種別・調査種別ごとの、条と業務内容の項目（各条の第2項）の表。"""
    from . import ledger
    led = led if led is not None else ledger.load(Path(project))
    mode = mode_of(led)
    if mode is None:
        return "[要確認：業務区分（業務台帳）]"
    try:
        _, kinds = load(mode=mode.kind)
    except RoadworkError as e:
        return f"[要確認：業務内容の条を読めない（{e}）]"
    matched, rest = match(_works(led), pick(kinds, led))
    if not matched:
        return f"[要確認：業務台帳の業務内容に当たる{mode.what}がない。業務内容・実施方針を特記仕様書から書く]"
    lines = [f"| 業務内容（業務台帳） | {mode.what} | 条 | 業務内容の項目 |", "|---|---|---|---|"]
    for work, k, _ in matched:
        items = "、".join(f"{it}（条件つき：{k.conditional[it]}）" if it in k.conditional else it for it in k.works)
        lines.append(f"| {work} | {k.name} | {k.part} {k.article} 第2項 | {items} |")
    lines += ["", f"（設計業務等共通仕様書の各条の業務内容の写し。業務内容は特記仕様書による。条件つきの項目を行うかは技術者が決める）"]
    if rest:
        lines += ["", f"（上の表のほかの業務内容：{'、'.join(rest)}。特記仕様書による）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if TOKEN not in text:
        return text
    return text.replace(TOKEN, articles_markdown(Path(project), led).rstrip("\n"))


def matched_kinds(led) -> list:
    """業務台帳の業務内容に当たる設計種別・調査種別（ひな形に 〔業務内容の条〕 を入れるか）。"""
    mode = mode_of(led)
    if mode is None:
        return []
    try:
        _, kinds = load(mode=mode.kind)
    except RoadworkError:
        return []
    return match(_works(led), pick(kinds, led))[0]
