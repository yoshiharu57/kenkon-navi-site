"""設計種別の成果品一覧表との照合（python -m kenkon deliverables、画面の「設計種別の成果品一覧表と照らし合わせる」）。

栃木県 設計業務等共通仕様書（令和2年度版）第2編 河川編 第2323条：表2.3.1（予備設計）・表2.3.2（詳細設計）の成果品を
護岸・樋門・堰・水門・排水機場・床止めごとに作成する（原本 p.3-2-99〜100）。築堤は表にない（特記仕様書による）。
栃木県 設計業務等共通仕様書（令和2年度版）第6編 道路編 第6433条・第6517条・第6611条・第6716条・第6811条：受注者は、表6.4.1〜表6.4.8（道路設計）・
表6.5.1〜表6.5.12（地下横断歩道等・共同溝・電線共同溝の設計。第6517条）・
表6.6.1（地下駐車場の基本調査・基本計画・予備設計・詳細設計。第6611条）・
表6.7.1〜表6.7.10（山岳・シールド・開削トンネル、立坑、トンネル設備の設計。第6716条）・
表6.8.1〜表6.8.3（橋梁設計・橋梁拡幅設計・橋梁補強設計）に示す成果品を作成し、第1117条 成果品の提出に従い納品する。
提出部数は特記仕様書による（原本 p.3-6-64〜70・p.3-6-104〜111・p.3-6-124〜126・p.3-6-160〜166・p.3-6-182〜184）。橋梁の補修設計は道路編の表にない（特記仕様書による）。

- 表は standards/design/道路設計_成果品一覧表.yaml・河川構造物設計_成果品一覧表.yaml（社内で写したもの。原本を正とする）。
- 業務台帳の業務内容の項目名から設計種別（道路詳細設計・一般構造物詳細設計など）を探し、その種別の成果品
  （図面・計算書・報告書）と縮尺を一覧にする。擁壁・函渠など一般構造物は第6408条第2項(5)により一般構造物として見る。
- 各成果品の名前が、成果品の構成（delivery/成果品.yaml）の名称・ファイル、output/・delivery/・drawings/ の
  ファイル名にあるかを確かめる。名前だけを見る目安で、縮尺・記載内容・図面の枚数は照査で確かめる。
- 見つかった図面が SFC・SFZ なら、表題欄などの縮尺の文字（S=1:500、V=1:100 H=1:500 など）を読み（cad.scales）、
  表の縮尺の範囲に入るかを「図面の縮尺（SFC）」の列に示す（栃木県CAD製図基準運用ガイドライン 3-3 尺度。文字だけの目安）。
- 特記仕様書に成果品の定めがあれば、それに従う（技術者が判断する）。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parent.parent
FILES = (ROOT / "standards" / "design" / "道路設計_成果品一覧表.yaml", ROOT / "standards" / "design" / "河川構造物設計_成果品一覧表.yaml")
FILE = FILES[0]
OUT_NAME = "設計種別の成果品一覧表との照合.xlsx"
SEARCH_DIRS = ("output", "delivery", "drawings")
FOUND, MISSING = "あり", "見当たらない"


class DeliverablesError(ValueError):
    pass


@dataclass
class Product:
    item: str      # 設計項目
    name: str      # 成果品
    scale: str
    note: str


@dataclass
class Kind:
    name: str
    aliases: list[str]
    table: str
    page: str
    article: str
    products: list[Product]
    part: str = ""     # 編（道路編・河川編）


@dataclass
class Match:
    work: str          # 業務台帳の業務内容の項目名
    kind: Kind
    by_alias: str = ""  # 別名で見たときの別名


@dataclass
class Row:
    work: str
    kind: str
    table: str
    product: Product
    state: str
    where: str = ""
    drawing_scale: str = ""   # 図面（SFC・SFZ）の表題欄などから読んだ縮尺と、表の縮尺との照合
    scale_out: bool = False   # 表の縮尺の範囲に入らない縮尺がある


@dataclass
class Result:
    path: Path
    matches: list[Match]
    rows: list[Row]
    unmatched: list[str]
    notes: list[str] = field(default_factory=list)

    @property
    def missing(self) -> list[Row]:
        return [r for r in self.rows if r.state == MISSING]


def _norm(text: str) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(text or "")))


def load(path: Path | None = None) -> tuple[str, list[Kind]]:
    """表を読む。path を省くと道路編・河川編のすべて（出典は「；」でつなぐ）。"""
    if path is None:
        parts = [load(f) for f in FILES]
        return "；".join(s for s, _ in parts), [k for _, ks in parts for k in ks]
    try:
        raw = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as e:
        raise DeliverablesError(f"{Path(path).name} を読み込めません: {e}") from None
    kinds = []
    part = str(raw.get("編") or "")
    for k in raw.get("種別") or []:
        prods = [Product(*(str(x or "") for x in r)) for r in k.get("成果品") or []]
        kinds.append(Kind(str(k["名称"]), [str(a) for a in k.get("別名") or []], str(k.get("表") or ""),
                          str(k.get("ページ") or ""), str(k.get("条") or ""), prods, part))
    return str(raw.get("出典") or ""), kinds


def match(works: list[str], kinds: list[Kind]) -> tuple[list[Match], list[str]]:
    """業務内容の項目名から設計種別を探す（長い名前を先に見る。修正設計を予備設計より先に）。"""
    keys = sorted(((_norm(n), k, "" if n == k.name else n) for k in kinds for n in [k.name, *k.aliases]),
                  key=lambda x: -len(x[0]))
    out, rest = [], []
    for w in works:
        nw = _norm(w)
        hit = next(((k, alias) for key, k, alias in keys if key and key in nw), None)
        if hit:
            out.append(Match(w, hit[0], hit[1]))
        else:
            rest.append(w)
    return out, rest


def _files(project: Path) -> list[str]:
    names = []
    for d in SEARCH_DIRS:
        base = project / d
        if base.is_dir():
            names += [f.relative_to(project).as_posix() for f in base.rglob("*")
                      if f.is_file() and not f.name.startswith((".", "~$")) and f.name != OUT_NAME]
    return sorted(names)


def _delivery(project: Path) -> list[tuple[str, list[str]]]:
    from . import delivery
    if not (project / delivery.FILE).exists():
        return []
    try:
        return [(it.name, it.files) for it in delivery.load(project)]
    except (delivery.DeliveryError, OSError, ValueError):
        return []


def find(product: str, files: list[str], goods: list[tuple[str, list[str]]]) -> list[str]:
    key = _norm(product)
    hits = [f"成果品の構成「{n}」" for n, fs in goods if key in _norm(n) or any(key in _norm(Path(f).name) for f in fs)]
    hits += [f for f in files if key in _norm(Path(f).stem)]
    return hits


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    if str(led.get("業務区分") or "") not in ("設計", ""):
        raise DeliverablesError("設計種別の成果品一覧表は設計業務のものです（道路編 第6433条・第6517条・第6611条・第6716条・第6811条、河川編 第2323条）")
    source, kinds = load()
    works = [str(x.get("項目") or "").strip() for x in led.get("業務内容") or [] if isinstance(x, dict)]
    matches, rest = match([w for w in works if w], kinds)
    files, goods = _files(project), _delivery(project)
    rows = []
    cache: dict[str, object] = {}
    for m in matches:
        for pr in m.kind.products:
            hits = find(pr.name, files, goods)
            row = Row(m.work, m.kind.name, f"{m.kind.part} {m.kind.table}（p.{m.kind.page}）", pr, FOUND if hits else MISSING,
                      "、".join(hits[:3]) + (f" ほか{len(hits) - 3}件" if len(hits) > 3 else ""))
            row.drawing_scale, row.scale_out = _drawing_scales(project, pr, hits, cache)
            rows.append(row)
    notes = []
    if not matches:
        notes.append("業務台帳の業務内容に、道路編・河川編の設計種別（道路詳細設計・一般構造物詳細設計・電線共同溝詳細設計・橋梁詳細設計・護岸詳細設計・樋門詳細設計など）が見当たりません。"
                     "それ以外の設計は対象外です（特記仕様書の成果品の定めに従う）")
    for m in matches:
        if m.by_alias:
            notes.append(f"業務内容「{m.work}」を「{m.kind.name}」（{m.kind.part} {m.kind.table}）として見ました（{m.by_alias}）。違うときは技術者が判断してください")
    levee = [w for w in rest if "築堤" in _norm(w) or "堤防" in _norm(w)]
    if levee:
        notes.append("築堤設計（" + "、".join(levee) + "）は河川編の成果品一覧表（表2.3.1・表2.3.2）にありません。特記仕様書の成果品の定めに従う")
    repair = [w for w in rest if "補修設計" in _norm(w)]
    if repair:
        notes.append("橋梁などの補修設計（" + "、".join(repair) + "）は道路編の成果品一覧表にありません。特記仕様書の成果品の定めに従う"
                     "（補強設計は表6.8.3）")
    if rest and matches:
        notes.append("成果品一覧表と照らし合わせていない業務内容：" + "、".join(rest) + "（現地踏査など、成果品の表がないもの）")
    if not goods:
        notes.append("成果品の構成（delivery/成果品.yaml）がまだありません。「成果品をまとめる」で作ると、名称とファイルも照らし合わせる")
    miss = [r for r in rows if r.state == MISSING]
    if miss:
        notes.append(f"名前が見当たらない成果品が {len(miss)}件 あります。作るか、ファイル名に成果品の名前（平面図・縦断図など）を入れてください。"
                     "特記仕様書に定めがあれば、それに従う")
    out = [r for r in rows if r.scale_out]
    if out:
        notes.append(f"図面（SFC・SFZ）の縮尺が成果品一覧表の縮尺の範囲に入らない成果品が {len(out)}件 あります："
                     + "、".join(f"{r.kind} {r.product.name}" for r in out[:5]) + ("ほか" if len(out) > 5 else "")
                     + "。特記仕様書・監督職員との協議で決めた縮尺か確かめる（栃木県CAD製図基準運用ガイドライン 3-3：用紙サイズに応じた尺度で作図）")
    notes.append(f"縮尺・記載内容・図面の枚数・提出部数は、特記仕様書とあわせて照査で確かめる（{source}）。"
                 "図面の SFC・SFZ があれば、表題欄などの縮尺の文字（S=1:500 など）を読んで表の縮尺と比べる（文字だけを見る目安）")
    res = Result(project / "output" / OUT_NAME, matches, rows, rest, notes)
    write_excel(res, led, res.path, draft)
    return res


def _drawing_scales(project: Path, pr: Product, hits: list[str], cache: dict) -> tuple[str, bool]:
    """見つかった図面のうち SFC・SFZ の縮尺を読み、表の縮尺と比べる。"""
    from . import cad
    sfcs = [h for h in hits if Path(h).suffix.lower() in (".sfc", ".sfz") and (project / h).is_file()]
    if not sfcs:
        return "", False
    has_range = bool(cad.allowed_scales(pr.scale))
    lines, out = [], False
    for h in sfcs[:5]:
        if h not in cache:
            try:
                cache[h] = cad.scales(cad.parse(project / h))
            except (cad.CadError, OSError):
                cache[h] = None
        items = cache[h]
        name = Path(h).name
        if items is None:
            lines.append(f"{name}：SFC として読めない")
        elif not items:
            lines.append(f"{name}：縮尺の文字が見当たらない")
        else:
            bad = cad.scale_fits(items, pr.scale)
            out = out or bool(bad)
            lines.append(f"{name}：{cad.scale_text(items)}" + (
                f"（{cad.scale_text(bad)} は表の範囲外）" if bad else "（表の範囲内）" if has_range else "（表は適宜）"))
    return "\n".join(lines), out


def missing_count(project: Path, led) -> int | None:
    """名前が見当たらない成果品の件数。道路編・河川編の設計種別がなければ None。"""
    try:
        _, kinds = load()
    except DeliverablesError:
        return None
    works = [str(x.get("項目") or "").strip() for x in led.get("業務内容") or [] if isinstance(x, dict)]
    matches, _ = match([w for w in works if w], kinds)
    if not matches:
        return None
    files, goods = _files(Path(project)), _delivery(Path(project))
    return sum(1 for m in matches for pr in m.kind.products if not find(pr.name, files, goods))


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_OK = PatternFill("solid", fgColor="E2F0D9")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "成果品一覧表との照合"
    ws["A1"] = f"{led.get('業務名') or ''}　設計種別の成果品一覧表との照合"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　成果品 {len(res.rows)}件（名前が見当たらない {len(res.missing)}件）。" \
        "栃木県 設計業務等共通仕様書 道路編 第6433条・第6517条・第6611条・第6716条・第6811条（表6.4.1〜6.4.8・表6.5.1〜6.5.12・表6.6.1・表6.7.1〜6.7.10・表6.8.1〜6.8.3）、河川編 第2323条（表2.3.1・2.3.2）。名前だけを見る目安で、縮尺・記載内容は照査で確かめる"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:J2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30
    heads = [("No.", 5), ("業務内容", 18), ("設計種別（表）", 26), ("設計項目", 16), ("成果品", 18), ("縮尺", 30),
             ("摘要", 24), ("状態", 13), ("見つかったところ", 40), ("図面の縮尺（SFC）", 36)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, r in enumerate(res.rows, 1):
        vals = [n, r.work, f"{r.kind}\n{r.table}", r.product.item, r.product.name, r.product.scale, r.product.note, r.state, r.where,
                r.drawing_scale]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=4 + n, column=8).fill = _NG if r.state == MISSING else _OK
        if r.scale_out:
            ws.cell(row=4 + n, column=10).fill = _NG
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
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
