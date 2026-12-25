"""調査業務の成果の確認（python -m kenkon results、画面の「調査業務の成果を確かめる」）。

栃木県 業務委託共通仕様書（令和2年度版）設計業務等 共通編 第1210条 調査業務及び計画業務の成果（原本 p.3-1-27）
  1. 成果は、特記仕様書に定めのない限り第2編以降の各章の該当条文に定めたものとする。
  2. 業務報告書は、検討・解析結果等を特記仕様書に定められた調査・計画項目に対応させて、その検討・解析等の
     過程と共にとりまとめる。
  3. 現地踏査を実施した場合には、現地の状況を示す写真と共にその結果をとりまとめる。
  4. 検討、解析に使用した理論、公式の引用、文献等並びにその計算過程を明記する。
  5. 成果品の作成にあたっては、成果品一覧表又は特記仕様書による。

環境調査・橋梁点検の業務で、報告書の章の下書き（drafts/報告書_第n章*.md）を読み、
- 業務台帳の業務内容の項目（特記仕様書の調査項目）が報告書に出てくるか（第2項）
- 現地作業・確認記録・点検データがあるとき、報告書に写真への言及があり、写真があるか（第3項）
- 参考文献・引用文献・出典を書いた箇所があるか（第4項）
- 業務台帳の成果品が成果品の構成（delivery/成果品.yaml）にあるか（第5項）
を確かめる。言葉とファイルの有無だけを見る目安で、内容（過程が書かれているか、写真が適切か）は照査で確かめる。
記録は作らず、プログラムは読むだけ。
"""

from __future__ import annotations

import csv
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT_NAME = "調査業務の成果の確認.xlsx"
SPEC = "栃木県 業務委託共通仕様書（令和2年度版）"
BASIS = f"{SPEC} 第1210条"
KINDS = ("環境調査", "橋梁点検")
FOUND, MISSING, NA = "あり", "見当たらない", "対象外"
_IMAGES = (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".gif", ".heic")
_REFS = ("参考文献", "引用文献", "出典", "文献")
_PHOTO = ("写真",)


class ResultsError(ValueError):
    pass


@dataclass
class Row:
    basis: str
    item: str
    state: str
    where: str = ""
    note: str = ""


@dataclass
class Result:
    path: Path
    rows: list[Row]
    chapters: int
    notes: list[str] = field(default_factory=list)

    @property
    def missing(self) -> list[Row]:
        return [r for r in self.rows if r.state == MISSING]


def applies(led) -> bool:
    return str(led.get("業務区分") or "") in KINDS


def _flat(text: str) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", text))


def _chapters(project: Path) -> list[tuple[str, str]]:
    from . import report
    out = []
    for ch in report.chapters(project):
        try:
            out.append((ch.path.name, _flat(report.written(report.without_method(ch.path.read_text(encoding="utf-8", errors="replace"))))))
        except OSError:
            continue
    return out


def _keys(name: str) -> list[str]:
    """業務内容の項目名から探す言葉：項目名そのものと、末尾の「調査」「業務」「点検」などを除いたもの。"""
    full = _flat(name)
    out = [full] if full else []
    core = re.sub(r"(調査|業務|点検|作業|一式|定期|詳細)+$", "", full)
    core = re.sub(r"^(定期|詳細)", "", core)
    if len(core) >= 2 and core not in out:
        out.append(core)
    return out


def _in(texts: list[tuple[str, str]], words) -> list[str]:
    return [n for n, t in texts if any(w and w in t for w in words)]


def _rows_of_csv(path: Path) -> int:
    if not path.is_file():
        return 0
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp932", errors="replace")
    try:
        rows = [r for r in csv.reader(text.splitlines()) if any(c.strip() for c in r)]
        return max(0, len(rows) - 1)  # 1行目は見出し
    except csv.Error:
        return 0


def field_records(project: Path) -> list[str]:
    """現地で調べた記録（現地作業の管理表・環境調査の確認記録・橋梁点検データ）。"""
    from . import sitework, survey
    p = Path(project)
    out = [f"drafts/{survey.LIST_NAME}"] if survey.recorded(p) else []
    if _rows_of_csv(p / "drafts" / sitework.WORK_NAME):
        out.append(f"drafts/{sitework.WORK_NAME}")
    if _rows_of_csv(p / "env" / "observations.csv"):
        out.append("env/observations.csv")
    b = p / "bridge"
    if b.is_dir() and any(f.suffix.lower() in (".yaml", ".yml") for f in b.rglob("*")):
        out.append("bridge/")
    return out


def photos(project: Path) -> list[str]:
    p = Path(project)
    out = []
    d = p / "photos"
    if d.is_dir():
        n = sum(1 for f in d.rglob("*") if f.is_file() and f.suffix.lower() in _IMAGES)
        if n:
            out.append(f"photos/（{n}枚）")
    o = p / "output"
    if o.is_dir():
        out += [f"output/{f.name}" for f in sorted(o.glob("写真台帳*.xlsx"))]
    return out


def _delivery_names(project: Path) -> list[str] | None:
    from . import delivery
    if not (Path(project) / delivery.FILE).exists():
        return None
    try:
        return [it.name for it in delivery.load(Path(project))]
    except (delivery.DeliveryError, OSError, ValueError):
        return None


def _few(names: list[str], n: int = 3) -> str:
    return "、".join(names[:n]) + (f" ほか{len(names) - n}件" if len(names) > n else "")


def build(project: Path, led) -> tuple[list[Row], int]:
    texts = _chapters(project)
    rows: list[Row] = []
    # 第2項：特記仕様書の調査項目（業務台帳の業務内容）に対応させる
    items = [str(x.get("項目") or "").strip() for x in led.get("業務内容") or [] if isinstance(x, dict)]
    items = [x for x in items if x]
    if not items:
        rows.append(Row("第2項", "業務内容の項目（特記仕様書の調査項目）", MISSING, "",
                        "業務台帳に業務内容がありません。特記仕様書の調査項目を台帳に書いてください"))
    for name in items:
        hit = _in(texts, _keys(name)) if texts else []
        rows.append(Row("第2項", f"調査項目「{name}」", FOUND if hit else MISSING, _few(hit),
                        "" if hit else "報告書の章の下書きに項目名が見当たりません。検討・解析の結果を調査項目に対応させ、過程と共にまとめる"))
    # 第3項：現地踏査を実施した場合は、現地の状況を示す写真と共に
    recs = field_records(project)
    if not recs:
        rows.append(Row("第3項", "現地の状況を示す写真", NA, "", "現地作業・確認記録・点検データが見当たりません（現地踏査をしたときは写真と共にまとめる）"))
    else:
        pics = photos(project)
        said = _in(texts, _PHOTO) if texts else []
        ok = bool(pics and said)
        why = [] if pics else ["写真（photos/ または写真台帳）がありません"]
        why += [] if said else ["報告書の下書きに「写真」の言葉がありません"]
        rows.append(Row("第3項", "現地の状況を示す写真", FOUND if ok else MISSING,
                        _few(pics + said), "現地の記録：" + "、".join(recs) + ("" if ok else "。" + "。".join(why))))
    # 第4項：理論・公式の引用・文献等と計算過程の明記
    refs = _in(texts, _REFS) if texts else []
    rows.append(Row("第4項", "使用した理論・公式の引用・文献等", FOUND if refs else MISSING, _few(refs),
                    "" if refs else "「参考文献」「引用文献」「出典」を書いた箇所が見当たりません（計算過程とあわせて明記する）"))
    # 第5項：成果品一覧表又は特記仕様書による
    goods = [str(x).strip() for x in led.get("成果品") or [] if str(x).strip()]
    have = _delivery_names(project)
    if have is None:
        rows.append(Row("第5項", "成果品の構成（成果品一覧表・特記仕様書）", MISSING, "",
                        "成果品の構成（delivery/成果品.yaml）がまだないか読めません。「成果品をまとめる」で作る"))
    else:
        flat = {_flat(h) for h in have}
        miss = [g for g in goods if _flat(g) not in flat]
        rows.append(Row("第5項", "成果品の構成（成果品一覧表・特記仕様書）", MISSING if miss else FOUND,
                        f"成果品の構成 {len(have)}件",
                        ("業務台帳の成果品のうち構成にないもの：" + "、".join(miss)) if miss else "業務台帳の成果品はすべて構成にある"))
    return rows, len(texts)


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_OK = PatternFill("solid", fgColor="E2F0D9")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "調査業務の成果"
    ws["A1"] = f"{led.get('業務名') or ''}　調査業務の成果の確認"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　報告書の章 {res.chapters}件、" \
        f"見当たらない {len(res.missing)}件（{BASIS}）。言葉とファイルの有無だけを見る目安で、内容は照査で確かめる"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    heads = [("No.", 5), ("根拠", 15), ("確かめること", 34), ("状態", 13), ("見つかったところ", 36), ("説明", 60)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, r in enumerate(res.rows, 1):
        for c, v in enumerate([n, f"第1210条{r.basis}", r.item, r.state, r.where, r.note], 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        ws.cell(row=4 + n, column=4).fill = _NG if r.state == MISSING else (_OK if r.state == FOUND else PatternFill())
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


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    if not applies(led):
        raise ResultsError("調査業務の成果の確認は環境調査・橋梁点検の業務のものです（設計業務は第1211条。照査チェックリストで確かめる）")
    rows, n = build(project, led)
    notes = []
    if not n:
        notes.append("報告書の章の下書き（drafts/報告書_第n章*.md）がありません。章ごとに下書きを書いてから、もう一度確かめてください")
    notes += [f"{r.item}（第1210条{r.basis}）：{r.note}" for r in rows if r.state == MISSING]
    notes.append(f"検討・解析の過程が書かれているか、写真が現地の状況を示しているかなど、内容は照査技術者が確かめる（{BASIS}）")
    res = Result(project / "output" / OUT_NAME, rows, n, notes)
    write_excel(res, led, res.path, draft)
    return res


def missing_count(project: Path, led) -> int | None:
    """見当たらない件数。報告書の章の下書きがなければ None。"""
    try:
        rows, n = build(Path(project), led)
    except (OSError, ValueError):
        return None
    return sum(1 for r in rows if r.state == MISSING) if n else None
