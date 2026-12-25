"""電子納品の事前確認（栃木県 電子納品運用ガイドライン 第11版（令和6年4月）、設計業務等）。

電子納品の準備 delivery/電子納品.yaml（なければ業務台帳・会社情報からひな形）を読み、
ガイドラインで機械的に確かめられる事項を調べて output/電子納品_事前確認.xlsx に書く。
- 業務管理項目（INDEX_D.XML に書く値）：必須の値があるか、設計書コードが半角数字9桁か、台帳と一致するか
- REPORT：報告書が PDF か、1ファイル 30MB 以下か、オリジナルファイル（ORG）があるか
- DRAWING：SXF（SFC・SFZ）か（DXF・DWG・P21 は不可）、ファイル名の規則（栃木県CAD製図基準運用ガイドライン 3-5）
- DRAWING/CAD：図面データの中身（cad.py）。レイヤ名（3-6）・禁則文字（3-4）・表題欄の項目の言葉（3-2）。
  読み取ったレイヤは「図面のレイヤ」のシートに図面ごとに並べる
- PHOTO：写真帳として整理する場合だけ。JPEG か、有効画素数 100万〜300万画素程度か
管理ファイル（INDEX_D.XML・REPORT.XML 等）と DTD は作らない。電子納品作成ソフトで作り、
国土交通省の電子納品チェックシステムで確かめる（要領・DTD は国土交通省の電子納品ホームページによる）。
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FILE = Path("delivery") / "電子納品.yaml"
OUT_NAME = "電子納品_事前確認.xlsx"
GUIDE = "栃木県CALS/EC 電子納品運用に関するガイドライン（案）第11版（令和6年4月）"
CAD_GUIDE = "栃木県CAD製図基準運用ガイドライン（令和6年4月版）"
REPORT_MAX = 30 * 1024 * 1024
PIXELS = (1_000_000, 3_000_000)
# 図面ファイル名：図面番号(3)・ライフサイクル(S/D/C/M)・整理番号(1)・図面種類(2)・改定履歴(1)［-ユーザ定義］.SFC/SFZ
DRAWING_NAME = re.compile(r"^(\d{3})([SDCM])([0-9A-Z])([A-Z]{2})([0-9A-Z])(-.{1,51})?\.(SFC|SFZ)$")
NG_CAD = (".dxf", ".dwg", ".p21", ".jww", ".jwc")
# ガイドラインが必須とする項目と、契約書のとおり書くとする項目（4-3-1）
REQUIRED = ("設計書コード", "業務名称", "住所", "対象水系路線名", "履行期間-着手", "履行期間-完了",
            "発注者機関事務所名", "受注者名")

OK, NG, INFO = "OK", "要修正", "要確認"

_F = Font(name="游ゴシック", size=10)
_HEAD = PatternFill("solid", fgColor="14305A")
_FILL = {NG: PatternFill("solid", fgColor="FDECEA"), INFO: PatternFill("solid", fgColor="FFFBE6")}
_THIN = Side(style="thin", color="7F8C9D")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


class EDeliveryError(ValueError):
    pass


@dataclass
class Finding:
    area: str
    target: str
    status: str
    message: str
    basis: str


@dataclass
class Result:
    path: Path
    findings: list[Finding] = field(default_factory=list)
    created: bool = False
    layers: list[tuple] = field(default_factory=list)  # (図面, レイヤ名, 規則, 要素の数, 線色)

    @property
    def errors(self) -> list[Finding]:
        return [f for f in self.findings if f.status == NG]


def template(led: dict, company: dict) -> str:
    period = led.get("履行期間") or {}
    q = lambda v: json.dumps(str(v or ""), ensure_ascii=False)  # noqa: E731
    return "\n".join([
        f"# 電子納品の準備（{GUIDE}、設計業務等）",
        "# 業務管理項目は INDEX_D.XML に書く値。契約書のとおりに書く（空欄は事前確認で「要修正」になる）",
        "業務管理項目:",
        "  設計書コード: \"\"          # 栃木県工事執行管理システムの契約番号から「-」を除いた半角数字9桁（例 205-010013 → 205010013）",
        f"  業務名称: {q(led.get('業務名'))}",
        f"  住所: \"\"                  # 契約書の委託箇所の箇所名と分割番号（例 ○○市○○その○○）。業務台帳の業務箇所: {' '.join(str(led.get('業務箇所') or '').split())}",
        "  住所コード: \"\"            # TECRIS コード表（市町村まで）",
        "  対象水系路線名: \"\"        # 契約書の委託箇所の路河川名（例 一般県道 ○○線）",
        f"  履行期間-着手: {q(period.get('着手'))}",
        f"  履行期間-完了: {q(period.get('完了'))}",
        f"  発注者機関事務所名: {q(led.get('発注者'))}",
        f"  受注者名: {q(company.get('会社名'))}",
        "  境界座標: \"\"              # 業務範囲を包括する外側境界の緯度経度（国土地理院の入力支援サービス）",
        "# 写真の提出方法：報告書に貼付け（基本） または 写真帳（PHOTO フォルダ）。事前協議で決める",
        "写真の提出: 報告書に貼付け",
        "# 電子納品するファイル（業務フォルダからのパス。delivery/ に図面の SFC・報告書の PDF を入れる）",
        "報告書: []          # REPORT：PDF（例 delivery/報告書.pdf）",
        "オリジナル: []      # REPORT/ORG：PDF にする前の Word・Excel（例 output/報告書.docx）",
        "図面: []            # DRAWING：SFC・SFZ（例 delivery/001D0PLZ-平面図.SFC）。レイヤ名・禁則文字・表題欄の言葉も確かめる",
        "",
    ])


def _company() -> dict:
    from .forms import ROOT
    p = ROOT / "standards" / "company" / "company.json"
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _files(project: Path, raw, key: str, out: list[Finding], area: str) -> list[tuple[str, Path | None]]:
    v = raw.get(key) or []
    if isinstance(v, str):
        v = [v]
    items = []
    base = project.resolve()
    for rel in v:
        rel = str(rel).strip()
        target = (project / rel).resolve()
        if not target.is_relative_to(base) or target.relative_to(base).parts[:1] in (("input",),):
            out.append(Finding(area, rel, NG, "業務フォルダの外、または発注者資料（input/）のファイルは使えません", ""))
            items.append((rel, None))
        elif not target.is_file():
            out.append(Finding(area, rel, NG, "ファイルがありません", ""))
            items.append((rel, None))
        else:
            items.append((rel, target))
    return items


def check(project: Path, led: dict, raw: dict, company: dict, layers: list | None = None) -> list[Finding]:
    fs: list[Finding] = []
    layers = [] if layers is None else layers
    kind = str(led.get("業務区分") or "")
    if kind != "設計":
        fs.append(Finding("適用", kind, INFO, "設計・測量・地質以外の業務は「その他業務」で、電子納品の対象と範囲は事前協議で決め、"
                          "事前協議チェックシートを業務計画書に添付する", f"{GUIDE} 4-1-2 表-6、4-2（p.27、29）"))

    # 業務管理項目
    m = raw.get("業務管理項目") or {}
    basis = f"{GUIDE} 4-3-1（p.31〜34）"
    for k in REQUIRED:
        if not str(m.get(k) or "").strip():
            fs.append(Finding("業務管理項目", k, NG, "未記入です（必須）", basis))
    code = str(m.get("設計書コード") or "").strip()
    if code and not re.fullmatch(r"\d{9}", code):
        fs.append(Finding("業務管理項目", "設計書コード", NG, f"半角数字9桁にする（「-」を除く）：{code}", basis))
    period = led.get("履行期間") or {}
    for k, lk in (("業務名称", led.get("業務名")), ("履行期間-着手", period.get("着手")), ("履行期間-完了", period.get("完了")),
                  ("発注者機関事務所名", led.get("発注者"))):
        v = str(m.get(k) or "").strip()
        if v and lk and v != str(lk).strip():
            fs.append(Finding("業務管理項目", k, INFO, f"業務台帳と違います（台帳：{lk}）。契約書（変更契約を含む）のとおりか確かめる", basis))
    for k in ("履行期間-着手", "履行期間-完了"):
        v = str(m.get(k) or "").strip()
        if v:
            try:
                date.fromisoformat(v)
            except ValueError:
                fs.append(Finding("業務管理項目", k, NG, f"YYYY-MM-DD で書く：{v}", basis))
    if company.get("会社名") and str(m.get("受注者名") or "").strip() not in ("", company["会社名"]):
        fs.append(Finding("業務管理項目", "受注者名", INFO, f"会社情報と違います（{company['会社名']}）。正式名称を省略せずに書く", basis))
    if not str(m.get("住所コード") or "").strip():
        fs.append(Finding("業務管理項目", "住所コード", INFO, "TECRIS コード表から（市町村まで）。記入の要否は土木設計業務等の電子納品要領による", basis))
    if not str(m.get("境界座標") or "").strip():
        fs.append(Finding("業務管理項目", "境界座標", INFO, "業務範囲を包括する外側境界の座標を電子納品作成ソフトで入れる", basis))

    # REPORT
    basis = f"{GUIDE} 4-3-2（p.35）"
    reports = _files(project, raw, "報告書", fs, "REPORT")
    if not reports:
        fs.append(Finding("REPORT", "報告書", NG, "報告書の PDF が指定されていません（必須）", f"{GUIDE} 4-1-2 表-6（p.27）"))
    for rel, p in reports:
        if p is None:
            continue
        if p.suffix.lower() != ".pdf":
            fs.append(Finding("REPORT", rel, NG, "報告書のファイル形式は PDF とする", basis))
        elif p.stat().st_size > REPORT_MAX:
            fs.append(Finding("REPORT", rel, NG, f"{p.stat().st_size / 1024 / 1024:.1f}MB：30MB 以下になるよう章や節で分割する", basis))
        else:
            fs.append(Finding("REPORT", rel, OK, "PDF・30MB 以下。しおり（見出しレベル1〜3）と目次に合わせたページ番号は目視で確かめる", basis))
    origs = _files(project, raw, "オリジナル", fs, "REPORT/ORG")
    if reports and not origs:
        fs.append(Finding("REPORT/ORG", "オリジナル", NG, "報告書のオリジナルファイル（PDF にする前の Word・Excel 等）を指定する", basis))
    for rel, p in origs:
        if p is not None:
            fs.append(Finding("REPORT/ORG", rel, OK if p.suffix.lower() != ".pdf" else INFO,
                              "オリジナルファイル" if p.suffix.lower() != ".pdf" else "PDF にする前の原本データを入れる", basis))

    # DRAWING
    basis = f"{CAD_GUIDE} 3-5（p.5）、{GUIDE} 4-3-3（p.36）"
    drawings = _files(project, raw, "図面", fs, "DRAWING")
    if kind == "設計" and not drawings:
        fs.append(Finding("DRAWING", "図面", NG, "図面（SFC・SFZ）が指定されていません（設計は必須）", f"{GUIDE} 4-1-2 表-6（p.27）"))
    for rel, p in drawings:
        if p is None:
            continue
        name = p.name
        if p.suffix.lower() in NG_CAD:
            fs.append(Finding("DRAWING", rel, NG, "DXF・DWG・P21 等での提出は認められない。SXF Ver3.1（SFC・SFZ）にする", basis))
            continue
        mt = DRAWING_NAME.match(name)
        if len(name) > 64:
            fs.append(Finding("DRAWING", rel, NG, f"ファイル名は拡張子を含めて64文字以内（{len(name)}文字）", basis))
        elif not mt:
            fs.append(Finding("DRAWING", rel, NG, "ファイル名が規則に合いません（例 001D0PLZ-平面図.SFC：図面番号3桁・ライフサイクル・"
                              "整理番号・図面種類2文字・改定履歴、拡張子は大文字の SFC・SFZ）", basis))
        else:
            notes = []
            if mt.group(2) != "D":
                notes.append(f"ライフサイクルが「{mt.group(2)}」（設計は D）")
            if mt.group(5) != "Z":
                notes.append(f"改定履歴が「{mt.group(5)}」（最終成果は Z）")
            if not mt.group(6):
                notes.append("ユーザ定義領域（-図面名）がない（図面表題欄の図面名を入れるのが原則）")
            fs.append(Finding("DRAWING", rel, INFO if notes else OK, "、".join(notes) or "ファイル名の規則に合っています", basis))
        from . import cad
        res, sfc = cad.check(rel, p, led)
        fs += [Finding("DRAWING/CAD", rel, st, msg, b) for st, msg, b in res]
        for ly in (sfc.layers if sfc else []):
            layers.append((rel, ly.name, "合う" if ly.valid else "合わない", ly.count,
                           "・".join(cad.colour_name(c) for c in sorted(ly.colours))))
    names = [p.name for _, p in drawings if p is not None]
    numbers = [n[:3] for n in names if DRAWING_NAME.match(n)]
    for n in sorted({x for x in numbers if numbers.count(x) > 1}):
        fs.append(Finding("DRAWING", n, INFO, f"図面番号 {n} が重複しています（整理番号で区別しているか確かめる）", basis))
    plans = [n for n in names if (mt := DRAWING_NAME.match(n)) and mt.group(4) == "PL"]
    if plans:
        fs.append(Finding("DRAWING", "基準点情報", INFO, f"平面図（{'、'.join(plans[:3])}{'ほか' if len(plans) > 3 else ''}）は、"
                          "図面管理ファイルに世界測地系の平面直角座標で図面の左上と右下の2点を記入する（任意座標の図面は左上の代表点1点）。"
                          "2点を入力できないソフトはテキストエディタで直接編集する", f"{CAD_GUIDE} 3-7（p.7〜8）"))

    # PHOTO
    how = str(raw.get("写真の提出") or "報告書に貼付け").strip()
    basis = f"{GUIDE} 4-3-4（p.37）"
    if how == "写真帳":
        from . import photobook
        files = photobook.image_files(project / "photos")
        if not files:
            fs.append(Finding("PHOTO", "photos/", NG, "写真帳として整理するが、写真がありません", basis))
        try:
            from PIL import Image
        except ImportError:
            Image = None
        for f in files:
            path = project / "photos" / f
            if path.suffix.lower() not in (".jpg", ".jpeg"):
                fs.append(Finding("PHOTO", f, NG, "写真のファイル形式は JPEG とする", basis))
                continue
            if Image is None:
                continue
            with Image.open(path) as im:
                px = im.size[0] * im.size[1]
            if not PIXELS[0] <= px <= PIXELS[1]:
                fs.append(Finding("PHOTO", f, INFO, f"有効画素数 {px / 10000:.0f}万画素（100万〜300万画素程度が標準）", basis))
        fs.append(Finding("PHOTO", "PHOTO.XML", INFO, "写真管理ファイル・写真の命名はデジタル写真管理情報基準（国土交通省）に従い、電子納品作成ソフトで作る", basis))
    elif how != "報告書に貼付け":
        fs.append(Finding("PHOTO", "写真の提出", NG, f"「報告書に貼付け」か「写真帳」と書く：{how}", basis))
    return fs


def write(findings: list[Finding], title: str, out: Path, layers: list | None = None) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "電子納品の事前確認"
    ws["A1"] = f"{title}　電子納品の事前確認"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (f"【下書き】{GUIDE}・{CAD_GUIDE} のうち、機械的に確かめられる事項だけを調べた。"
                "管理ファイル（INDEX_D.XML 等）は電子納品作成ソフトで作り、電子納品チェックシステムで確かめること。")
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    heads = [("No.", 5), ("区分", 14), ("対象", 36), ("結果", 8), ("内容", 70), ("根拠", 40)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        ws.column_dimensions[cell.column_letter].width = w
    order = {NG: 0, INFO: 1, OK: 2}
    for n, f in enumerate(sorted(findings, key=lambda f: order[f.status]), 1):
        for c, v in enumerate([n, f.area, f.target, f.status, f.message, f.basis], 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if f.status in _FILL:
            ws.cell(row=4 + n, column=4).fill = _FILL[f.status]
    ws.freeze_panes = "A5"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    _layer_sheet(wb, layers or [])
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def _layer_sheet(wb, layers: list) -> None:
    """図面ごとのレイヤの一覧（SFC から読み取ったもの）。"""
    ws = wb.create_sheet("図面のレイヤ")
    ws["A1"] = "図面のレイヤ（SFC から読み取ったもの）"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (f"【下書き】{CAD_GUIDE} 3-6 のレイヤ名の規則に合うかと、レイヤごとの要素の数・線色（SXF の既定義色の番号から）。"
                "レイヤが作図内容に沿っているか、線色が正しいかは SXF ブラウザで目視する（5-1）。")
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    heads = [("図面", 36), ("レイヤ名", 30), ("名前の規則", 10), ("要素の数", 9), ("線色", 30)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        ws.column_dimensions[cell.column_letter].width = w
    for r, row in enumerate(layers, 5):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if row[2] != "合う":
            ws.cell(row=r, column=3).fill = _FILL[NG]
    if not layers:
        ws.cell(row=5, column=1, value="読み取った図面はありません").font = _F
    ws.freeze_panes = "A5"


def run(project_dir: str | Path) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project).data
    company = _company()
    path = project / FILE
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(template(led, company), encoding="utf-8")
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as e:
        raise EDeliveryError(f"{FILE.as_posix()} を読み込めません: {e}") from None
    if not isinstance(raw, dict):
        raise EDeliveryError(f"{FILE.as_posix()}: 「業務管理項目:」などの項目で書いてください")
    layers: list[tuple] = []
    findings = check(project, led, raw, company, layers)
    out = write(findings, str(led.get("業務名") or project.name), project / "output" / OUT_NAME, layers)
    return Result(out, findings, created, layers)
