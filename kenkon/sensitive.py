"""重要種の位置の確認（python -m kenkon sensitive、画面の「重要種の位置の確認」）。

重要種の確認位置は、乱獲・盗掘を防ぐため取扱注意とし、報告書の公開版では位置を伏せる
（standards/environment/environmental-survey.md「4. 取扱いの注意」。公開の扱いは特記仕様書・監督職員の指示による）。

確認記録（env/observations.csv）と重要種リストから、重要種とその確認地点を求め、下書き（drafts/）と
出力（output/）の文書の同じ段落・表の行・セルの行に、重要種の名前と位置の手がかりが一緒に出てくる箇所を探す。
- 位置の手がかり：その種を確認した地点名（St.1 など。St.10 とは区別する）、緯度・経度の数値、度分秒、
  「北緯」「東経」「緯度」「経度」の言葉
- ファイル名に「公開」を含むものは公開版として扱い、見つかった箇所を「要修正」にする。それ以外は社内・
  発注者向けの資料として「参考」にする（公開版を作るときに伏せる箇所の目安）。
- 文字の組み合わせを見るだけで、図面・地図・写真の位置は見ない。伏せ方（地点名を伏せる、メッシュにする等）と、
  公開してよいかの判断は技術者が行う。
"""

from __future__ import annotations

import csv
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import env

OUT_NAME = "重要種の位置の確認.xlsx"
PUBLIC_WORD = "公開"
NOTE = "重要種の確認位置は取扱注意（standards/environment/environmental-survey.md 4.）。公開の扱いは特記仕様書・監督職員の指示による"
# 緯度（20〜46度）・経度（122〜154度）の小数（小数点以下3桁以上）、度分秒、言葉
COORD = re.compile(r"(?<![\d.])(?:2\d|3\d|4[0-6])\.\d{3,}|(?<![\d.])1(?:2[2-9]|[34]\d|5[0-4])\.\d{3,}"
                   r"|\d{2,3}\s*[°度]\s*\d{1,2}\s*['′分]|北緯|東経|緯度|経度")


@dataclass
class Hit:
    file: str        # 業務フォルダからの相対パス
    where: str       # 段落・行・シートとセルの行
    species: str
    clue: str        # 位置の手がかり
    public: bool
    excerpt: str


@dataclass
class Result:
    path: Path | None
    species: dict[str, set[str]]        # 重要種 → 確認地点
    files: list[str]
    hits: list[Hit] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def public_hits(self) -> list[Hit]:
        return [h for h in self.hits if h.public]

    @property
    def public_files(self) -> list[str]:
        return [f for f in self.files if is_public(f)]


def is_public(name: str) -> bool:
    return PUBLIC_WORD in Path(name).name


def _norm(text: str) -> str:
    return env.to_katakana(unicodedata.normalize("NFKC", text or ""))


def important_sites(project: Path, redlist_path: Path | None = None) -> tuple[dict[str, set[str]], list[str]]:
    """重要種（和名）→ 確認地点。確認記録がなければ空。"""
    obs = Path(project) / "env" / "observations.csv"
    if not obs.exists():
        return {}, []
    records, _ = env.load_observations(obs)
    redlist = env.load_redlist(redlist_path or env.REDLIST_FILE)
    notes = [] if redlist else ["重要種リスト（standards/environment/redlist.csv）がないため、重要種を照合できません"]
    _, species, important, _ = env.summarize(records, redlist)
    out: dict[str, set[str]] = {}
    for _group, name, s, _rl in important:
        out.setdefault(name, set()).update(x for x in s["地点"] if x)
    return out, notes


def _chunks(path: Path) -> list[tuple[str, str]]:
    """（場所, 文字）の並び。段落・表の行・シートの行ごと。"""
    suffix = path.suffix.lower()
    out: list[tuple[str, str]] = []
    if suffix in (".md", ".txt"):
        for i, line in enumerate(path.read_text(encoding="utf-8-sig", errors="replace").splitlines(), 1):
            if line.strip():
                out.append((f"{i}行目", line))
    elif suffix == ".csv":
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp932", errors="replace")
        for i, row in enumerate(csv.reader(text.splitlines()), 1):
            out.append((f"{i}行目", " ".join(row)))
    elif suffix == ".docx":
        from docx import Document
        doc = Document(str(path))
        for i, p in enumerate(doc.paragraphs, 1):
            if p.text.strip():
                out.append((f"段落{i}", p.text))
        for t, table in enumerate(doc.tables, 1):
            for r, row in enumerate(table.rows, 1):
                out.append((f"表{t}の{r}行目", " ".join(c.text for c in row.cells)))
        for s, sec in enumerate(doc.sections, 1):
            for part, label in ((sec.header, "ヘッダー"), (sec.footer, "フッター")):
                text = " ".join(p.text for p in part.paragraphs)
                if text.strip():
                    out.append((f"{label}（{s}）", text))
    elif suffix == ".xlsx":
        wb = load_workbook(str(path), read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                for r, row in enumerate(ws.iter_rows(values_only=True), 1):
                    text = " ".join(str(v) for v in row if v not in (None, ""))
                    if text.strip():
                        out.append((f"{ws.title}の{r}行目", text))
        finally:
            wb.close()
    return out


def _site_pattern(site: str) -> re.Pattern:
    s = re.escape(_norm(site))
    return re.compile(rf"(?<![0-9A-Za-z]){s}(?![0-9])" if s[:1].isalnum() else rf"{s}(?![0-9])")


def scan_file(path: Path, rel: str, species: dict[str, set[str]]) -> list[Hit]:
    if not species:
        return []
    pats = {name: [(site, _site_pattern(site)) for site in sorted(sites)] for name, sites in species.items()}
    hits = []
    for where, text in _chunks(path):
        t = _norm(text)
        coords = [m.group(0) for m in COORD.finditer(t)]
        for name, sites in pats.items():
            if _norm(name) not in t:
                continue
            clues = [f"地点 {site}" for site, pat in sites if pat.search(t)] + [f"位置 {c}" for c in dict.fromkeys(coords)]
            if clues:
                hits.append(Hit(rel, where, name, "、".join(clues[:4]), is_public(rel), text.strip()[:120]))
    return hits


def target_files(project: Path) -> list[Path]:
    files = []
    for d, pats in (("drafts", ("*.md", "*.txt")), ("output", ("*.docx", "*.xlsx")), ("delivery", ("*.docx", "*.xlsx", "*.md"))):
        base = project / d
        if base.is_dir():
            for pat in pats:
                files += [f for f in base.rglob(pat) if not f.name.startswith(("~$", ".")) and f.name != OUT_NAME]
    return sorted(set(files))


def public_problems(project: Path, path: Path, cache: dict | None = None) -> list[str]:
    """公開版（ファイル名に「公開」）に重要種の位置の手がかりがあれば指摘（成果品の確認で使う）。"""
    if not is_public(path.name):
        return []
    if cache is not None and "species" in cache:
        species = cache["species"]
    else:
        species, _ = important_sites(project)
        if cache is not None:
            cache["species"] = species
    try:
        hits = scan_file(path, path.name, species)
    except (zipfile.BadZipFile, OSError, ValueError):
        return []
    if not hits:
        return []
    h = hits[0]
    return [f"公開版に重要種の位置の手がかりが {len(hits)}箇所あります（例：{h.where} {h.species}・{h.clue}）。位置を伏せる"]


_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDE2E2")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "重要種の位置の確認"
    ws["A1"] = f"{led.get('業務名') or ''}　重要種の位置の確認"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (("【下書き】" if draft else "") + f"【取扱注意：重要種の確認位置を含む。社外に出さない】重要種 {len(res.species)}種、"
                f"調べた文書 {len(res.files)}件（うち公開版 {len(res.public_files)}件）、公開版で要修正 {len(res.public_hits)}箇所、"
                f"公開版以外で参考 {len(res.hits) - len(res.public_hits)}箇所。ファイル名に「{PUBLIC_WORD}」を含むものを公開版とする。"
                f"同じ段落・表の行に重要種の名前と位置の手がかりがある箇所を示す（図面・地図・写真は見ない）。{NOTE}")
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    ws.merge_cells("A2:G2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 45
    heads = [("No.", 5), ("区分", 9), ("ファイル", 30), ("場所", 16), ("重要種", 16), ("位置の手がかり", 24), ("該当の文（抜粋）", 60)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    hits = sorted(res.hits, key=lambda h: (not h.public, h.file))
    for n, h in enumerate(hits, 1):
        vals = [n, "要修正" if h.public else "参考", h.file, h.where, h.species, h.clue, h.excerpt]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if h.public:
            ws.cell(row=4 + n, column=2).fill = _NG
    if not hits:
        ws.cell(row=5, column=3, value="重要種の名前と位置の手がかりが一緒に出てくる箇所はありません").font = _F
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"

    ws2 = wb.create_sheet("重要種と確認地点")
    ws2["A1"] = "重要種と確認地点（確認記録と重要種リストの照合による）"
    ws2["A1"].font = Font(name="游ゴシック", bold=True, size=12)
    for c, (h, w) in enumerate([("重要種", 20), ("確認地点", 40)], 1):
        cell = ws2.cell(row=3, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        ws2.column_dimensions[cell.column_letter].width = w
    for r, (name, sites) in enumerate(sorted(res.species.items()), 4):
        for c, v in enumerate((name, "、".join(sorted(sites))), 1):
            cell = ws2.cell(row=r, column=c, value=v)
            cell.font, cell.border = _F, _BOX
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for r, t in enumerate(res.notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def scan(project: Path, redlist_path: Path | None = None) -> Result:
    project = Path(project)
    if not (project / "env" / "observations.csv").exists():
        raise FileNotFoundError("確認記録（env/observations.csv）がありません。重要種と確認地点がわかりません")
    species, notes = important_sites(project, redlist_path)
    files = target_files(project)
    res = Result(None, species, [str(f.relative_to(project)).replace("\\", "/") for f in files], notes=notes)
    for f, rel in zip(files, res.files):
        try:
            res.hits += scan_file(f, rel, species)
        except (zipfile.BadZipFile, OSError, ValueError, KeyError) as e:
            res.notes.append(f"{rel} を読めませんでした（{type(e).__name__}）")
    if species and not res.public_files:
        res.notes.append(f"公開版（ファイル名に「{PUBLIC_WORD}」を含む文書）がありません。報告書の公開版が要るかは特記仕様書・"
                         "監督職員の指示で確かめる（作るときは、この一覧の「参考」の箇所の位置を伏せる）")
    for h in res.public_hits:
        res.notes.append(f"{h.file} {h.where}: 公開版に重要種「{h.species}」の位置の手がかり（{h.clue}）があります。位置を伏せる")
    return res


def run(project_dir: str | Path, draft: bool = True, redlist_path: Path | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    res = scan(project, redlist_path)
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
