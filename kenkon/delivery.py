"""成果品の取りまとめ（提出前の確認と ZIP）。

成果品の構成 delivery/成果品.yaml に、成果品ごとのファイルを書く。
- ファイルがなければ、業務台帳の「成果品」から作り、output/ のファイル名で当てはまりそうなものを入れる
  （名前で選んだだけなので、技術者が確かめて直す）。
- 各ファイルに「下書き」の表示や [要確認] が残っていないかを調べ、output/成果品一覧.xlsx に書く。
- 指摘がないときだけ output/成果品_<業務番号>.zip（成果品ごとのフォルダ）を作る。
  栃木県の電子納品（電子納品運用に関するガイドライン（案））のフォルダ構成にはしない。
"""

from __future__ import annotations

import html
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FILE = Path("delivery") / "成果品.yaml"
LIST_NAME = "成果品一覧.xlsx"
ALLOWED_DIRS = ("output", "delivery", "photos")
DRAFT_WORD = "【下書き】"
NOTE = re.compile(r"（Word にするとき、[^）]*|参考の業務計画書（[^）]*|（会社情報（standards/[^）]*")      # 案内文を外す前の版で作った Word に残るもの
PENDING = re.compile(r"\[要確認[^\]]*\]")
# 台帳の成果品名 → output/ のファイル名に含まれる語（ひな形を作るときの候補。技術者が確かめる）
ALIASES = {
    "報告書": ("報告書",), "設計図": ("設計図", "図面"), "数量計算書": ("数量計算書", "数量集計表"),
    # 点検調書_*.xlsx は社内の作業用（案を含む）なので、点検記録様式を候補にする
    "点検調書": ("点検記録様式",), "点検記録": ("点検記録様式",), "写真": ("写真台帳",), "照査": ("照査報告書",),
    "確認種": ("確認種リスト",), "工程": ("業務工程表",),
}
_SKIP = ("照査チェックリスト", "照査チェック結果", LIST_NAME.split(".")[0], "成果品_", "電子納品_", "表の差し込みの確認")

_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_HEAD = PatternFill("solid", fgColor="14305A")
_NG = PatternFill("solid", fgColor="FDECEA")
_THIN = Side(style="thin", color="7F8C9D")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


class DeliveryError(ValueError):
    pass


@dataclass
class Item:
    name: str
    files: list[str]
    copies: str = ""
    note: str = ""
    checks: list[tuple[str, list[str]]] = field(default_factory=list)  # (ファイル, 指摘)

    @property
    def problems(self) -> list[str]:
        out = [] if self.files else ["ファイルが指定されていません"]
        return out + [f"{f}: {p}" for f, ps in self.checks for p in ps]


@dataclass
class Result:
    items: list[Item]
    list_path: Path
    zip_path: Path | None
    created: bool

    @property
    def problems(self) -> list[str]:
        return [f"{it.name}：{p}" for it in self.items for p in it.problems]


def _candidates(project: Path) -> list[str]:
    out = project / "output"
    if not out.is_dir():
        return []
    return sorted(f"output/{f.name}" for f in out.iterdir()
                  if f.is_file() and not f.name.startswith((".", "~$")) and f.suffix.lower() != ".zip"
                  and not f.name.startswith(_SKIP))


def template(project: Path, led: dict) -> str:
    names = [str(n).strip() for n in led.get("成果品") or [] if str(n).strip()]
    team = led.get("体制") or {}
    if team.get("照査技術者") and not any("照査" in n for n in names):
        names.append("照査報告書")  # 照査が定められた場合は成果品に含める（共通仕様書 第1117条）
    files = _candidates(project)
    lines = ["# 成果品の構成。ファイルは業務フォルダからのパス（output/・delivery/・photos/ の中）",
             "# ひな形のファイルは名前で選んだ候補なので、技術者が確かめて直す。部数は特記仕様書による",
             "成果品:"]
    if not names:
        lines.append("  - {名称: \"[要確認：成果品（業務台帳の「成果品」が空）]\", 部数: , ファイル: []}")
    for n in names:
        words = next((w for k, w in ALIASES.items() if k in n), (n,))
        hit = [f for f in files if any(w in Path(f).name for w in words)
               and ("照査" in n or "照査報告書" not in Path(f).name)]
        lines.append(f"  - 名称: {n}")
        lines.append("    部数: ")
        lines.append("    ファイル:" + ("" if hit else " []"))
        lines += [f"      - {f}" for f in hit]
    return "\n".join(lines) + "\n"


def load(project: Path) -> list[Item]:
    path = project / FILE
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as e:
        raise DeliveryError(f"{FILE.as_posix()} を読み込めません: {e}") from None
    rows = raw.get("成果品") if isinstance(raw, dict) else None
    if not isinstance(rows, list):
        raise DeliveryError(f"{FILE.as_posix()}: 「成果品:」の下に一覧を書いてください")
    items = []
    for i, r in enumerate(rows, 1):
        if not isinstance(r, dict) or not str(r.get("名称") or "").strip():
            raise DeliveryError(f"成果品{i}: 名称がありません")
        files = r.get("ファイル") or []
        if isinstance(files, str):
            files = [files]
        items.append(Item(str(r["名称"]).strip(), [str(f).strip() for f in files if str(f).strip()],
                          "" if r.get("部数") is None else str(r.get("部数")), str(r.get("備考") or "")))
    return items


# ---- ファイルの確認 ----

def _inside(project: Path, rel: str) -> Path | None:
    target = (project / rel).resolve()
    base = project.resolve()
    if not target.is_relative_to(base):
        return None
    parts = target.relative_to(base).parts
    if not parts or parts[0] not in ALLOWED_DIRS or any(p.startswith(".") for p in parts):
        return None
    return target


def _office_text(path: Path) -> str:
    """Word・Excel の文字（本文・表・ヘッダー、シートのセル）を XML のまま取り出す。"""
    prefix = "word/" if path.suffix.lower() == ".docx" else "xl/"
    with zipfile.ZipFile(path) as z:
        texts = [z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.startswith(prefix) and n.endswith(".xml") and "/theme/" not in n and "styles" not in n]
    # タグを外して（Word の run の切れ目をつなぐ）、&#12304; などの文字参照を文字に戻す
    return html.unescape(re.sub(r"<[^>]+>", "" if prefix == "word/" else " ", "".join(texts)))


def check_file(project: Path, rel: str) -> list[str]:
    path = _inside(project, rel)
    if path is None:
        return [f"使えない場所です（{'・'.join(d + '/' for d in ALLOWED_DIRS)} の中のファイルにする）"]
    if not path.is_file():
        return ["ファイルがありません"]
    problems = []
    suffix = path.suffix.lower()
    text = ""
    try:
        if suffix in (".docx", ".xlsx"):
            text = _office_text(path)
        elif suffix in (".md", ".txt", ".csv"):
            text = path.read_text(encoding="utf-8-sig", errors="replace")
    except (zipfile.BadZipFile, OSError) as e:
        return [f"読み込めません（{type(e).__name__}）"]
    if DRAFT_WORD in text:
        problems.append("「下書き」の表示が残っています（技術者が確認してから、下書き表示を外して作り直す）")
    pending = PENDING.findall(text)
    if pending:
        problems.append(f"[要確認] が {len(pending)}件残っています（例: {pending[0][:40]}）")
    if suffix == ".docx" and (old := NOTE.findall(text)):
        problems.append(f"建コンナビの案内文が {len(old)}か所 残っています（例: {old[0][:30]}…）。下書きから Word を作り直す")
    left = list(dict.fromkeys(re.findall(r"〔[^〔〕<>\n]{1,30}〕", re.sub(r"<[^>]+>", "", text) if suffix in (".docx", ".xlsx") else text)))
    if left:
        problems.append(f"置き換わっていない印が残っています：{'、'.join(left[:3])}"
                        "（印の名前の書き違いか業務台帳にない値。下書きを直して作り直す）")
    if suffix in (".docx", ".xlsx", ".md", ".txt", ".csv"):
        from . import sensitive
        problems += sensitive.public_problems(project, path)
    return problems


# ---- 出力 ----

def write_list(items: list[Item], title: str, out: Path, zip_name: str | None) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "成果品一覧"
    ws["A1"] = f"{title}　成果品一覧"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (f"ZIP：{zip_name}" if zip_name else
                "ZIP は作っていない（指摘をすべて直すと作る）。部数・電子納品の形式は特記仕様書と監督職員の指示による。")
    ws["A2"].font = _B if zip_name else Font(name="游ゴシック", size=10, bold=True, color="C00000")
    heads = [("No.", 5), ("成果品", 20), ("部数", 6), ("ファイル", 44), ("確認結果", 60), ("備考", 20)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        ws.column_dimensions[cell.column_letter].width = w
    r = 4
    for n, it in enumerate(items, 1):
        rows = it.checks or [("（なし）", ["ファイルが指定されていません"])]
        for k, (f, ps) in enumerate(rows):
            r += 1
            vals = [n if k == 0 else None, it.name if k == 0 else None, it.copies if k == 0 else None, f,
                    "\n".join(ps) if ps else "OK", it.note if k == 0 else None]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
            if ps:
                ws.cell(row=r, column=5).fill = _NG
    ws.freeze_panes = "A5"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def _safe_folder(name: str) -> str:
    return re.sub(r"[\\/:*?\"<>|\s]+", "_", name).strip("_") or "成果品"


def write_zip(project: Path, items: list[Item], out: Path) -> Path:
    tmp = out.with_name(f".{out.name}.tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, it in enumerate(items, 1):
            folder = f"{n:02d}_{_safe_folder(it.name)}"
            for rel in it.files:
                path = _inside(project, rel)
                z.write(path, f"{folder}/{path.name}")
    tmp.replace(out)
    return out


def run(project_dir: str | Path) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project).data
    path = project / FILE
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(template(project, led), encoding="utf-8")
    items = load(project)
    for it in items:
        it.checks = [(f, check_file(project, f)) for f in it.files]
    number = re.sub(r"[\\/:*?\"<>|\s]+", "_", str(led.get("業務番号") or project.name))
    zip_path = project / "output" / f"成果品_{number}.zip"
    ok = items and not any(it.problems for it in items) and not created
    zip_path.unlink(missing_ok=True)  # 古い ZIP を残さない
    if ok:
        write_zip(project, items, zip_path)
    title = str(led.get("業務名") or project.name)
    list_path = write_list(items, title, project / "output" / LIST_NAME, zip_path.name if ok else None)
    return Result(items, list_path, zip_path if ok else None, created)


# ---- 業務計画書・報告書の 〔成果品〕 ----

TOKEN = "〔成果品〕"


def markdown(project: Path, led=None) -> str:
    """成果品の内容・部数の表。成果品の構成（delivery/成果品.yaml）があればそれ、なければ業務台帳の成果品。部数は書いたものだけ。"""
    from . import ledger
    project = Path(project)
    rows, src = [], "業務台帳の成果品"
    if (project / FILE).is_file():
        try:
            rows = [(it.name, it.copies, it.note) for it in load(project)]
            src = FILE.as_posix()
        except DeliveryError:
            rows = []
    if not rows:
        led = led if led is not None else ledger.load(project)
        rows = [(str(n).strip(), "", "") for n in led.get("成果品") or [] if str(n).strip()]
    if not rows:
        return "[要確認：成果品の内容・部数（特記仕様書）]"
    lines = ["| No. | 成果品 | 部数 | 備考 |", "|---|---|---|---|"]
    for n, (name, copies, note) in enumerate(rows, 1):
        cells = (n, name, copies.strip() or "[要確認：部数（特記仕様書）]", note)
        lines.append("| " + " | ".join(str(c).replace("|", "／").replace("\n", " ") for c in cells) + " |")
    lines += ["", f"（{src}から。成果品の内容・部数は特記仕様書による（共通仕様書 第1117条））"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if TOKEN not in text:
        return text
    return text.replace(TOKEN, markdown(Path(project), led).rstrip("\n"))
