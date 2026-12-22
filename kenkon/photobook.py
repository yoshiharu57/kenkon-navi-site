"""写真台帳（Excel、A4縦に3枚）。

photos/ の写真と写真一覧（photos/写真台帳.csv）から写真台帳を作る。
- 写真一覧がなければ作る。photos/ にあって一覧にない写真は末尾に足す（既存の行は書き換えない）。
- 撮影日は写真の撮影情報（Exif）から読む。一覧に書いた値が優先。
- 橋梁点検の業務では、点検データ（bridge/*.yaml。橋ごとに1ファイル）の部材番号・変状の種類を説明の初期値にする。
- 説明・撮影日が空の欄は [要確認：…] と表示し、確認事項シートに一覧にする。説明は技術者が確かめて書く。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.pagebreak import Break

from .forms import wareki

LIST_NAME = "写真台帳.csv"
OUT_NAME = "写真台帳.xlsx"
COLUMNS = ["写真番号", "ファイル", "撮影日", "撮影場所", "説明", "備考", "台帳"]
SKIP = "入れない"         # 「台帳」の列に書くと、写真台帳に入れない（ぶれた写真・同じ写真など。写真は photos/ に残る）
IMAGE_SUFFIX = (".jpg", ".jpeg", ".png")
PER_PAGE = 3
BLOCK_ROWS = 16          # 1枚あたりの行数（このあと1行あける）
ROW_PT = 14              # 行の高さ（pt）
PHOTO_BOX_PX = (350, 275)  # 写真の最大の大きさ（幅・高さ、px）
FRAME_PX = (369, 298)      # 写真欄（B列幅52・14pt×16行）の大きさ（px）。写真はこの中央に置く
PHOTO_MAX_PX = 1600

_FONT = Font(name="游ゴシック", size=10)
_BOLD = Font(name="游ゴシック", size=10, bold=True)
_THIN = Side(style="thin", color="7F8C9D")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


@dataclass
class Photo:
    number: str
    file: str
    date: str = ""
    place: str = ""
    text: str = ""
    note: str = ""
    book: str = ""      # 「入れない」なら写真台帳に入れない

    @property
    def skip(self) -> bool:
        return self.book == SKIP


@dataclass
class Result:
    path: Path
    photos: int
    added: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


# ---- 写真一覧（CSV） ----

def image_files(photos_dir: Path) -> list[str]:
    """photos/ の写真（サブフォルダを含む、名前順）。photos/ からの相対パス。"""
    if not photos_dir.is_dir():
        return []
    out = []
    for f in sorted(photos_dir.rglob("*")):
        rel = f.relative_to(photos_dir)
        if f.is_file() and f.suffix.lower() in IMAGE_SUFFIX and not any(p.startswith(".") for p in rel.parts):
            out.append(rel.as_posix())
    return out


def exif_date(path: Path) -> str:
    """撮影日（YYYY-MM-DD）。撮影情報がなければ空。"""
    try:
        from PIL import Image
        with Image.open(path) as im:
            exif = im.getexif()
            raw = exif.get_ifd(0x8769).get(36867) or exif.get(306) or ""
    except Exception:
        return ""
    m = re.match(r"(\d{4})[:\-](\d{2})[:\-](\d{2})", str(raw))
    if not m:
        return ""
    try:
        return date(*map(int, m.groups())).isoformat()
    except ValueError:
        return ""


def bridge_captions(project: Path) -> dict[str, tuple[str, str]]:
    """橋梁点検データから 写真ファイル → (撮影場所, 説明) の初期値を作る（記録の転記のみ）。"""
    import yaml
    from .bridge import data_files
    out: dict[str, tuple[str, str]] = {}
    for path in data_files(project):
        try:
            data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        except yaml.YAMLError:
            continue
        if isinstance(data, dict):
            _captions_of(data, out)
    return out


def _captions_of(data: dict, out: dict[str, tuple[str, str]]) -> None:
    br = data.get("橋梁") or {}
    if isinstance(br, dict) and br.get("全景写真"):
        out[str(br["全景写真"])] = ("", f"{br.get('橋梁名', '')} 全景".strip())
    for comp in data.get("構成要素") or []:
        if not isinstance(comp, dict):
            continue
        for rec in comp.get("状態の記録") or []:
            if not isinstance(rec, dict):
                continue
            span = str(rec.get("径間") or "").strip()
            place = f"第{span}径間" if span else ""
            words = [str(rec.get(k) or "").strip() for k in ("部材番号", "部材種別", "変状の種類")]
            text = " ".join(w for w in words if w)
            if rec.get("備考"):
                text += f"（{str(rec['備考']).strip().rstrip('。')}）"
            for f in rec.get("写真") or []:
                out.setdefault(str(f), (place, text))


def read_list(path: Path) -> list[Photo]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    rows = list(csv.DictReader(text.splitlines()))
    out = []
    for r in rows:
        r = {k.strip(): (v or "").strip() for k, v in r.items() if k}
        if not r.get("ファイル"):
            continue
        out.append(Photo(r.get("写真番号", ""), r["ファイル"], r.get("撮影日", ""), r.get("撮影場所", ""),
                         r.get("説明", ""), r.get("備考", ""), r.get("台帳", "")))
    return out


def write_list(path: Path, photos: list[Photo]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for p in photos:
            w.writerow([p.number, p.file, p.date, p.place, p.text, p.note, p.book])


def merged_list(project: Path) -> tuple[list[Photo], list[str]]:
    """写真一覧に、photos/ にあって一覧にない写真を末尾に足したもの（保存しない）と、足した写真の名前。"""
    photos_dir = project / "photos"
    path = photos_dir / LIST_NAME
    photos = read_list(path) if path.exists() else []
    listed = {p.file for p in photos}
    new = [f for f in image_files(photos_dir) if f not in listed]
    if new:
        captions = bridge_captions(project)
        nums = [int(p.number) for p in photos if p.number.isdigit()]
        n = max(nums, default=0)
        for f in new:
            n += 1
            place, text = captions.get(f, ("", ""))
            photos.append(Photo(str(n), f, exif_date(photos_dir / f), place, text))
    return photos, new


def sync_list(project: Path) -> tuple[list[Photo], list[str]]:
    """写真一覧を読み、photos/ にあって一覧にない写真を末尾に足して保存する。足した写真の名前を返す。"""
    photos, new = merged_list(project)
    if new:
        write_list(project / "photos" / LIST_NAME, photos)
    return photos, new


def thumbnail(path: Path, size: int) -> bytes:
    """画面で見るための小さい写真（JPEG。向きは撮影情報に合わせる）。"""
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        im.draft("RGB", (size, size))       # 大きな JPEG を小さく読んで速くする
        im = flat(ImageOps.exif_transpose(im))
        im.thumbnail((size, size))
        buf = BytesIO()
        im.save(buf, "JPEG", quality=80)
        return buf.getvalue()


# ---- 写真台帳（Excel） ----

def _date_text(v: str) -> str:
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", v.strip())
    if not m:
        return v
    try:
        return wareki(date(*map(int, m.groups())))
    except ValueError:
        return v


def _load_image(path: Path) -> tuple[bytes, tuple[int, int]]:
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im).convert("RGB")
        im.thumbnail((PHOTO_MAX_PX, PHOTO_MAX_PX))
        buf = BytesIO()
        im.save(buf, "JPEG", quality=85)
        return buf.getvalue(), im.size


def flat(im):
    """透明なところを白にした RGB（そのまま変換すると黒くなる）。"""
    from PIL import Image
    if im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info:
        im = im.convert("RGBA")
        im = Image.alpha_composite(Image.new("RGBA", im.size, "white"), im)
    return im.convert("RGB")


def line_image(path: Path, size: int = 2400) -> bytes:
    """報告書に入れる図。線や文字がにじまないように、JPEG でない図は PNG のまま入れる。"""
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        kind = "JPEG" if im.format == "JPEG" else "PNG"
        im = flat(ImageOps.exif_transpose(im))
        im.thumbnail((size, size))
        buf = BytesIO()
        im.save(buf, kind, **({"quality": 90} if kind == "JPEG" else {"optimize": True}))
        return buf.getvalue()


def _resolve(photos_dir: Path, name: str) -> Path | None:
    target = (photos_dir / name).resolve()
    if not target.is_relative_to(photos_dir.resolve()):
        return None
    return target


def write(title: str, photos: list[Photo], photos_dir: Path, out: Path, draft: bool = True) -> list[str]:
    """写真台帳を書き、確認事項の一覧を返す。"""
    notes: list[str] = []
    wb = Workbook()
    ws = wb.active
    ws.title = "写真台帳"
    for col, w in zip("ABCD", (1.5, 52, 9, 27)):
        ws.column_dimensions[col].width = w
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.top, ws.page_margins.bottom = 0.75, 0.6
    ws.page_margins.header, ws.page_margins.footer = 0.35, 0.3
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.oddHeader.left.text = f"{title}　写真台帳"
    if draft:
        ws.oddHeader.right.text = "【下書き】"
        ws.oddHeader.right.color = "C00000"
    ws.oddFooter.center.text = "&P / &N"
    ws.print_options.horizontalCentered = True

    try:
        import PIL  # noqa: F401
        has_pil = True
    except ImportError:
        has_pil = False
        notes.append("写真を貼るための部品（Pillow）が入っていないため、写真は貼り付けていません（pip install Pillow）")

    for i, p in enumerate(photos):
        top = 1 + i * (BLOCK_ROWS + 1)
        if i and i % PER_PAGE == 0:
            ws.row_breaks.append(Break(id=top - 1))
        for r in range(top, top + BLOCK_ROWS + 1):
            ws.row_dimensions[r].height = ROW_PT
        _photo_frame(ws, top)
        label = f"写真{p.number}" if p.number else f"写真{i + 1}"
        src = _resolve(photos_dir, p.file)
        if src is None:
            notes.append(f"{label}：photos/ の外のファイルは使えません（{p.file}）")
        elif not src.is_file():
            notes.append(f"{label}：写真が見つかりません（photos/{p.file}）")
        elif has_pil:
            try:
                data, (w, h) = _load_image(src)
            except Exception as e:  # 壊れた画像など
                notes.append(f"{label}：写真を読み込めません（{p.file}：{type(e).__name__}）")
            else:
                scale = min(PHOTO_BOX_PX[0] / w, PHOTO_BOX_PX[1] / h)
                img = XLImage(BytesIO(data))
                img.width, img.height = round(w * scale), round(h * scale)
                off_x, off_y = (FRAME_PX[0] - img.width) // 2, (FRAME_PX[1] - img.height) // 2
                img.anchor = OneCellAnchor(
                    _from=AnchorMarker(col=1, colOff=pixels_to_EMU(off_x), row=top - 1, rowOff=pixels_to_EMU(off_y)),
                    ext=XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height)))
                ws.add_image(img)
        if not p.text:
            notes.append(f"{label}：説明が空です（{p.file}）")
        if not p.date:
            notes.append(f"{label}：撮影日が空です（{p.file}。撮影情報がない写真は一覧に書く）")
        _caption(ws, top, [
            ("写真番号", label, 1),
            ("撮影日", _date_text(p.date) or "[要確認：撮影日]", 1),
            ("撮影場所", p.place, 2),
            ("説明", p.text or "[要確認：写真の説明]", 8),
            ("備考", p.note, 3),
            ("ファイル", p.file, 1),
        ])
    if photos:
        ws.print_area = f"A1:D{len(photos) * (BLOCK_ROWS + 1) - 1}"

    ws2 = wb.create_sheet("確認事項")
    ws2.column_dimensions["A"].width = 90
    ws2["A1"] = f"{title}　写真台帳の確認事項"
    ws2["A1"].font = Font(name="游ゴシック", bold=True, size=12)
    ws2["A2"] = (f"写真一覧（photos/{LIST_NAME}）の順に並べている。説明・撮影場所は一覧に書く。"
                 "撮影日は写真の撮影情報から読み取り、一覧に書いた値を優先する。")
    ws2["A2"].alignment = Alignment(wrap_text=True)
    if draft:
        ws2["A3"] = "【下書き】説明・撮影場所は技術者が写真と記録を見て確かめること。"
        ws2["A3"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    for r, n in enumerate(notes or ["なし"], 5):
        c = ws2.cell(row=r, column=1, value=n)
        c.font, c.alignment = _FONT, Alignment(wrap_text=True)
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.fitToWidth, ws2.page_setup.fitToHeight = 1, 0
    ws2.sheet_properties.pageSetUpPr.fitToPage = True

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return notes


def _photo_frame(ws, top: int) -> None:
    bottom = top + BLOCK_ROWS - 1
    for r in range(top, bottom + 1):
        ws.cell(row=r, column=2).border = Border(left=_THIN, right=_THIN,
                                                 top=_THIN if r == top else None,
                                                 bottom=_THIN if r == bottom else None)


def _caption(ws, top: int, fields: list[tuple[str, str, int]]) -> None:
    r = top
    for label, value, rows in fields:
        end = r + rows - 1
        if rows > 1:
            ws.merge_cells(start_row=r, start_column=3, end_row=end, end_column=3)
            ws.merge_cells(start_row=r, start_column=4, end_row=end, end_column=4)
        c = ws.cell(row=r, column=3, value=label)
        c.font, c.alignment = _BOLD, Alignment(horizontal="center", vertical="center")
        v = ws.cell(row=r, column=4, value=value)
        v.font = Font(name="游ゴシック", size=10, color="C00000") if value.startswith("[要確認") else _FONT
        v.alignment = Alignment(vertical="top" if rows > 1 else "center", wrap_text=True)
        for rr in range(r, end + 1):
            for col in (3, 4):
                ws.cell(row=rr, column=col).border = _BOX
        r = end + 1


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """写真一覧を更新し、output/写真台帳.xlsx を作る。"""
    from . import ledger
    project = Path(project_dir)
    photos, added = sync_list(project)
    if not photos:
        raise ValueError("photos/ に写真（.jpg .jpeg .png）がありません")
    skipped = [p for p in photos if p.skip]
    photos = [p for p in photos if not p.skip]
    if not photos:
        raise ValueError(f"写真台帳に入れる写真がありません（{len(skipped)}枚すべてが「{SKIP}」になっています）")
    led = ledger.load(project)
    title = str(led.get("業務名") or project.name)
    out = project / "output" / OUT_NAME
    notes = write(title, photos, project / "photos", out, draft)
    return Result(out, len(photos), added, notes)
