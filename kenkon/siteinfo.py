"""現況の整理と、報告書の 〔現況〕（〔現況：土地利用〕〔現況：法規制〕）。

- drafts/現況の整理.csv に、計画箇所の現況（地形・地質、気象、土地利用、公共施設など）、法規制・指定区域、上位計画を1項目1行で書く。
- 値・該当するか・必要な手続きは技術者が資料で確かめて書く。プログラムは、出典・該当の有無・手続きの抜けを知らせる。
- 1項目の節には文・図・出典を、法規制・上位計画などの区分の節には表を入れる。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .estimate import _flat, _more
from .survey import _date

LIST_NAME = "現況の整理.csv"          # drafts/ に置く
OUT_NAME = "現況の整理.xlsx"
COLUMNS = ("区分", "項目", "現況", "該当", "必要な手続き", "窓口", "出典", "確認日", "図", "設計への反映", "備考")
NATURE, SOCIETY, LAW, WORKS, PLAN = "自然条件", "社会条件", "法規制", "施設の現況", "上位計画"
KINDS = (NATURE, SOCIETY, LAW, WORKS, PLAN)
HIT, CLEAR, OPEN = "該当する", "該当しない", "確認中"
STATES = (HIT, CLEAR, OPEN)
TOKEN = "〔現況〕"
TOKEN_RE = re.compile(r"〔現況(?:[：:]([^〔〕\n]+))?〕")


class SiteInfoError(ValueError):
    pass


@dataclass
class Item:
    kind: str = ""
    name: str = ""
    text: str = ""
    hit: str = ""
    procedure: str = ""
    office: str = ""
    source: str = ""
    day: str = ""
    figure: str = ""
    effect: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.kind, self.name, self.text, self.hit, self.procedure, self.office, self.source, self.day, self.figure, self.effect, self.note]

    @property
    def written(self) -> bool:
        """項目の名前だけの行（まだ調べていない）ではない。"""
        return bool(self.text or self.hit)

    @property
    def figures(self) -> list[str]:
        return [f.strip() for f in re.split(r"[、,]", self.figure) if f.strip()]


@dataclass
class Result:
    path: Path | None              # できた Excel（書いた行がまだなければ None）
    items: list[Item]
    added: list[str] = field(default_factory=list)      # 下書きの印に合わせて足した項目
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise SiteInfoError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "項目" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise SiteInfoError(f"{Path(path).name} の1行目に「項目」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in COLUMNS):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(x.row() for x in items)


def load(project: Path) -> list[Item]:
    f = Path(project) / "drafts" / LIST_NAME
    return read_list(f) if f.is_file() else []


def recorded(project: Path) -> bool:
    try:
        return any(x.written for x in load(project))
    except (SiteInfoError, OSError, csv.Error):
        return False


# ---- 報告書の表・文 ----

def pick(items: list[Item], word: str) -> list[Item]:
    """区分の名前ならその区分の行、項目の名前と同じ行、なければ項目に言葉を含む行（「、」はどれか）。"""
    if not word:
        return items
    out: list[Item] = []
    for w in (_flat(v) for v in re.split(r"[、,]", word) if v.strip()):
        got = [x for x in items if _flat(x.kind) == w] if w in KINDS else (
            [x for x in items if _flat(x.name) == w] or [x for x in items if w in _flat(x.name)])
        out += [x for x in got if not any(x is y for y in out)]
    return out


def is_table(word: str) -> bool:
    return not word or any(w.strip() in KINDS for w in re.split(r"[、,]", word))


def _state(x: Item) -> str:
    return x.hit if x.hit in (HIT, CLEAR) else "[要確認：該当するか]"


def _source(x: Item) -> str:
    from .plantables import _cell
    return _cell(x.source) or "[要確認：出典]"


def _drawings(x: Item) -> list[str]:
    from .plantables import _cell
    return [v for n, f in enumerate(x.figures, 1) for v in ("", f"〔図：{f}｜{_cell(x.name)}{f'（{n}）' if len(x.figures) > 1 else ''}〕")]


def _para(x: Item) -> list[str]:
    """1項目の節の本文：現況の文・該当の有無・設計への反映・図・出典。"""
    from .plantables import _cell
    if not x.written:
        return [f"[要確認：{_cell(x.name)}の現況（画面の「記録の表に書く」の「現況・法規制の整理」に、技術者が資料で確かめて書く）]", ""]
    out = []
    if x.kind == LAW:
        said = f"計画箇所は、{_cell(x.name)}に{x.hit}。" if x.hit in (HIT, CLEAR) else f"[要確認：{_cell(x.name)}に該当するか]"
        if x.hit == HIT:
            said += f"必要な手続きは、{_cell(x.procedure)}{f'（窓口：{_cell(x.office)}）' if x.office else ''}である。" if x.procedure else "[要確認：必要な手続き（なければ「なし」）]"
        out += [said, ""]
    out += [v for p in x.text.splitlines() if p.strip() for v in (re.sub(r"^[#|>\-]+\s*", "", p.strip()), "")]
    if x.effect:
        out += [x.effect.replace("\n", " "), ""]
    return [*out, *(v for v in _drawings(x)[1:]), *([""] if x.figures else []), f"出典：{_source(x)}", ""]


def markdown(project: Path, word: str = "") -> str:
    from .plantables import _cell
    try:
        items = load(project)
    except (SiteInfoError, OSError, csv.Error) as e:
        return f"[要確認：現況の整理（{e}）]"
    if not items:
        return "[要確認：現況の整理（画面の「記録の表に書く」の「現況・法規制の整理」に、技術者が資料で確かめて1項目1行で書く）]"
    rows = pick(items, word)
    if not rows:
        return f"[要確認：現況の整理に「{word}」に当たる行がない（区分（{'・'.join(KINDS)}）か項目の名前で絞る）]"
    if not is_table(word):
        many = len(rows) > 1
        return "\n".join(v for x in rows for v in ([f"**{_cell(x.name)}**", ""] if many else []) + _para(x)).strip() + "\n"
    law = all(x.kind == LAW for x in rows)
    heads = [("区分", lambda x: _cell(x.kind), len({x.kind for x in rows}) > 1), ("法規制・指定" if law else "項目", lambda x: _cell(x.name) or "[要確認：項目]", True),
             ("該当", lambda x: _state(x) if x.kind == LAW else "", any(x.kind == LAW for x in rows)),
             ("現況", lambda x: _cell(x.text) or ("" if x.kind == LAW else "[要確認：現況]"), any(x.text or x.kind != LAW for x in rows)),
             ("必要な手続き", lambda x: _cell(x.procedure) or ("[要確認：必要な手続き]" if x.kind == LAW and x.hit == HIT else ""), any(x.procedure or x.hit == HIT for x in rows)),
             ("窓口", lambda x: _cell(x.office), any(x.office for x in rows)), ("設計への反映", lambda x: _cell(x.effect), any(x.effect for x in rows)),
             ("出典", _source, True)]
    cols = [(h, get) for h, get, on in heads if on]
    return "\n".join(["| " + " | ".join(h for h, _ in cols) + " |", "|" + "---|" * len(cols),
                      *("| " + " | ".join(get(x) for _, get in cols) + " |" for x in rows), *(v for x in rows for v in _drawings(x))]) + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔現況" in text else text


# ---- 報告書のひな形 ----

_AND = r"(?:・|＆|&|及び|および|と|、)"
_TITLES = (      # (節の題名, 一覧の項目の名前（区分の名前ならその区分の表）, 区分)
    (rf"地形(?:{_AND}地質)?(?:の?(?:状況|概要))?", "地形・地質", NATURE), (r"地質(?:の?(?:状況|概要))?|土質概要", "地質", NATURE),
    (rf"(?:自然{_AND})?気[象候](?:の?(?:状況|概要))?|自然条件", "自然・気象", NATURE), (r"自然環境(?:の?状況)?", "自然環境", NATURE),
    (r"動植物等?(?:の?(?:状況|生息・?生育状況))?", "動植物", NATURE), (r"(?:対象)?流域の概要", "流域の概要", NATURE),
    (rf"土地利用(?:の?(?:状況|現況))?(?:{_AND}.{{0,12}}利用形態)?", "土地利用", SOCIETY), (r"(?:主な|周辺の)?公共施設(?:の?(?:状況|配置))?", "公共施設", SOCIETY),
    (rf"(?:遺跡{_AND})?(?:埋蔵)?文化財(?:{_AND}遺跡)?(?:の?状況)?", "遺跡・文化財", SOCIETY), (r"社会(?:環境|条件)(?:の?状況)?", "社会環境", SOCIETY),
    (r"(?:計画地|設計箇所|設計区間)?の?周辺(?:の)?(?:状況|環境)", "周辺の状況", SOCIETY), (r"保全対象(?:の?状況)?", "保全対象", SOCIETY),
    (rf"(?:関係)?法規制等?(?:の?(?:状況|整理))?|関係法令(?:{_AND}条例)?(?:の?整理)?|法規制{_AND}指定(?:区域)?", LAW, LAW),
    (r"上下流の状況", "上下流の状況", WORKS), (r"河川の(?:状況|現況)|現況河川の?(?:状況|概要)", "河川の状況", WORKS), (r"河川構造物の(?:状況|現況)", "河川構造物の状況", WORKS),
    (r"道路(?:施設|の現況|現況|の状況)|(?:計画地|現場)?周辺の道路(?:の?)状況|計画地周辺の道路状況", "道路の現況", WORKS), (r"現況", "設計区間の現況", WORKS),
    (r"(?:計画|対象)?路線の位置[づ付]け", "路線の位置づけ", PLAN), (r"上位(?:・関連)?計画(?:の?整理)?|関連計画", PLAN, PLAN),
    (r"(.{2,12}ネットワーク計画)", "", PLAN),
)
_LAW_TITLE = re.compile(r"(?:.{1,10}?(?:法|条例))?((?:[^、。]{0,14})(?:指定地|保安林|国有林|公園|区域|保護区|保全地域|水源地域|地区))等?")
_LAW_WORD = re.compile(r"法|条例|砂防指定地|保安林|国有林|自然公園|国立公園|鳥獣保護区|風致地区|河川保全区域|都市計画区域|農用地区域|急傾斜地|土砂災害|自然環境保全地域")


def entry(title: str) -> tuple[str, str]:
    """報告書の節の題名 → (一覧の項目の名前, 区分)。当たらなければ ("", "")。"""
    t = re.sub(r"[\s　]+", "", re.sub(r"\[要確認[^\]]*\]", "", unicodedata.normalize("NFC", title)))
    for pat, name, kind in _TITLES:
        if m := re.fullmatch(pat, t):
            return name or m.group(1), kind
    if _LAW_WORD.search(t) and (m := _LAW_TITLE.fullmatch(t)) and 3 <= len(m.group(1)) <= 24:
        return m.group(1), LAW
    return "", ""


def token(title: str) -> str:
    name, _ = entry(title)
    return f"〔現況：{name}〕" if name else ""


def add_rows(project: Path, items: list[Item]) -> list[str]:
    """下書きの印で使う項目が一覧になければ、名前だけの行を足す。足した項目の名前を返す。"""
    from . import tables
    kinds = {_flat(n): k for _, n, k in _TITLES if n}
    added = []
    for t in tables.find(project):
        m = TOKEN_RE.fullmatch(t)
        for w in re.split(r"[、,]", (m.group(1) or "") if m else ""):
            w = w.strip()
            if w and w not in KINDS and not pick(items, w):
                items.append(Item(kinds.get(_flat(w)) or (LAW if _LAW_WORD.search(w) else PLAN if w.endswith("計画") else ""), w))
                added.append(w)
    return added


# ---- 確かめ ----

def check(project: Path, items: list[Item], today: date | None = None) -> list[str]:
    today = today or date.today()
    notes: list[str] = []

    def tell(text: str, rows: list[Item]) -> None:
        names = [x.name or "（項目が空欄）" for x in rows]
        if names:
            notes.append(f"{text}：{_more(names)}")
    done = [x for x in items if x.written]
    laws = [x for x in items if x.kind == LAW]
    tell("まだ書いていない項目があります（今回の業務に要らなければ行を消す）", [x for x in items if not x.written])
    tell(f"区分は {'／'.join(KINDS)} のどれかにしてください", [x for x in items if x.kind not in KINDS])
    tell(f"該当するかが決まっていません（{HIT}／{CLEAR}。技術者が資料か窓口で確かめる）", [x for x in laws if x.written and x.hit not in (HIT, CLEAR)])
    tell("該当しますが、必要な手続きが空欄です（なければ「なし」）", [x for x in laws if x.hit == HIT and not x.procedure])
    tell("手続きがありますが、窓口が空欄です", [x for x in laws if x.hit == HIT and x.procedure and x.procedure not in ("なし", "不要") and not x.office])
    tell("出典が空欄です（資料名・年月・ページ、または図の提供元）", [x for x in done if not x.source])
    tell("確認日が読めないか、今日より後の日付です（YYYY-MM-DD で書く）", [x for x in items if x.day and ((d := _date(x.day)) is None or d > today)])
    root = Path(project) / "figures"
    tell("図のファイルが figures/（画面の「報告書に入れる図」）にありません", [x for x in items if any(not (root / f).is_file() for f in x.figures)])
    twice = [n for n, c in Counter(_flat(x.name) for x in items if x.name).items() if c > 1]
    if twice:
        notes.append(f"同じ項目の行が2つ以上あります：{_more(twice)}")
    return notes


def write_excel(items: list[Item], out: Path, name: str, draft: bool = True) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    line = Side(style="thin", color="999999")
    box, wrap = Border(left=line, right=line, top=line, bottom=line), Alignment(vertical="top", wrap_text=True)
    head, warn = PatternFill("solid", fgColor="D9E2EC"), PatternFill("solid", fgColor="FFF2CC")
    wb = Workbook()
    ws = wb.active
    ws.title = "現況の整理"
    ws["A1"], ws["A2"] = "現況の整理" + ("（下書き）" if draft else ""), f"業務名：{name}"
    ws["A1"].font = Font(bold=True, size=14)
    for c, (h, w) in enumerate(zip(("No.", *COLUMNS), (5, 12, 20, 50, 11, 26, 20, 30, 12, 20, 34, 20)), 1):
        cell = ws.cell(4, c, h)
        cell.font, cell.fill, cell.border, cell.alignment = Font(bold=True), head, box, wrap
        ws.column_dimensions[get_column_letter(c)].width = w
    for r, x in enumerate(items, 5):
        left = not x.written or not x.source or x.kind == LAW and (x.hit not in (HIT, CLEAR) or x.hit == HIT and not x.procedure)
        for c, v in enumerate((r - 4, *x.row()), 1):
            cell = ws.cell(r, c, v)
            if isinstance(v, str):
                cell.data_type = "s"          # 「=」で始まる文字を式にしない
            cell.border, cell.alignment = box, wrap
            if left:
                cell.fill = warn
    ws.freeze_panes, ws.print_title_rows = "A5", "4:4"
    ws.page_setup.orientation, ws.page_setup.paperSize, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 8, 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    items = read_list(f) if f.is_file() else []
    added = add_rows(project, items)
    if added or not f.is_file():
        write_list(f, items)
    if not any(x.written for x in items):
        return Result(None, items, added)
    notes = check(project, items)
    if not draft and any(not x.written or x.kind == LAW and x.hit not in (HIT, CLEAR) for x in items):
        raise SiteInfoError("まだ書いていない項目か、該当するかが決まっていない法規制があるため、下書き表示を外せません")
    return Result(write_excel(items, project / "output" / OUT_NAME, led.get("業務名") or "", draft), items, added, notes)
