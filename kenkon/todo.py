"""下書きに残っている [要確認] を、業務全体で1枚の一覧表にする（output/要確認の一覧.xlsx）。

- 対象：drafts/ の下書き（業務計画書・報告書の章・概要書など）。Word にするとき表の差し込み（〔設計条件〕など）や
  業務台帳の値（〔業務名〕など）から出る [要確認] も数えるので、件数は最終版（--final）を止めているものと同じになる。
- 1件ごとに、書類・章節・どこ（表の行と欄、項目）・確認すること・何をすれば消えるか・もとの記録を並べる。
- 「もとの記録ごと」のシートは、どの記録を書けば何件消えるかを多い順に並べる（先に書くと早く減るもの）。
- 担当・予定日・メモは技術者が Excel に書く。作り直しても、残っている [要確認] の記入は引き継ぐ
  （画面では、記入した一覧を「下書き」にアップロードしてから作り直す）。
- 画面の「[要確認] を1件ずつ埋める」は、下書きの文にある [要確認] を一覧から直接書き換える（fill）。
  差し込みから出るものは、もとの記録を直すと消える。
- 内容は判断しない。一覧は社内の作業用で、成果品に入れない。
"""

from __future__ import annotations

import hashlib
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import ledger, review_plan, tables

OUT_NAME = "要確認の一覧.xlsx"
SKIP = ("報告書_章立て.md", "参考にした報告書.md")   # 成果品にならない覚え書き
MAIN, BY_SOURCE, BY_DOC = "一覧", "もとの記録ごと", "書類ごとの件数"

WRITE, FIX, RECORD, BIND, JUDGE, HINT, OTHER = (
    "本文を書く", "今回の名称・値に直す", "もとの記録を書く", "綴じるものを確かめる", "技術者が確かめる・決める",
    "手がかり（書いたら消す）", "確かめて書く")
WAYS = (WRITE, FIX, RECORD, BIND, JUDGE, HINT, OTHER)
_RULES = (
    (HINT, re.compile(r"今回の資料の手がかり")),
    (BIND, re.compile(r"綴じる")),
    (FIX, re.compile(r"^今回の(?:名称|値|日付|測点)")),
    (WRITE, re.compile(r"^この(?:章|節)(?:の本文)?を今回の業務")),
    (JUDGE, re.compile(r"技術者が(?:確かめ|決め|確定|書く|判断)|かは技術者")),
)
_TOKEN = re.compile(r"〔[^〔〕\n]{1,200}〕")
_MARK = re.compile(r"\[要確認[^\]]*\]|〔[^〔〕\n]{1,200}〕")
FILL_IN = ("担当", "予定日", "メモ")


@dataclass
class Item:
    doc: str          # 書類（drafts/ のファイル名）
    section: str      # 章・節
    place: str        # 表の行と欄、項目の名前
    text: str         # 確認すること（[要確認：] の中身）
    way: str          # 何をすれば消えるか
    source: str = ""  # もとの記録（表の差し込み・台帳から出るもの）
    notes: tuple[str, str, str] = ("", "", "")   # 担当・予定日・メモ（技術者が Excel に書く）
    pos: int = -1     # 下書きの文にある [要確認] の、その下書きの中での順番（0 から）。差し込みから出るものは -1

    @property
    def key(self) -> tuple[str, str, str, str]:
        return self.doc, self.section, self.place, self.text


@dataclass
class Result:
    path: Path
    items: list[Item]
    docs: list[str] = field(default_factory=list)   # 見た下書き
    kept: int = 0        # 引き継いだ記入
    before: int | None = None   # 前の一覧の件数

    def by_source(self) -> list[tuple[str, int]]:
        return Counter(i.source for i in self.items if i.source).most_common()


class TodoError(ValueError):
    pass


def _order(f: Path) -> tuple[bool, list]:
    """業務計画書などを先に、報告書は章の番号の順に（第2章の次が第10章にならないよう、数字は数として比べる）。"""
    return f.name.startswith("報告書"), [(0, int(x), "") if x.isdecimal() else (1, 0, x) for x in re.split(r"(\d+)", f.name) if x]


def drafts(project: str | Path) -> list[Path]:
    """見る下書き（覚え書きは除く）。"""
    d = Path(project) / "drafts"
    return [f for f in sorted(d.glob("*.md"), key=_order) if f.is_file() and not f.name.startswith((".", "~$")) and f.name not in SKIP] if d.is_dir() else []


def _inside(mark: str) -> str:
    return mark[1:-1].removeprefix("要確認").lstrip("：:").strip()


def _cells(line: str) -> list[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def _plain(text: str) -> str:
    return re.sub(r"\s+", " ", _MARK.sub("", text)).strip(" -*・#|：:　")


class _Lines:
    """行を順に読み、[要確認] の場所（表の行と欄、項目の名前）を言う。"""

    def __init__(self) -> None:
        self.head: list[str] | None = None

    def marks(self, line: str):
        """(場所, 印) を行の中の順に。"""
        if not line.lstrip().startswith("|"):
            self.head = None
            for m in _MARK.finditer(line):
                yield _plain(line[:m.start()])[-40:], m.group(0)
            return
        cells = _cells(line)
        if self.head is None:
            self.head = cells
        # 行の名前：番号だけの欄を除いた、最初の書いてある欄
        name = next((_plain(c) for c in cells if _plain(c) and not re.fullmatch(r"[\d.．]+", _plain(c))), "")
        for n, c in enumerate(cells):
            col = self.head[n] if n < len(self.head) and self.head is not cells else ""
            for m in _MARK.finditer(c):
                yield "／".join(x for x in dict.fromkeys((name[:30], _plain(col))) if x), m.group(0)


def _way(text: str) -> str:
    return next((w for w, r in _RULES if r.search(text)), OTHER)


def _source(token: str) -> str:
    return tables._meta(token)[1] or "業務台帳"


def collect(project: Path, path: Path, led) -> list[Item]:
    """1つの下書きの [要確認]（下書きの文にあるものと、Word にするとき差し込みから出るもの）。"""
    out: list[Item] = []
    trail: dict[int, str] = {}
    lines = _Lines()
    pos = 0
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        if review_plan.is_note(line):      # Word に入らない案内文（印が例として書いてあることがある）
            continue
        h = re.match(r"^(#{1,6})\s+(.*)$", line)
        if h:
            level = len(h.group(1))
            trail = {k: v for k, v in trail.items() if k < level}
            trail[level] = _plain(h.group(2)) or h.group(2).strip()
        section = " ＞ ".join(trail[k] for k in sorted(trail))
        for place, mark in lines.marks(line):
            if mark.startswith("["):
                text = _inside(mark)
                out.append(Item(path.name, section, place, text or "空欄になっている値", _way(text), pos=pos))
                pos += 1
                continue
            made = review_plan.render(mark, project, led)
            if made == mark:      # 置き換わらない印は「表の差し込みの確認」で知らせる
                continue
            inner = _Lines()
            for row in made.splitlines():
                for where, m in inner.marks(row):
                    if m.startswith("["):
                        spot = "／".join(x for x in (mark, where or place) if x)
                        out.append(Item(path.name, section, spot, _inside(m) or "空欄になっている値", RECORD, _source(mark)))
    return out


def digest(path: Path) -> str:
    """下書きの中身の印。画面を開いてから保存するまでに、ほかの人が書き換えていないかを確かめる。"""
    return hashlib.sha256(path.read_bytes()).hexdigest()


def fill(path: Path, answers: dict[int, str], drop: set[int] = frozenset(), seen: str = "") -> tuple[int, int]:
    """下書きの文にある [要確認] を、順番（Item.pos）で選んで書いた文に置き換える。drop は印ごと消すもの。
    （書いた件数, 消した件数）を返す。seen（画面を開いたときの digest）と違えば書き換えずに TodoError。

    - 表の欄・文の途中の [要確認] は1行にして入れる（表がくずれないよう「|」は「／」にする）。
    - 消して空になった行は、行ごと消す。
    """
    if seen and digest(path) != seen:
        raise TodoError(f"{path.name} は、画面を開いたあとに書き換えられています。開き直してから書いてください（書き込んでいません）")
    out: list[str] = []
    pos = wrote = gone = 0
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        marks = [m for m in _MARK.finditer(line) if m.group(0).startswith("[")]
        made, last, dropped = "", 0, False
        for m in marks:
            text = answers.get(pos, "").replace("\r\n", "\n").strip()
            made += line[last:m.start()]
            last = m.end()
            if pos in drop:
                gone, dropped = gone + 1, True
            elif text:
                alone = line.strip() == m.group(0)
                made += text if alone else re.sub(r"\s*\n\s*", " ", text).replace("|", "／" if line.lstrip().startswith("|") else "|")
                wrote += 1
            else:
                made += m.group(0)
            pos += 1
        made += line[last:]
        if dropped and not made.strip(" 　-*・"):
            if out and not out[-1].strip():     # 消した行の前の空行も詰める
                out.pop()
            continue
        out.append(made if marks else line)
    if wrote or gone:
        tmp = path.with_name(f".{path.name}.tmp")
        tmp.write_text("\n".join(out).rstrip("\n") + "\n", encoding="utf-8")
        tmp.replace(path)
    return wrote, gone


def _previous(path: Path) -> tuple[dict[tuple, list[tuple[str, str, str]]], int | None]:
    """前の一覧の担当・予定日・メモ（同じ [要確認] が複数あるときは出てきた順）と件数。"""
    try:
        ws = load_workbook(path, read_only=True)[MAIN]
    except Exception:  # noqa: BLE001  こわれた・別の Excel なら引き継がない
        return {}, None
    got: dict[tuple, list] = {}
    n, cols = 0, None
    for row in ws.iter_rows(values_only=True):
        vals = ["" if v is None else str(v).strip() for v in row]
        if cols is None:
            if "確認すること" in vals and "担当" in vals:
                cols = {v: i for i, v in enumerate(vals) if v}
            continue
        if not vals[cols["確認すること"]]:
            continue
        n += 1
        key = tuple(vals[cols[c]] for c in ("書類", "章・節", "どこ", "確認すること"))
        got.setdefault(key, []).append(tuple(vals[cols[c]].removesuffix(" 00:00:00") for c in FILL_IN))
    return got, n if cols else None


_HEAD = PatternFill("solid", fgColor="14305A")
_INPUT = PatternFill("solid", fgColor="FFF9E5")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_WRAP = Alignment(wrap_text=True, vertical="top")


def _table(ws, top: int, heads: list[tuple[str, float]], rows: list[list], inputs: int = 0) -> None:
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=top, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for r, vals in enumerate(rows, top + 1):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            if isinstance(v, str) and v.startswith("="):
                cell.data_type = "s"      # 下書きの文字を数式にしない
            cell.font, cell.border, cell.alignment = _F, _BOX, _WRAP
            if inputs and c > len(heads) - inputs:
                cell.fill = _INPUT
    ws.freeze_panes = ws.cell(row=top + 1, column=1)
    ws.print_title_rows = f"{top}:{top}"
    ws.page_setup.paperSize, ws.page_setup.orientation = ws.PAPERSIZE_A4, "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def write_excel(res: Result, led) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = MAIN
    ws["A1"] = f"{led.get('業務名') or ''}　[要確認] の一覧（{len(res.items)}件）"
    ws["A1"].font = Font(name="游ゴシック", size=14, bold=True)
    ws["A2"] = "社内の作業用（成果品に入れない）。担当・予定日・メモは技術者が書く。作り直しても、残っている行の記入は引き継ぐ（画面では、記入したこのファイルを「下書き」にアップロードしてから作り直す）。"
    ws["A2"].font = _F
    heads = [("No.", 5), ("書類", 26), ("章・節", 34), ("どこ", 26), ("確認すること", 52), ("何をすれば消えるか", 20), ("もとの記録", 26),
             ("担当", 11), ("予定日", 12), ("メモ", 22)]
    _table(ws, 4, heads, [[n, i.doc, i.section, i.place, i.text, i.way, i.source, *i.notes] for n, i in enumerate(res.items, 1)], inputs=3)
    if res.items:
        ws.auto_filter.ref = f"A4:J{4 + len(res.items)}"

    ws = wb.create_sheet(BY_SOURCE)
    ws["A1"] = "もとの記録を書くと消える [要確認]（多い順）"
    ws["A1"].font = Font(name="游ゴシック", size=12, bold=True)
    _table(ws, 3, [("もとの記録", 60), ("消える件数", 14)], [[s, n] for s, n in res.by_source()])

    ws = wb.create_sheet(BY_DOC)
    ws["A1"] = "書類ごとの [要確認] の件数"
    ws["A1"].font = Font(name="游ゴシック", size=12, bold=True)
    count = Counter((i.doc, i.way) for i in res.items)
    rows = [[d, *[count[d, w] for w in WAYS], sum(count[d, w] for w in WAYS)] for d in res.docs]
    rows.append(["合計", *[sum(count[d, w] for d in res.docs) for w in WAYS], len(res.items)])
    _table(ws, 3, [("書類", 38), *[(w, 16) for w in WAYS], ("合計", 9)], rows)
    res.path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(res.path))
    return res.path


def run(project_dir: str | Path) -> Result:
    project = Path(project_dir)
    led = ledger.load(project)
    files = drafts(project)
    if not files:
        raise TodoError("下書き（drafts/*.md）がありません。業務計画書・報告書の下書きかひな形を作ってから、一覧を作ってください")
    items: list[Item] = []
    for f in files:
        items += collect(project, f, led)
    out = project / "output" / OUT_NAME
    # 記入した一覧は、画面から「下書き」にアップロードするか output/ のものをそのまま使う（新しい方から引き継ぐ）
    filled = [f for f in (out, project / "drafts" / OUT_NAME) if f.is_file()]
    old, before = _previous(max(filled, key=lambda f: f.stat().st_mtime)) if filled else ({}, None)
    kept = 0
    for i in items:
        if old.get(i.key):
            i.notes = old[i.key].pop(0)
            kept += any(i.notes)
    res = Result(out, items, [f.name for f in files], kept, before)
    write_excel(res, led)
    return res
