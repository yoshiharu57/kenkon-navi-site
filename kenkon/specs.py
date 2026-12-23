"""設計諸元の一覧と、報告書の 〔設計諸元〕（〔設計諸元：平面計画〕〔設計諸元：交差点＋縦断計画〕）。

- drafts/設計諸元.csv に、設計で決めた寸法・規格を1つ1行で書く（箇所・節・項目・採用値・規定値・決めた理由・適用基準・図面）。
- 値と理由は技術者が書く。プログラムは、規定値が数字のとき採用値との大小を比べ、理由・協議日・基準の抜けを知らせる。
- 下書きの印で使う節の行がなければ、項目の名前だけの行を足す（要らない項目は消す）。
"""

from __future__ import annotations

import csv
import io
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from . import calcs
from .calcs import NG, SIGNS, _bare, _number
from .estimate import _flat, _more
from .survey import _date

LIST_NAME = "設計諸元.csv"          # drafts/ に置く
OUT_NAME = "設計諸元の一覧.xlsx"
COLUMNS = ("箇所", "節", "項目", "採用値", "比較", "規定値", "単位", "決めた理由", "適用基準", "図面・計算書", "協議日", "備考")
TOKEN = "〔設計諸元〕"
TOKEN_RE = re.compile(r"〔設計諸元(?:[：:]([^〔〕\n]+))?〕")


class SpecError(ValueError):
    pass


@dataclass
class Item:
    place: str = ""
    section: str = ""
    name: str = ""
    value: str = ""
    sign: str = ""
    limit: str = ""
    unit: str = ""
    reason: str = ""
    basis: str = ""
    drawing: str = ""
    day: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.place, self.section, self.name, self.value, self.sign, self.limit, self.unit, self.reason, self.basis, self.drawing, self.day, self.note]

    @property
    def compared(self) -> calcs.Item:
        return calcs.Item(value=self.value, sign=self.sign, limit=self.limit)

    @property
    def result(self) -> str:
        """採用値と規定値の大小（満たす／満たさない）。比べられなければ空。"""
        return self.compared.result


@dataclass
class Result:
    path: Path | None              # できた Excel（値を書いた行がまだなければ None）
    items: list[Item]
    added: list[str] = field(default_factory=list)      # 下書きの印に合わせて行を足した節
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise SpecError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    heads = [(c or "").strip() for c in rows.fieldnames or []]
    lost = [c for c in ("節", "項目", "採用値") if c not in heads]
    if lost:
        raise SpecError(f"{Path(path).name} の1行目に「{'」「'.join(lost)}」の列がありません")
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
        return any(x.value for x in load(project))
    except (SpecError, OSError, csv.Error):
        return False


# ---- 報告書の表 ----

def pick(items: list[Item], word: str) -> list[Item]:
    """言葉に当たる行。「、」はどれか、「＋」はすべてに当たるもの。空なら全部。

    節の名前だけなら、その節の箇所が空欄の行（なければ箇所を書いた行も）。「交差点＋縦断計画」の行が本線の表に混ざらないようにする。"""
    out: list[Item] = []
    for g in re.split(r"[、,]", word):
        ws = [_flat(w) for w in re.split(r"[＋+]", g) if w.strip()]
        if not ws:
            continue
        got = [x for x in items if _flat(x.section) == ws[0]] if len(ws) == 1 else []
        got = [x for x in got if not x.place] or got
        got = got or [x for x in items if all(any(w in _flat(v) for v in (x.place, x.section, x.name)) for w in ws)]
        out += [x for x in got if not any(x is y for y in out)]
    return out if word.strip() else items


def markdown(project: Path, word: str = "") -> str:
    from .plantables import _cell
    try:
        items = load(project)
    except (SpecError, OSError, csv.Error) as e:
        return f"[要確認：設計諸元（{e}）]"
    if not items:
        return "[要確認：設計諸元の一覧（画面の「記録の表に書く」の「設計諸元」に、設計で決めた寸法・規格を技術者が1つ1行で書く）]"
    rows = pick(items, word)
    if not rows:
        return f"[要確認：設計諸元の一覧に「{word}」に当たる行がない（箇所・節・項目の言葉で絞る。「交差点＋縦断計画」は両方に当たる行）]"

    def limit(x: Item) -> str:
        return _cell(calcs._limit_text(x.compared) if x.compared.mark else x.limit)
    heads = [("箇所", lambda x: _cell(x.place), len({x.place for x in rows}) > 1), ("節", lambda x: _cell(x.section), len({x.section for x in rows}) > 1),
             ("項目", lambda x: _cell(x.name) or "[要確認：項目]", True), ("単位", lambda x: _cell(x.unit), False), ("規定値", limit, False),
             ("採用値", lambda x: _cell(x.value) or "[要確認：採用値]", True),
             ("規定値との比較", lambda x: NG + ("" if x.reason else "（[要確認：理由]）") if x.result == NG else x.result, False),
             ("決めた理由", lambda x: _cell(x.reason), False), ("適用基準", lambda x: _cell(x.basis), False), ("図面・計算書", lambda x: _cell(x.drawing), False),
             ("備考", lambda x: _cell(x.note), False)]
    cols = [(h, get) for h, get, must in heads if must or h not in ("箇所", "節") and any(get(x) for x in rows)]
    return "\n".join(["| " + " | ".join(h for h, _ in cols) + " |", "|" + "---|" * len(cols),
                      *("| " + " | ".join(get(x) for _, get in cols) + " |" for x in rows)]) + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔設計諸元" in text else text


# ---- 報告書のひな形 ----

_RIVER = re.compile(r"河川|河道|護岸|築堤|堤防|樋[管門]")
_SECTIONS = (      # (節の題名, 一覧の「節」, 項目の名前の候補, 河川の業務のときの候補)
    (r"平面(?:線形)?(?:計画|設計|検討|線形)(?:の?検討)?|平面・断面計画(?:の策定)?", "平面計画",
     ("設計区間の延長", "最小曲線半径", "最小曲線長", "緩和区間長"), ("計画区間の延長", "計画法線の最小曲率半径", "計画川幅")),
    (r"縦断(?:線形)?(?:計画|設計|検討)", "縦断計画", ("最急縦断勾配", "最緩縦断勾配", "最小縦断曲線半径", "最小縦断曲線長"), ("計画河床勾配", "計画河床高", "計画高水位", "計画堤防高")),
    (r"横断(?:計画|設計)|標準(?:横断図?|断面)(?:計画|設計)?|標準横断図", "横断計画", ("車線の幅員", "路肩の幅員", "歩道等の幅員", "標準横断勾配", "切土・盛土の法勾配"), ("河床幅", "堤防天端幅", "余裕高", "法勾配")),
    (r"(?:標準)?幅員構成(?:の?検討)?", "幅員構成", ("車線の幅員", "路肩の幅員", "歩道等の幅員", "全幅員"), ()),
    (r"舗装(?:計画|設計)", "舗装計画", ("舗装計画交通量", "設計期間", "設計CBR", "必要等値換算厚", "舗装構成"), ()),
    (r"(?:雨水|道路|路面)?排水(?:施設)?の?(?:計画|設計)", "排水計画", ("確率年", "降雨強度", "流出係数", "側溝の規格", "管渠の規格", "流末"), ()),
    (r"(?:平面)?交差点(?:の?計画|の?設計|幾何構造)", "交差点計画", ("交差角", "右折車線の幅員", "右折車線の滞留長", "隅切り長", "設計車両"), ()),
    (r"護岸(?:の?(?:基本事項|工種|設計|計画))?|護岸基礎の?天端高", "護岸", ("護岸の工種", "法勾配", "護岸の天端高", "基礎の天端高", "根入れ深さ"), ()),
    (r"堤防の?構造", "堤防の構造", ("堤防天端幅", "余裕高", "法勾配", "計画堤防高"), ()),
    (r"根固めブロックの?.{0,6}|根固め工?", "根固め工", ("根固めの規格・質量", "敷設幅", "敷設厚", "敷設の範囲"), ()),
    (r"坂路の?.{0,10}|付帯構造物計画", "坂路", ("坂路の幅員", "坂路の縦断勾配", "坂路の位置"), ()),
    (r"階段工?", "階段工", ("階段の幅員", "蹴上げ・踏面", "階段の位置"), ()),
    (r"樋管(?:の?(?:敷高|断面|位置))", "樋管の諸元", ("樋管の位置", "敷高", "内空断面", "樋管の延長", "計画流量"), ()),
    (r"スパン割|函体標準部断面|川[表裏](?:側)?端部(?:の?(?:形状|位置))", "函体", ("函体の内空断面", "函体の部材厚", "スパン割", "川表端部の位置", "川裏端部の位置"), ()),
    (r"川[表裏]胸壁", "胸壁", ("胸壁の天端高", "胸壁の幅", "胸壁の部材厚"), ()),
    (r"川[表裏]翼壁", "翼壁", ("翼壁の天端高", "翼壁の範囲", "翼壁の構造形式", "翼壁の部材厚"), ()),
    (r"遮水壁の.{1,6}|遮水工の設計", "遮水壁", ("遮水壁の設置箇所", "遮水壁の幅", "遮水壁の高さ", "遮水壁の厚さ", "遮水矢板の根入れ長"), ()),
    (r"門柱", "門柱", ("門柱の天端高", "門柱の断面", "ゲートの引上げ高"), ()),
    (r"操作台", "操作台", ("操作台の高さ", "操作台の幅・奥行", "操作台の部材厚"), ()),
    (r"(?:箱型)?函渠(?:の?(?:内空)?断面|の?位置)", "函渠", ("函渠の位置", "内空幅", "内空高", "函渠の延長", "土被り"), ()),
    (r"(?:電線共同溝)?一般部(?:施設)?の?構造|管路部", "一般部", ("管路の配置", "管径・条数", "管路の土被り", "管と管の間隔"), ()),
    (r"特殊部(?:施設)?(?:の?構造)?|特殊部(?:等各施設の)?配置計画", "特殊部", ("特殊部の種類", "特殊部の内空寸法", "特殊部の設置間隔", "特殊部の土被り"), ()),
    (r"地上機器部|特殊部・地上機器配置検討", "地上機器部", ("地上機器の台数", "地上機器の寸法", "歩道の有効幅員"), ()),
    (r"埋設深さ", "埋設深さ", ("車道部の土被り", "歩道部の土被り", "乗入れ部の土被り"), ()),
    (r"(?:掘削(?:・|及び|および))?埋戻し", "掘削・埋戻し", ("掘削幅", "掘削深さ", "掘削の勾配・土留め", "埋戻しの材料"), ()),
    (r"橋台設置位置|橋長の決定", "橋長・橋台の位置", ("橋長", "支間長", "A1橋台の位置", "A2橋台の位置", "桁下余裕高"), ()),
    (r"橋座幅の検討", "橋座幅", ("桁かかり長", "橋座幅", "支承の縁端距離", "桁の遊間"), ()),
    (r"水通し(?:(?:・|及び|および)開口部)?の?設計", "水通し", ("水通し幅", "水通し高さ", "余裕高", "袖の勾配"), ()),
    (r"砂防堰堤の?断面形状の設計", "堰堤の断面", ("堰堤の高さ", "天端幅", "上流法勾配", "下流法勾配", "根入れ深さ"), ()),
    (r"(?:管理|工事)用?道路計画", "管理用・工事用道路", ("道路の幅員", "最急縦断勾配", "最小曲線半径", "路面の種類"), ()),
)
_ONE = (      # 1項目だけの節の題名 → その項目の行に絞る印
    (r"樋管の?敷高", "樋管の諸元＋敷高"), (r"樋管の?断面", "樋管の諸元＋内空断面"), (r"樋管の?位置", "樋管の諸元＋樋管の位置"), (r"スパン割", "函体＋スパン割"),
    (r"函体標準部断面", "函体＋函体の"), (r"川表(?:側)?端部(?:の?(?:形状|位置))", "函体＋川表端部"), (r"川裏(?:側)?端部(?:の?(?:形状|位置))", "函体＋川裏端部"),
    (r"川表胸壁", "川表＋胸壁"), (r"川裏胸壁", "川裏＋胸壁"), (r"川表翼壁", "川表＋翼壁"), (r"川裏翼壁", "川裏＋翼壁"),
    (r"遮水壁の設置箇所", "遮水壁＋設置箇所"), (r"遮水壁の幅", "遮水壁＋遮水壁の幅"), (r"遮水壁の高さ", "遮水壁＋遮水壁の高さ"), (r"遮水壁の厚さ", "遮水壁＋遮水壁の厚さ"),
    (r"護岸の?工種", "護岸＋工種"), (r"護岸基礎の?天端高", "護岸＋基礎の天端高"), (r"(?:箱型)?函渠の?位置", "函渠＋函渠の位置"), (r"(?:箱型)?函渠の?内空断面", "函渠＋内空"),
)
_PLACES = ("平面交差点", "交差点", "箱型函渠", "函渠", "調整池", "付替河川", "付替道路")


def token(title: str, parents: tuple[str, ...] = ()) -> str:
    """報告書の節の題名 → 入れる印。当たらなければ空。parents は上の見出し（近い順）。"""
    t = _bare(title)
    if one := next((w for pat, w in _ONE if re.fullmatch(pat, t)), ""):
        return f"〔設計諸元：{one}〕"
    section = next((name for pat, name, *_ in _SECTIONS if re.fullmatch(pat, t)), "")
    if section not in ("平面計画", "縦断計画", "横断計画"):
        return f"〔設計諸元：{section}〕" if section else ""
    place = next((p for up in parents for p in _PLACES if p in _bare(up)), "")
    return f"〔設計諸元：{place}＋{section}〕" if place else f"〔設計諸元：{section}〕"


def add_rows(project: Path, items: list[Item], led: dict | None = None) -> list[str]:
    """下書きの印で使う節の行が一覧になければ、項目の名前だけの行を足す。足した節の名前を返す。"""
    from . import tables
    led = led or {}
    river = bool(_RIVER.search(str(led.get("業務名") or "") + str(led.get("業務内容") or "")))
    known = {name: (std, riv) for _, name, std, riv in _SECTIONS}
    added = []
    for t in sorted(tables.find(project), key=lambda t: "＋" in t):          # 節の全部の行を先に足す
        m = TOKEN_RE.fullmatch(t)
        for g in re.split(r"[、,]", (m.group(1) or "") if m else ""):
            words = [w.strip() for w in re.split(r"[＋+]", g) if w.strip()]
            section = next((w for w in words if w in known), "")
            rest = [w for w in words if w != section]
            if not section or len(rest) > 1 or pick(items, g):
                continue
            std, riv = known[section]
            names = [n for n in std if rest and rest[0] in n]          # 「遮水壁＋遮水壁の幅」は項目で絞る印。「交差点＋縦断計画」は箇所
            place = rest[0] if rest and not names else ""
            items += [Item(place, section, n) for n in names or (riv if river and riv and not place else std)]
            added.append(g.strip())
    return added


# ---- 確かめ ----

def check(items: list[Item], today: date | None = None) -> list[str]:
    today = today or date.today()
    notes: list[str] = []
    rows = list(enumerate(items, 1))
    done = [(n, x) for n, x in rows if x.value]

    def tell(text: str, nums: list[int]) -> None:
        if nums:
            notes.append(f"{text}：No.{_more([str(n) for n in nums])}")
    bad = [(n, x) for n, x in rows if x.result == NG]
    tell("規定値を満たさない採用値で、決めた理由が空欄です", [n for n, x in bad if not x.reason])
    tell("規定値を満たさない採用値で、監督職員との協議日が空欄です（特例値などを使うときの扱いを技術者が確かめる）", [n for n, x in bad if not x.day])
    tell("採用値が空欄です（今回の設計に要らない項目は行を消す）", [n for n, x in rows if not x.value])
    tell("節か項目が空欄です", [n for n, x in rows if not x.section or not x.name])
    tell(f"比較の記号が読めません（{'／'.join(SIGNS)}）", [n for n, x in rows if x.sign and not x.compared.mark])
    tell("比較の記号がありますが、採用値か規定値を数字として読めません（単位は「単位」の列に書く。範囲は 2.0〜5.0 のように書く）",
         [n for n, x in done if x.compared.mark and not x.result])
    tell("規定値が数字ですが、比較の記号が空欄です（≧・≦ などを選ぶと大小を比べる）", [n for n, x in done if not x.sign and _number(x.limit) is not None])
    tell("適用基準も決めた理由も空欄です", [n for n, x in done if not x.basis and not x.reason])
    tell("協議日が読めないか、今日より後の日付です（YYYY-MM-DD で書く）", [n for n, x in rows if x.day and ((d := _date(x.day)) is None or d > today)])
    same: dict[tuple, list[tuple[int, Item]]] = defaultdict(list)
    for n, x in done:
        if x.name:
            same[(_flat(x.place), _flat(x.name))].append((n, x))
    tell("箇所と項目が同じで、採用値が違います（どちらが正しいか、図面・計算書で確かめる）",
         [n for v in same.values() if len({(_number(x.value) if _number(x.value) is not None else _flat(x.value), _flat(x.unit)) for _, x in v}) > 1 for n, _ in v])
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
    ws.title = "設計諸元"
    ws["A1"], ws["A2"] = "設計諸元の一覧" + ("（下書き）" if draft else ""), f"業務名：{name}"
    ws["A3"] = "値は技術者が決めたもの。比較は採用値と規定値の大小だけで、基準の当てはめが正しいかは照査技術者が確かめる。"
    ws["A1"].font = Font(bold=True, size=14)
    heads = ("No.", *COLUMNS[:7], "規定値との比較", *COLUMNS[7:])
    for c, (h, w) in enumerate(zip(heads, (5, 14, 16, 24, 16, 7, 14, 9, 14, 40, 26, 22, 12, 20)), 1):
        cell = ws.cell(4, c, h)
        cell.font, cell.fill, cell.border, cell.alignment = Font(bold=True), head, box, wrap
        ws.column_dimensions[get_column_letter(c)].width = w
    for r, x in enumerate(items, 5):
        for c, v in enumerate((r - 4, *x.row()[:7], x.result, *x.row()[7:]), 1):
            cell = ws.cell(r, c, v)
            if isinstance(v, str):
                cell.data_type = "s"          # 「=」で始まる文字を式にしない
            cell.border, cell.alignment = box, wrap
            if not x.value or x.result == NG:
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
    added = add_rows(project, items, led)
    if added or not f.is_file():
        write_list(f, items)
    if not any(x.value for x in items):
        return Result(None, items, added)
    bad = [str(n) for n, x in enumerate(items, 1) if not x.value or x.result == NG and not x.reason]
    if not draft and bad:
        raise SpecError(f"採用値が空欄か、規定値を満たさないのに理由のない行（No.{_more(bad)}）があるため、下書き表示を外せません")
    return Result(write_excel(items, project / "output" / OUT_NAME, led.get("業務名") or "", draft), items, added, check(items))
