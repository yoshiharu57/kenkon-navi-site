"""環境配慮・維持管理への配慮の検討の記録（python -m kenkon eco、画面の「環境配慮・維持管理の検討一覧を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）設計業務等 共通編（原本 p.3-1-27〜28）
- 第1212条 環境配慮の条件
  1. 循環型社会形成推進基本法に基づき、エコマテリアル（自然素材、リサイクル資材等）の使用をはじめ、
     現場発生材の積極的な利活用を検討し、監督職員と協議のうえ設計に反映させる。
  2. グリーン購入法に基づき、物品使用の検討にあたっては環境物品等の採用を推進する。特定調達品目の
     調達に係る設計では、原則として判断の基準を満たすものが調達されるように設計する。
  3. 建設リサイクル法に基づき、再生資源の十分な利用及び廃棄物の減量を図るなど適切な設計を行う。
  4. 「建設汚泥の再生利用に関するガイドライン」（平成18年6月）の趣旨に配慮した設計を行う。
- 第1213条 維持管理への配慮
  1. 各技術基準に基づき、維持管理の方法、容易さ等を考慮し設計を行う。

- 元データは drafts/環境配慮・維持管理の検討.csv（画面の「編集」で直す）。なければ上の5項目で作る。
  技術者が足した行・書いた記録は書き換えない。
- 検討の内容・設計への反映・対象外の理由・協議日・報告書の記載箇所は技術者が書く。プログラムは書き漏れ、
  協議の記録の抜け（第1212条第1項）、報告書・設計業務成果概要書の下書きに言葉があるかを知らせるだけ。
  何を採用するか、対象外とするかの判断は技術者が行う。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

LIST_NAME = "環境配慮・維持管理の検討.csv"     # drafts/ に置く
OUT_NAME = "環境配慮・維持管理の検討一覧.xlsx"
COLUMNS = ("項目", "根拠", "検討の内容", "設計への反映", "対象外の理由", "協議日", "協議の記録", "報告書の記載箇所", "備考")
SPEC = "栃木県 業務委託共通仕様書（令和2年度版）"
BASIS = f"{SPEC} 第1212条・第1213条"
DONE, OUT, WAIT, TODO = "検討済み", "対象外", "協議待ち", "未検討"


@dataclass(frozen=True)
class Topic:
    name: str
    basis: str
    words: tuple[str, ...]       # 報告書・概要書の下書きで探す言葉（どれか1つ）
    consult: bool = False        # 監督職員と協議のうえ反映する（第1212条第1項）


TOPICS = (
    Topic("エコマテリアル（自然素材・リサイクル資材等）の使用と現場発生材の利活用", "第1212条第1項",
          ("エコマテリアル", "現場発生材", "発生土", "リサイクル資材", "自然素材"), True),
    Topic("環境物品等の採用（グリーン購入法の特定調達品目は判断の基準を満たすもの）", "第1212条第2項",
          ("グリーン購入", "環境物品", "特定調達")),
    Topic("再生資源の利用と廃棄物の減量（建設リサイクル法）", "第1212条第3項",
          ("再生資源", "建設リサイクル", "再資源化", "再生材", "廃棄物の減量", "リサイクル")),
    Topic("建設汚泥の再生利用に関するガイドライン（平成18年6月）の趣旨への配慮", "第1212条第4項",
          ("建設汚泥",)),
    Topic("維持管理の方法・容易さ等の考慮", "第1213条第1項",
          ("維持管理",)),
)
_BY_NAME = {t.name: t for t in TOPICS}
_BY_BASIS = {t.basis: t for t in TOPICS}


class EcoError(ValueError):
    pass


@dataclass
class Item:
    name: str
    basis: str = ""
    study: str = ""
    reflect: str = ""
    excluded: str = ""
    consulted: str = ""
    record: str = ""
    where: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.name, self.basis, self.study, self.reflect, self.excluded, self.consulted, self.record,
                self.where, self.note]

    @property
    def topic(self) -> Topic | None:
        return _BY_NAME.get(self.name) or _BY_BASIS.get(self.basis.strip())

    @property
    def state(self) -> str:
        if self.excluded and not self.study:
            return OUT
        if not self.study:
            return TODO
        t = self.topic
        if t and t.consult and self.reflect and not self.consulted:
            return WAIT
        return DONE


@dataclass
class Result:
    path: Path
    items: list[Item]
    created: bool
    notes: list[str] = field(default_factory=list)
    found: dict[str, list[str]] = field(default_factory=dict)   # 項目 → 言葉があった下書き
    drafts: list[Path] = field(default_factory=list)

    @property
    def open_items(self) -> list[Item]:
        return [x for x in self.items if x.state in (TODO, WAIT)]


def is_design(led) -> bool:
    return str(led.get("業務区分") or "") in ("設計", "")


def _day(text: str) -> date | None:
    t = text.strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_list(path: Path) -> list[Item]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if r.get(COLUMNS[0]):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for x in items:
            w.writerow(x.row())


def report_drafts(project: Path) -> list[Path]:
    """言葉を探す下書き：報告書の章と設計業務成果概要書。"""
    d = Path(project) / "drafts"
    if not d.is_dir():
        return []
    return sorted(f for f in d.glob("*.md") if f.name.startswith("報告書") or "概要書" in f.name)


def _flat(text: str) -> str:
    return re.sub(r"\s", "", text)


def find_words(items: list[Item], drafts: list[Path]) -> dict[str, list[str]]:
    from .report import without_method, written   # ひな形の [要確認：…] の言葉は書いたものに数えない
    texts = [(f.name, _flat(written(without_method(f.read_text(encoding="utf-8", errors="replace"))))) for f in drafts]
    out = {}
    for x in items:
        t = x.topic
        if t:
            out[x.name] = [n for n, s in texts if any(w in s for w in t.words)]
    return out


def check(items: list[Item], found: dict[str, list[str]], has_drafts: bool) -> list[str]:
    notes = []
    names = {x.name for x in items}
    for t in TOPICS:
        if t.name not in names and not any(x.basis.strip() == t.basis for x in items):
            notes.append(f"一覧に「{t.name}」（{t.basis}）の行がありません。対象外のときも行を残して対象外の理由を書いてください")
    for x in items:
        w = x.name
        if x.study and x.excluded:
            notes.append(f"{w}: 検討の内容と対象外の理由の両方が書かれています。どちらかにしてください")
        if x.consulted and _day(x.consulted) is None:
            notes.append(f"{w}: 協議日は YYYY-MM-DD で書いてください（{x.consulted}）")
        if x.consulted and not x.record:
            notes.append(f"{w}: 協議の記録（打合せ記録簿の回など）が空欄です")
        if "要確認" in " ".join(x.row()):
            notes.append(f"{w}: [要確認] が残っています")
        if x.state == WAIT:
            notes.append(f"{w}: 設計に反映する内容がありますが、協議日がありません。監督職員と協議のうえ設計に反映させてください（{SPEC} 第1212条第1項）")
        if x.state == DONE and not x.where:
            notes.append(f"{w}: 報告書の記載箇所（章・節）が空欄です")
        if x.state == DONE and has_drafts and x.name in found and not found[x.name]:
            t = x.topic
            notes.append(f"{w}: 報告書・設計業務成果概要書の下書きに「{'」「'.join(t.words[:3])}」などの言葉が見当たりません（言葉の有無だけを見ています）")
    left = [x for x in items if x.state == TODO]
    if left:
        notes.append(f"検討の内容も対象外の理由も書かれていない項目が {len(left)}件 あります（{BASIS}）")
    return notes


_HEAD = PatternFill("solid", fgColor="14305A")
_OPEN = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text) if text else None
    return wareki(d) if d else text


def write_excel(res: Result, led, out: Path, draft: bool = True) -> Path:
    items = res.items
    wb = Workbook()
    ws = wb.active
    ws.title = "環境配慮・維持管理"
    ws["A1"] = f"{led.get('業務名') or ''}　環境配慮・維持管理への配慮の検討一覧"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    left = len(res.open_items)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　全{len(items)}件（未検討・協議待ち {left}件）。" \
        f"検討の内容と採否は技術者が書く（{BASIS}）"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    heads = [("No.", 5), ("項目", 32), ("根拠", 13), ("検討の内容", 32), ("設計への反映", 24), ("対象外の理由", 20),
             ("協議日", 15), ("協議の記録", 16), ("状態", 9), ("報告書の記載箇所", 16), ("下書きの言葉", 10), ("備考", 18)]
    for c, (h, wd) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = wd
    for n, x in enumerate(items, 1):
        hit = res.found.get(x.name)
        mark = "" if hit is None or not res.drafts else ("あり" if hit else "なし")
        vals = [n, x.name, x.basis, x.study, x.reflect, x.excluded, _w(x.consulted), x.record, x.state, x.where, mark, x.note]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if x.state in (TODO, WAIT):
            ws.cell(row=4 + n, column=9).fill = _OPEN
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
        for r, t in enumerate(res.notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    if not is_design(led):
        raise EcoError("環境配慮・維持管理の検討一覧は設計業務のものです（共通仕様書 第1212条・第1213条）")
    path = project / "drafts" / LIST_NAME
    created = not path.exists()
    items = read_list(path) if not created else [Item(t.name, t.basis) for t in TOPICS]
    if created:
        write_list(path, items)
    drafts = report_drafts(project)
    found = find_words(items, drafts)
    res = Result(project / "output" / OUT_NAME, items, created, [], found, drafts)
    res.notes = check(items, found, bool(drafts))
    write_excel(res, led, res.path, draft)
    return res


def open_count(project: Path) -> int | None:
    """未検討・協議待ちの件数。一覧がなければ None。"""
    path = Path(project) / "drafts" / LIST_NAME
    if not path.exists():
        return None
    try:
        return sum(1 for x in read_list(path) if x.state in (TODO, WAIT))
    except (OSError, UnicodeDecodeError, csv.Error, ValueError):
        return None
