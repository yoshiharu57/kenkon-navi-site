"""照査チェックリスト（Excel）を作る。

standards/company/checklist.yaml の標準項目から、業務区分に合う項目を選び、機械的に確かめられる
項目には自動チェックの結果を入れる。照査結果（○／×／－）・指摘事項・対応の欄は照査技術者が記入する。
照査の合否はプログラムもAIも判断しない。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from . import basis as basis_mod, stdyaml
from . import bridge as bridge_mod
from . import env as env_mod
from . import ledger as ledger_mod
from . import meeting_items
from . import photobook as photobook_mod
from . import quantity as quantity_mod

ROOT = Path(__file__).resolve().parent.parent
MASTER_FILE = ROOT / "standards" / "company" / "checklist.yaml"
EXTRA_NAME = "drafts/照査項目_追加.yaml"
CHECKLIST_NAME = "照査チェックリスト.xlsx"
REVIEW_DIR = "review"   # 照査技術者が記入した照査チェックリストを入れるフォルダ
FOOTER = ("照査技術者 所見", "照査技術者 署名・日付", "主任技術者 確認・日付")
HEAD_ROW = 8

OK, NG, NONE, INFO = "指摘なし", "指摘あり", "対象なし", "参考"


@dataclass
class Auto:
    status: str
    details: list[str] = field(default_factory=list)

    @property
    def label(self) -> str:
        return f"{self.status}（{len(self.details)}件）" if self.status == NG else self.status


@dataclass
class Entry:
    stage: str
    item: str
    content: str
    basis: str
    auto_key: str = ""
    auto: Auto | None = None
    extra: bool = False


class ChecklistError(ValueError):
    pass


# ---- 照査技術者の記入（作り直しても引き継ぐ） ----

@dataclass
class Filled:
    """照査チェックリストに照査技術者が記入した内容。キーは (段階, 照査項目)。"""
    source: Path
    rows: dict[tuple[str, str], tuple] = field(default_factory=dict)   # (照査結果, 指摘事項, 対応・確認日)
    footer: dict[str, object] = field(default_factory=dict)
    info: dict[str, str] = field(default_factory=dict)
    order: list[tuple[str, str]] = field(default_factory=list)          # 記載順（記入のない行も含む）


def filled_source(project: Path) -> Path | None:
    """記入済みの照査チェックリスト：review/ の最も新しい .xlsx、なければ output/ のもの。"""
    review = project / REVIEW_DIR
    if review.is_dir():
        files = [f for f in review.glob("*.xlsx") if not f.name.startswith(("~$", "."))]
        if files:
            return max(files, key=lambda f: f.stat().st_mtime)
    out = project / "output" / CHECKLIST_NAME
    return out if out.exists() else None


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def read_filled(path: Path) -> Filled:
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        raise ChecklistError(f"{path.name} を読み込めません（{type(e).__name__}）") from None
    if "照査チェックリスト" not in wb.sheetnames:
        raise ChecklistError(f"{path.name} に「照査チェックリスト」シートがありません")
    ws = wb["照査チェックリスト"]
    head = next((r for r in range(1, 30) if ws.cell(row=r, column=3).value == "照査項目"), None)
    if head is None:
        raise ChecklistError(f"{path.name}: 見出しの行（照査項目）が見つかりません")
    f = Filled(path)
    for r in range(3, head):
        for c in (2, 6):
            k = ws.cell(row=r, column=c).value
            if isinstance(k, str) and k:
                f.info[k] = str(ws.cell(row=r, column=c + 1).value or "")
    for r in range(head + 1, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        if label in FOOTER:
            f.footer[label] = ws.cell(row=r, column=3).value
            continue
        stage, item = ws.cell(row=r, column=2).value, ws.cell(row=r, column=3).value
        if not stage or not item:
            continue
        key = (str(stage), str(item))
        f.order.append(key)
        vals = tuple(ws.cell(row=r, column=c).value for c in (8, 9, 10))
        if not all(_blank(v) for v in vals):
            f.rows[key] = vals
    return f


def load_master(path: Path = MASTER_FILE) -> tuple[str, list[dict]]:
    doc = stdyaml.read(path)
    return str(doc.get("版", "")), list(doc.get("項目") or [])


def _entries(raw: list[dict], kind: str, where: str, extra: bool = False) -> list[Entry]:
    out = []
    for n, r in enumerate(raw, 1):
        if not isinstance(r, dict):
            raise ChecklistError(f"{where} {n}番目: 「段階」「項目」「確認内容」「根拠」をもつ形式で書いてください")
        kinds = r.get("区分")
        if kinds and kind not in ([kinds] if isinstance(kinds, str) else kinds):
            continue
        for key in ("段階", "項目", "確認内容"):
            if not r.get(key):
                raise ChecklistError(f"{where} {n}番目: 「{key}」がありません")
        out.append(Entry(str(r["段階"]), str(r["項目"]), str(r["確認内容"]), str(r.get("根拠") or ""),
                         str(r.get("自動") or ""), extra=extra))
    return out


# ---- 自動チェック ----

_PLAN_ITEMS = [
    ("業務概要", ("業務概要",)), ("実施方針", ("実施方針",)), ("業務工程", ("業務工程", "工程")),
    ("業務組織計画", ("業務組織", "組織計画")), ("打合せ計画", ("打合せ計画", "打ち合わせ計画")),
    ("成果品の品質を確保するための計画", ("品質",)), ("成果品の内容、部数", ("成果品",)),
    ("使用する主な図書及び基準", ("図書", "基準")), ("連絡体制（緊急時含む）", ("連絡体制",)),
    ("使用する主な機器", ("機器",)), ("その他", ("その他",)),
    ("個人情報の取扱い（第1131条）", ("個人情報",)), ("安全等の確保（第1132条）", ("安全",)),
    ("行政情報流出防止対策（第1136条）", ("流出",)),
]


class _Context:
    def __init__(self, project: Path, led: ledger_mod.Ledger, documents: list[tuple[str, str]], findings: list):
        self.project, self.led, self.documents, self.findings = project, led, documents, findings
        self._insp = None
        self._insp_error = None

    def docs(self, *words: str) -> list[tuple[str, str]]:
        # 報告書の章の下書き・Word（「報告書_第8章_現地踏査.md」「報告書_第1章_設計概要書.md」）は、名前の言葉の書類そのものではない
        from .meeting_items import is_report_chapter
        return [(n, t) for n, t in self.documents if any(w in Path(n).name for w in words) and not is_report_chapter(n)]

    def by_kind(self, *kinds: str) -> Auto:
        hits = [f for f in self.findings if f.kind in kinds]
        return Auto(NG, [f"{f.file} {f.line or '-'}行: {f.message}" for f in hits]) if hits else Auto(OK)

    def inspections(self):
        """[(ファイル名, 点検データ)] と、読めなかったときの指摘の一覧。橋ごとに1ファイル（bridge/*.yaml）。"""
        if self._insp is None:
            self._insp, self._insp_error = [], []
            files = bridge_mod.data_files(self.project)
            if not files:
                self._insp_error.append("bridge/ に点検データ（*.yaml）がありません")
            for path in files:
                try:
                    self._insp.append((path.name, bridge_mod.load(path)))
                except Exception as e:  # 書き方の誤りは指摘として返す
                    self._insp_error.append(f"bridge/{path.name} を読み込めません: {e}")
        return self._insp, self._insp_error

    def _label(self, name: str, insp) -> str:
        """複数の橋があるときは指摘の頭に橋梁名をつける。"""
        if len(self._insp or []) <= 1:
            return ""
        return f"{insp.bridge.get('橋梁名') or name}："

    def bridge_warnings(self, *patterns: str) -> Auto:
        items, errs = self.inspections()
        hits = list(errs)
        for name, insp in items:
            hits += [self._label(name, insp) + w for w in insp.warnings if any(re.search(p, w) for p in patterns)]
        return Auto(NG, hits) if hits else Auto(OK)


def _ledger(c: _Context) -> Auto:
    hits = [str(i) for i in c.led.issues if not i.item.startswith("体制")]
    return Auto(NG, hits) if hits else Auto(OK)


def _team(c: _Context) -> Auto:
    team = c.led.get("体制") or {}
    hits = [str(i) for i in c.led.issues if i.item.startswith("体制")]
    for key in ("主任技術者", "照査技術者"):
        if not team.get(key) or str(team.get(key)).startswith("["):
            hits.append(f"{key}が業務台帳に入力されていません")
    if not team.get("担当技術者"):
        hits.append("担当技術者が業務台帳に入力されていません")
    return Auto(NG, hits) if hits else Auto(OK)


def _plan_docs(c: _Context):
    return c.docs("業務計画書", "点検計画書", "調査計画書")


def _plan(c: _Context) -> Auto:
    docs = _plan_docs(c)
    if not docs:
        return Auto(NG, ["業務計画書（drafts/ または output/ の「業務計画書」を含む名前のファイル）が見つかりません"])
    from .report import without_method, written   # ひな形の [要確認：…] の案内の言葉は書いたものに数えない
    text = written("\n".join(without_method(t) for _, t in docs))
    missing = [label for label, words in _PLAN_ITEMS if not any(w in text for w in words)]
    return Auto(NG, [f"記載が見つかりません: {m}" for m in missing]) if missing else Auto(OK)


def _review_plan(c: _Context) -> Auto:
    team = c.led.get("体制") or {}
    if not team.get("照査技術者"):
        return Auto(NONE, ["業務台帳に照査技術者がありません。特記仕様書で照査の定めを確認してください"])
    docs = _plan_docs(c)
    if not docs:
        return Auto(NG, ["業務計画書が見つかりません"])
    from .report import without_method, written
    text = written("\n".join(without_method(t) for _, t in docs))
    hits = []
    if "照査" not in text:
        hits.append("業務計画書に照査計画（照査の時期・項目・方法）の記載が見つかりません")
    name = str(team["照査技術者"])
    if name not in text and "〔照査技術者〕" not in text:
        hits.append(f"業務計画書に照査技術者（{name}）の記載が見つかりません")
    return Auto(NG, hits) if hits else Auto(OK)


def _meetings(c: _Context) -> Auto:
    files = [n for n, _ in c.docs("打合せ")]   # 報告書の章（打合せ記録簿を綴じる章）は docs が除く
    planned = (c.led.get("打合せ") or {}).get("回数") if isinstance(c.led.get("打合せ"), dict) else None
    if not files:
        return Auto(NG, ["打合せ記録（ファイル名に「打合せ」を含む下書き・Word）が見つかりません"])
    details = [f"打合せ記録のファイル: {len(files)}件（{'、'.join(Path(f).name for f in files)}）"]
    ng = False
    if isinstance(planned, int) and len(files) < planned:
        details.append(f"業務台帳の打合せ回数は {planned}回です。残りの回の記録を確認してください")
        ng = True
    path = c.project / "drafts" / meeting_items.LIST_NAME
    if path.exists():
        items = meeting_items.read_list(path)
        left = [i for i in items if i.status in meeting_items.OPEN]
        details.append(f"協議・指示事項 {len(items)}件のうち未処理（未・対応中）{len(left)}件（drafts/{meeting_items.LIST_NAME}）")
        details += [f"  {i.meeting} No.{i.no}：{i.text[:40]}（{i.status}）" for i in left[:5]]
        ng = ng or bool(left)
    elif meeting_items.minutes(c.project):
        details.append("協議・指示事項の処理一覧がまだありません（「打合せの協議・指示事項の処理一覧を作る」）")
    return Auto(NG if ng else INFO, details)


def _standards(c: _Context) -> Auto:
    items = c.led.get("適用基準") or []
    if not items:
        return Auto(NG, ["業務台帳に適用基準がありません"])
    hits = [f"版（年月・年度）が書かれていません: {s}" for s in items
            if not basis_mod.VERSION.search(str(s))]
    return Auto(NG, hits) if hits else Auto(OK)


def _survey(c: _Context) -> Auto:
    hits = []
    if not c.docs("踏査"):
        hits.append("現地踏査報告書（ファイル名に「踏査」を含むもの）が見つかりません")
    photos = photobook_mod.image_files(c.project / "photos")
    if not photos:
        hits.append("photos/ に写真がありません")
    return Auto(NG, hits) if hits else Auto(OK, [f"写真 {len(photos)}枚"])


def _quantity_basis(c: _Context) -> Auto:
    files = quantity_mod.data_files(c.project)
    if not files:
        return Auto(NG, ["数量計算データ（quantities/*.yaml）がありません"])
    hits = []
    for y in files:
        try:
            _, items = quantity_mod.load(y)
        except Exception as e:
            hits.append(f"{y.name}: 計算できません: {e}")
            continue
        for it in items:
            if re.search(r"\[要確認|\[__\]", it.basis):
                hits.append(f"{y.name} {it.category}／{it.kind}: 根拠が未確定です（{it.basis}）")
            for r in it.rows:
                if "[要確認" in r.note:
                    hits.append(f"{y.name} {it.category}／{it.kind} {r.name}: {r.note}")
    return Auto(NG, hits) if hits else Auto(OK)


def quantity_totals(project: Path) -> list[tuple[str, str, quantity_mod.Decimal, str]]:
    """(ファイル名, 種別, 数量, 単位) の一覧。計算できないファイルは除く。"""
    out = []
    for y in quantity_mod.data_files(project):
        try:
            _, items = quantity_mod.load(y)
        except Exception:
            continue
        out += [(y.name, it.kind, it.total, it.unit) for it in items]
    return out


def _quantity_in_docs(c: _Context) -> Auto:
    totals = quantity_totals(c.project)
    if not totals:
        return Auto(NONE, ["計算できる数量計算データがありません"])
    hits = []
    for name, text in c.documents:
        if "数量計算書" in name:
            continue
        for no, line in enumerate(text.splitlines(), 1):
            for src, kind, total, unit in totals:
                if kind not in line:
                    continue
                nums = re.findall(rf"([\d,]+(?:\.\d+)?)\s*{re.escape(unit)}(?![\w²³])", line)
                vals = {quantity_mod.Decimal(n.replace(",", "")) for n in nums}
                if vals and total not in vals:
                    hits.append(f"{name} {no}行: 「{kind}」が {', '.join(nums)}{unit}（数量計算書 {src}: {total}{unit}）")
    return Auto(NG, hits) if hits else Auto(OK)


_DELIVERABLES = [("設計業務成果概要書", ("概要",)), ("設計計算書", ("計算書",)), ("設計図面", ("図面", "図")),
                 ("数量計算書", ("数量計算",)), ("概算工事費", ("工事費",)), ("施工計画書", ("施工計画",)),
                 ("現地踏査結果", ("踏査",))]


def _deliverables(c: _Context) -> Auto:
    names = [p.name for d in ("drafts", "output") if (c.project / d).is_dir() for p in (c.project / d).iterdir()
             if p.suffix.lower() != ".csv"]      # 記録の表（概算工事費.csv など）は成果そのものではない
    missing = [label for label, words in _DELIVERABLES if not any(w in n for n in names for w in words)]
    details = [f"drafts/・output/ に見当たりません: {m}（特記仕様書で求められているか確認）" for m in missing]
    return Auto(INFO, details or ["第1211条の7項目に当たるファイルがそろっています"])


SUMMARY_ITEMS = ("設計条件", "特に考慮した事項", "コントロールポイント", "検討内容", "施工性", "経済性",
                 "耐久性", "維持管理", "美観", "環境")


def _summary(c: _Context) -> Auto:
    docs = c.docs("成果概要書", "概要書")
    if not docs:
        return Auto(NG, ["設計業務成果概要書（drafts/ または output/ の「概要書」を含む名前のファイル）が見つかりません"])
    text = "\n".join(t for _, t in docs)
    # 見出しは「## 2 設計条件」（下書き）や「2 設計条件」（Word の段落）の形。番号と記号を外して行の始まりで見る
    heads = [re.sub(r"^[#\s\d０-９.．、)）(（]+", "", ln) for ln in text.splitlines()]
    missing = [w for w in SUMMARY_ITEMS if not any(h.startswith(w) for h in heads)]
    hits = [f"見出しが見つかりません: {m}" for m in missing]
    pending = len(re.findall(r"\[要確認[^\]]*\]", text))
    if pending:
        hits.append(f"[要確認] が {pending}件 残っています")
    return Auto(NG, hits) if hits else Auto(OK, [f"第1211条第1号の{len(SUMMARY_ITEMS)}項目の見出しがあります（内容は照査技術者が確認）"])


def _premise(c: _Context) -> Auto:
    return c.bridge_warnings("前提")


def _photobook(c: _Context) -> Auto:
    photos_dir = c.project / "photos"
    files = photobook_mod.image_files(photos_dir)
    if not files:
        return Auto(NONE, ["photos/ に写真がありません"])
    path = photos_dir / photobook_mod.LIST_NAME
    if not path.exists():
        return Auto(NG, [f"写真一覧（photos/{photobook_mod.LIST_NAME}）がありません。写真台帳を作ると一覧ができます"])
    try:
        listed = photobook_mod.read_list(path)
    except Exception as e:
        return Auto(NG, [f"写真一覧を読み込めません: {e}"])
    hits = []
    names = {p.file for p in listed}
    hits += [f"写真一覧にない写真: {f}" for f in files if f not in names]
    listed = [p for p in listed if not p.skip]      # 「台帳に入れない」写真は、説明・番号を求めない
    for p in listed:
        label = f"写真{p.number or '?'}（{p.file}）"
        if p.file not in files:
            hits.append(f"{label}: 写真が photos/ にありません")
        if not p.text:
            hits.append(f"{label}: 説明が空です")
        if not p.date:
            hits.append(f"{label}: 撮影日が空です")
    nums = [p.number for p in listed if p.number]
    hits += [f"写真番号が重複しています: {n}" for n in sorted({n for n in nums if nums.count(n) > 1})]
    if not (c.project / "output" / photobook_mod.OUT_NAME).exists():
        hits.append(f"output/{photobook_mod.OUT_NAME} がありません（写真台帳を作る）")
    return Auto(NG, hits) if hits else Auto(OK, [f"写真 {len(listed)}枚"])


def _review_report(c: _Context) -> Auto:
    reports = sorted((c.project / "output").glob("照査報告書*.docx")) if (c.project / "output").is_dir() else []
    if not reports:
        return Auto(NG, ["output/ に照査報告書がありません（照査チェックリストの記入後に「照査報告書を作る」）"])
    return Auto(OK, [r.name for r in reports])


def _records(c: _Context) -> Auto:
    return c.bridge_warnings("写真", "状態の記録", "構成要素「")


def _progress(c: _Context) -> Auto:
    return c.bridge_warnings("進行")


def _evaluation(c: _Context) -> Auto:
    return c.bridge_warnings("技術的な評価（案）の根拠", "伸縮装置", "フェールセーフ", "「その他」")


def _events(c: _Context) -> Auto:
    return c.bridge_warnings("特定事象")


def _soundness(c: _Context) -> Auto:
    return c.bridge_warnings("区分（案）")


def _final(c: _Context) -> Auto:
    items, errs = c.inspections()
    hits, oks = list(errs), []
    for name, insp in items:
        f = insp.final or {}
        missing = [k for k in ("健全性の診断の区分", "確定者", "確定日") if not f.get(k)]
        if missing:
            hits.append(c._label(name, insp) + f"診断（技術者記入）の未記入: {'、'.join(missing)}（技術者が記入する。AIは記入しない）")
        else:
            oks.append(c._label(name, insp) + f"確定: {f.get('健全性の診断の区分')}（{f.get('確定者')}、{f.get('確定日')}）")
    return Auto(NG, hits) if hits else Auto(OK, oks)


def _form1(c: _Context) -> Auto:
    return c.bridge_warnings("様式1", "架設年度")


def _seasons(c: _Context) -> Auto:
    path = c.project / "env" / "observations.csv"
    if not path.exists():
        return Auto(NG, ["env/observations.csv がありません"])
    try:
        records, _ = env_mod.load_observations(path)
    except Exception as e:
        return Auto(NG, [str(e)])
    counts: dict[str, int] = {}
    for r in records:
        counts[r.season or "（空欄）"] = counts.get(r.season or "（空欄）", 0) + 1
    details = [f"{s}: {n}件" for s, n in counts.items()]
    if "（空欄）" in counts:
        return Auto(NG, ["調査時期が空欄の記録があります"] + details)
    return Auto(INFO, details or ["記録がありません"])


def _species(c: _Context) -> Auto:
    path = c.project / "env" / "observations.csv"
    if not path.exists():
        return Auto(NG, ["env/observations.csv がありません"])
    try:
        records, notes = env_mod.load_observations(path)
    except Exception as e:
        return Auto(NG, [str(e)])
    no_sci = sorted({r.name for r in records if not r.sci})
    hits = [n for n in notes if "除外" in n] + ([f"学名が空欄の種: {'、'.join(no_sci)}"] if no_sci else [])
    fixed = [n for n in notes if "そろえました" in n]
    return Auto(NG, hits + fixed) if hits else Auto(OK, fixed)


def _redlist(c: _Context) -> Auto:
    rl = env_mod.load_redlist()
    if not rl:
        return Auto(NG, ["重要種リスト（standards/environment/redlist.csv）が未登録のため、照合していません。管理者に登録を依頼してください"])
    unsure = [k for k, r in rl.items() if any("要確認" in str(v) for v in r.values())]
    if unsure:
        return Auto(NG, [f"[要確認] が残っている種: {'、'.join(unsure[:20])}"])
    msg = [f"登録 {len(rl)}種"]
    src = env_mod.REDLIST_FILE.with_name("redlist_出典.md")
    if src.exists():
        made = next((ln.strip("- ") for ln in src.read_text(encoding="utf-8").splitlines() if ln.startswith("- 作成日")), "")
        msg.append(f"出典：栃木県版レッドリスト（第4次／2023年版）。{made}。環境省RLは栃木県版の掲載種のみのため、"
                   "特記仕様書で指定された他のリストとの照合は別に確認する")
    return Auto(OK, msg)


def _draft_mark(c: _Context) -> Auto:
    from docx import Document
    from .docx_writer import DRAFT_MARK
    files = sorted((c.project / "output").glob("*.docx")) if (c.project / "output").is_dir() else []
    if not files:
        return Auto(NONE, ["output/ にWordがありません"])
    marked = []
    for p in files:
        try:
            doc = Document(str(p))
        except Exception:
            continue
        parts = [s.header for s in doc.sections] + [doc]
        if any(DRAFT_MARK[:6] in para.text for part in parts for para in part.paragraphs):
            marked.append(p.name)
    if marked:
        return Auto(INFO, [f"下書き表示あり（提出前に技術者の確認が必要）: {n}" for n in marked])
    return Auto(OK)


AUTO_CHECKS = {
    "台帳": _ledger, "体制": _team, "計画書": _plan, "照査計画": _review_plan, "打合せ": _meetings, "概要書": _summary,
    "適用基準": _standards, "現地踏査": _survey, "数量根拠": _quantity_basis, "数量と書類": _quantity_in_docs,
    "成果品構成": _deliverables,
    "点検の前提": _premise, "点検記録": _records, "変状の進行": _progress, "技術的な評価": _evaluation,
    "特定事象": _events, "区分": _soundness, "診断の確定": _final, "様式1": _form1,
    "調査時期": _seasons, "確認種": _species, "重要種リスト": _redlist, "写真台帳": _photobook, "照査報告書": _review_report,
    "書類と台帳": lambda c: c.by_kind("台帳との不一致"),
    "記録と本文": lambda c: c.by_kind("値の食い違い"),
    "未確定": lambda c: c.by_kind("確認待ち"),
    "用語": lambda c: c.by_kind("用語", "表記ゆれ"),
    "下書き表示": _draft_mark,
}


def entries_for(project: Path, led: ledger_mod.Ledger, master: Path = MASTER_FILE) -> tuple[str, list[Entry]]:
    """業務区分に合う標準項目と、業務ごとの追加項目（drafts/照査項目_追加.yaml）。自動チェックはしない。"""
    version, raw = load_master(master)
    kind = str(led.get("業務区分") or "")
    entries = _entries(raw, kind, master.name)
    extra = project / EXTRA_NAME
    if extra.exists():
        try:
            with extra.open(encoding="utf-8") as f:
                doc = yaml.safe_load(f) or []
        except yaml.YAMLError as e:
            mark = getattr(e, "problem_mark", None)
            at = f"{mark.line + 1}行目付近" if mark else ""
            raise ChecklistError(f"{EXTRA_NAME} の書き方に誤りがあります（{at}）。字下げと「:」の後の空白を確認してください") from None
        items = doc.get("項目") if isinstance(doc, dict) else doc
        if not isinstance(items, list):
            raise ChecklistError(f"{EXTRA_NAME} は「- 段階: …」で始まる項目の並びで書いてください")
        entries += _entries(list(items or []), kind, EXTRA_NAME, extra=True)
    return version, entries


def stages(project: Path, led: ledger_mod.Ledger) -> list[str]:
    """照査の段階（照査チェックリストの「段階」。番号順）。"""
    _, entries = entries_for(project, led)
    return sorted(dict.fromkeys(e.stage for e in entries))


def build(project: Path, led: ledger_mod.Ledger, documents: list[tuple[str, str]], findings: list,
          master: Path = MASTER_FILE) -> tuple[str, list[Entry]]:
    version, entries = entries_for(project, led, master)
    ctx = _Context(project, led, documents, findings)
    for e in entries:
        if e.auto_key:
            fn = AUTO_CHECKS.get(e.auto_key)
            if fn is None:
                raise ChecklistError(f"{master.name}: 自動チェック「{e.auto_key}」はありません（使えるもの: {'、'.join(AUTO_CHECKS)}）")
            e.auto = fn(ctx)
    entries.sort(key=lambda e: e.stage)  # 段階の番号順（同じ段階の中は記載順のまま）
    return version, entries


# ---- Excel ----

_THIN = Side(style="thin", color="7F8C9D")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD = PatternFill("solid", fgColor="14305A")
_STAGE = PatternFill("solid", fgColor="EAF1F9")
_NG = PatternFill("solid", fgColor="FDECEA")
_ENTRY = PatternFill("solid", fgColor="FFFBE6")
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_WRAP = Alignment(wrap_text=True, vertical="top")


def write_excel(led: ledger_mod.Ledger, version: str, entries: list[Entry], out_path: Path,
                filled: Filled | None = None) -> Path:
    """照査チェックリストを書く。filled があれば、照査技術者の記入（照査結果・指摘事項・対応、所見・署名欄）を引き継ぐ。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "照査チェックリスト"
    team = led.get("体制") or {}
    ws["A1"] = "照査チェックリスト"
    ws["A1"].font = Font(name="游ゴシック", size=14, bold=True)
    ws["A2"] = "【下書き】自動チェックは機械的に確かめられる範囲だけを示す。照査結果・指摘事項・対応は照査技術者が記入する。"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=True, color="C00000")
    info = [("業務名", led.get("業務名")), ("業務番号", led.get("業務番号")), ("発注者", led.get("発注者")),
            ("業務区分", led.get("業務区分")), ("主任技術者", team.get("主任技術者")),
            ("照査技術者", team.get("照査技術者")), ("作成日", date.today().isoformat()),
            ("標準項目の版", version)]
    for i, (k, v) in enumerate(info):
        r, col = 3 + i // 2, (2, 6)[i % 2]
        ws.cell(row=r, column=col, value=k).font = _B
        ws.cell(row=r, column=col + 1, value=str(v or "")).font = _F
    head_row = HEAD_ROW
    heads = ["No.", "段階", "照査項目", "確認内容", "根拠", "自動チェック", "自動チェックの内容",
             "照査結果\n（○×－）", "指摘事項", "対応・確認日"]
    widths = [5, 14, 18, 44, 30, 16, 50, 10, 30, 18]
    for c, (h, w) in enumerate(zip(heads, widths), 1):
        cell = ws.cell(row=head_row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    used: set[tuple[str, str]] = set()
    dv = DataValidation(type="list", formula1='"○,×,－"', allow_blank=True)
    ws.add_data_validation(dv)
    r = head_row
    for n, e in enumerate(entries, 1):
        r += 1
        a = e.auto
        detail = "\n".join(f"・{d}" for d in a.details[:15]) if a else ""
        if a and len(a.details) > 15:
            detail += f"\n・ほか {len(a.details) - 15}件（「自動チェックの指摘」シート）"
        vals = [n, e.stage, e.item + ("（業務固有）" if e.extra else ""), e.content, e.basis,
                a.label if a else "（目視で確認）", detail, "", "", ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BORDER, _WRAP
        ws.cell(row=r, column=2).fill = _STAGE
        if a and a.status == NG:
            ws.cell(row=r, column=6).fill = _NG
        for c in (8, 9, 10):
            ws.cell(row=r, column=c).fill = _ENTRY
        key = (e.stage, vals[2])
        if filled and key in filled.rows:
            for c, v in zip((8, 9, 10), filled.rows[key]):
                ws.cell(row=r, column=c).value = v
            used.add(key)
        ws.cell(row=r, column=8).alignment = Alignment(horizontal="center", vertical="top")
        dv.add(ws.cell(row=r, column=8))
    r += 2
    for label in FOOTER:
        ws.cell(row=r, column=1, value=label).font = _B
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
        if filled and not _blank(filled.footer.get(label)):
            ws.cell(row=r, column=3, value=filled.footer[label]).alignment = _WRAP
        for c in range(1, 11):
            ws.cell(row=r, column=c).border = _BORDER
        r += 1
    ws.freeze_panes = ws.cell(row=head_row + 1, column=4)
    ws.print_title_rows = f"{head_row}:{head_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws2 = wb.create_sheet("自動チェックの指摘")
    for c, (h, w) in enumerate(zip(["No.", "照査項目", "自動チェック", "内容"], [5, 22, 14, 100]), 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BORDER
        ws2.column_dimensions[cell.column_letter].width = w
    r = 1
    for n, e in enumerate(entries, 1):
        if not e.auto:
            continue
        for d in e.auto.details or [""]:
            r += 1
            for c, v in enumerate([n, e.item, e.auto.status, d], 1):
                cell = ws2.cell(row=r, column=c, value=v)
                cell.font, cell.border, cell.alignment = _F, _BORDER, _WRAP
    ws2.freeze_panes = "A2"

    if filled:
        lost = [(k, v) for k, v in filled.rows.items() if k not in used]
        ws3 = wb.create_sheet("前回の記入")
        ws3["A1"] = (f"照査技術者の記入は {filled.source.name} から引き継いだ（{len(used)}項目）。"
                     + (f"項目がなくなったため引き継げなかった記入 {len(lost)}件を下に残す。" if lost else "引き継げなかった記入はない。"))
        ws3["A1"].font = _B
        for c, (h, w) in enumerate(zip(["段階", "照査項目", "照査結果", "指摘事項", "対応・確認日"], [14, 22, 10, 40, 18]), 1):
            cell = ws3.cell(row=3, column=c, value=h)
            cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BORDER
            ws3.column_dimensions[cell.column_letter].width = w
        for i, ((stage, item), v) in enumerate(lost, 4):
            for c, val in enumerate([stage, item, *v], 1):
                cell = ws3.cell(row=i, column=c, value=val)
                cell.font, cell.border, cell.alignment = _F, _BORDER, _WRAP

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))
    return out_path
