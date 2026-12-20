"""業務計画書の変更の確認（python -m kenkon planchange、画面の「業務計画書の変更を確かめる」）。

栃木県 業務委託共通仕様書（令和2年度版）第1112条第3項：業務計画書の重要な内容を変更する場合は、理由を明確にしたうえ、
その都度監督職員に変更業務計画書を提出しなければならない。

提出した業務計画書の内容（業務台帳の体制・履行期間・業務内容・打合せ・適用基準など）を記録しておき、
いまの業務台帳と比べて変わった項目を一覧にする。
- 業務計画書の提出日（提出書類管理簿）を記録すると、その時点の台帳を drafts/業務計画書_提出時の台帳.json に記録する。
  （提出日を書いたあとで初めて使ったときは、その日の台帳を記録する。提出のあとに台帳を直していたら、このファイルを直す）
- 変更業務計画書を提出したとき、または変わった項目を見て変更業務計画書は不要と判断したときは、
  drafts/変更業務計画書.csv に日付・区分（提出／不要と判断）・変更の内容・理由・判断した人を書く。
  その行の日付の台帳を新しい基準にして、それより後の変更を知らせる。
- 重要な内容の変更か（変更業務計画書が要るか）は技術者が判断する。プログラムは変わった項目を示すだけ。
"""

from __future__ import annotations

import csv
import json
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .forms import wareki

SNAP_NAME = "業務計画書_提出時の台帳.json"   # drafts/ に置く
LIST_NAME = "変更業務計画書.csv"              # drafts/ に置く
OUT_NAME = "業務計画書の変更の確認.xlsx"
COLUMNS = ("日付", "区分", "変更の内容", "理由", "判断した人", "備考")
KINDS = ("提出", "不要と判断")
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1112条第3項"

# 比べる項目と、変わったときに関係する条項
WHY = {
    "主任技術者": "主任技術者は原則として変更できない。やむをえず変更するときは同等以上の技術者とし、発注者の承諾を得る（第1107条第7項）",
    "照査技術者": "照査技術者は原則として変更できない。やむをえず変更するときは同等以上の技術者とし、発注者の承諾を得る（第1108条第3項）",
    "担当技術者": "担当技術者は8名まで、照査技術者を兼ねることはできない（第1109条）",
    "履行期間": "履行期間の変更（第1123条。「履行期間の変更を整理する」）",
    "業務内容": "業務内容の変更（第1121条・第1122条。「業務内容の変更対比表を作る」）",
    "打合せ回数": "打合せの回数（第1111条。特記仕様書又は数量総括表による）",
    "適用基準": "使用する技術基準は事前に監督職員の承諾を得る（第1201条）",
    "情報管理責任者": "情報管理責任者は業務計画書に記載する（第1136条）",
    "契約金額": "変更契約。テクリスの登録内容の変更（第1110条第3項）",
}


class PlanChangeError(ValueError):
    pass


@dataclass
class Record:
    day: str
    kind: str = ""
    what: str = ""
    reason: str = ""
    who: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.day, self.kind, self.what, self.reason, self.who, self.note]


@dataclass
class Diff:
    item: str
    before: str
    now: str

    @property
    def why(self) -> str:
        return WHY.get(self.item, "")


@dataclass
class Result:
    path: Path
    base: dict                  # 比べた基準（日付・区分・内容）
    diffs: list[Diff]
    history: list[dict]
    notes: list[str] = field(default_factory=list)


def contents(led) -> dict[str, str]:
    """業務計画書に書く、業務台帳の主な内容（比べる項目ごとに1つの文字列）。"""
    body = led.get("体制") or {}
    period = led.get("履行期間") or {}
    meet = led.get("打合せ") or {}
    work = []
    for w in led.get("業務内容") or []:
        if isinstance(w, dict) and w.get("項目"):
            qty = "" if w.get("数量") in (None, "") else f" {w.get('数量')}{w.get('単位') or ''}"
            work.append(f"{w['項目']}{qty}")
    staff = body.get("担当技術者") or []
    staff = staff if isinstance(staff, list) else [staff]
    return {
        "業務名": str(led.get("業務名") or ""),
        "業務箇所": str(led.get("業務箇所") or ""),
        "履行期間": f"{period.get('着手') or ''}〜{period.get('完了') or ''}",
        "業務内容": "、".join(work),
        "契約金額": "" if led.get("契約金額") in (None, "") else f"{led.get('契約金額'):,}円"
        if isinstance(led.get("契約金額"), (int, float)) else str(led.get("契約金額")),
        "主任技術者": str(body.get("主任技術者") or ""),
        "照査技術者": str(body.get("照査技術者") or ""),
        "担当技術者": "、".join(sorted(str(s) for s in staff if s)),
        "個人情報管理責任者": str(body.get("個人情報管理責任者") or ""),
        "情報管理責任者": str(body.get("情報管理責任者") or ""),
        "打合せ回数": "" if meet.get("回数") in (None, "") else f"{meet.get('回数')}回",
        "打合せ時期": "、".join(str(x) for x in meet.get("時期") or []),
        "適用基準": "、".join(str(x) for x in led.get("適用基準") or []),
    }


def _day(text: str) -> date | None:
    t = (text or "").strip().replace("/", "-")
    try:
        y, m, d = (int(x) for x in t.split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def read_list(path: Path) -> list[Record]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # Excel で「CSV」保存したもの（Shift_JIS）
        text = raw.decode("cp932")
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if any(r.get(c) for c in COLUMNS):
            out.append(Record(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, recs: list[Record]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:  # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for r in recs:
            w.writerow(r.row())


def load_snaps(project: Path) -> list[dict]:
    path = Path(project) / "drafts" / SNAP_NAME
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        raise PlanChangeError(f"drafts/{SNAP_NAME} を読めません（JSON の書き方を確かめてください）")
    return [s for s in data.get("基準", []) if isinstance(s, dict) and isinstance(s.get("内容"), dict)]


def save_snaps(project: Path, snaps: list[dict]) -> None:
    path = Path(project) / "drafts" / SNAP_NAME
    path.parent.mkdir(parents=True, exist_ok=True)
    note = ("提出した業務計画書・変更業務計画書の時点の業務台帳の内容（建コンナビが記録）。"
            "提出のあとで台帳を直してから記録したときは、「内容」を提出した計画書のとおりに直す。")
    path.write_text(json.dumps({"説明": note, "基準": snaps}, ensure_ascii=False, indent=2), encoding="utf-8")


def compare(before: dict, now: dict) -> list[Diff]:
    """記録した基準にある項目だけを比べる（あとから比べる項目を足しても、古い記録で違いにしない）。"""
    return [Diff(k, before[k], v) for k, v in now.items() if k in before and before[k] != v]


# テクリスの登録内容に当たる項目（変わったら変更時の登録申請。第1110条第3項）
TECRIS_ITEMS = ("業務名", "履行期間", "契約金額", "業務内容", "主任技術者", "照査技術者", "担当技術者")


def tecris_hint(project: Path, led) -> str:
    """提出した業務計画書のあとでテクリスの登録内容に当たる項目が変わり、提出書類管理簿に
    「テクリス登録（変更時）」の行（起算日がその後のもの）がなければ、知らせる文。なければ空。"""
    from . import submittals
    amount = led.get("契約金額")
    if isinstance(amount, (int, float)) and amount < submittals.TECRIS_MIN:
        return ""
    try:
        snaps = load_snaps(project)
    except PlanChangeError:
        return ""
    first = min((s for s in snaps if s.get("区分") == "業務計画書"), key=lambda s: s.get("日付") or "", default=None)
    if not first:
        return ""
    items = [d.item for d in compare(first["内容"], contents(led)) if d.item in TECRIS_ITEMS]
    if not items:
        return ""
    path = Path(project) / "drafts" / submittals.LIST_NAME
    rows = submittals.read_list(path) if path.exists() else []
    if any(r["書類"].startswith(submittals.TECRIS_CHANGE) and (r.get("起算日") or "") >= first["日付"] for r in rows):
        return ""
    return (f"業務計画書（{first['日付']}）のあとにテクリスの登録内容に当たる項目（{'、'.join(items)}）が変わっています。"
            "変更があった日から15日（休日等を除く）以内に変更時の登録申請をする（第1110条第3項）。"
            f"提出書類管理簿に「{submittals.TECRIS_CHANGE}」で始まる行を足し、起算日に変更があった日を書く"
            "（業務完了まで15日に満たなければ省略できる）")


def _key(s: dict) -> str:
    return f"{s.get('区分')}|{s.get('日付')}"


def _plan_submitted(project: Path, led) -> date | None:
    from . import submittals
    it = next((x for x in submittals.items(project, led) if x.name == submittals.PLAN), None)
    return it.submitted if it else None


def latest_diffs(project: Path, led) -> tuple[dict, list[Diff]] | None:
    """記録した基準のうち最新のものと、いまの台帳との違い。基準がなければ None（進み具合・完了検査準備表で使う）。"""
    snaps = load_snaps(project)
    if not snaps:
        return None
    base = max(snaps, key=lambda s: (s.get("日付") or "", s.get("区分") != "業務計画書"))
    return base, compare(base["内容"], contents(led))


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    notes: list[str] = []
    plan_day = _plan_submitted(project, led)
    if not plan_day:
        raise PlanChangeError("業務計画書の提出日が記録されていません。提出書類管理簿（drafts/提出書類管理簿.csv）に"
                              "業務計画書の提出日を書いてから使ってください")
    path = project / "drafts" / LIST_NAME
    if not path.exists():
        write_list(path, [])
    recs = read_list(path)
    snaps = load_snaps(project)
    have = {_key(s) for s in snaps}
    now = contents(led)
    events = [("業務計画書", plan_day, None)]
    for r in recs:
        d = _day(r.day)
        if r.day and d is None:
            notes.append(f"変更業務計画書の記録：日付は YYYY-MM-DD で書いてください（{r.day}）")
            continue
        if not d:
            notes.append(f"変更業務計画書の記録：日付が空欄の行があります（{r.what or r.kind}）")
            continue
        if r.kind not in KINDS:
            notes.append(f"変更業務計画書の記録 {r.day}：区分は {'／'.join(KINDS)} のどちらかにしてください（{r.kind}）")
            continue
        if d < plan_day:
            notes.append(f"変更業務計画書の記録 {r.day}：業務計画書の提出日（{plan_day.isoformat()}）より前です")
        if not r.reason:
            notes.append(f"変更業務計画書の記録 {r.day}：理由が空欄です（変更の理由を明確にする。第1112条第3項）")
        if r.kind == "不要と判断" and not r.who:
            notes.append(f"変更業務計画書の記録 {r.day}：不要と判断した人が空欄です")
        events.append(("変更業務計画書" if r.kind == "提出" else "変更業務計画書は不要と判断", d, r))
    added = 0
    for kind, d, r in events:
        s = {"区分": kind, "日付": d.isoformat()}
        if _key(s) in have:
            continue
        s.update({"記録日": today.isoformat(), "内容": now})
        if r is not None:
            s["変更の内容"] = r.what
        snaps.append(s)
        have.add(_key(s))
        added += 1
        if d < today:
            notes.append(f"{kind}（{d.isoformat()}）の時点の台帳は、{today.isoformat()} の台帳から記録しました。"
                         f"その後に台帳を直していたら、drafts/{SNAP_NAME} の「内容」を提出した計画書のとおりに直してください")
    if added:
        save_snaps(project, snaps)
    base = max(snaps, key=lambda s: (s.get("日付") or "", s.get("区分") != "業務計画書"))
    diffs = compare(base["内容"], now)
    if diffs:
        notes.append(f"{base['区分']}（{base['日付']}）のあとに業務台帳の {len(diffs)}項目が変わっています。"
                     f"重要な内容の変更なら、理由を明確にして変更業務計画書を提出する（{BASIS}）。"
                     f"提出したとき・不要と判断したときは drafts/{LIST_NAME} に書く")
    hint = tecris_hint(project, led)
    if hint:
        notes.append(hint)
    history = sorted(snaps, key=lambda s: s.get("日付") or "")
    out = write_excel(base, diffs, history, recs, notes, led, project / "output" / OUT_NAME, draft)
    return Result(out, base, diffs, history, notes)


_HEAD = PatternFill("solid", fgColor="14305A")
_CHG = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)


def _w(text: str) -> str:
    d = _day(text)
    return wareki(d) if d else (text or "")


def _table(ws, heads, rows, fills=None, top=4):
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=top, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    for n, vals in enumerate(rows, 1):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=top + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
            if fills and n in fills:
                cell.fill = fills[n]
    ws.freeze_panes = ws.cell(row=top + 1, column=1).coordinate
    ws.print_title_rows = f"{top}:{top}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.center.text = "&P / &N"


def write_excel(base: dict, diffs: list[Diff], history: list[dict], recs: list[Record], notes: list[str], led,
                out: Path, draft: bool = True) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "変わった項目"
    ws["A1"] = f"{led.get('業務名') or ''}　業務計画書の変更の確認"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】" if draft else "") + f"業務番号 {led.get('業務番号') or ''}　{base['区分']}（{_w(base['日付'])}）と" \
        f"いまの業務台帳を比べた（変わった項目 {len(diffs)}）。重要な内容を変更する場合は、理由を明確にしたうえ" \
        f"その都度変更業務計画書を提出する（{BASIS}）。重要な変更かは技術者が判断する"
    ws["A2"].font = Font(name="游ゴシック", size=10, bold=draft, color="C00000" if draft else "000000")
    ws.merge_cells("A2:E2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 42
    now = contents(led)
    rows, fills = [], {}
    for n, k in enumerate(now, 1):
        d = next((x for x in diffs if x.item == k), None)
        rows.append([k, base["内容"].get(k, ""), now[k], "変わった" if d else "", d.why if d else ""])
        if d:
            fills[n] = _CHG
    _table(ws, [("項目", 20), ("提出した計画書の時点", 40), ("いまの業務台帳", 40), ("変更", 9), ("関係する条項など", 48)],
           rows, fills)
    hs = wb.create_sheet("提出・判断の記録")
    hs["A1"] = "業務計画書・変更業務計画書の提出と判断の記録"
    hs["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    hrows = []
    for s in history:
        r = next((x for x in recs if _day(x.day) and _day(x.day).isoformat() == s.get("日付")
                  and ("不要" in s.get("区分", "")) == (x.kind == "不要と判断") and s.get("区分") != "業務計画書"), None)
        hrows.append([_w(s.get("日付", "")), s.get("区分", ""), (r.what if r else s.get("変更の内容", "")) or "",
                      r.reason if r else "", r.who if r else "", _w(s.get("記録日", ""))])
    _table(hs, [("日付", 16), ("区分", 24), ("変更の内容", 36), ("理由", 36), ("判断した人", 14), ("台帳を記録した日", 16)], hrows)
    if notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for r, t in enumerate(notes, 2):
            ns.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
