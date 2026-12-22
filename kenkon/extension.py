"""履行期間の変更（延長）の整理（python -m kenkon extension、画面の「履行期間の変更を整理する」）。

栃木県 業務委託共通仕様書 第1123条第3項：受注者は、履行期間の延長が必要と判断した場合には、
履行期間の延長理由、必要とする延長日数の算定根拠、変更工程表その他必要な資料を発注者に提出する。

- 元データは drafts/履行期間の変更.yaml。なければ業務台帳と工程データから作る（当初の着手・完了は台帳から写す）。
- 延長理由・根拠（打合せ簿）・影響日数・変更後の日付は技術者が書く。延長日数（暦日）と影響日数の合計は
  プログラムで数える。
- 出力：output/履行期間変更理由書.xlsx（延長理由と算定根拠、作業ごとの当初・変更の対比）と
  output/変更工程表.xlsx（業務工程表と同じ旬単位の工程表を、変更後の日付で作る）。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import schedule
from .forms import wareki

FILE = Path("drafts") / "履行期間の変更.yaml"
OUT_NAME = "履行期間変更理由書.xlsx"
PLAN_NAME = "変更工程表.xlsx"
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1123条第3項"


class ExtensionError(ValueError):
    pass


@dataclass
class Reason:
    text: str
    basis: str
    start: date | None
    end: date | None
    days: int | None


@dataclass
class TaskChange:
    name: str
    before: tuple[date | None, date | None]
    after: tuple[date | None, date | None]


@dataclass
class Result:
    path: Path
    plan: Path | None
    begin: date
    finish: date
    new_finish: date | None
    days: int | None          # 延長日数（暦日）
    reasons: list[Reason]
    tasks: list[TaskChange]
    created: bool
    notes: list[str] = field(default_factory=list)

    @property
    def reason_days(self) -> int | None:
        vals = [r.days for r in self.reasons]
        return sum(vals) if vals and all(v is not None for v in vals) else None


def _d(v, where: str, notes: list[str]) -> date | None:
    if v in (None, ""):
        return None
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v).strip())
    except ValueError:
        notes.append(f"{where}：日付は YYYY-MM-DD で書いてください（{v}）")
        return None


def template(led, sch: schedule.Schedule | None) -> str:
    p = led.get("履行期間") or {}
    lines = [
        "# 履行期間の変更（延長）の整理。日付は YYYY-MM-DD。延長理由・影響日数・変更後の日付は技術者が書く",
        f"# 準拠：{BASIS}（延長理由、延長日数の算定根拠、変更工程表を提出する）",
        f"当初の着手: {p.get('着手') or ''}",
        f"当初の完了: {p.get('完了') or ''}",
        "変更後の完了:            # 変更契約の協議で決める日",
        "延長の理由:",
        "  - 理由:                # 例：関係機関協議の遅れにより設計条件の確定が遅れた",
        "    根拠:                # 指示・協議した打合せ簿（例：令和8年10月20日 打合せ簿 No.3）",
        "    期間: {開始: , 終了: }  # 影響を受けた期間（任意）",
        "    影響日数:            # 延長が必要な日数（算定根拠。技術者が判断する）",
        "作業の変更:              # 工程表の作業ごとの変更後の開始・終了（変わらない作業は空欄のまま）",
    ]
    for t in sch.tasks if sch else []:
        lines.append(f"  - {{名称: {schedule.scalar(t.name)}, 変更後の開始: , 変更後の終了: }}")
    if not sch or not sch.tasks:
        lines.append("  []")
    return "\n".join(lines) + "\n"


def is_blank(project: str | Path) -> bool:
    """変更後の完了・延長の理由のどちらも書いていないひな形のままか。ない・読めないときは False。"""
    try:
        raw = yaml.safe_load((Path(project) / FILE).read_text(encoding="utf-8")) or {}
    except (OSError, UnicodeDecodeError, yaml.YAMLError):
        return False
    if not isinstance(raw, dict):
        return False
    reasons = raw.get("延長の理由")
    return not raw.get("変更後の完了") and not any(
        isinstance(x, dict) and any(x.get(k) for k in ("理由", "根拠", "影響日数")) for x in (reasons if isinstance(reasons, list) else []))


_HEAD = PatternFill("solid", fgColor="14305A")
_SUB = PatternFill("solid", fgColor="EAF1F9")
_CHG = PatternFill("solid", fgColor="FFF4E0")
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")
_WRAP = Alignment(wrap_text=True, vertical="top")
_TODO = "[要確認]"


def _w(d: date | None) -> str:
    return wareki(d) if d else _TODO


def _head(ws, row: int, labels: list[tuple[str, float]]) -> None:
    for c, (h, w) in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if w:
            ws.column_dimensions[cell.column_letter].width = max(w, ws.column_dimensions[cell.column_letter].width or 0)


def write_excel(res: Result, led, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "履行期間変更理由書"
    ws["A1"] = "履行期間変更理由書"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = ("【下書き】延長日数は発注者との協議で決まる。" if draft else "") + BASIS
    ws["A2"].font = _RED if draft else _F
    rows = [("業務番号", led.get("業務番号") or ""), ("業務名", led.get("業務名") or ""), ("発注者", led.get("発注者") or ""),
            ("当初の履行期間", f"{wareki(res.begin)}〜{wareki(res.finish)}"),
            ("変更後の履行期間", f"{wareki(res.begin)}〜{_w(res.new_finish)}"),
            ("延長日数", f"{res.days}日間（暦日）" if res.days is not None else _TODO)]
    for r, (k, v) in enumerate(rows, 4):
        a = ws.cell(row=r, column=1, value=k)
        a.font, a.fill, a.border = _B, _SUB, _BOX
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        b = ws.cell(row=r, column=2, value=v)
        b.font = _RED if _TODO in str(v) else _F
        for c in range(2, 7):
            ws.cell(row=r, column=c).border = _BOX
    r = 4 + len(rows) + 1
    ws.cell(row=r, column=1, value="1. 延長の理由と延長日数の算定根拠").font = _B
    r += 1
    _head(ws, r, [("No.", 6), ("延長の理由", 44), ("根拠（打合せ簿）", 26), ("影響を受けた期間", 34), ("影響日数", 10), ("", 0)])
    for n, x in enumerate(res.reasons, 1):
        r += 1
        span = f"{_w(x.start)}〜{_w(x.end)}" if x.start or x.end else ""
        vals = [n, x.text or "[要確認：延長の理由]", x.basis or "[要確認：根拠の打合せ簿]", span,
                f"{x.days}日" if x.days is not None else _TODO]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border, cell.alignment = _BOX, _WRAP
            cell.font = _RED if "要確認" in str(v) else _F
    r += 1
    total = res.reason_days
    ws.cell(row=r, column=2, value="影響日数の合計").font = _B
    cell = ws.cell(row=r, column=5, value=f"{total}日" if total is not None else _TODO)
    cell.font = _RED if total is None or (res.days is not None and total != res.days) else _B
    for c in range(1, 6):
        ws.cell(row=r, column=c).border = _BOX
        ws.cell(row=r, column=c).fill = _SUB
    if total is not None and res.days is not None and total != res.days:
        r += 1
        ws.cell(row=r, column=2, value=f"影響日数の合計（{total}日）と延長日数（{res.days}日）が違う。"
                "重なる期間や余裕日数の扱いを算定根拠に書く。").font = _RED
    r += 2
    ws.cell(row=r, column=1, value="2. 作業ごとの当初と変更（変更工程表）").font = _B
    r += 1
    _head(ws, r, [("No.", 0), ("作業", 0), ("当初の期間", 34), ("変更後の期間", 0), ("終了の差", 0)])
    for n, t in enumerate(res.tasks, 1):
        r += 1
        b1, b2 = t.before
        a1, a2 = t.after
        changed = (a1, a2) != (b1, b2)
        diff = (a2 - b2).days if a2 and b2 else None
        vals = [n, t.name, f"{_w(b1)}〜{_w(b2)}", f"{_w(a1)}〜{_w(a2)}" if changed else "変更なし",
                (f"{diff:+d}日" if diff else "0日") if diff is not None else ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, _WRAP
            if changed and c in (4, 5):
                cell.fill = _CHG
    r += 2
    ws.cell(row=r, column=1, value=f"延長日数は当初の完了日から変更後の完了日までの暦日数。変更工程表は {PLAN_NAME}。"
            "打合せ・照査の日は工程データのまま（変わるときは工程データを直す）。延長の要否・日数は技術者が判断し、発注者と協議する。").font = Font(name="游ゴシック", size=9)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 110
        for k, t in enumerate(res.notes, 2):
            ns.cell(row=k, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    sch = None
    if (project / schedule.FILE).exists():
        sch = schedule.load(project, led)
    path = project / FILE
    created = not path.exists()
    if created:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(template(led, sch), encoding="utf-8")
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as e:
        raise ExtensionError(f"{FILE.as_posix()} を読み込めません: {e}") from None
    if not isinstance(raw, dict):
        raise ExtensionError(f"{FILE.as_posix()}：「当初の完了」「変更後の完了」「延長の理由」を書いてください")
    notes: list[str] = []
    period = led.get("履行期間") or {}

    def first(key: str, ledger_key: str) -> date | None:
        """当初の日付。台帳が空のうちに作ったひな形で空欄（[要確認]）のままなら、業務台帳の履行期間を使って知らせる。"""
        v = raw.get(key)
        if v is None or not str(v).strip() or "要確認" in str(v):
            d = _d(period.get(ledger_key), key, []) if period.get(ledger_key) else None
            if d:
                notes.append(f"{key}が書いていないので、業務台帳の{ledger_key}（{d.isoformat()}）を使いました。"
                             f"変更契約の前の日付かを確かめて {FILE.as_posix()} に書いてください")
            return d
        return _d(v, key, notes)

    begin, finish = first("当初の着手", "着手"), first("当初の完了", "完了")
    if not begin or not finish:
        raise ExtensionError(f"{FILE.as_posix()}：当初の着手・完了を YYYY-MM-DD で書いてください（業務台帳の履行期間）")
    new_finish = _d(raw.get("変更後の完了"), "変更後の完了", notes)
    days = None
    if new_finish is None:
        notes.append("変更後の完了が空欄です（変更契約の協議で決める日）")
    elif new_finish <= finish:
        notes.append(f"変更後の完了（{new_finish.isoformat()}）が当初の完了（{finish.isoformat()}）より後になっていません"
                     "（短縮のときは第1123条第4項：業務工程表を修正して提出）")
    else:
        days = (new_finish - finish).days
    led_begin, led_finish = led.period
    if led_begin and led_begin != begin:
        notes.append(f"当初の着手が業務台帳（{led_begin.isoformat()}）と違います")
    if led_finish and led_finish not in (finish, new_finish):
        notes.append(f"業務台帳の完了（{led_finish.isoformat()}）が当初の完了とも変更後の完了とも違います")

    reasons = []
    for i, x in enumerate(raw.get("延長の理由") or [], 1):
        if not isinstance(x, dict):
            raise ExtensionError(f"延長の理由{i}：「理由」「根拠」「影響日数」を書いてください")
        where = f"延長の理由{i}"
        per = x.get("期間") if isinstance(x.get("期間"), dict) else {}
        s, e = _d(per.get("開始"), f"{where} 期間の開始", notes), _d(per.get("終了"), f"{where} 期間の終了", notes)
        if s and e and e < s:
            notes.append(f"{where}：期間の終了が開始より前です")
        raw_days = x.get("影響日数")
        n = None
        if raw_days not in (None, ""):
            try:
                n = int(str(raw_days).replace("日", "").strip())
                if n < 0:
                    raise ValueError
            except ValueError:
                notes.append(f"{where}：影響日数「{raw_days}」は0以上の整数で書いてください")
                n = None
        r = Reason(str(x.get("理由") or "").strip(), str(x.get("根拠") or "").strip(), s, e, n)
        if not r.text:
            notes.append(f"{where}：理由が空欄です")
        if not r.basis:
            notes.append(f"{where}：根拠（指示・協議した打合せ簿）が空欄です")
        if raw_days in (None, ""):
            notes.append(f"{where}：影響日数（延長日数の算定根拠）が空欄です")
        reasons.append(r)
    if not reasons:
        notes.append("延長の理由が1件もありません")
    total = sum(r.days for r in reasons if r.days is not None)
    if days is not None and reasons and all(r.days is not None for r in reasons) and total != days:
        notes.append(f"影響日数の合計（{total}日）と延長日数（{days}日）が違います。重なる期間や余裕日数の扱いを書いてください")

    after = {}
    for i, x in enumerate(raw.get("作業の変更") or [], 1):
        if isinstance(x, dict) and str(x.get("名称") or "").strip():
            name = str(x["名称"]).strip()
            after[name] = (_d(x.get("変更後の開始"), f"作業の変更 {name}", notes),
                           _d(x.get("変更後の終了"), f"作業の変更 {name}", notes))
    tasks, plan_tasks = [], []
    known = set()
    for t in sch.tasks if sch else []:
        known.add(t.name)
        a1, a2 = after.get(t.name, (None, None))
        a1, a2 = a1 or t.start, a2 or t.end
        if a1 and a2 and a2 < a1:
            notes.append(f"{t.name}：変更後の終了が開始より前です")
        limit = new_finish or finish
        if a2 and a2 > limit:
            notes.append(f"{t.name}：変更後の終了（{a2.isoformat()}）が{'変更後の' if new_finish else '当初の'}完了より後です")
        tasks.append(TaskChange(t.name, (t.start, t.end), (a1, a2)))
        plan_tasks.append(schedule.Task(t.name, a1, a2, t.note))
    for name in after:
        if name not in known:
            notes.append(f"作業の変更「{name}」は工程表にない作業です（工程表の作業名と合わせてください）")
    if sch is None:
        notes.append("工程データ（schedule/工程表.yaml）がないため、変更工程表は作っていません")
    elif new_finish and not any(tc.after != tc.before for tc in tasks):
        notes.append("作業の変更後の日付が1件もありません（変更工程表が当初と同じです）")

    res = Result(Path(), None, begin, finish, new_finish, days, reasons, tasks, created, notes)
    if sch is not None:
        plan = schedule.Schedule(sch.title, begin, max(new_finish or finish, finish), plan_tasks, sch.meetings,
                                 reviews=sch.reviews)
        out = schedule.write_excel(plan, project / "output" / PLAN_NAME, draft=draft)
        wb = load_workbook(out)
        ws = wb.active
        ws.title = "変更工程表"
        ws["A1"] = f"{sch.title}　変更工程表"
        ws["A2"] = (f"履行期間：{wareki(begin)} 〜 {_w(new_finish)}（変更後。当初の完了 {wareki(finish)}）")
        wb.save(str(out))
        res.plan = out
    res.path = write_excel(res, led, project / "output" / OUT_NAME, draft)
    return res
