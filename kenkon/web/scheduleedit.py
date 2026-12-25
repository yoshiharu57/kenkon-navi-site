"""業務工程表の工程データ（schedule/工程表.yaml）を、画面の表で書くための読み書き。

- 作業（名称・開始・終了・備考）、打合せ（名称・日）、照査（名称・日）の3つの表。日付は技術者が決める。
- まだなければ業務台帳から作ったひな形（日付は空欄）を出し、保存したときに作る。
- 誤り（日付として読めない・終了が開始より前など）があれば保存しない。工程データを読めなくすると、工程表・履行状況報告・
  打合せ計画・期限の一覧がすべて止まるため。
- 表にない項目が書いてある工程データは、黙って落とさないよう「文字のまま編集」に案内する（NeedText）。
"""

from __future__ import annotations

from pathlib import Path

import yaml

from .. import schedule
from .tableedit import _one_line, digest, to_day

SHEETS = (("作業", ("名称", "開始", "終了", "備考"), "期間のある作業。工程表の棒になる"),
          ("打合せ", ("名称", "日"), "着手時・中間・成果品納入時など。工程表の◆と、業務計画書の打合せ計画・期限の一覧に使う"),
          ("照査", ("名称", "日"), "照査の段階ごとの予定日。工程表の●と、業務計画書の照査計画に使う（照査技術者が決める。照査がなければ空欄でよい）"))
DAYS = {"開始", "終了", "日"}
MAX_ROWS = 300


class NeedText(schedule.ScheduleError):
    """画面の表では扱えない工程データ（文字のまま直す）。"""


def _text(project: Path, led) -> str:
    path = project / schedule.FILE
    if path.is_file():
        try:
            return path.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            raise NeedText(f"{schedule.FILE.as_posix()} の文字を読めません（UTF-8 で保存し直す）") from None
    return schedule.new_text(project, led)


def read(project: Path, led) -> dict[str, list[list[str]]]:
    text = _text(project, led)
    try:
        raw = yaml.safe_load(text) or {}
    except yaml.YAMLError:
        raise NeedText("工程データの書き方に誤りがあり、表で開けません。文字のまま直すか、ファイルを消して作り直してください") from None
    extra = set(raw) - {s for s, _, _ in SHEETS} if isinstance(raw, dict) else {"?"}
    out: dict[str, list[list[str]]] = {}
    for sheet, cols, _ in SHEETS:
        out[sheet] = []
        for r in (raw.get(sheet) or [] if not extra else []):
            if not isinstance(r, dict) or set(r) - set(cols):
                extra.add(sheet)
                break
            name = r.get("名称")      # 前のひな形の [要確認：…] は一覧（リスト）として読まれる
            out[sheet].append([f"[{name[0]}]" if isinstance(name, list) and len(name) == 1 else _one_line(name),
                               *[_one_line(r.get(c)) for c in cols[1:]]])
    if extra:
        raise NeedText("工程データに、画面の表にない項目があります。文字のまま直してください")
    return out


def clean(data) -> dict[str, list[list[str]]]:
    """画面から受け取った表。形が違えば ValueError。日付は YYYY-MM-DD にそろえ、空欄だけの行は除く。"""
    if not isinstance(data, dict) or set(data) != {s for s, _, _ in SHEETS}:
        raise ValueError("表の形が正しくありません")
    out = {}
    for sheet, cols, _ in SHEETS:
        rows = data[sheet]
        if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
                isinstance(r, list) and len(r) == len(cols) and all(isinstance(c, str) for c in r) for r in rows):
            raise ValueError("表の形が正しくありません")
        out[sheet] = [[to_day(_one_line(v)) if c in DAYS else _one_line(v) for c, v in zip(cols, r)] for r in rows if any(v.strip() for v in r)]
    return out


def _yaml(data: dict[str, list[list[str]]], old: str) -> str:
    head = "# 業務工程表の工程データ。開始・終了・日は YYYY-MM-DD で書く（空欄は工程表に [要確認] と出る）"
    # 人が書いた注記の行は残す（ひな形が書く見出しの注記は書き直す）
    kept = [ln for ln in old.splitlines() if ln.startswith("#") and not ln.startswith(("# 業務工程表の工程データ", "# 履行期間:", "# 照査の予定日"))]
    lines = [head, *kept]
    for sheet, cols, _ in SHEETS:
        rows = data[sheet]
        if not rows:
            if sheet != "照査":
                lines.append(f"{sheet}: []")
            continue
        if sheet == "照査":
            lines.append("# 照査の予定日（段階ごと。照査計画に使う。照査技術者が決める）")
        lines.append(f"{sheet}:")
        for r in rows:
            cells = [f"{c}: {v if c in DAYS else schedule.scalar(v)}" for c, v in zip(cols, r) if v or c != "備考"]
            lines.append("  - {" + ", ".join(cells) + "}")
    return "\n".join(lines) + "\n"


def save(project: Path, led, data: dict[str, list[list[str]]], seen: str) -> list[str]:
    """工程データを書き、確認事項（日付の未記入・履行期間の外など）を返す。誤りがあれば書かずに ScheduleError。"""
    path = project / schedule.FILE
    if digest(path) != seen:
        raise schedule.ScheduleError("工程データは、画面を開いたあとに書き換えられています（保存していません）。"
                                     "書いた内容を控えてから、画面を開き直してください")
    for sheet, cols, _ in SHEETS:
        for n, r in enumerate(data[sheet], 1):
            if not r[0]:
                raise schedule.ScheduleError(f"{sheet}の{n}行目：名称を書いてください（保存していません）")
            for c, v in zip(cols, r):
                if c in DAYS and v:
                    try:
                        schedule._date(v, "")
                    except schedule.ScheduleError:
                        raise schedule.ScheduleError(f"{sheet}の{n}行目（{r[0]}）：{c}「{v}」は日付として読めません。"
                                                     "2026-10-05 のように書いてください（保存していません）") from None
    old = path.read_text(encoding="utf-8-sig") if path.is_file() else ""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(_yaml(data, old), encoding="utf-8")
    try:
        notes = schedule.load(project, led, tmp).notes
    except schedule.ScheduleError as e:
        tmp.unlink()
        raise schedule.ScheduleError(f"{e}（保存していません）") from None
    tmp.replace(path)
    return notes


def chart(project: Path, led) -> dict | None:
    """保存してある工程を旬ごとの棒で見せる表（画面用）。読めなければ None。"""
    try:
        sch = schedule.load(project, led)
    except (OSError, schedule.ScheduleError):
        return None
    ds = schedule.dekads(sch.begin, sch.finish)
    rows = [(t.name, ["on" if t.start and t.end and schedule._overlap(t.start, t.end, a, b) else "off" for a, b, _ in ds], []) for t in sch.tasks]
    for label, mark, items in (("打合せ", "◆", sch.meetings), ("照査の予定", "●", sch.reviews)):
        if items:
            rows.append((label, ["off"] * len(ds), [mark if any(m.day and a <= m.day <= b for m in items) else "" for a, b, _ in ds]))
    return {"months": [m for _, m in schedule.months(sch.begin, sch.finish)], "dekads": [x for _, _, x in ds], "rows": rows}
