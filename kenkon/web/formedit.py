"""欄と表でできた元データ（電子納品の準備・履行期間の変更）を、画面で書くための読み書き。

- まだなければ各コマンドのひな形（業務台帳・会社情報・工程データから）を出し、保存したときに作る。
- 日付として読めない値・工程表の形に合わない値があれば保存しない。内容の確認（要修正・確認事項）は各コマンドが行う。
- 画面にない項目があれば、黙って落とさないよう「文字のまま編集」に案内する（NeedText）。
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml

from .. import edelivery, extension, schedule
from .bridgeedit import NeedText, _text
from .deliveryedit import files as delivery_files
from .tableedit import _one_line, digest, to_day

MAX_ROWS = 500


class FormError(ValueError):
    pass


@dataclass(frozen=True)
class Field:
    path: tuple[str, ...]          # 元データの中の場所
    hint: str = ""
    day: bool = False
    choices: tuple[str, ...] = ()

    @property
    def key(self) -> str:
        return "/".join(self.path)

    @property
    def label(self) -> str:
        return self.path[-1]


@dataclass(frozen=True)
class Sheet:
    key: str
    columns: tuple[str, ...]
    what: str
    days: tuple[str, ...] = ()
    nested: dict[str, tuple[str, str]] = field(default_factory=dict)    # 列 → 元データの中の場所（期間の開始など）
    files: bool = False            # ファイルの一覧（1行に1ファイル）
    beside: str = ""               # 行の横に見せる参考の列の見出し（書けない）


@dataclass(frozen=True)
class FormDef:
    name: str
    title: str
    file: Path
    action: str
    note: str
    groups: tuple[tuple[str, str, tuple[Field, ...]], ...]     # 見出し・説明・欄
    sheets: tuple[Sheet, ...]
    template: Callable
    result: Callable


def _schedule(project: Path, led):
    try:
        return schedule.load(project, led) if (project / schedule.FILE).is_file() else None
    except (OSError, schedule.ScheduleError):
        return None


def _cells(path: Path, sheet: int, first: int, cols: tuple[int, ...], last: int | None = None) -> list[list[str]]:
    """作ってある Excel の表の値。なければ・読めなければ空。"""
    if not path.is_file():
        return []
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        try:
            if sheet >= len(wb.worksheets):
                return []
            rows = wb.worksheets[sheet].iter_rows(min_row=first, max_row=last, values_only=True)
            return [[_one_line(r[c]) if c < len(r) else "" for c in cols] for r in rows if any(r)]
        finally:
            wb.close()
    except Exception:  # noqa: BLE001 - 結果の表示は止めない
        return []


def _edelivery_result(project: Path):
    rows = _cells(project / "output" / edelivery.OUT_NAME, 0, 5, (3, 1, 2, 4))
    left = [r for r in rows if r[0] != edelivery.OK]
    return ("事前確認の結果（要修正・要確認）", ("結果", "区分", "対象", "内容"), left, f"問題のないもの {len(rows) - len(left)}件は省いた。") if rows else None


def _extension_result(project: Path):
    out = project / "output" / extension.OUT_NAME
    rows = _cells(out, 0, 4, (0, 1), 9)
    if not rows:
        return None
    return "延長理由書の内容と確認事項", ("項目", "内容"), rows + [["確認事項", t] for (t,) in _cells(out, 1, 2, (0,))], ""


_M = "業務管理項目"
FORMS = {f.name: f for f in (
    FormDef("edelivery", "電子納品の準備", edelivery.FILE, "edelivery",
            f"{edelivery.GUIDE}に沿った事前確認に使う。契約書のとおりに書く。",
            ((_M, "電子納品作成ソフトで INDEX_D.XML に入れる値。", (
                Field((_M, "設計書コード"), "契約番号から「-」を除いた数字9桁"), Field((_M, "業務名称")), Field((_M, "住所"), "契約書の委託箇所の箇所名と分割番号"),
                Field((_M, "住所コード"), "TECRIS コード表（市町村まで）"), Field((_M, "対象水系路線名"), "契約書の路河川名（例：一般県道 ○○線）"),
                Field((_M, "履行期間-着手"), "例：2026-06-01", True), Field((_M, "履行期間-完了"), "例：2027-02-26", True),
                Field((_M, "発注者機関事務所名")), Field((_M, "受注者名")), Field((_M, "境界座標"), "外側境界の緯度経度"))),
             ("写真", "提出方法は事前協議で決める。", (Field(("写真の提出",), choices=("報告書に貼付け", "写真帳")),))),
            (Sheet("報告書", ("ファイル",), "REPORT：PDF（例：delivery/報告書.pdf）", files=True),
             Sheet("オリジナル", ("ファイル",), "REPORT/ORG：PDF にする前の Word・Excel（例：output/報告書.docx）", files=True),
             Sheet("図面", ("ファイル",), "DRAWING：SFC・SFZ（例：delivery/001D0PLZ-平面図.SFC）", files=True)),
            lambda p, led: edelivery.template(led.data, edelivery._company()), _edelivery_result),
    FormDef("extension", "履行期間の変更（延長理由書・変更工程表）", extension.FILE, "extension",
            f"{extension.BASIS}。延長の理由・影響日数・変更後の日付は技術者が書き、延長日数はプログラムが数える。",
            (("履行期間", "当初は、変更契約の前の日付。", (Field(("当初の着手",), day=True), Field(("当初の完了",), day=True),
                                              Field(("変更後の完了",), "変更契約の協議で決める日", True))),),
            (Sheet("延長の理由", ("理由", "根拠", "期間の開始", "期間の終了", "影響日数"), "根拠は、指示・協議した打合せ簿（例：令和8年10月20日 打合せ簿 No.3）。期間は影響を受けた期間（任意）。",
                   ("期間の開始", "期間の終了"), {"期間の開始": ("期間", "開始"), "期間の終了": ("期間", "終了")}),
             Sheet("作業の変更", ("名称", "変更後の開始", "変更後の終了"), "日付が変わる作業だけ書く。変わらない作業は空欄のまま。", ("変更後の開始", "変更後の終了"), beside="いまの工程")),
            lambda p, led: extension.template(led, _schedule(p, led)), _extension_result),
)}


def _value(v) -> str:
    """欄に出す文字。引用符なしの [要確認：…] は一覧として読まれるので、もとの文字に戻す。"""
    return f"[{_one_line(v[0])}]" if isinstance(v, list) and len(v) == 1 and not isinstance(v[0], (dict, list)) else _one_line(v)


def _load(form: FormDef, project: Path, led) -> tuple[dict, str]:
    path = project / form.file
    try:
        text = path.read_text(encoding="utf-8-sig") if path.is_file() else form.template(project, led)
        doc = yaml.safe_load(text) or {}
    except (UnicodeDecodeError, yaml.YAMLError):
        raise NeedText(f"{form.file.name} の書き方に誤りがあり、画面で開けません。文字のまま直すか、ファイルを消して作り直してください") from None
    top = {f.path[0] for _, _, fs in form.groups for f in fs} | {s.key for s in form.sheets}
    ok = isinstance(doc, dict) and not set(doc) - top
    for _, _, fs in form.groups if ok else ():
        for f in fs:
            node = doc.get(f.path[0])
            if len(f.path) == 2:
                ok = ok and (node is None or isinstance(node, dict) and not set(node) - {x.path[-1] for x in fs})
                node = node.get(f.path[1]) if isinstance(node, dict) else None
            ok = ok and not isinstance(node, dict) and not (isinstance(node, list) and len(node) > 1)
    for s in form.sheets if ok else ():
        rows = doc.get(s.key) or []
        if s.files:
            ok = ok and (isinstance(rows, str) or isinstance(rows, list) and not any(isinstance(r, (dict, list)) for r in rows))
            continue
        plain = {c for c in s.columns if c not in s.nested}
        inner = {}
        for a, b in s.nested.values():
            inner.setdefault(a, set()).add(b)
        ok = ok and isinstance(rows, list) and all(
            isinstance(r, dict) and not set(r) - plain - set(inner)
            and all(r.get(a) is None or isinstance(r[a], dict) and not set(r[a]) - bs for a, bs in inner.items()) for r in rows)
    if not ok:
        raise NeedText(f"{form.file.name} に、画面にない項目があります。文字のまま直してください")
    return doc, text


def read(form: FormDef, project: Path, led) -> dict:
    """{"fields": key → 文字, "sheets": 名前 → 行}"""
    doc, _ = _load(form, project, led)
    fields = {}
    for _, _, fs in form.groups:
        for f in fs:
            node = doc
            for k in f.path:
                node = node.get(k) if isinstance(node, dict) else None
            fields[f.key] = _value(node)
    sheets = {}
    for s in form.sheets:
        raw = doc.get(s.key) or []
        if s.files:
            rows = [[_one_line(x)] for x in ([raw] if isinstance(raw, str) else raw)]
        else:
            rows = [[_value((r.get(s.nested[c][0]) or {}).get(s.nested[c][1]) if c in s.nested else r.get(c)) for c in s.columns] for r in raw]
        sheets[s.key] = [r for r in rows if any(r)]
        if s.beside:      # 元データを作ったあとに工程表へ足した作業も並べる
            have = {r[0] for r in sheets[s.key]}
            sheets[s.key] += [[n] + [""] * (len(s.columns) - 1) for n in current(project, led) if n not in have]
    return {"fields": fields, "sheets": sheets}


def current(project: Path, led) -> dict[str, str]:
    """作業 → いまの工程（変更後の日付を書くときの参考）。"""
    sch = _schedule(project, led)
    day = lambda d: d.isoformat() if d else "未定"  # noqa: E731
    return {t.name: f"{day(t.start)} 〜 {day(t.end)}" for t in sch.tasks} if sch else {}


def clean(form: FormDef, data) -> dict:
    """画面から受け取った内容。形が違えば ValueError。日付は YYYY-MM-DD にそろえる。"""
    fields, sheets = (data.get("@"), {k: v for k, v in data.items() if k != "@"}) if isinstance(data, dict) else (None, None)
    want = {f.key: f for _, _, fs in form.groups for f in fs}
    if not isinstance(fields, dict) or set(fields) != set(want) or not all(isinstance(v, str) for v in fields.values()) \
            or set(sheets) != {s.key for s in form.sheets}:
        raise ValueError("画面の内容を受け取れませんでした")
    out = {}
    for s in form.sheets:
        rows = sheets[s.key]
        if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
                isinstance(r, list) and len(r) == len(s.columns) and all(isinstance(c, str) for c in r) for r in rows):
            raise ValueError("画面の内容を受け取れませんでした")
        out[s.key] = [[to_day(_one_line(v)) if c in s.days else _one_line(v) for c, v in zip(s.columns, r)] for r in rows if any(v.strip() for v in r)]
    return {"fields": {k: to_day(_one_line(v)) if want[k].day else _one_line(v) for k, v in fields.items()}, "sheets": out}


def _day(v: str, where: str) -> str:
    if v and not v.startswith("[要確認"):
        try:
            date.fromisoformat(v)
        except ValueError:
            raise FormError(f"{where}「{v}」は日付として読めません。2026-10-05 のように書いてください（保存していません）") from None
    return v


def save(form: FormDef, project: Path, led, got: dict, seen: str) -> None:
    """元データを書く。誤りがあれば書かずに FormError。"""
    path = project / form.file
    if digest(path) != seen:
        raise FormError(f"{form.file.name} は、画面を開いたあとに書き換えられています（保存していません）。"
                        "書いた内容を控えてから、画面を開き直してください")
    _, old = _load(form, project, led)
    doc: dict = {}
    for _, _, fs in form.groups:
        for f in fs:
            v = got["fields"][f.key]
            if f.day:
                _day(v, f.label)
            node = doc
            for k in f.path[:-1]:
                node = node.setdefault(k, {})
            node[f.path[-1]] = v
    for s in form.sheets:
        rows = got["sheets"][s.key]
        if s.files:
            doc[s.key] = list(dict.fromkeys(r[0].replace("\\", "/") for r in rows))
            continue
        doc[s.key] = []
        for n, r in enumerate(rows, 1):
            row: dict = {}
            for c, v in zip(s.columns, r):
                if c in s.days:
                    _day(v, f"{s.key}の{n}行目：{c}")
                if c in s.nested:
                    a, b = s.nested[c]
                    row.setdefault(a, {})[b] = v
                else:
                    row[c] = int(v) if c == "影響日数" and v.isascii() and v.isdigit() else v
            if s.beside and not r[0]:
                raise FormError(f"{s.key}の{n}行目：名称を書いてください（保存していません）")
            doc[s.key].append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(_text(doc, old), encoding="utf-8")
    tmp.replace(path)


def file_words(project: Path) -> list[str]:
    return delivery_files(project)
