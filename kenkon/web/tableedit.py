"""記録の表（drafts/ などの CSV）を、画面の表でそのまま書くための読み書き。

- 列は CSV の見出しのまま。値は判断せず、書いたとおりに入れる。日付として読めない値は保存したうえで知らせる。
- まだない記録は、各コマンドの列で空の表を出し、保存したときに作る。
- 決まった言葉がある列（区分・種類など）は選べるようにするが、ほかの言葉も書ける（各コマンドが知らせる）。
- 記録を読む側は1行に1件とみなすので、値の中の改行は空白にする。空欄だけの行は保存しない。
"""

from __future__ import annotations

import csv
import hashlib
import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .. import (basis, changes, conditions, ecodesign, envplan, incidents, infosec, inquiries, liaison, loans, meeting_items, planchange,
                privacy, repairs, sitework, subcontract, submittals, thirdparty)

MAX_ROWS = 2000
ALL, D, B, E = ("設計", "橋梁点検", "環境調査"), ("設計",), ("橋梁点検",), ("環境調査",)
_YN = ("有", "無")


@dataclass(frozen=True)
class Table:
    """画面で書ける記録の表。choices は 列 → 言葉。"""
    name: str
    label: str
    columns: tuple[str, ...]
    action: str               # 書いたあとに押すボタン（progress.BUTTONS のキー）
    kinds: tuple[str, ...] = ALL
    choices: dict[str, tuple[str, ...]] = field(default_factory=dict)


TABLES = {t.name: t for t in (
    Table(submittals.LIST_NAME, "提出書類（提出日）", submittals.COLUMNS, "submittals"),
    Table(conditions.LIST_NAME, "設計条件と承諾", conditions.COLUMNS, "conditions", D,
          {"区分": tuple(conditions.KINDS), "図書等に": (conditions.SHOWN, conditions.NOT_SHOWN)}),
    Table(conditions.SURVEY_LIST_NAME, "調査条件と承諾", conditions.COLUMNS, "conditions", B + E,
          {"区分": tuple(conditions.SURVEY_KINDS), "図書等に": (conditions.SHOWN, conditions.NOT_SHOWN)}),
    Table(basis.LIST_NAME, "使用する技術基準と承諾", basis.COLUMNS, "basis"),
    Table(envplan.LIST_NAME, "調査計画と実施日", envplan.COLUMNS, "envplan", E),
    Table(meeting_items.LIST_NAME, "打合せの協議・指示事項", meeting_items.COLUMNS, "meetings", ALL,
          {"対応状況": ("未", "対応中", "済", "対象外")}),
    Table(inquiries.LIST_NAME, "質問・問合せ・設計図書の点検", inquiries.COLUMNS, "inquiries", ALL, {"区分": inquiries.KINDS}),
    Table(loans.LIST_NAME, "貸与資料", loans.COLUMNS, "loans", ALL, {"形態": loans.FORMS}),
    Table(sitework.WORK_NAME, "現地作業", sitework.WORK_COLUMNS, "sitework", ALL, {"第三者の土地への立入": _YN}),
    Table(sitework.ID_NAME, "身分証明書", sitework.ID_COLUMNS, "sitework"),
    Table(thirdparty.LIST_NAME, "第三者被害・応急措置", thirdparty.COLUMNS, "thirdparty", B),
    Table(ecodesign.LIST_NAME, "環境配慮・維持管理の検討", ecodesign.COLUMNS, "eco", D),
    Table(liaison.LIST_NAME, "関係官公庁・地元関係者との協議", liaison.COLUMNS, "liaison", ALL, {"種類": liaison.KINDS}),
    Table(incidents.LIST_NAME, "事故・中止等", incidents.COLUMNS, "incidents", ALL, {"種類": incidents.KINDS}),
    Table(subcontract.LIST_NAME, "再委託", subcontract.COLUMNS, "subcontract", ALL, {"区分": subcontract.KINDS}),
    Table(privacy.LIST_NAME, "個人情報を含む資料", privacy.COLUMNS, "privacy", ALL,
          {"入手の区分": privacy.SOURCES, "返却等の方法": privacy.METHODS}),
    Table(infosec.DEVICE_NAME, "業務で使うパソコン・記録媒体", infosec.DEVICE_COLUMNS, "infosec"),
    Table(infosec.MOVE_NAME, "重要情報の移送", infosec.MOVE_COLUMNS, "infosec"),
    Table(changes.LIST_NAME, "業務内容の変更", changes.COLUMNS, "changes"),
    Table(planchange.LIST_NAME, "変更業務計画書", planchange.COLUMNS, "planchange", ALL, {"区分": ("提出", "不要と判断")}),
    Table(repairs.LIST_NAME, "修補の指示と完了", repairs.COLUMNS, "repairs"),
)}
# 名前が日・期限で終わっていても、日付を1つだけ書く欄ではないもの
_NOT_DAY = {"実施日"}


class TableError(ValueError):
    pass


def is_day(column: str, name: str = "") -> bool:
    """YYYY-MM-DD を1つ書く欄か。"""
    if name == envplan.LIST_NAME and column in ("開始", "終了"):
        return True
    return column not in _NOT_DAY and bool(re.search(r"(?:日|日付|期限)$", column))


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else ""


def _one_line(v) -> str:
    return re.sub(r"\s*[\r\n]+\s*", " ", str(v if v is not None else "")).strip()


def read(path: Path) -> tuple[list[str], list[list[str]]]:
    """（見出し, 行）。まだない記録は決まった列で空の表。列の数が合わない行があれば、黙って値を落とさずに TableError。"""
    if not path.is_file():
        known = TABLES.get(path.name)
        if known is None or path.parent.name != "drafts":
            raise TableError(f"{path.name} がありません")
        return list(known.columns), []
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            text = raw.decode("cp932")      # Excel で「CSV」保存したもの
        except UnicodeDecodeError:
            raise TableError(f"{path.name} の文字を読めません。Excel で「CSV UTF-8」で保存し直してください") from None
    got = [r for r in csv.reader(io.StringIO(text, newline="")) if any(c.strip() for c in r)]
    if not got:
        raise TableError(f"{path.name} に見出しの行がありません")
    head = [_one_line(c) for c in got[0]]
    rows = []
    for n, r in enumerate(got[1:], 2):
        if any(c.strip() for c in r[len(head):]):
            raise TableError(f"{path.name} の{n}行目は、見出しより列が多くなっています（値の中の「,」など）。「文字のまま編集」で直してください")
        rows.append([_one_line(c) for c in r[:len(head)]] + [""] * (len(head) - len(r)))
    if len(rows) > MAX_ROWS:
        raise TableError(f"{path.name} は {len(rows)}行あります。画面の表は {MAX_ROWS}行までです。Excel で直してください")
    return head, rows


def to_day(text: str) -> str:
    """「2026/10/5」「令和8年10月5日」「R8.10.5」を YYYY-MM-DD にする。日付として読めなければそのまま。"""
    t = re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))
    m = re.fullmatch(r"(令和|R|r)?(\d{1,4}|元)[-/.年](\d{1,2})[-/.月](\d{1,2})日?", t)
    if not m:
        return text
    y = 1 if m.group(2) == "元" else int(m.group(2))
    if m.group(1):
        y += 2018
    try:
        return date(y, int(m.group(3)), int(m.group(4))).isoformat() if y >= 1900 else text
    except ValueError:
        return text


def bad_days(name: str, head: list[str], rows: list[list[str]]) -> list[str]:
    """日付の欄のうち、日付として読めないもの（[要確認…] は除く）。"""
    out = []
    for n, r in enumerate(rows, 1):
        for c, v in zip(head, r):
            if v and is_day(c, name) and not v.startswith("[要確認"):
                try:
                    date.fromisoformat(v)
                except ValueError:
                    out.append(f"{n}行目の{c}「{v}」")
    return out


def save(path: Path, rows, seen: str) -> list[list[str]]:
    """表を書き、書いた行を返す。日付の欄は YYYY-MM-DD にそろえる。見出しは変えない。画面を開いたあとに書き換わっていれば TableError。"""
    if digest(path) != seen:
        raise TableError(f"{path.name} は、画面を開いたあとに書き換えられています。開き直してから書いてください（保存していません）")
    head, _ = read(path)
    if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
            isinstance(r, list) and len(r) == len(head) and all(isinstance(c, str) for c in r) for r in rows):
        raise TableError("表の形が正しくありません（保存していません）。画面を開き直してください")
    clean = [[to_day(v) if v and is_day(c, path.name) else v for c, v in zip(head, r)]
             for r in ([_one_line(c) for c in r] for r in rows) if any(r)]
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as f:     # Excel で開けるよう BOM つき
        w = csv.writer(f)
        w.writerow(head)
        w.writerows(clean)
    tmp.replace(path)
    return clean
