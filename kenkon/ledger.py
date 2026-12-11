"""業務台帳（ledger.json）の読み込みと検証。

業務台帳は、設計書・特記仕様書から読み取った業務の基本情報を1か所にまとめたもの。
計画書・報告書・照査など、後工程はすべてこの台帳を参照する。
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

LEDGER_FILE = "ledger.json"

BUSINESS_TYPES = ("設計", "橋梁点検", "環境調査")

# 必須項目（キー: 説明）
REQUIRED = {
    "業務番号": "発注者の業務番号（契約書・特記仕様書の表記どおり）",
    "業務名": "業務名（契約書の表記どおり）",
    "発注者": "発注機関名（例：栃木県○○土木事務所）",
    "業務区分": "設計 / 橋梁点検 / 環境調査 のいずれか",
    "履行期間": "{'着手': 'YYYY-MM-DD', '完了': 'YYYY-MM-DD'}",
    "業務箇所": "業務の場所",
    "業務内容": "[{'項目', '数量', '単位'}] の一覧",
    "適用基準": "適用する基準・要領の一覧（版・年月を含める）",
}

PLACEHOLDER = re.compile(r"\[要確認[^\]]*\]|\[__\]")


@dataclass
class Issue:
    level: str  # "エラー" / "警告"
    item: str
    message: str

    def __str__(self) -> str:
        return f"[{self.level}] {self.item}: {self.message}"


@dataclass
class Ledger:
    data: dict
    path: Path | None = None
    issues: list[Issue] = field(default_factory=list)

    def get(self, key: str, default=None):
        return self.data.get(key, default)

    @property
    def name(self) -> str:
        return self.data.get("業務名", "")

    @property
    def period(self) -> tuple[date | None, date | None]:
        p = self.data.get("履行期間") or {}
        return _parse_date(p.get("着手")), _parse_date(p.get("完了"))


def _parse_date(value) -> date | None:
    if not value or not isinstance(value, str):
        return None
    try:
        return date.fromisoformat(value)
    except ValueError:
        return None


def load(project_dir: str | Path) -> Ledger:
    path = Path(project_dir) / LEDGER_FILE
    if not path.exists():
        raise FileNotFoundError(f"業務台帳がありません: {path}")
    with path.open(encoding="utf-8") as f:
        data = json.load(f)
    ledger = Ledger(data=data, path=path)
    ledger.issues = validate(data)
    return ledger


def validate(data: dict) -> list[Issue]:
    issues: list[Issue] = []
    for key, desc in REQUIRED.items():
        value = data.get(key)
        if value in (None, "", [], {}):
            issues.append(Issue("エラー", key, f"未入力です（{desc}）"))

    kind = data.get("業務区分")
    if kind and kind not in BUSINESS_TYPES:
        issues.append(Issue("エラー", "業務区分", f"「{kind}」は対象外です。{' / '.join(BUSINESS_TYPES)} のいずれかにしてください"))

    period = data.get("履行期間") or {}
    if isinstance(period, dict):
        start, end = _parse_date(period.get("着手")), _parse_date(period.get("完了"))
        for label, raw, parsed in (("着手", period.get("着手"), start), ("完了", period.get("完了"), end)):
            if not raw and "履行期間" not in [i.item for i in issues]:
                issues.append(Issue("エラー", f"履行期間.{label}", "未入力です（YYYY-MM-DD）"))
            elif raw and parsed is None:
                issues.append(Issue("エラー", f"履行期間.{label}", f"日付の形式が不正です: {raw}（YYYY-MM-DD で入力）"))
        if start and end and start > end:
            issues.append(Issue("エラー", "履行期間", "着手日が完了日より後になっています"))
    elif period:
        issues.append(Issue("エラー", "履行期間", "{'着手': ..., '完了': ...} の形式で入力してください"))

    for i, row in enumerate(data.get("業務内容") or [], 1):
        if not isinstance(row, dict):
            issues.append(Issue("エラー", f"業務内容[{i}]", "項目・数量・単位をもつ形式で入力してください"))
            continue
        for k in ("項目", "数量", "単位"):
            if row.get(k) in (None, ""):
                issues.append(Issue("警告", f"業務内容[{i}]", f"「{k}」が未入力です"))
        qty = row.get("数量")
        if qty not in (None, "") and not isinstance(qty, (int, float)):
            issues.append(Issue("警告", f"業務内容[{i}]", f"数量が数値ではありません: {qty}"))

    team = data.get("体制") or {}
    if team and team.get("管理技術者") and team.get("管理技術者") == team.get("照査技術者"):
        issues.append(Issue("エラー", "体制", "管理技術者と照査技術者が同一人物です（共通仕様書上、兼務できません）"))

    for path, text in _walk_strings(data):
        if PLACEHOLDER.search(text):
            issues.append(Issue("警告", path, f"確認待ちの箇所が残っています: {text}"))

    sources = data.get("出典") or {}
    for key in REQUIRED:
        if data.get(key) and key not in sources:
            issues.append(Issue("警告", f"出典.{key}", "読み取り元（資料名・ページ）が記録されていません"))
    return issues


def _walk_strings(obj, prefix: str = ""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _walk_strings(v, f"{prefix}.{k}" if prefix else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj, 1):
            yield from _walk_strings(v, f"{prefix}[{i}]")
    elif isinstance(obj, str):
        yield prefix, obj
