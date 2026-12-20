"""報告書の 〔協議事項〕〔関係機関協議〕 を表に置き換える。

- 〔協議事項〕：打合せの協議・指示事項の処理一覧（drafts/協議事項一覧.csv。「協議・指示事項の処理一覧を作る」で作る）。
  対応状況は技術者が書いたものをそのまま写し、空欄は [要確認]（AI は「済」にしない）。
- 〔関係機関協議〕：関係官公庁・地元関係者との協議の記録（drafts/関係者との協議.csv。共通仕様書 第1114条・第1115条）。
記録がないときは [要確認]。
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

ITEMS = "〔協議事項〕"
LIAISON = "〔関係機関協議〕"


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def _w(v) -> str:
    from .forms import wareki
    if isinstance(v, date):
        return wareki(v)
    try:
        return wareki(date.fromisoformat(str(v).strip().replace("/", "-"))) if str(v or "").strip() else ""
    except ValueError:
        return _cell(v)


def items_markdown(project: Path) -> str:
    from . import meeting_items
    path = Path(project) / "drafts" / meeting_items.LIST_NAME
    if not path.is_file():
        return (f"[要確認：協議・指示事項の処理一覧（drafts/{meeting_items.LIST_NAME}）がない。"
                "打合せ記録簿の下書きから「協議・指示事項の処理一覧を作る」で作る]")
    items = meeting_items.read_list(path)
    if not items:
        return f"[要確認：drafts/{meeting_items.LIST_NAME} に協議・指示事項がない]"
    lines = ["| 打合せ | No. | 打合年月日 | 区分 | 協議・指示事項 | 回答 | 対応状況 | 対応内容・反映先 |",
             "|---|---|---|---|---|---|---|---|"]
    for x in items:
        lines.append("| " + " | ".join(_cell(v) for v in (x.meeting, x.no, _w(x.day), x.kind, x.text, x.answer,
                                                             x.state or "[要確認：対応状況（技術者が書く）]", x.action)) + " |")
    lines += ["", f"（drafts/{meeting_items.LIST_NAME} から。対応状況は技術者が書いたもの）"]
    return "\n".join(lines) + "\n"


def liaison_markdown(project: Path) -> str:
    from . import liaison
    path = Path(project) / "drafts" / liaison.LIST_NAME
    if not path.is_file():
        return (f"[要確認：関係機関との協議の記録（drafts/{liaison.LIST_NAME}）がない。"
                "協議がなかったときはその旨を書く]")
    talks = liaison.load(path, [])
    if not talks:
        return f"[要確認：drafts/{liaison.LIST_NAME} に協議の記録がない。協議がなかったときはその旨を書く]"
    lines = ["| No. | 日付 | 相手 | 種類 | 内容 | 監督職員への報告日 | 監督職員の指示 |", "|---|---|---|---|---|---|---|"]
    for t in talks:
        lines.append("| " + " | ".join(_cell(v) for v in (t.no, _w(t.day), t.party, t.kind, t.what, _w(t.reported), t.order)) + " |")
    lines += ["", f"（drafts/{liaison.LIST_NAME} から。共通仕様書 第1114条・第1115条）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if ITEMS in text:
        text = text.replace(ITEMS, items_markdown(Path(project)).rstrip("\n"))
    if LIAISON in text:
        text = text.replace(LIAISON, liaison_markdown(Path(project)).rstrip("\n"))
    return text
