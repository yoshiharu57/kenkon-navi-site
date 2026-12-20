"""業務計画書・報告書の 〔業務項目〕〔貸与資料〕 を表に置き換える。

- 〔業務項目〕：業務台帳の業務内容（項目・数量・単位・備考）。数量は台帳からそのまま写す（計算しない）。
- 〔貸与資料〕：貸与資料管理簿（drafts/貸与資料管理簿.csv）の資料名・形態・受領日、なければ業務台帳の貸与資料。
台帳・記録にないときは [要確認]。
"""

from __future__ import annotations

from pathlib import Path

ITEMS = "〔業務項目〕"
LOANS = "〔貸与資料〕"


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def _qty(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return _cell(v)


def items_markdown(project: Path, led=None) -> str:
    from . import ledger
    led = led if led is not None else ledger.load(Path(project))
    rows = [x for x in led.get("業務内容") or [] if isinstance(x, dict) and str(x.get("項目") or "").strip()]
    if not rows:
        return "[要確認：業務項目（業務台帳の業務内容が空。特記仕様書・設計書で確かめる）]"
    lines = ["| No. | 業務項目 | 数量 | 単位 | 備考 |", "|---|---|---|---|---|"]
    for n, x in enumerate(rows, 1):
        q = _qty(x.get("数量"))
        lines.append(f"| {n} | {_cell(x.get('項目'))} | {q or '[要確認：数量]'} | {_cell(x.get('単位')) or ('[要確認：単位]' if q else '')} "
                     f"| {_cell(x.get('備考'))} |")
    lines += ["", "（業務台帳の業務内容から写した。数量は設計書による）"]
    return "\n".join(lines) + "\n"


def loans_markdown(project: Path, led=None) -> str:
    from . import ledger, loans
    from .forms import wareki
    from datetime import date
    project = Path(project)
    path = project / "drafts" / loans.LIST_NAME
    rows: list[tuple[str, str, str, str]] = []
    src = f"貸与資料管理簿（drafts/{loans.LIST_NAME}）"
    if path.is_file():
        for x in loans.read_list(path):
            try:
                got = wareki(date.fromisoformat(x.received.strip().replace("/", "-"))) if x.received.strip() else ""
            except ValueError:
                got = x.received
            rows.append((x.name, x.form, got, x.note))
    if not rows:
        led = led if led is not None else ledger.load(project)
        rows = [(str(v).strip(), "", "", "") for v in led.get("貸与資料") or [] if str(v).strip()]
        src = "業務台帳の貸与資料"
    if not rows:
        return "[要確認：貸与資料（特記仕様書。貸与資料がなければ「なし」と書く）]"
    lines = ["| No. | 資料名 | 形態 | 受領日 | 備考 |", "|---|---|---|---|---|"]
    lines += [f"| {n} | {_cell(a)} | {_cell(b)} | {_cell(c)} | {_cell(d)} |" for n, (a, b, c, d) in enumerate(rows, 1)]
    lines += ["", f"（{src}から。貸与資料は管理簿で受領から返却まで管理する（共通仕様書 第1113条））"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if ITEMS in text:
        text = text.replace(ITEMS, items_markdown(Path(project), led).rstrip("\n"))
    if LOANS in text:
        text = text.replace(LOANS, loans_markdown(Path(project), led).rstrip("\n"))
    return text
