"""業務の進み具合（業務の画面と python -m kenkon status）。

業務フォルダのファイルから、手順ごとの状態を機械的に調べる。内容の良し悪しは判断しない。
- 済：成果がある
- 要確認：成果はあるが、元のデータの方が新しい（作り直しが必要）、照査技術者の記入待ち など
- 未：まだ作っていない
- 対象外：資料がないなど、この業務では手順に当たらない
ページを開くたびに調べるので、ファイルの有無と更新日時だけを見る（重い読み込みはしない）。
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

DONE, CHECK, TODO, NA = "済", "要確認", "未", "対象外"


@dataclass
class Step:
    label: str
    status: str
    detail: str = ""
    action: str = ""   # 次に使うボタン（BUTTONS のキー）

    @property
    def button(self) -> str:
        return BUTTONS.get(self.action, "")


# 業務の画面のボタン名（project.html と合わせる）。CLI では python -m kenkon <キー> に当たる
BUTTONS = {
    "ledger": "台帳を開く",
    "extract": "発注者資料（PDF）から文字を取り出す",
    "docx": "Wordを作る",
    "form": "様式に差し込む",
    "schedule": "業務工程表を作る",
    "quantity": "数量計算書を作る",
    "bridge": "点検調書と国交省の点検記録様式1〜3を作る",
    "env": "確認種リスト・重要種照合を作る",
    "photos": "写真台帳を作る",
    "check": "整合チェック・照査チェックリストを作る",
    "review": "照査報告書を作る",
    "delivery": "成果品をまとめる",
    "edelivery": "電子納品の事前確認",
}


def _files(d: Path, pattern: str) -> list[Path]:
    return sorted(f for f in d.glob(pattern) if f.is_file() and not f.name.startswith((".", "~$"))) if d.is_dir() else []


def _newest(paths: list[Path]) -> float:
    return max((p.stat().st_mtime for p in paths), default=0.0)


def _made(outs: list[Path], sources: list[Path], label: str, action: str, what: str = "") -> Step:
    """成果 outs と元データ sources の新旧で状態を決める。"""
    if not outs:
        return Step(label, TODO, what or "まだ作っていません", action)
    if sources and _newest(sources) > min(o.stat().st_mtime for o in outs) + 1:
        return Step(label, CHECK, "元のデータが成果より新しくなっています。作り直してください", action)
    return Step(label, DONE, "、".join(o.name for o in outs[:3]) + (" ほか" if len(outs) > 3 else ""), action)


def _edelivery_ng(path: Path) -> int | None:
    """電子納品_事前確認.xlsx の「要修正」の件数（結果は D 列、5行目から）。読めなければ None。"""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        try:
            return sum(1 for (v,) in wb.worksheets[0].iter_rows(min_row=5, min_col=4, max_col=4, values_only=True) if v == "要修正")
        finally:
            wb.close()
    except Exception:  # noqa: BLE001 - 進み具合の表示は止めない
        return None


def steps(project: Path, led) -> list[Step]:
    p = Path(project)
    out, kind = p / "output", str(led.get("業務区分") or "")
    errs = [i for i in led.issues if i.level == "エラー"]
    s: list[Step] = [Step("業務台帳", CHECK if errs else DONE, f"エラー {len(errs)}件" if errs else "エラーなし", "ledger")]

    pdfs = _files(p / "input", "*.pdf")
    if not pdfs:
        s.append(Step("発注者資料の文字の取り出し", NA, "input/ に PDF がありません", "extract"))
    else:
        s.append(_made(_files(p / "input" / "_text", "*"), pdfs, "発注者資料の文字の取り出し", "extract"))

    plan_md = _files(p / "drafts", "*計画書*.md")
    plan_doc = _files(out, "*計画書*.docx")
    if plan_doc:
        s.append(_made(plan_doc, plan_md, "業務計画書（Word）", "docx"))
    else:
        s.append(Step("業務計画書（Word）", CHECK if plan_md else TODO,
                      "下書きはあるが Word にしていません" if plan_md else "契約締結後14日以内に提出（共通仕様書 第1112条）", "docx"))

    sched = _files(p / "schedule", "*.yaml")
    s.append(_made(_files(out, "業務工程表.xlsx"), sched, "業務工程表", "schedule"))

    meetings = _files(p / "drafts", "*打合せ*.md")
    planned = (led.get("打合せ") or {}).get("回数")
    s.append(Step("打合せ記録簿", DONE if meetings else TODO,
                  f"下書き {len(meetings)}件" + (f"（台帳の打合せ回数 {planned}回）" if planned else ""), "form"))

    if kind == "設計":
        survey = _files(p / "drafts", "*踏査*.md") + _files(out, "*踏査*.docx")
        s.append(Step("現地踏査報告書", DONE if survey else TODO, "、".join(f.name for f in survey[:2]) or "まだ作っていません", "docx"))
        yamls = _files(p / "quantities", "*.yaml")
        if yamls:
            s.append(_made(_files(out, "数量計算書_*.xlsx") + _files(out, "数量集計表.xlsx"), yamls, "数量計算書・数量集計表", "quantity"))
        else:
            s.append(Step("数量計算書・数量集計表", TODO, "quantities/ に数量計算データがありません", "quantity"))
    if kind == "橋梁点検":
        data = _files(p / "bridge", "*.yaml")
        s.append(_made(_files(out, "点検記録様式_*.xlsx"), data + _files(p / "photos", "*"), "点検調書・国交省の点検記録様式", "bridge",
                       "" if data else "bridge/ に点検データ（inspection.yaml）がありません"))
    if kind == "環境調査":
        s.append(_made(_files(out, "確認種リスト*.xlsx"), _files(p / "env", "*"), "確認種リスト・重要種の照合", "env"))

    photos = [f for f in _files(p / "photos", "*") if f.suffix.lower() in (".jpg", ".jpeg", ".png")]
    if photos:
        s.append(_made(_files(out, "写真台帳.xlsx"), photos + _files(p / "photos", "写真台帳.csv"), "写真台帳", "photos"))
    else:
        s.append(Step("写真台帳", NA, "photos/ に写真がありません", "photos"))

    checklist = _files(out, "照査チェックリスト.xlsx")
    reviewed = _files(p / "review", "*.xlsx")
    if not checklist:
        s.append(Step("整合チェック・照査チェックリスト", TODO, "まだ作っていません", "check"))
    elif not reviewed:
        s.append(Step("整合チェック・照査チェックリスト", CHECK, "照査技術者の記入待ち（記入したものを「照査」にアップロードする）"))
    else:
        s.append(Step("整合チェック・照査チェックリスト", DONE, f"記入済み：{reviewed[-1].name}", "check"))
    s.append(_made(_files(out, "照査報告書*.docx"), reviewed, "照査報告書", "review"))

    if kind == "設計":
        ed = _made(_files(out, "電子納品_事前確認.xlsx"), _files(p / "delivery", "*"), "電子納品の事前確認", "edelivery")
        ng = _edelivery_ng(out / "電子納品_事前確認.xlsx") if ed.status == DONE else None
        if ng:
            ed.status, ed.detail = CHECK, f"要修正 {ng}件（電子納品_事前確認.xlsx）"
        s.append(ed)
    zips = _files(out, "成果品_*.zip")
    if zips:
        s.append(_made(zips, _files(out, "*.docx") + _files(out, "*.xlsx") + _files(p / "delivery", "*"), "成果品のまとめ（ZIP）", "delivery"))
    else:
        listed = _files(out, "成果品一覧.xlsx")
        s.append(Step("成果品のまとめ（ZIP）", CHECK if listed else TODO,
                      "成果品一覧.xlsx の指摘を直す（下書き表示・[要確認] の残りなど）" if listed else "まだ作っていません", "delivery"))
    return s


def summary(items: list[Step]) -> dict[str, int]:
    return {k: sum(1 for i in items if i.status == k) for k in (DONE, CHECK, TODO, NA)}
