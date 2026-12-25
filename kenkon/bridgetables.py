"""橋梁点検の報告書に入れる表（〔橋梁点検結果一覧〕〔第三者被害の記録〕）。

報告書の章の下書きに 〔橋梁点検結果一覧〕 と書くと、Word にするとき点検データ（bridge/*.yaml）から作った
橋ごとの一覧（橋梁名・路線名・橋長・架設年度・定期点検実施年月日・健全性の診断の区分・前回の区分）に置き換わる。
〔第三者被害の記録〕 は drafts/第三者被害の記録.csv の記録（部位・状態・応急措置・措置後の状態・次回点検までの
措置の要否）の表に置き換わる。〔橋梁諸元〕 は点検データの諸元、〔点検・調査履歴〕〔補修・補強履歴〕 は点検データの
「前回点検」と「履歴」（区分・年度・内容・資料。台帳・貸与資料から技術者が写す）の表に置き換わる。
〔損傷一覧〕 は点検データの状態の記録（様式2：構成要素・径間・部材番号・部材種別・変状の種類・前回との比較・写真）の表に置き換わる。

- 健全性の診断の区分は「診断（技術者記入）」の区分と確定者があるものだけを書く。確定していない橋は
  [要確認] にする（区分（案）は報告書に書かない。区分は技術者が決める）。
- 記録がない・点検データがないときも [要確認] にする（成果品の確認で残りとして見つかる）。
"""

from __future__ import annotations

import re
from pathlib import Path

RESULTS = "〔橋梁点検結果一覧〕"
THIRDPARTY = "〔第三者被害の記録〕"
SPECS = "〔橋梁諸元〕"
INSPECTIONS = "〔点検・調査履歴〕"
REPAIRS = "〔補修・補強履歴〕"
DAMAGES = "〔損傷一覧〕"
TARGETS = "〔点検対象橋梁一覧〕"
TOKENS = (RESULTS, THIRDPARTY, SPECS, INSPECTIONS, REPAIRS, DAMAGES, TARGETS)
SPEC_FIELDS = ("橋梁名", "路線名", "所在地", "架設年度", "橋長", "幅員", "橋梁形式", "路下条件", "緊急輸送道路", "占用物件")


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def results_markdown(project: Path, only: str = "") -> str:
    from . import bridge
    from .bridge import _RANK, _try_soundness, _wareki_text, normalize_soundness, wareki_fiscal_year
    rows, broken = _bridges(project, only)
    if not rows:
        return _none(only)
    lines = ["| No. | 橋梁名 | 路線名 | 橋長 | 架設年度 | 定期点検実施年月日 | 健全性の診断の区分 | 前回の区分 | 前回からの変化 |",
             "|---|---|---|---|---|---|---|---|---|"]
    count = {k: 0 for k in ("I", "II", "III", "IV")}
    pending = 0
    for n, insp in enumerate(rows, 1):
        b = insp.bridge
        fin = normalize_soundness(insp.final.get("健全性の診断の区分")) if insp.final.get("確定者") else None
        prev = _try_soundness(insp.previous.get("健全性の診断の区分"))
        if fin:
            count[fin] += 1
        else:
            pending += 1
        change = ""
        if fin and prev:
            change = "変化なし" if fin == prev else f"{prev}→{fin}（{'上がった' if _RANK[fin] > _RANK[prev] else '下がった'}）"
        day = _wareki_text(str(b.get("定期点検実施年月日") or "")) or "[要確認：定期点検実施年月日]"
        length = f"{_cell(b.get('橋長'))} m" if _cell(b.get("橋長")) and not _cell(b.get("橋長")).endswith("m") else _cell(b.get("橋長"))
        lines.append("| " + " | ".join(_cell(v) for v in (
            n, b.get("橋梁名"), b.get("路線名") or "[要確認：路線名]", length or "[要確認：橋長]",
            wareki_fiscal_year(b.get("架設年度", "")) or "[要確認：架設年度（不明なら「不明」）]", day,
            fin or "[要確認：健全性の診断の区分（技術者が確定する）]", prev or "", change)) + " |")
    lines.append("")
    total = "、".join(f"{k} {v}橋" for k, v in count.items() if v)
    lines.append(f"点検した橋：{len(rows)}橋" + (f"（{total}）" if total else "")
                 + (f"。区分が確定していない橋：{pending}橋" if pending else ""))
    lines.append("")
    lines.append(f"健全性の診断の区分は「診断（技術者記入）」の区分（確定者のあるもの）。準拠：{bridge.GUIDELINE}")
    if broken:
        lines += ["", f"[要確認：読めない点検データがある（{'、'.join(broken)}）]"]
    return "\n".join(lines) + "\n"


def _none(only: str) -> str:
    if only:
        return f"[要確認：橋梁名「{only}」の点検データ（bridge/*.yaml）がない。印の橋梁名を点検データの橋梁名と同じにする]"
    return _NO_DATA


def _bridges(project: Path, only: str = ""):
    """点検データ（only があればその橋梁名のものだけ）と、読めないファイル。"""
    from . import bridge
    out, broken = [], []
    for f in bridge.data_files(project):
        try:
            insp = bridge.load(f)
        except Exception:
            broken.append(f.name)
            continue
        name = str(insp.bridge.get("橋梁名") or "").strip()
        if name and name != bridge.PLACEHOLDER and (not only or name == only):
            out.append(insp)
    return out, broken


_NO_DATA = "[要確認：点検データ（bridge/*.yaml）がない。「点検調書と国交省の点検記録様式1〜3を作る」で作ってから Word にする]"


def specs_markdown(project: Path, only: str = "") -> str:
    from .bridge import wareki_fiscal_year
    items, broken = _bridges(project, only)
    if not items:
        return _none(only)
    lines = ["| " + " | ".join(SPEC_FIELDS) + " |", "|" + "---|" * len(SPEC_FIELDS)]
    for insp in items:
        b = insp.bridge
        vals = [wareki_fiscal_year(b.get(k, "")) if k == "架設年度" else b.get(k, "") for k in SPEC_FIELDS]
        lines.append("| " + " | ".join(_cell(v) or "[要確認]" for v in vals) + " |")
    lines += ["", "（点検データ（bridge/*.yaml）の諸元。様式1と同じ値）"]
    if broken:
        lines += ["", f"[要確認：読めない点検データがある（{'、'.join(broken)}）]"]
    return "\n".join(lines) + "\n"


TARGET_FIELDS = ("橋梁名", "路線名", "所在地", "橋長", "幅員", "橋梁形式", "架設年度")


def targets_markdown(project: Path, only: str = "") -> str:
    """点検する橋の一覧（業務計画書・報告書の「点検対象橋梁一覧表」）。橋梁一覧（bridge/橋梁一覧.csv）の順。諸元が空の欄と、一覧にない橋は点検データから。"""
    from . import bridge, ledger
    data = {str(i.bridge.get("橋梁名") or "").strip(): i.bridge for i in _bridges(project, only)[0]}
    f = project / "bridge" / bridge.LIST_NAME
    rows = [r for r in (bridge.read_list(f) if f.is_file() else []) if r.get("橋梁名") and (not only or r["橋梁名"] == only)]
    rows += [{"橋梁名": n} for n in data if n not in {r["橋梁名"] for r in rows}]
    if not rows:
        return _none(only) if only else "[要確認：点検する橋の一覧（bridge/橋梁一覧.csv。特記仕様書の別紙一覧表から写す）がない]"
    lines = ["| No. | " + " | ".join(TARGET_FIELDS) + " |", "|" + "---|" * (len(TARGET_FIELDS) + 1)]
    for n, r in enumerate(rows, 1):
        vals = []
        for k in TARGET_FIELDS:
            v = str(r.get(k) or data.get(r["橋梁名"], {}).get(k) or "").strip()
            v = bridge.wareki_fiscal_year(v) if k == "架設年度" else f"{v}m" if k in ("橋長", "幅員") and re.fullmatch(r"[\d.]+", v) else v
            vals.append(_cell(v) or f"[要確認：{k}]")
        lines.append(f"| {n} | " + " | ".join(vals) + " |")
    lines += ["", "（橋梁一覧（bridge/橋梁一覧.csv）と点検データの諸元から写した）"]
    total = sum(float(x.get("数量") or 0) for x in ledger.load(project).get("業務内容") or []
                if isinstance(x, dict) and str(x.get("単位") or "").strip() == "橋" and isinstance(x.get("数量"), (int, float)))
    if total and total != len(rows) and not only:
        lines += ["", f"[要確認：一覧は {len(rows)}橋だが、業務台帳の業務内容は {total:g}橋]"]
    return "\n".join(lines) + "\n"


def history_markdown(project: Path, kinds: tuple[str, ...], only: str = "") -> str:
    from .bridge import _try_soundness, _wareki_text
    items, broken = _bridges(project, only)
    if not items:
        return _none(only)
    what = "・".join(kinds)
    lines = ["| 橋梁名 | 区分 | 年度 | 内容 | 資料 |", "|---|---|---|---|---|"]
    for insp in items:
        name = insp.bridge.get("橋梁名")
        rows = [r for r in insp.history if any(k in r["区分"] for k in kinds)]
        prev = insp.previous or {}
        if "点検" in kinds and (prev.get("実施年月日") or prev.get("健全性の診断の区分")):
            day = str(prev.get("実施年月日") or "")
            sound = _try_soundness(prev.get("健全性の診断の区分"))
            if not any(r["区分"].startswith("点検") and day[:4] and r["年度"].startswith(day[:4]) for r in rows):
                rows.insert(0, {"区分": "点検", "年度": _wareki_text(day) if day else "[要確認]",
                                "内容": "定期点検" + (f"（健全性の診断の区分 {sound}）" if sound else ""), "資料": "前回の点検調書"})
        if not rows:
            lines.append(f"| {_cell(name)} | [要確認：{what}の履歴（台帳・貸与資料で確かめ、点検データの「履歴」に書く。なければ「なし」）] |  |  |  |")
            continue
        for r in rows:
            year = r["年度"]
            if year and year.isdigit() and len(year) == 4:
                from .bridge import wareki_fiscal_year
                year = wareki_fiscal_year(year)
            lines.append("| " + " | ".join(_cell(v) for v in (name, r["区分"], year, r["内容"], r["資料"])) + " |")
    lines += ["", f"（点検データの「前回点検」と「履歴」。{what}の履歴は台帳・貸与資料から技術者が写す）"]
    if broken:
        lines += ["", f"[要確認：読めない点検データがある（{'、'.join(broken)}）]"]
    return "\n".join(lines) + "\n"


def damages_markdown(project: Path, only: str = "") -> str:
    items, broken = _bridges(project, only)
    if not items:
        return _none(only)
    lines = ["| 橋梁名 | 構成要素 | 径間 | 部材番号 | 部材種別 | 変状の種類 | 前回との比較 | 写真 | 備考 |",
             "|---|---|---|---|---|---|---|---|---|"]
    for insp in items:
        name = insp.bridge.get("橋梁名")
        recs = [(c.name, r) for c in insp.components for r in c.records if r.member_no or r.deformation or r.photos or r.note]
        if not recs:
            lines.append(f"| {_cell(name)} | [要確認：状態の記録（様式2）がない。変状がなければ「なし」と書く] |  |  |  |  |  |  |  |")
        for comp, r in recs:
            lines.append("| " + " | ".join(_cell(v) for v in (name, comp, r.span, r.member_no, r.member_type, r.deformation,
                                                               r.change, "、".join(r.photos), r.note)) + " |")
    lines += ["", "（点検データの状態の記録（様式2）。写真は photos/ のファイル名・写真台帳の番号と同じ）"]
    if broken:
        lines += ["", f"[要確認：読めない点検データがある（{'、'.join(broken)}）]"]
    return "\n".join(lines) + "\n"


def thirdparty_markdown(project: Path, only: str = "") -> str:
    from . import thirdparty
    from .bridge import _wareki_text
    path = Path(project) / "drafts" / thirdparty.LIST_NAME
    if not path.is_file():
        return (f"[要確認：第三者被害の記録（drafts/{thirdparty.LIST_NAME}）がない。"
                "「第三者被害・応急措置の記録を作る」で作り、おそれのある箇所がなければその旨を書く]")
    records = [r for r in thirdparty.read_list(path) if not only or r.bridge == only]
    if only and not records:
        return f"[要確認：第三者被害の記録に「{only}」の記録がない。第三者被害のおそれのある箇所がなかったときは、その旨を書いてこの行を消す]"
    if not records:
        return (f"[要確認：第三者被害の記録（drafts/{thirdparty.LIST_NAME}）に記録がない。"
                "第三者被害のおそれのある箇所がなかったときは、その旨を書いてこの行を消す]")
    lines = ["| No. | 橋梁名 | 部位・部材番号 | 状態 | 応急措置 | 措置日 | 措置後の状態 | 次回点検までの措置の要否 |",
             "|---|---|---|---|---|---|---|---|"]
    for n, r in enumerate(records, 1):
        lines.append("| " + " | ".join(_cell(v) for v in (
            n, r.bridge, r.part or "[要確認：部位・部材番号]", r.state or "[要確認：状態]",
            r.measure or "[要確認：応急措置（しなかったときは「なし」と書く）]", _wareki_text(r.measured) if r.measured else "",
            r.after, r.need or "[要確認：次回点検までの措置の要否（技術者が書く）]")) + " |")
    lines += ["", f"（drafts/{thirdparty.LIST_NAME} の記録。{thirdparty.BASIS} 5. 健全性の診断の区分の決定・様式3 特記事項）"]
    return "\n".join(lines) + "\n"


_TOKEN_RE = re.compile(r"〔(橋梁点検結果一覧|第三者被害の記録|橋梁諸元|点検・調査履歴|補修・補強履歴|損傷一覧|点検対象橋梁一覧)(?:[：:]([^〕]+))?〕")


def expand(text: str, project: Path, led=None) -> str:
    """下書きの 〔橋梁点検結果一覧〕〔第三者被害の記録〕〔橋梁諸元〕〔点検・調査履歴〕〔補修・補強履歴〕〔損傷一覧〕 を表に置き換える。
    〔橋梁諸元：○○橋〕 のように橋梁名をつけると、その橋だけの表になる（橋ごとの節に使う）。"""
    if "〔" not in text:
        return text
    project = Path(project)
    fns = {"点検対象橋梁一覧": lambda o: targets_markdown(project, o),
           "橋梁点検結果一覧": lambda o: results_markdown(project, o), "第三者被害の記録": lambda o: thirdparty_markdown(project, o),
           "橋梁諸元": lambda o: specs_markdown(project, o), "損傷一覧": lambda o: damages_markdown(project, o),
           "点検・調査履歴": lambda o: history_markdown(project, ("点検", "調査"), o),
           "補修・補強履歴": lambda o: history_markdown(project, ("補修", "補強"), o)}
    return _TOKEN_RE.sub(lambda m: fns[m.group(1)]((m.group(2) or "").strip()).rstrip("\n"), text)
