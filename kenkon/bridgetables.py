"""橋梁点検の報告書に入れる表（〔橋梁点検結果一覧〕〔第三者被害の記録〕）。

報告書の章の下書きに 〔橋梁点検結果一覧〕 と書くと、Word にするとき点検データ（bridge/*.yaml）から作った
橋ごとの一覧（橋梁名・路線名・橋長・架設年度・定期点検実施年月日・健全性の診断の区分・前回の区分）に置き換わる。
〔第三者被害の記録〕 は drafts/第三者被害の記録.csv の記録（部位・状態・応急措置・措置後の状態・次回点検までの
措置の要否）の表に置き換わる。

- 健全性の診断の区分は「診断（技術者記入）」の区分と確定者があるものだけを書く。確定していない橋は
  [要確認] にする（区分（案）は報告書に書かない。区分は技術者が決める）。
- 記録がない・点検データがないときも [要確認] にする（成果品の確認で残りとして見つかる）。
"""

from __future__ import annotations

from pathlib import Path

RESULTS = "〔橋梁点検結果一覧〕"
THIRDPARTY = "〔第三者被害の記録〕"
TOKENS = (RESULTS, THIRDPARTY)


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def results_markdown(project: Path) -> str:
    from . import bridge
    from .bridge import _RANK, _try_soundness, _wareki_text, normalize_soundness, wareki_fiscal_year
    rows, broken = [], []
    for f in bridge.data_files(project):
        try:
            insp = bridge.load(f)
        except Exception:  # 点検データの誤りは「点検調書」の作成で知らせる
            broken.append(f.name)
            continue
        name = str(insp.bridge.get("橋梁名") or "").strip()
        if not name or name == bridge.PLACEHOLDER:
            continue
        rows.append(insp)
    if not rows:
        return "[要確認：点検データ（bridge/*.yaml）がない。「点検調書と国交省の点検記録様式1〜3を作る」で作ってから Word にする]"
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
            n, b.get("橋梁名"), b.get("路線名"), length, wareki_fiscal_year(b.get("架設年度", "")), day,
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


def thirdparty_markdown(project: Path) -> str:
    from . import thirdparty
    from .bridge import _wareki_text
    path = Path(project) / "drafts" / thirdparty.LIST_NAME
    if not path.is_file():
        return (f"[要確認：第三者被害の記録（drafts/{thirdparty.LIST_NAME}）がない。"
                "「第三者被害・応急措置の記録を作る」で作り、おそれのある箇所がなければその旨を書く]")
    records = thirdparty.read_list(path)
    if not records:
        return (f"[要確認：第三者被害の記録（drafts/{thirdparty.LIST_NAME}）に記録がない。"
                "第三者被害のおそれのある箇所がなかったときは、その旨を書いてこの行を消す]")
    lines = ["| No. | 橋梁名 | 部位・部材番号 | 状態 | 応急措置 | 措置日 | 措置後の状態 | 次回点検までの措置の要否 |",
             "|---|---|---|---|---|---|---|---|"]
    for n, r in enumerate(records, 1):
        lines.append("| " + " | ".join(_cell(v) for v in (
            n, r.bridge, r.part, r.state, r.measure or "なし", _wareki_text(r.measured) if r.measured else "",
            r.after, r.need or "[要確認：次回点検までの措置の要否（技術者が書く）]")) + " |")
    lines += ["", f"（drafts/{thirdparty.LIST_NAME} の記録。{thirdparty.BASIS} 5. 健全性の診断の区分の決定・様式3 特記事項）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path) -> str:
    """下書きの 〔橋梁点検結果一覧〕〔第三者被害の記録〕 を表に置き換える。"""
    if RESULTS in text:
        text = text.replace(RESULTS, results_markdown(Path(project)).rstrip("\n"))
    if THIRDPARTY in text:
        text = text.replace(THIRDPARTY, thirdparty_markdown(Path(project)).rstrip("\n"))
    return text
