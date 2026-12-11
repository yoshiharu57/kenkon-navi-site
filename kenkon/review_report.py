"""照査報告書（Word）。

照査技術者が記入した照査チェックリスト（review/ に入れたもの、なければ output/ のもの）を集計し、
照査報告書の下書きを作る（栃木県業務委託共通仕様書 第1108条：節目ごとの照査報告書と完了時の全体の照査報告書）。
- 照査結果（○×－）・指摘事項・対応・所見は照査技術者の記入をそのまま写す。プログラムは合否を判断しない。
- ×で対応が空の項目、照査結果が未記入の項目は一覧にする。
- 署名・捺印の欄は空けておく（照査技術者・主任技術者が記入する）。
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from . import checklist
from . import ledger as ledger_mod
from .docx_writer import markdown_to_docx
from .forms import wareki

RESULTS = ("○", "×", "－")


@dataclass
class Result:
    path: Path
    source: Path
    counts: dict[str, int]
    open_items: list[str]
    blank_items: list[str]
    stages: list[str]


def _text(v) -> str:
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        return wareki(v)
    return "" if v is None else str(v).strip().replace("\n", " ").replace("|", "｜")


def _stage_match(stage: str, want: str | None) -> bool:
    return not want or stage == want or stage.split(" ")[0] == want


def build_markdown(led: ledger_mod.Ledger, filled: checklist.Filled, stage: str | None = None) -> tuple[str, Result]:
    team = led.get("体制") or {}
    keys = [k for k in filled.order if _stage_match(k[0], stage)]
    if not keys:
        raise checklist.ChecklistError(f"段階「{stage}」の照査項目がありません" if stage else "照査項目がありません")
    stages = list(dict.fromkeys(k[0] for k in keys))
    rows = {k: filled.rows.get(k, (None, None, None)) for k in keys}

    def result_of(k) -> str:
        v = _text(rows[k][0])
        return v if v in RESULTS else ("" if not v else "その他")

    lines = ["## 1. 照査の概要", "",
             "| 項目 | 内容 |", "|---|---|",
             f"| 照査の範囲 | {'、'.join(stages) if stage else '全段階（完了時の全体の照査）'} |",
             f"| 照査技術者 | {team.get('照査技術者') or '[要確認：照査技術者]'} |",
             f"| 主任技術者 | {team.get('主任技術者') or '[要確認：主任技術者]'} |",
             f"| 照査チェックリスト | {filled.source.name}（標準項目の版：{filled.info.get('標準項目の版') or '不明'}） |",
             "", "照査は照査チェックリストの項目ごとに行い、結果を下に集計した。根拠は栃木県業務委託共通仕様書 第1108条。", ""]

    counts_all = {r: 0 for r in (*RESULTS, "未記入")}
    lines += ["## 2. 照査結果の集計", "", "| 段階 | 項目数 | ○ | × | － | 未記入 |", "|---|---|---|---|---|---|"]
    for s in stages:
        ks = [k for k in keys if k[0] == s]
        c = {r: sum(1 for k in ks if result_of(k) == r) for r in RESULTS}
        c["未記入"] = len(ks) - sum(c.values())
        for r in counts_all:
            counts_all[r] += c[r]
        lines.append(f"| {s} | {len(ks)} | {c['○']} | {c['×']} | {c['－']} | {c['未記入']} |")
    lines.append(f"| 計 | {len(keys)} | {counts_all['○']} | {counts_all['×']} | {counts_all['－']} | {counts_all['未記入']} |")
    lines.append("")

    noted = [k for k in keys if result_of(k) == "×" or _text(rows[k][1])]
    open_items = [f"{k[0]}：{k[1]}" for k in keys if result_of(k) == "×" and not _text(rows[k][2])]
    lines += ["## 3. 指摘事項と対応", ""]
    if noted:
        lines += ["| No. | 段階 | 照査項目 | 結果 | 指摘事項 | 対応・確認日 |", "|---|---|---|---|---|---|"]
        for n, k in enumerate(noted, 1):
            res, finding, action = (_text(v) for v in rows[k])
            lines.append(f"| {n} | {k[0]} | {k[1]} | {res} | {finding or '[要確認：指摘事項]'} | "
                         f"{action or ('[要確認：対応]' if res == '×' else '')} |")
    else:
        lines.append("指摘事項はない。")
    lines.append("")
    if open_items:
        lines += ["対応が記入されていない指摘（照査結果が×）：", ""] + [f"- {t}" for t in open_items] + [""]

    blank_items = [f"{k[0]}：{k[1]}" for k in keys if result_of(k) == ""]
    lines += ["## 4. 照査結果が未記入の項目", ""]
    lines += [f"- {t}" for t in blank_items] if blank_items else ["なし。"]
    lines.append("")

    remark = _text(filled.footer.get("照査技術者 所見"))
    lines += ["## 5. 照査技術者の所見", "", remark or "[要確認：照査技術者の所見]", ""]
    lines += ["## 6. 署名", "",
              "| 区分 | 氏名 | 日付 | 署名・捺印 |", "|---|---|---|---|",
              f"| 照査技術者 | {team.get('照査技術者') or ''} |  |  |",
              f"| 主任技術者（確認） | {team.get('主任技術者') or ''} |  |  |", ""]
    res = Result(Path(), filled.source, counts_all, open_items, blank_items, stages)
    return "\n".join(lines), res


def run(project_dir: str | Path, stage: str | None = None, final: bool = False) -> Result:
    project = Path(project_dir)
    src = checklist.filled_source(project)
    if src is None:
        raise checklist.ChecklistError("照査チェックリストがありません。先に「整合チェック・照査チェックリストを作る」を実行し、"
                                       "照査技術者が記入したものを「照査」に入れてください")
    filled = checklist.read_filled(src)
    led = ledger_mod.load(project)
    text, res = build_markdown(led, filled, stage)
    if final and (res.blank_items or res.open_items):
        raise checklist.ChecklistError("照査結果が未記入の項目、または対応が未記入の指摘があるため、下書き表示を外せません")
    suffix = f"_段階{stage.split(' ')[0]}" if stage else ""
    title = "照査報告書" + (f"（{'、'.join(res.stages)}）" if stage else "")
    res.path = markdown_to_docx(text, project / "output" / f"照査報告書{suffix}.docx", ledger=led, title=title, draft=not final)
    return res
