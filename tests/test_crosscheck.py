"""記録と本文の値の食い違い（kenkon/crosscheck.py）。"""

import shutil
from pathlib import Path

import pytest

from kenkon import check, compare, conditions, crosscheck as cc, specs

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "R1_見本"
    shutil.copytree(ROOT / "samples" / "design", p)
    return p


def _find(job, *texts):
    return cc.find(job, [(f"drafts/報告書_第{n}章.md", t) for n, t in enumerate(texts, 1)])


def _specs(job, *items):
    specs.write_list(job / "drafts" / specs.LIST_NAME, [specs.Item(*x) for x in items])


@pytest.mark.parametrize("a,b,want", [("200m", "200.0 m", True), ("0.8m", "800mm", True), ("1,250台/日", "1250 台/日", True), ("５％", "5%", True), ("40km/h", "50km/h", False),
                                      ("14400", "14.4m", None), ("5%", "5m", None), ("第3種第2級", "第3種第3級", None), ("ブロック張", "ブロック張り", True), ("石張り", "ブロック張り", False), ("5以上", "6", None)])
def test_same(a, b, want):
    assert cc.same(a, b) is want


def test_records_and_text(job):
    conditions.write_list(job / "drafts" / conditions.DESIGN.list_name, [conditions.Condition("設計条件", "車線幅員", "3.25m"), conditions.Condition("設計条件", "設計速度", "50km/h")])
    _specs(job, ("", "幅員構成", "車線の幅員", "3.00", "", "", "m"), ("", "平面計画", "最小曲線半径", "200", "≧", "150", "m"), ("交差点", "平面計画", "最小曲線半径", "60", "", "", "m"))
    got = _find(job, "最小曲線半径は 200m とした。\n設計速度は 50km/h である。交差点の最小曲線半径は60mである。\n",
                "最小曲線半径は、180m とする。\n設計速度40km/hで設計した。\n\n最小曲線半径は180mである。\n交差点の最小曲線半径は 50m である。")
    text = "\n".join(f"{x.file}:{x.line} {x.message}" for x in got)
    assert "「車線の幅員」の採用値 3.00m が、設計条件の一覧（2行目）の設定値 3.25m と違います" in text
    assert "第2章.md:1 本文の「最小曲線半径」180m が、記録（drafts/設計諸元.csv 3行目）の 200m と違います（同じ値がほか 1か所）" in text
    assert "第2章.md:2 本文の「設計速度」40km/h" in text and "の 60m と違います" in text and "第1章" not in text and len(got) == 4


def test_not_compared(job):
    _specs(job, ("", "平面計画", "最小曲線半径", "200", "≧", "150", "m"), ("", "橋長", "橋長", "14.4", "", "", "m"))
    assert _find(job, "最小曲線半径は 150m 以上とする。\n現況の最小曲線半径は 80m である。\n| 最小曲線半径 | 150 |\n第1案の最小曲線半径は 90m である。\n"
                      "[要確認：最小曲線半径は 10m か]\n計画最小曲線半径は 90m である。\n上流側の最小曲線半径は 90m である。\n橋長は3径間で割る。\n橋長 14400 とする。\n# 橋長 20m\n") == []


def test_text_only(job):
    assert len(_find(job, "設計速度は 40km/h とする。", "設計速度は 50km/h とする。")) == 1
    assert _find(job, "計画高水位は 1.0m である。計画高水位は 2.0m である。", "計画高水位は 3.0m である。計画高水位は 4.0m である。") == []       # 場所ごとの値


def test_adopted_plan(job):
    compare.write_list(job / "drafts" / compare.LIST_NAME, [{compare.STUDY: "橋梁形式", compare.PLAN: "第１案 PC床版橋", compare.ADOPT: compare.NO}, {compare.PLAN: "第2案 鋼橋", compare.ADOPT: compare.YES}])
    got = _find(job, "以上より第１案（PC床版橋）を採用する。\n第2案を採用した。\n第1案を採用しない。\n第1案を採用した場合は費用が増える。")
    assert [x.line for x in got] == [1] and "採用になっているのは 第2案 です" in got[0].message


def test_in_check(job):
    _specs(job, ("", "平面計画", "最小曲線半径", "200", "", "", "m"))
    (job / "drafts" / "報告書_第3章_設計.md").write_text("# 第3章 設計\n\n最小曲線半径は 180m とする。\n", encoding="utf-8")
    out, _, findings = check.run(job)
    assert [f.line for f in findings if f.kind == cc.KIND] == [3] and "図面・計算書で確かめてください" in out.read_text(encoding="utf-8")
    from openpyxl import load_workbook
    book = load_workbook(out.parent / "照査チェックリスト.xlsx")
    row = next(r for ws in book for r in ws.iter_rows(values_only=True) if "設計条件・諸元の値の一致" in r)
    assert any("180m" in str(v) for v in row)
    (job / "drafts" / specs.LIST_NAME).write_text("a\n1\n", encoding="utf-8")       # 読めない記録があっても止まらない
    assert not [f for f in check.run(job)[2] if f.kind == cc.KIND]
