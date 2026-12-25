"""比較検討の記録と 〔比較検討：…〕（kenkon/compare.py）。"""

import shutil
from pathlib import Path

import pytest

from kenkon import compare, ledger, progress, review_plan

ROOT = Path(__file__).resolve().parent.parent


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _row(study, plan, cost="", adopt="", why="", **more):
    return {"検討": study, "案": plan, "概要": "構造の説明", compare.COST: cost, "採用": adopt, "選定理由": why, **more}


def _write(p, *rows, head=compare.COLUMNS):
    compare.write_list(p / "drafts" / compare.LIST_NAME, list(rows), head)


def test_table_and_ratio(job):
    _write(job, _row("擁壁構造", "重力式", "12,000", "採用", "工期が短い", 施工性="よい", 走行性="同じ"), _row("", "Ｌ型", "11,000千円"),
           _row("管の形式", "A管"), head=(*compare.COLUMNS, "走行性"))
    text = review_plan.expand_all("〔比較検討：擁壁構造〕", job)
    assert "| 項目 | 重力式 | Ｌ型 |" in text
    assert "| 概算工事費（千円） | 12,000 | 11,000 |" in text and "| 1.09 | 1.00 |" in text      # 12000/11000=1.0909
    assert "| 施工性 | よい | [要確認：施工性] |" in text and "| 走行性 | 同じ |" in text
    assert "維持管理性" not in text and "A管" not in text                                       # 使わない項目・ほかの検討は出さない
    assert "「重力式」を採用する" in text and "- 工期が短い" in text
    assert "A管" in review_plan.expand_all("〔比較検討〕", job)
    notes = "\n".join(compare.check(job, *compare.load(job)))
    assert "いちばん安い案ではありません" in notes and "管の形式：案が1つ" in notes and "管の形式：採用する案が決まっていません" in notes


def test_cost_units():
    assert compare.cost("１２，３００") == 12300 and compare.cost("0") is None
    for bad in ("1.2億円", "12,300円", "約100", ""):
        assert compare.cost(bad) is None
    assert compare.ratios([{compare.COST: "100"}, {compare.COST: "100円"}]) is None
    assert compare.ratios([{compare.COST: "200"}, {compare.COST: "201"}]) == ["1.00", "1.01"]      # 1.005 は四捨五入


def test_undecided_and_two_adopted(job):
    _write(job, _row("X", "a"), _row("X", "b"))
    assert "[要確認：「X」で採用する案（技術者が決めて" in compare.markdown(job, "X")
    _write(job, _row("X", "a", adopt="採用"), _row("X", "b", adopt="採用"))
    t = compare.markdown(job, "X")
    assert "2つ以上" in t and "を採用する。" not in t
    assert "「Y」の比較検討の記録" in compare.markdown(job, "Y")


def test_run_adds_rows_from_tokens(job):
    from docx import Document
    from PIL import Image
    (job / "drafts" / "報告書_第9章_比較.md").write_text(
        "# 第9章 比較\n\n〔比較検討：ゲート形式〕\n\n[要確認：例 〔比較検討：例の形式〕]\n", encoding="utf-8")
    res = compare.run(job)
    assert res.path is None and res.added == ["ゲート形式"] and not compare.recorded(job)
    assert len(compare.load(job)[1]) == 3 and compare.run(job).added == []
    (job / "figures").mkdir(exist_ok=True)
    Image.new("RGB", (400, 300), "white").save(job / "figures" / "a.png")
    _write(job, _row("ゲート形式", "スライド、手動", "100", "採用", "安い", 図="a.png"), _row("ゲート形式", "フラップ", "120", "不採用", 図="zz.png"))
    res = compare.run(job)
    assert res.path.name == compare.OUT_NAME and any("にない図：zz.png" in n for n in res.notes)
    _write(job, _row("ゲート形式", "スライド、手動", "100", "採用", "安い", 図="a.png"), _row("ゲート形式", "フラップ", "120", "不採用"))
    res = compare.run(job, draft=False)
    assert not res.notes and not res.pending and len(Document(str(res.path)).inline_shapes) == 1
    step = next(x for x in progress.steps(job, ledger.load(job)) if x.label == "比較検討")
    assert step.status == progress.DONE
    _write(job, _row("ゲート形式", "a"), _row("ゲート形式", "b"))
    with pytest.raises(compare.CompareError):
        compare.run(job, draft=False)


def test_find():
    all_ = {"地盤改良工": [], "管の形式（呑口側）": []}
    assert compare.find(all_, "地盤改良工法") == [] and compare.find(all_, "管の形式") == ["管の形式（呑口側）"]


def test_broken(job):
    (job / "drafts" / compare.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert compare.markdown(job).startswith("[要確認：比較検討の記録（") and not compare.recorded(job)


def test_subject():
    for t, w in {"擁壁構造比較": "擁壁構造", "函渠構造比較検討": "函渠構造", "ゲート形式の選定": "ゲート形式", "橋梁形式比較表": "橋梁形式",
                 "函体構造形式の検討": "函体構造形式", "電線共同溝整備方式の選定": "電線共同溝整備方式"}.items():
        assert compare.subject(t) == w
    for t in ("選定方式", "基礎形式の検討の流れ", "伸縮装置の伸縮量計算と形式選定", "橋座幅の検討", "構造形式", "設計条件の選定"):
        assert compare.subject(t) == ""
