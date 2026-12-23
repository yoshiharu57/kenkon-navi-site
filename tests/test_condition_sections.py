"""報告書の「設計速度」「計画交通量」などの節と、設計条件の一覧。"""

import shutil
from pathlib import Path

import pytest

from kenkon import conditions, ledger, outline, progress, review_plan

ROOT = Path(__file__).resolve().parent.parent
C = conditions.Condition


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def test_titles():
    w = conditions.section_words
    assert w("道路区分および設計速度") == ("道路の区分", "設計速度")
    assert w("計画交通量") == ("計画交通量",) and w("道路 幅員") == ("幅員",) and w("基本条件") == ()
    for other in ("標準幅員構成の検討", "計画交通量の算定", "荷重図", "荷重の組合せ", "現地踏査", "施工条件"):
        assert w(other) is None


def test_prefill_only_for_design(job):
    led = ledger.load(job)
    assert outline.prefill("設計速度", job, led)[0] == "〔設計条件：設計速度〕"
    assert outline.prefill("基本条件", job, led)[0] == "〔設計条件〕"
    b = ROOT / "samples" / "bridge"
    assert outline.prefill("設計速度", b, ledger.load(b)) is None


def test_several_words(job):
    conditions.write_list(job / "drafts" / conditions.LIST_NAME, [
        C(conditions.CONDITION, "設計速度", "40km/h", "道路構造令"), C(conditions.CONDITION, "道路の区分", "第3種第3級", "道路構造令"),
        C(conditions.CONDITION, "車道幅員", "3.0m", "道路構造令", note="手がかり：特記仕様書 p.1「設計速度と幅員」")])
    t = review_plan.expand_all("〔設計条件：道路の区分、設計速度〕", job)
    assert "40km/h" in t and "第3種第3級" in t and "3.0m" not in t      # 手がかりの文では絞らない


def test_missing_rows_are_added_once_and_not_counted(job):
    (job / "drafts" / "報告書_第2章_設計条件.md").write_text(
        "# 第2章 設計条件\n\n〔設計条件：道路の区分、設計速度〕\n\n〔設計条件：幅員〕\n\n〔設計条件：樋管〕\n\n[要確認：〔設計条件：計画流量〕 は例]\n", encoding="utf-8")
    path = job / "drafts" / conditions.LIST_NAME
    conditions.write_list(path, [C(conditions.CONDITION, "設計速度", "40km/h", "道路構造令", conditions.SHOWN)])
    res = conditions.run(job)
    assert [x.item for x in res.items] == ["設計速度", "道路の区分", "幅員構成"] and res.items[0].value == "40km/h"
    assert all(not x.value and not x.approved for x in res.items[1:])
    assert any("2件 あります" in n and "道路の区分、幅員構成" in n for n in res.notes)
    assert len(conditions.run(job).items) == 3 and not conditions.is_blank(path)
    conditions.write_list(path, res.items[1:])      # 項目の名前だけなら、まだ書いていない
    assert conditions.is_blank(path)
    conditions.run(job)
    step = next(x for x in progress.steps(job, ledger.load(job)) if x.label.startswith("設計条件の承諾"))
    assert step.status == progress.TODO
