"""コスト縮減・新技術・生産性向上の検討（kenkon/improve.py）。"""

import json
import shutil
from decimal import Decimal
from pathlib import Path

import pytest

from kenkon import conditions, improve as im, ledger, progress, review_plan

ROOT = Path(__file__).resolve().parent.parent
I = im.Item


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _write(p, *rows):
    im.write_list(p / "drafts" / im.LIST_NAME, list(rows))


def _rough(p):
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    led["業務名"] = "道路予備設計業務委託 試行線"
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")


CUT = I(im.COST, "一般部の構造", "単管路方式にする", unit="円/m", old="57,600", new="42900", basis="協議した単価", choice=im.TAKE, reason="安い")
TECH = I(im.NEW, "ふた", "軽いふたを使う", code="KT-000000-A", choice=im.TAKE, reason="施工が早い", talked="2026-07-10")


def _found(p, word):
    return next(d for d in conditions.deliverables(p, ledger.load(p)) if d.name.startswith(word)).found


def test_first_run(job):
    res = im.run(job)
    assert res.created and res.path is None and [x.kind for x in res.items] == [im.COST, im.NEW] and not im.recorded(job)
    assert im.markdown(job, im.NEW).startswith("[要確認：新技術・新工法の検討（")
    _rough(job)
    assert [x.kind for x in im.first_rows(ledger.load(job))] == list(im.KINDS)


def test_table_and_rate(job):
    _write(job, CUT, TECH, I(im.COST, "路盤", "x", old="100", new="103", basis="b", choice=im.DROP, reason="高い"))
    assert CUT.rate == Decimal("25.5")
    t = review_plan.expand_all("〔コスト縮減〕\n\n〔新技術〕", job)
    assert "| 57,600円/m | 42,900円/m | 25.5 | 採用 | 安い |" in t and "| 100円 | 103円 | 3.0（増） | 不採用 |" in t
    assert "| 1 | ふた | 軽いふたを使う | KT-000000-A | 採用 | 施工が早い |" in t and "要確認" not in t
    res = im.run(job, draft=False)
    assert [n for n in res.notes if "費用が減っていません" not in n] == [] and len(res.notes) == 1


def test_undecided_blocks_final(job):
    _write(job, I(im.NEW, "ふた", "x", choice=im.OPEN))
    assert "[要確認：採否]" in im.markdown(job, im.NEW)
    with pytest.raises(im.ImproveError):
        im.run(job, draft=False)


def test_none_needs_reason(job):
    _write(job, I(im.NEW, "なし", reason="工種に当たる技術がない"), I(im.COST, "なし"))
    assert im.markdown(job, im.NEW).strip() == "新技術・新工法について検討した結果、該当するものはなかった。理由：工種に当たる技術がない"
    assert "[要確認：該当するものがないとした理由]" in im.markdown(job, im.COST)


def test_check(job):
    led = ledger.load(job)
    bad = [I(im.NEW, "ふた", "x", code="ABC", choice=im.TAKE), I(im.COST, "管", "x", old="1円", basis=""), I("縮減", "y", "z", choice=im.LATER, talked="7月")]
    t = "\n".join(im.check(job, bad, led))
    for w in ("理由が空欄です：ふた", "協議した日の記録がありません", "NETIS の番号", "片方だけです", "根拠が空欄です：管", "いずれかにしてください（縮減）", "YYYY-MM-DD", "採否が決まっていません"):
        assert w in t, w
    _write_conditions = conditions.Condition(im.NEW, "ふた", "軽いふた", approved="2026-07-10")
    conditions.write_list(job / "drafts" / conditions.LIST_NAME, [_write_conditions])
    assert "協議した日の記録がありません" not in "\n".join(im.check(job, bad, led))
    _rough(job)
    assert any(x.startswith("生産性向上の行がありません") for x in im.check(job, [TECH], ledger.load(job)))


def test_record_counts_but_token_does_not(job):
    (job / "drafts" / "報告書_第9章_工夫.md").write_text("# 第9章 工夫\n\n〔新技術〕\n", encoding="utf-8")
    im.run(job)
    before = _found(job, "新技術")
    assert f"drafts/{im.LIST_NAME}" not in before and "drafts/報告書_第9章_工夫.md" not in before
    _write(job, TECH, CUT)
    assert f"drafts/{im.LIST_NAME}" in _found(job, "新技術")
    im.run(job)
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label.startswith("コスト縮減")).status == progress.DONE


def test_broken(job):
    (job / "drafts" / im.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in im.markdown(job, im.COST) and not im.recorded(job)


def test_titles():
    assert im.token("コスト縮減計画") == im.token("電線共同溝整備におけるコスト縮減計画") == "〔コスト縮減〕"
    assert im.token("新技術の活用の検討") == "〔新技術〕" and im.token("生産性向上の提案") == "〔生産性向上〕"
    assert im.token("概算工事費") == ""
