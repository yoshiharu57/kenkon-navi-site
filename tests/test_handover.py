"""申し送り事項の一覧と 〔申し送り事項〕（kenkon/handover.py）。"""

import shutil
from pathlib import Path

import pytest

from kenkon import conditions, handover, inquiries, ledger, meeting_items, progress, review_plan, survey

ROOT = Path(__file__).resolve().parent.parent
I = handover.Item


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _write(p, *items):
    handover.write_list(p / "drafts" / handover.LIST_NAME, list(items))


def _records(p, state="未"):
    d = p / "drafts"
    meeting_items.write_list(d / meeting_items.LIST_NAME, [
        meeting_items.Item("第1回", "1", text="排水先の協議", state=state), meeting_items.Item("第1回", "2", text="終わった件", state="済")])
    inquiries.write_list(d / inquiries.LIST_NAME, [inquiries.Inquiry("2026-07-01", inquiries.ASK, "町", "地下埋設物の深さ")])
    survey.write_list(d / survey.LIST_NAME, [survey.Item("2026-07-01", "No.5", "", "水路がある", "なし", "図面にない水路")])


def test_candidates_are_not_shown_until_decided(job):
    _records(job)
    res = handover.run(job)
    assert res.path is None and res.added == 3 and handover.run(job).added == 0
    got = handover.load(job)
    assert [x.text for x in got] == ["排水先の協議", "地下埋設物の深さ", "図面にない水路"] and all(x.undecided for x in got)
    t = review_plan.expand_all(handover.TOKEN, job)
    assert "候補 3件" in t and "排水先" not in t
    got[0].use, got[0].stage, got[1].use, got[2].use = "載せる", "関係機関協議", "載せない", "載せない"
    _write(job, *got)
    t = handover.markdown(job)
    assert "| 1 | 関係機関協議 | 排水先の協議 |" in t and "要確認" not in t and "候補" not in t and "埋設物" not in t
    # もとの協議事項が済になったら、まだ申し送るかを知らせる（行は消さない）
    _records(job, "済")
    res = handover.run(job)
    assert any("終わっている" in n and "第1回 No.1" in n for n in res.notes) and len(res.items) == 3


def test_difference_uses_conditions_when_written(job):
    _records(job)
    c = conditions.Condition(conditions.DIFF, "水路", "図面にない")
    f = job / "drafts" / conditions.LIST_NAME
    conditions.write_list(f, [c])
    led = ledger.load(job)
    src = [x.source for x in handover.candidates(job, led)]
    assert any("設計条件の一覧" in s for s in src) and not any("現地踏査の記録" in s for s in src)
    c.approved = "2026-07-10"
    conditions.write_list(f, [c])
    assert not any("相違" in x.source or "現地踏査" in x.source for x in handover.candidates(job, led))


def test_filter_order_and_columns(job):
    _write(job, I("維持管理", "点検", "点検用の階段を付ける"), I("施工", "埋設物", "試掘をする", "深さが不明"), I("", "", "x"))
    t = handover.markdown(job)
    assert t.index("試掘") < t.index("階段") and "対応の案" not in t and "[要確認：申し送り先" in t
    s = review_plan.expand_all("〔申し送り事項：施工〕", job)
    assert "試掘" in s and "階段" not in s
    assert "用地・補償に向けて申し送る事項はない" in handover.markdown(job, "用地・補償")


def test_none_and_final(job):
    assert handover.markdown(job).startswith("[要確認：申し送り事項（")
    _write(job, I(text="なし"))
    assert handover.markdown(job) == "申し送る事項はない。\n"
    res = handover.run(job, draft=False)
    assert res.path.name == handover.OUT_NAME and not res.notes
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label == "申し送り事項").status == progress.DONE
    _write(job, I(text="なし"), I("", "", "x", use="はい"))
    assert len(handover.run(job).notes) == 3
    with pytest.raises(handover.HandoverError):
        handover.run(job, draft=False)
    (job / "drafts" / handover.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert handover.markdown(job).startswith("[要確認：") and not handover.recorded(job)


def test_unreadable_source_is_told(job):
    (job / "drafts" / survey.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert any(survey.LIST_NAME in n for n in handover.run(job).notes)


def test_titles():
    for t in ("申し送り事項", "工事に向けて申し送り事項", "今後の課題", "詳細設計に向けた課題", "施工に向けた課題", "今後の検討課題の整理"):
        assert handover.TITLES.fullmatch(t), t
    for t in ("設計における留意点", "課題", "現況の課題"):
        assert not handover.TITLES.fullmatch(t), t


def test_items_of_the_reference_are_dropped():
    from types import SimpleNamespace as H
    from kenkon.outline import _without_items
    heads = [H(level=1, title="道路概略設計"), H(level=2, title="申し送り 事項"), H(level=3, title="甲川の協議について"),
             H(level=2, title="概算工事費"), H(level=3, title="算定の条件")]
    assert [h.title for h in _without_items(heads)] == ["道路概略設計", "申し送り 事項", "概算工事費", "算定の条件"]
