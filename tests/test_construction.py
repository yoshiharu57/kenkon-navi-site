"""施工計画書と 〔施工計画〕〔計画工程表〕（kenkon/construction.py）。"""

import shutil
from decimal import Decimal
from pathlib import Path

import pytest

from kenkon import construction as con, ledger, progress, review_plan

ROOT = Path(__file__).resolve().parent.parent
S, I = con.Step, con.Item


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _steps(p, *rows):
    con.write_steps(p / "drafts" / con.STEP_NAME, list(rows))


def _items(p, *rows):
    con.write_items(p / "drafts" / con.LIST_NAME, list(rows))


DIG = dict(work="土工", sort="掘削", spec="土砂", unit="m3")


def test_first_run_makes_tables(job):
    res = con.run(job)
    assert res.path is None and set(res.created) == {con.LIST_NAME, con.STEP_NAME} and not con.recorded(job)
    steps = con.steps_of(job)
    assert steps[0].name == "準備工" and steps[-1].name == "後片付け" and any(x.sort == "掘削" and not x.qty for x in steps)
    assert con.steps_markdown(job).startswith("[要確認：計画工程表（") and con.markdown(job).startswith("[要確認：施工計画（")
    assert con.run(job).created == []


def test_days_and_order(job):
    _steps(job, S("準備工", days="10"), S("掘削", speed="100", teams="2", factor="1.7", basis="積算基準", **DIG),
           S("水路", "準備工", days="40"), S("看板", "着手", days="1"), S("片付け", "掘削、水路", days="5"))
    a, b, c, d, e = con.calculate(job, con.steps_of(job))
    # 518÷(100×2)=2.59日、×1.7=4.403→切り上げて5日
    assert b.qty == 518 and b.work_days == Decimal("2.59") and (b.begin, b.end) == (11, 15)
    assert (c.begin, c.end) == (11, 50) and (d.begin, d.end) == (1, 1) and (e.begin, e.end) == (51, 55)
    t = review_plan.expand_all(con.STEP_TOKEN, job)
    assert "| 掘削 | 518 | m3 | 100 | 2 | 2.6 | 1.7 | 5 | 積算基準 |" in t
    assert "| 水路 | 11〜50 | ■ | ■ |" in t and "| 片付け | 51〜55 |  | ■ |" in t and "55日（約1.8か月）" in t and "要確認" not in t


def test_undecided_days_give_no_total(job):
    _steps(job, S("a", days="3"), S("b", "c", days="3"), S("c", "b", days="3"), S("d", "ない作業", days="3"), S("e", speed="10"), S("f", "a", days="3日"))
    bars = con.calculate(job, con.steps_of(job))
    assert con.total_days(bars) is None and bars[0].end == 3 and all(b.end is None and b.error for b in bars[1:])
    assert "輪になっている" in bars[1].error and "見つからない" in bars[3].error and "数量がない" in bars[4].error and "数字ではない" in bars[5].error
    t = con.steps_markdown(job)
    assert "全体の工程は" not in t and "日数の決まらない作業がある" in t


def test_same_name_is_not_guessed(job):
    _steps(job, S("掘削", days="1"), S("掘削", days="1"), S("埋戻し", "掘削", days="1"))
    assert "2つ以上" in con.calculate(job, con.steps_of(job))[2].error


def test_kinds_and_report(job):
    _steps(job, S("準備工", days="10", factor="1.0", basis="実績"))
    _items(job, I("施工方法", "掘削", "バックホウで掘る"), I("使用機械", "バックホウ", "", "0.8m3", "1台"), I("仮設", "足場", "x"))
    t = con.markdown(job)
    assert "| 1 | バックホウ | 0.8m3 | 1台 |" in t and "[要確認：施工管理（" in t and "施工条件" not in t
    assert "どれか（「機械」はない）" in con.markdown(job, "機械")
    res = con.run(job)
    notes = "\n".join(res.notes)
    assert res.drafted and res.path.name == con.OUT_NAME and "施工管理、仮設備計画、特記事項" in notes and "（仮設）" in notes
    with pytest.raises(con.ConstructionError):
        con.run(job, draft=False)
    _items(job, *(I(k, "", "なし") for k in con.KINDS))
    res = con.run(job, draft=False)
    assert not res.drafted and not res.notes and "特に記載する事項はない" in con.markdown(job, "特記事項")
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label == "施工計画書").status == progress.DONE


def test_broken(job):
    for f in (con.LIST_NAME, con.STEP_NAME):
        (job / "drafts" / f).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in con.markdown(job) and "列がありません" in con.steps_markdown(job) and not con.recorded(job)


def test_section_titles():
    assert con.tokens("施工計画", "x") == [con.TOKEN, con.STEP_TOKEN]
    assert con.tokens("施工計画", "施工計画", ("施工計画概要", "工程表")) == [con.TOKEN]
    got = con.tokens("施工計画", "x", ("仮設計画",))
    assert "〔施工計画：仮設備計画〕" not in got and "〔施工計画：施工方法〕" in got and got[-1] == con.STEP_TOKEN
    assert con.tokens("工程表", "施工計画") == [con.STEP_TOKEN] and con.tokens("工程表", "業務概要") == []
    assert con.tokens("仮設計画", "x") == ["〔施工計画：仮設備計画〕"] and con.tokens("施工 要領", "x") == ["〔施工計画：施工方法〕"]
    for t in ("業務工程", "設計計画及び施工計画", "施工時期", "仮設備設計", "施工計画概要"):
        assert con.tokens(t, "施工計画") == [], t
