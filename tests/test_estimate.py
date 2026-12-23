"""概算工事費の一覧と 〔概算工事費〕（kenkon/estimate.py）。"""

import shutil
from decimal import Decimal
from pathlib import Path

import pytest

from kenkon import estimate, ledger, progress, review_plan

ROOT = Path(__file__).resolve().parent.parent
I = estimate.Item


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _write(p, *items):
    estimate.write_list(p / "drafts" / estimate.LIST_NAME, list(items))


def _it(price, **k):
    return I(**{"kind": "直接工事費", "work": "土工", "name": "掘削", "spec": "土砂", "unit": "m3", "price": price, "basis": "協議", "agreed": "2026-07-01", **k})


def test_items_come_from_quantities(job):
    res = estimate.run(job)
    assert res.path is None and res.added == 5 and not estimate.priced(job)
    got = estimate.load(job)
    assert got[0].name == "掘削" and not any(x.qty or x.price for x in got)      # 数量は写さず、計算のときに読む
    assert estimate.run(job).added == 0
    assert estimate.markdown(job).startswith("[要確認：概算工事費（")


def test_calculation(job):
    _write(job, _it("1,000"), _it("20,000.5", work="擁壁工", name="L型擁壁 コンクリート", spec="18-8-25"),
           I(kind="諸経費", unit="%", qty="35.5"), I(kind="消費税", unit="％", qty="10"),
           I(kind="用地補償費", name="田", unit="m2", qty="100", price="3000", basis="協議", agreed="2026-07-01"))
    c, = estimate.calculate(job, estimate.load(job))
    # 518×1000=518000、21.8×20000.5=436010.9→436011、計954011、諸経費338673.905→338674、工事価格1292685、税129268.5→129269
    assert [ln.amount for ln in c.lines] == [Decimal(x) for x in (518000, 436011, 338674, 129269, 300000)]
    assert c.totals["工事価格"] == 1292685 and c.totals["合計"] == 1721954
    t = review_plan.expand_all(estimate.TOKEN, job)
    assert "| 土工 | 掘削 | 土砂 | m3 | 518 | 1,000 | 518,000 |" in t and "**1,421,954**" in t
    assert "用地補償費の合計は、1,722千円である" in t and "要確認" not in t


def test_missing_price_gives_no_total(job):
    _write(job, _it("1000"), _it("", name="盛土", spec="路体"), _it("5万円", name="x", qty="1"), _it("5", name="ない項目"))
    t = estimate.markdown(job)
    assert "千円である" not in t and "数量か単価のない行がある" in t and "[要確認：単価]" in t and "[要確認：数量]" in t
    notes = "\n".join(estimate.run(job).notes)
    assert "単価がありません：土工／盛土" in notes and "数字ではありません（円" in notes and "ない項目" in notes and "諸経費の行がない" in notes
    with pytest.raises(estimate.EstimateError):
        estimate.run(job, draft=False)


def test_cases(job):
    _write(job, _it("1000", case="第1工区"), _it("1000", case="第1案"), _it("1000", case="第2案", qty="10", agreed=""))
    a, b, c = estimate.calculate(job, estimate.load(job))
    assert a.lines[0].qty == 518 and b.lines[0].qty is None and c.totals["合計"] == 10000      # 案の名前には全体の数量を当てない
    assert "第2案の直接工事費は、10千円" in estimate.markdown(job, "第2案") and "第1工区" not in estimate.markdown(job, "第2案")
    assert "協議日のない単価 1件" in estimate.markdown(job, "第2案") and "協議日" not in estimate.markdown(job, "第1工区")
    assert "「第9案」がない" in estimate.markdown(job, "第9案")
    res = estimate.run(job)
    assert res.added == 0 and any("一覧にない項目" in n for n in res.notes) and any("協議日がありません" in n and "第2案" in n for n in res.notes)


def test_typed_quantity_differs(job):
    _write(job, _it("1000", qty="500"))
    assert any("数量計算データと違います" in n for n in estimate.run(job).notes)
    step = next(x for x in progress.steps(job, ledger.load(job)) if x.label == "概算工事費")
    assert step.status == progress.DONE


def test_unknown_kind_is_not_dropped(job):
    _write(job, _it("1000"), _it("1000", kind="仮設費", qty="1", name="足場"))
    t = estimate.markdown(job)
    assert "[要確認：費目「仮設費」]" in t and "**519,000**" in t


def test_broken(job):
    (job / "drafts" / estimate.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert estimate.markdown(job).startswith("[要確認：概算工事費（") and not estimate.priced(job)
    for bad in ("1.2万", "約100", "", "100円"):
        assert estimate.number(bad) is None
    assert estimate.number("△１，０００") == -1000


def test_titles():
    for t in ("概算工事費", "概算工事費の算定", "道路概算工事費", "概算工事費集計表", "概算事業費"):
        assert estimate.TITLES.fullmatch(t), t
    for t in ("概算工事費の比較", "概算数量"):
        assert not estimate.TITLES.fullmatch(t), t


def test_record_table_is_not_the_deliverable(job):
    from kenkon import checklist
    for f in [*(job / "drafts").glob("*工事費*"), *(job / "output").glob("*工事費*")]:
        f.unlink()
    estimate.run(job)
    out = checklist._deliverables(type("C", (), {"project": job})())
    assert any("概算工事費" in d for d in out.details)
