"""リサイクル計画書と 〔リサイクル計画〕（kenkon/recycling.py）。"""

import shutil
from pathlib import Path

import pytest

from kenkon import conditions, ledger, progress, recycling as rc, review_plan

ROOT = Path(__file__).resolve().parent.parent


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _m(name, *parts, total="", place="", basis="数量計算書", note="", unit="m3"):
    return rc.Row(place, name, unit, [*parts, "", "", ""][:3], total, basis, note)


def _w(name, *parts, total="", place="", basis="数量計算書", note="", unit="m3"):
    return rc.Row(place, name, unit, [*parts, "", "", "", ""][:4], total, basis, note)


def _write(p, materials, wastes):
    rc.write(p / "drafts" / rc.MATERIAL_NAME, rc.MATERIAL_COLUMNS, materials)
    rc.write(p / "drafts" / rc.WASTE_NAME, rc.WASTE_COLUMNS, wastes)


def _found(p):
    return next(d for d in conditions.deliverables(p, ledger.load(p)) if d.name == "リサイクル計画書").found


def test_first_run(job):
    res = rc.run(job)
    assert res.path is None and res.created == [rc.MATERIAL_NAME, rc.WASTE_NAME] and "掘削" in res.notes[0] and not rc.recorded(job)
    assert rc.markdown(job).startswith("[要確認：リサイクル計画（") and _found(job) == []      # 記録の表だけでは、計画書があることにしない
    assert rc.run(job).created == []


def test_rates_and_totals(job):
    _write(job, [_m("土砂", "460", "388"), _m("砕石", "", "0", "100.5"), _m("アスファルト混合物", total="0")],
           [_w("発生土（礫質土）", "", "224"), _w("発生土（砂・砂質土）", "460", "554", total="1,014"), _w("コンクリート塊", "", "", "43")])
    t = review_plan.expand_all(rc.TOKEN, job)
    assert "| 土砂 | m3 | 848 | 460 | 388 | 0 | 100.0 |" in t and "| 砕石 | m3 | 100.5 | 0.0 | 0.0 | 100.5 | 0.0 |" in t
    assert "| アスファルト混合物 | m3 | 0 | 0 | 0 | 0 | － |" in t
    assert "| 発生土（砂・砂質土） | m3 | 1,014 | 460 | 554 | 0 | 0 | 45.4 |" in t
    rows = t.splitlines()
    at = next(i for i, x in enumerate(rows) if x.startswith("| 発生土 計"))
    assert "| 1,238 | 460 | 778 | 0 | 0 | 37.2 |" in rows[at] and rows[at + 1].startswith("| コンクリート塊") and "要確認" not in t
    res = rc.run(job, draft=False)
    assert res.notes == [] and res.pending == 0 and _found(job) == [f"output/{rc.OUT_NAME}"]
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label == "リサイクル計画書").status == progress.DONE


def test_problems_are_not_hidden(job):
    _write(job, [_m("土砂", "10", total="12"), _m("砕石", total="5"), _m("石材"), _m("鋼材", "1t"), _m("木材", "1", unit="")],
           [_w("発生土（礫質土）", "3"), _w("発生土（粘性土）")])
    t = rc.markdown(job)
    for w in ("内訳の計と総量が合わない", "内訳が空欄", "量が空欄", "数字ではない", "単位が空欄"):
        assert w in t, w
    assert "発生土 計" not in t
    with pytest.raises(rc.RecyclingError):
        rc.run(job, draft=False)


def test_places(job):
    _write(job, [_m("土砂", "10", place="1工区"), _m("土砂", "", "30.5", place="2工区")], [_w("発生土（礫質土）", "10", "10", place="1工区"), _w("発生土（礫質土）", "", "20", place="2工区")])
    t = rc.markdown(job)
    assert t.index("（全体）") < t.index("（1工区）") < t.index("（2工区）") and "| 土砂 | m3 | 40.5 | 10.0 | 30.5 | 0.0 | 100.0 |" in t
    assert "| 発生土（礫質土） | m3 | 40 | 10 | 30 | 0 | 0 | 25.0 |" in t
    one, whole = rc.markdown(job, "1工区"), rc.markdown(job, "全体")
    assert "40.5" not in one and "| 土砂 | m3 | 10 |" in one and "40.5" in whole and "（1工区）" not in whole
    assert "「3工区」の工区がない" in rc.markdown(job, "3工区")
    _write(job, [_m("土砂", place="1工区"), _m("土砂", "1", place="2工区")], [])
    assert "全体の計（量の決まらない行がある）" in rc.markdown(job)


def test_check():
    t = "\n".join(rc.check([_m("土砂", "10"), _m("砕石", "1", basis=""), _m("砕石", "1")], [_w("発生土（礫質土）", "8"), _w("建設汚泥", "", "", "", "5")]))
    assert "（10）と、発生土の現場内利用の量（8）が違います" in t and "2つ以上あります：砕石" in t and "根拠（数量計算書など）が空欄：砕石" in t
    assert "再利用できない理由を備考に書いてください：建設汚泥" in t


def test_broken(job):
    (job / "drafts" / rc.WASTE_NAME).write_text("副産物の種類\n土\n", encoding="utf-8")
    assert "の列がありません" in rc.markdown(job) and not rc.recorded(job)


def test_titles():
    assert all(rc.TITLES.fullmatch(t) for t in ("リサイクル計画", "リサイクル計画書の作成", "建設副産物の処理計画"))
    assert not rc.TITLES.fullmatch("コスト縮減計画")
