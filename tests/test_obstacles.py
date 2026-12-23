"""支障物件・埋設物の一覧と 〔支障物件〕（kenkon/obstacles.py）。"""

import shutil
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from kenkon import ledger, obstacles as ob, progress, review_plan, survey

ROOT = Path(__file__).resolve().parent.parent
I = ob.Item
DAY = date(2026, 12, 1)


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    (p / "drafts").mkdir(exist_ok=True)
    return p


def _write(p, *rows):
    ob.write_list(p / "drafts" / ob.LIST_NAME, list(rows))
    return list(rows)


def _pipe(**k):
    base = dict(place="No.1〜No.3", kind=ob.UNDER, name="水道管", owner="○○市水道課", spec="φ100", depth="1.20", way="試掘",
                state=ob.HIT, action="移設", talked="2026-07-10", result="移設先を確認した")
    return I(**{**base, **k})


def test_first_run_and_survey_hint(job):
    survey.write_list(job / "drafts" / survey.LIST_NAME, [survey.Item("2026-07-01", "No.1", "支障物件・埋設物", "弁がある")])
    res = ob.run(job)
    assert res.created and res.path is None and "No.1" in res.notes[0] and not ob.recorded(job)
    assert ob.markdown(job).startswith("[要確認：支障物件・埋設物の一覧")


def test_tables(job):
    _write(job, _pipe(), I(kind=ob.ABOVE, name="電柱", owner="△△電力", state=ob.CLEAR), I(kind=ob.UNDER, name="通信管", owner="□□通信", state=ob.OPEN))
    t = review_plan.expand_all(ob.TOKEN, job)
    assert "| 1 | No.1〜No.3 | 水道管 | ○○市水道課 | φ100 | 1.20 | 試掘 | 支障あり |" in t
    assert "このうち支障となる物件" in t and "令和8年7月10日　移設先を確認した" in t and t.count("要確認") == 1
    under = ob.markdown(job, "地下埋設物")
    assert "電柱" not in under and "| 3 |" in under                       # 番号は一覧のまま
    hit = ob.markdown(job, ob.HIT)
    assert "電柱" not in hit and "支障となる物件と" not in hit and "（No.3）" in hit
    assert "電柱" in ob.markdown(job, "△△電力") and "当たる行がない" in ob.markdown(job, "ガス")


def test_none_and_clear(job):
    _write(job, I(kind=ob.UNDER, name="なし"), I(kind=ob.ABOVE, name="標識", owner="○○市", way="現地踏査", state=ob.CLEAR))
    assert ob.markdown(job, ob.UNDER).strip() == "地下埋設物は確認されなかった。"
    assert "支障となるものはない" in ob.markdown(job, ob.HIT) and ob.check(ob.load(job), DAY) == []
    res = ob.run(job, draft=False)
    assert res.path and next(x for x in progress.steps(job, ledger.load(job)) if x.label.startswith("支障物件")).status == progress.DONE


def test_undecided_is_never_called_clear(job):
    _write(job, _pipe(state="", action="", talked="", result=""))
    t = ob.markdown(job, ob.HIT)
    assert "支障となるものはない" not in t and "[要確認：支障の有無" in t
    with pytest.raises(ob.ObstacleError):
        ob.run(job, draft=False)


def test_check():
    assert ob.check([_pipe(), _pipe(depth="1.07〜0.90")], DAY) == []
    t = "\n".join(ob.check([_pipe(action="検討中", talked="", way=ob.DRAWING), _pipe(depth="浅い", owner=""), _pipe(talked="2027-01-01", result=""),
                            _pipe(kind="地下", way=""), I(kind=ob.UNDER, name="なし")], DAY))
    for w in ("対応が決まっていません：No.1", "記録がありません：No.1", "だけで確かめています", "数字（m）で書いてください（幅があるときは 0.90〜1.07）：No.2",
              "管理者が空欄です：No.2", "結果が空欄です：No.3", "今日より後の日付です（YYYY-MM-DD で書く）：No.3", "どちらかにしてください：No.4",
              "確認の方法が空欄です：No.4", "「なし」の行を消してください"):
        assert w in t, w


def test_excel_by_owner(job):
    _write(job, _pipe(), _pipe(name="=仕切弁", talked=""), I(kind=ob.ABOVE, name="電柱", owner="△△電力", state=ob.CLEAR))
    wb = load_workbook(ob.run(job).path)
    assert wb["一覧"]["D6"].value == "=仕切弁" and wb["一覧"]["D6"].data_type == "s"
    assert [c.value for c in wb["管理者ごと"][5]] == ["○○市水道課", "水道管、=仕切弁", 2, 2, 0, "2"]


def test_broken(job):
    (job / "drafts" / ob.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in ob.markdown(job) and not ob.recorded(job)


def test_titles():
    for t in ("現況の埋設物", "埋設物占用位置", "地下埋設物調査結果"):
        assert ob.token(t) == "〔支障物件：地下埋設物〕", t
    for t in ("支障となる構造物", "支障物件の整理", "支障移設"):
        assert ob.token(t) == "〔支障物件：支障あり〕", t
    assert ob.token("支障物件・埋設物の調査") == ob.TOKEN
    for t in ("埋設深さ", "浅層埋設方式の適用", "物件補償費", "現地踏査及び埋設調査結果"):
        assert ob.token(t) == "", t
