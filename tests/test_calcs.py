"""計算結果の一覧（kenkon/calcs.py）。"""

import shutil
from pathlib import Path

import openpyxl
import pytest

from kenkon import calcs as cc, ledger, progress, review_plan

ROOT = Path(__file__).resolve().parents[1]
WALL = cc.Item("A1橋台", "竪壁", cc.STRESS, "地震時", "コンクリートの圧縮応力度", "5.2", cc.LE, "12.0", "N/mm2", "計算書 p.12")
SLIDE = cc.Item("A1橋台", "", cc.STABLE, "常時", "滑動の安全率", "1.62", cc.GE, "1.5", "", "計算書 p.5")
GIRDER = cc.Item("上部工", "主桁", cc.STRESS, "永続支配", "合成応力度", "-1.96", cc.IN, "-2.20〜16.50", "N/mm2", "計算書 p.80")
BAD = cc.Item("A2橋台", "竪壁", cc.STRESS, "地震時", "鉄筋の引張応力度", "310", cc.LE, "300", "N/mm2", "計算書 p.40")


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "R1_見本"
    shutil.copytree(ROOT / "samples" / "design", p)
    return p


def _write(job, *items):
    cc.write_list(job / "drafts" / cc.LIST_NAME, list(items))


@pytest.mark.parametrize("value,sign,limit,want,ratio", [
    ("5.2", "≦", "12.0", cc.OK, "43.3%"), ("12.0", "<=", "12", cc.OK, "100.0%"), ("12.0", "＜", "12", cc.NG, "100.0%"), ("1.4", "以上", "1.5", cc.NG, ""),
    ("1.50", "≧", "1.5", cc.OK, ""), ("－1.96", "範囲", "-2.20～16.50", cc.OK, ""), ("-3", "範囲", "-2.20〜16.50", cc.NG, ""), ("1,250", "≦", "1,300", cc.OK, "96.2%"),
    ("0.1", "≦", "0.10", cc.OK, "100.0%"), ("5.2N", "≦", "12", "", ""), ("5.2", "", "12", "", ""), ("5", "範囲", "9〜1", "", ""), ("5", "≦", "", "", ""), ("-5", "≦", "3", cc.OK, "")])
def test_compare(value, sign, limit, want, ratio):
    x = cc.Item(value=value, sign=sign, limit=limit)
    assert (x.result, x.ratio) == (want, ratio)


def test_table(job):
    assert cc.markdown(job).startswith("[要確認：計算結果の一覧")
    _write(job, WALL, SLIDE, GIRDER, BAD)
    t = cc.markdown(job)
    assert "| ≦ 12.0 | 43.3% | 満たす |" in t and "-2.20〜16.50" in t and "満たさない（[要確認：対応]）" in t and "備考" not in t
    one = review_plan.expand_all("〔計算結果：A1橋台＋竪壁〕", job)
    assert "圧縮応力度" in one and "引張" not in one and "滑動" not in one
    assert "滑動" in cc.markdown(job, "安定、主桁") and "主桁" in cc.markdown(job, "安定、主桁") and "A2" not in cc.markdown(job, "安定、主桁")
    assert "当たる行がない" in cc.markdown(job, "門柱")
    assert cc.read_list(job / "drafts" / cc.LIST_NAME)[0] == WALL


def test_check():
    assert cc.check([WALL, SLIDE, GIRDER]) == []
    t = "\n".join(cc.check([BAD, WALL, cc.Item("A1橋台", "竪壁", "", "地震時", "コンクリートの圧縮応力度", "x", cc.LE, "8.0"), cc.Item(value="1", sign="?", limit="2")]))
    for w in ("対応が空欄です（", "数字として読めません（単位", "比較は", "計算書のページが空欄です", "同じ行があります", "許容値が違います", "構造物か項目が空欄です：No.4"):
        assert w in t, w


def test_run(job):
    res = cc.run(job)
    assert res.created and res.path is None and not cc.recorded(job)
    _write(job, WALL, BAD)
    (job / "drafts" / "報告書_第5章_橋台.md").write_text("# 第5章 橋台\n\n〔計算結果：門柱〕\n\n〔計算結果：竪壁〕\n", encoding="utf-8")
    res = cc.run(job)
    assert any("当たる行がありません：〔計算結果：門柱〕" in n for n in res.notes)
    wb = openpyxl.load_workbook(res.path)
    assert wb["一覧"]["L6"].value == cc.NG and wb["構造物ごと"]["G5"].value.startswith("43.3%")
    st = next(x for x in progress.steps(job, ledger.load(job)) if x.label == "計算結果の一覧")
    assert st.status == progress.CHECK and st.action == "calcs"
    with pytest.raises(cc.CalcError):
        cc.run(job, draft=False)
    BAD2 = cc.Item(*[*BAD.row()[:11], "鉄筋を D25 にして計算し直す", ""])
    _write(job, WALL, BAD2)
    assert cc.run(job, draft=False).path.is_file() and "計算し直す" in cc.markdown(job)


def test_broken(job):
    (job / "drafts" / cc.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in cc.markdown(job) and not cc.recorded(job)


def test_titles():
    for title, want in (("竪壁の設計", "竪壁"), ("A1橋台 翼壁の設計", "A1橋台＋翼壁"), ("側溝（管（函）渠型側溝）の許容通水量", "側溝"), ("安定計算", "安定"), ("地震時の安定検討", "地震時＋安定"), ("側溝（管渠型）の許容通水量", "側溝"),
                        ("現況流下能力", "水理"), ("耐震性能２の照査", "耐震性能2"), ("函渠構造計算", "函渠")):
        assert cc.token(title) == (f"〔計算結果：{want}〕", False), title
    assert cc.token("計算結果一覧表（A1橋台）") == ("〔計算結果：A1橋台〕", True) and cc.token("結果一覧") == ("〔計算結果〕", True)
    assert cc.token("（4）計算結果"[3:], ("門柱レール部の計算", "ゲート")) == ("〔計算結果：門柱レール部〕", True)
    assert cc.token("竪壁の設計", ("設計計算", "§8 Ａ２橋台")) == ("〔計算結果：A2橋台＋竪壁〕", False)
    assert cc.token("結果一覧", ("A1橋台の計算",)) == ("〔計算結果：A1橋台〕", True)
    for title in ("平面計画", "数量計算", "照査", "設計計画", "基礎工形式の選定", "不等流計算の結果", "排水施設の設計", "橋梁の設計", "照査計画"):
        assert cc.token(title) == ("", False), title
