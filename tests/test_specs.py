"""設計諸元の一覧と 〔設計諸元〕（kenkon/specs.py）。"""

import shutil
from datetime import date
from pathlib import Path

import pytest

from kenkon import ledger, progress, review_plan, specs as sp

ROOT = Path(__file__).resolve().parents[1]
CURVE = sp.Item("", "平面計画", "最小曲線半径", "200", "≧", "150", "m", "住宅を避けるため", "架空の基準 p.10", "平面図")
SLOPE = sp.Item("", "縦断計画", "最急縦断勾配", "6.5", "≦", "5", "％", basis="架空の基準 p.20")
CROSS = sp.Item("交差点", "縦断計画", "最急縦断勾配", "2.5", "≦", "2.5", "％", basis="架空の基準 p.30")
KIND = sp.Item("", "護岸", "護岸の工種", "ブロック張り", limit="流速 5m/s 以下で適用", reason="流速による")


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "R1_見本"
    shutil.copytree(ROOT / "samples" / "design", p)
    return p


def _write(job, *items):
    sp.write_list(job / "drafts" / sp.LIST_NAME, list(items))


def test_table(job):
    assert sp.markdown(job).startswith("[要確認：設計諸元の一覧")
    _write(job, CURVE, SLOPE, CROSS, KIND, sp.Item("", "平面計画", "緩和区間長"))
    t = review_plan.expand_all("〔設計諸元：平面計画〕", job)
    assert "| 項目 | 単位 | 規定値 | 採用値 | 規定値との比較 | 決めた理由 | 適用基準 | 図面・計算書 |" in t
    assert "| 最小曲線半径 | m | ≧ 150 | 200 | 満たす | 住宅を避けるため |" in t and "[要確認：採用値]" in t
    main = sp.markdown(job, "縦断計画")
    assert "6.5" in main and "2.5" not in main and "満たさない（[要確認：理由]）" in main       # 箇所のある行は混ざらない
    assert "2.5" in sp.markdown(job, "交差点＋縦断計画") and "6.5" not in sp.markdown(job, "交差点＋縦断計画")
    assert "規定値との比較" not in sp.markdown(job, "護岸") and "流速 5m/s 以下で適用" in sp.markdown(job, "護岸")
    assert "| 箇所 | 節 | 項目 |" in sp.markdown(job) and "当たる行がない" in sp.markdown(job, "舗装計画")
    assert sp.read_list(job / "drafts" / sp.LIST_NAME)[0] == CURVE
    _write(job, CROSS)
    assert "2.5" in sp.markdown(job, "縦断計画")


def test_check():
    assert sp.check([CURVE, CROSS, KIND]) == []
    t = "\n".join(sp.check([SLOPE, CURVE, sp.Item("", "横断計画", "最小曲線半径", "180", limit="150"), sp.Item("", "", "幅", "広い", "≧", "3"),
                            sp.Item("", "平面計画", "延長"), sp.Item("", "舗装計画", "厚さ", "5", "?", "4", reason="a", day="2030-01-01")], date(2026, 12, 1)))
    for w in ("決めた理由が空欄です：No.1", "協議日が空欄です（", "採用値が空欄です（今回の設計に要らない項目は行を消す）：No.5", "節か項目が空欄です：No.4", "記号が読めません（", "数字として読めません（",
              "比較の記号が空欄です（≧・≦ などを選ぶと大小を比べる）：No.3", "適用基準も決めた理由も空欄です：No.3、4", "今日より後", "採用値が違います（どちらが正しいか、図面・計算書で確かめる）：No.2、3"):
        assert w in t, (w, t)


def test_run_adds_rows_used_in_drafts(job):
    f = job / "drafts" / "報告書_第3章_設計.md"
    f.write_text("# 第3章 設計\n\n〔設計諸元：平面計画〕\n\n〔設計諸元：交差点＋縦断計画〕\n", encoding="utf-8")
    res = sp.run(job)
    items = sp.load(job)
    assert res.path is None and sorted(res.added) == ["交差点＋縦断計画", "平面計画"] and not sp.recorded(job)
    assert {x.place for x in items if x.section == "縦断計画"} == {"交差点"} and any(x.name == "最小曲線半径" for x in items)
    assert sp.run(job).added == []
    f.write_text("〔設計諸元：遮水壁＋遮水壁の幅〕\n\n〔設計諸元：川表＋翼壁〕\n", encoding="utf-8")
    some: list = []
    sp.add_rows(job, some)
    assert [(x.place, x.name) for x in some if x.section == "遮水壁"] == [("", "遮水壁の幅")] and {x.place for x in some if x.section == "翼壁"} == {"川表"}
    f.write_text("〔設計諸元：平面計画〕\n\n〔設計諸元：交差点＋縦断計画〕\n", encoding="utf-8")
    river: list = []
    sp.add_rows(job, river, {"業務名": "架空川 河道詳細設計"})
    assert any(x.name == "計画川幅" for x in river) and any(x.name == "最急縦断勾配" for x in river)
    _write(job, CURVE, CROSS)
    res = sp.run(job, draft=False)
    assert res.path.is_file() and res.notes == []
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label == "設計諸元の一覧").status == progress.DONE
    _write(job, CURVE, CROSS, SLOPE)
    with pytest.raises(sp.SpecError):
        sp.run(job, draft=False)


def test_one_item_marks_have_candidates():
    names = {name: std for _, name, std, _ in sp._SECTIONS}
    for _, mark in sp._ONE:
        section, word = mark.split("＋")
        assert any(word in n for n in names[section]) if section in names else word in names, mark


def test_broken(job):
    (job / "drafts" / sp.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in sp.markdown(job) and not sp.recorded(job)


@pytest.mark.parametrize("title,parents,want", [
    ("平面計画", (), "平面計画"), ("§2 平面線形検討"[3:], (), "平面計画"), ("縦断設計", ("道路詳細設計",), "縦断計画"), ("縦断計画", ("平面交差点詳細設計",), "平面交差点＋縦断計画"),
    ("縦断計画", ("設計", "箱型函渠予備設計"), "箱型函渠＋縦断計画"), ("標準幅員構成の検討", (), "幅員構成"), ("舗装設計", (), "舗装計画"), ("雨水排水計画", (), "排水計画"),
    ("排水施設の設計", (), "排水計画"), ("護岸の工種", (), "護岸＋工種"), ("樋管敷高", (), "樋管の諸元＋敷高"), ("川裏翼壁", (), "川裏＋翼壁"), ("遮水壁の幅", (), "遮水壁＋遮水壁の幅"), ("特殊部", (), "特殊部"),
    ("掘削および埋戻し", (), "掘削・埋戻し"), ("橋長の決定", (), "橋長・橋台の位置"),
    ("照査計画", (), ""), ("平面図", (), ""), ("竪壁の設計", (), ""), ("施工計画", (), ""), ("交差点設計条件", (), ""), ("護岸法線の線形計算書", (), ""), ("測量成果", (), "")])
def test_titles(title, parents, want):
    assert sp.token(title, parents) == (f"〔設計諸元：{want}〕" if want else "")
