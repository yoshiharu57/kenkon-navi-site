"""現況の整理と 〔現況〕（kenkon/siteinfo.py）。"""

import shutil
from datetime import date
from pathlib import Path

import pytest

from kenkon import captions, ledger, progress, review_plan, siteinfo as si

ROOT = Path(__file__).resolve().parents[1]
LAND = si.Item(si.SOCIETY, "土地利用", "周辺は主に水田である。\n住宅が点在する。", source="架空の土地利用図（令和5年）p.3", figure="land.png", effect="住宅への影響を小さくする線形とする。")
FOREST = si.Item(si.LAW, "保安林", "", si.HIT, "作業許可の申請", "架空農林事務所", "架空の森林計画図", "2026-07-01")
BIRD = si.Item(si.LAW, "鳥獣保護区", "", si.CLEAR, source="架空の鳥獣保護区等位置図")


@pytest.fixture
def job(tmp_path):
    p = tmp_path / "R1_見本"
    shutil.copytree(ROOT / "samples" / "design", p)
    return p


def _write(job, *items):
    si.write_list(job / "drafts" / si.LIST_NAME, list(items))


def test_text_and_table(job):
    assert si.markdown(job).startswith("[要確認：現況の整理")
    _write(job, LAND, FOREST, BIRD, si.Item(si.SOCIETY, "公共施設"))
    t = si.markdown(job, "土地利用")
    assert t.startswith("周辺は主に水田である。\n\n住宅が点在する。\n\n住宅への影響") and "\n\n〔図：land.png｜土地利用〕\n\n出典：架空の土地利用図（令和5年）p.3" in t
    assert "計画箇所は、保安林に該当する。必要な手続きは、作業許可の申請（窓口：架空農林事務所）である。" in si.markdown(job, "保安林")
    assert "鳥獣保護区に該当しない。" in si.markdown(job, "鳥獣保護区") and si.markdown(job, "公共施設").startswith("[要確認：公共施設の現況")
    law = review_plan.expand_all("〔現況：法規制〕", job)
    assert "| 法規制・指定 | 該当 | 必要な手続き | 窓口 | 出典 |" in law and "土地利用" not in law
    assert "| 区分 |" in si.markdown(job) and "〔図：land.png｜土地利用〕" in si.markdown(job, si.SOCIETY)
    assert "当たる行がない" in si.markdown(job, "気象") and "**保安林**" in si.markdown(job, "保安林、鳥獣保護区")
    assert si.read_list(job / "drafts" / si.LIST_NAME)[0] == LAND


def test_run_adds_rows_used_in_drafts(job):
    f = job / "drafts" / "報告書_第2章_現況.md"
    f.write_text("# 第2章 現況\n\n## 2.1 土地利用\n\n〔現況：土地利用〕\n\n## 2.2 法\n\n〔現況：法規制〕\n\n〔現況：保安林〕\n", encoding="utf-8")
    res = si.run(job)
    assert res.path is None and res.added == ["土地利用", "保安林"] and [x.kind for x in si.load(job)] == [si.SOCIETY, si.LAW]
    assert not si.recorded(job) and si.run(job).added == []
    assert [x.what for x in captions._untitled(f)] == ["〔現況：法規制〕"]       # 文になる印には表の題をつけない
    _write(job, LAND, FOREST)
    (job / "figures").mkdir(exist_ok=True)
    (job / "figures" / "land.png").write_bytes(b"x")
    res = si.run(job, draft=False)
    assert res.path.is_file() and res.notes == []
    assert next(x for x in progress.steps(job, ledger.load(job)) if x.label == "現況・法規制の整理").status == progress.DONE
    _write(job, LAND, si.Item(si.LAW, "保安林", hit=si.OPEN))
    with pytest.raises(si.SiteInfoError):
        si.run(job, draft=False)


def test_check(job):
    bad = [si.Item(si.LAW, "国有林", hit=si.HIT), si.Item(si.LAW, "公園", hit=si.OPEN, source="a", day="2030-01-01"), si.Item("x", "地形", "平地", figure="no.png"),
           si.Item(si.LAW, "保安林", hit=si.HIT, procedure="申請", source="a"), si.Item(si.LAW, "保安林"), LAND]
    t = "\n".join(si.check(job, bad, date(2026, 12, 1)))
    for w in ("まだ書いていない項目", "区分は", "該当するかが決まっていません（該当する／該当しない。技術者が資料か窓口で確かめる）：公園", "手続きが空欄です（なければ「なし」）：国有林",
              "窓口が空欄です：保安林", "出典が空欄です", "確認日が読めない", "figures/", "2つ以上あります：保安林"):
        assert w in t, w


def test_broken(job):
    (job / "drafts" / si.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert "列がありません" in si.markdown(job) and not si.recorded(job)


@pytest.mark.parametrize("title,name,kind", [
    ("地形＆地質", "地形・地質", si.NATURE), ("地形・地質の状況", "地形・地質", si.NATURE), ("自然・気象", "自然・気象", si.NATURE), ("土地利用及び河川の利用形態", "土地利用", si.SOCIETY),
    ("遺跡＆文化財", "遺跡・文化財", si.SOCIETY), ("法規制", "法規制", si.LAW), ("砂防法砂防指定地", "砂防指定地", si.LAW), ("森林法保安林", "保安林", si.LAW),
    ("自然環境保全地域等", "自然環境保全地域", si.LAW), ("鳥獣保護区", "鳥獣保護区", si.LAW), ("水源地域保全条例水源地域", "水源地域", si.LAW), ("都市計画法未線引き区域", "未線引き区域", si.LAW),
    ("計画路線の位置づけ", "路線の位置づけ", si.PLAN), ("自転車ネットワーク計画", "自転車ネットワーク計画", si.PLAN), ("計画地周辺の道路状況", "道路の現況", si.WORKS), ("現況", "設計区間の現況", si.WORKS),
    ("平面計画", "", ""), ("集水区域", "", ""), ("掘削工法", "", ""), ("検討方法", "", ""), ("現況流下能力", "", ""), ("設計概要", "", ""), ("箱型函渠位置", "", ""), ("地形図", "", "")])
def test_titles(title, name, kind):
    assert si.entry(title) == (name, kind)
