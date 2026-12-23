"""1項目ずつの節（業務名・履行期間・調査箇所・現地写真・実施方法の下の項目など）を台帳・記録・特記仕様書から埋める。"""

import json

import pytest

from kenkon import captions, envplan, envtables, ledger, method, outline, review_plan, survey, tables

SPEC = """===== 特記仕様書.pdf p.1 =====
第４条 業務内容
本業務は、次の作業を行うものとする。
１ 調査計画・計画準備
調査に先立ち現地踏査を行い、設計図書に従い業務計画書を作成する。

２ 環境整備
機器の設置に支障となる草木等の刈り払いを実施する。整備箇所の具体的な範囲は監督員と協議する。

３ 報告書作成
上記の内容についてとりまとめを行い、報告書を作成する。

第５条 貸与資料
"""


def _project(tmp_path, kind="環境調査"):
    p = tmp_path / "R1_試し"
    for d in ("drafts", "input/_text"):
        (p / d).mkdir(parents=True)
    (p / "ledger.json").write_text(json.dumps({
        "業務番号": "R1", "業務名": "架空川環境調査業務委託", "発注者": "架空県架空土木事務所", "業務区分": kind, "業務箇所": "架空市架空地内",
        "履行期間": {"着手": "2026-06-01", "完了": "2027-02-26"}, "業務内容": [{"項目": "環境整備", "数量": 2, "単位": "箇所"}]}, ensure_ascii=False), encoding="utf-8")
    (p / "input" / "_text" / "特記仕様書.txt").write_text(SPEC, encoding="utf-8")
    return p


def test_one_field(tmp_path):
    p = _project(tmp_path)
    put = lambda t: review_plan.expand_all(t, p)  # noqa: E731
    assert put("〔業務概要：業務名〕") == "架空川環境調査業務委託"
    assert "令和8年6月1日 から 令和9年2月26日 まで" == put("〔業務概要：履行期間〕")
    two = put("〔業務概要：業務名、発注者〕")
    assert "| 発注者 | 架空県架空土木事務所 |" in two and "業務箇所" not in two
    assert put("〔業務概要：路線〕").startswith("[要確認：") and "| 業務箇所 |" in put("〔業務概要〕")
    (p / "drafts" / "a.md").write_text("# 1 概要\n\n〔業務概要：業務名〕\n\n〔業務概要〕\n", encoding="utf-8")
    assert [x.what for x in captions._untitled(p / "drafts" / "a.md")] == ["〔業務概要〕"]       # 値だけの印に表の題をつけない
    assert p / "ledger.json" in review_plan.table_sources(p, ["〔業務概要：業務名〕"])
    assert tables.run(p).uses


def test_plan_columns(tmp_path):
    p = _project(tmp_path)
    envplan.write_plan(p / "drafts" / envplan.LIST_NAME, [
        envplan.Plan("鳥類", "春季", "2026-06-02", "2026-06-05", "St.1", "定点観察", "2人・日"),
        envplan.Plan("鳥類", "春季", "2026-06-10", "2026-06-12", "St.1", "任意観察", "1人・日")])
    t = review_plan.expand_all("〔調査計画：地点〕", p)
    assert "| 分類群 | 調査時期 | 地点 |" in t and t.count("| 鳥類 | 春季 | St.1 |") == 1 and "定点" not in t
    assert "| 定点観察 | 2人・日 |" in envtables.plan_markdown(p, "手法、調査努力量")
    assert envtables.plan_markdown(p).count("| 鳥類 |") == 2 and envtables.plan_markdown(p, "色").startswith("[要確認：")


def test_photos_only(tmp_path):
    p = _project(tmp_path)
    assert survey.photos_markdown(p).startswith("[要確認：")
    survey.write_list(p / "drafts" / survey.LIST_NAME, [survey.Item(day="2026-06-02", place="起点", seen="水路あり", photos="P1.jpg、P2.jpg")])
    assert survey.expand(survey.PHOTOS, p) == "〔写真：P1.jpg、P2.jpg〕"
    assert survey.PHOTO_TITLES.fullmatch("現地写真") and not survey.PHOTO_TITLES.fullmatch("沿道家屋等調査写真")


@pytest.mark.parametrize("title,token", [("業務名", "〔業務概要：業務名〕"), ("業務範囲", "〔業務概要：業務箇所〕"), ("業務の作業手順", "〔業務フロー〕"),
                                         ("業務のフロチャート", "〔業務フロー〕"), ("調査箇所・範囲", "〔調査計画：地点〕"), ("関連機関との調整", "〔関係機関協議〕")])
def test_prefill(tmp_path, title, token):
    p = _project(tmp_path)
    assert outline.prefill(title, p, ledger.load(p))[0] == token


def test_prefill_design(tmp_path):
    p = _project(tmp_path, "設計")
    led = ledger.load(p)
    assert outline.prefill("数量計算書及び概算工費", p, led)[:3] == ["〔数量集計表〕", "", "〔概算工事費〕"]
    assert outline.prefill("概算数量計算書", p, led)[0] == "〔数量集計表〕" and outline.prefill("数量計算書", p, led) is None
    assert "15日" in "".join(outline.prefill("テクリス", p, led)) and outline.prefill("調査箇所", p, led) is None


def test_method_sections(tmp_path):
    p = _project(tmp_path)
    led = ledger.load(p)
    assert method.section("環境整備", p, led)[0].startswith("機器の設置に支障となる")
    assert "業務計画書を作成する" in method.section("計画準備", p, led)[0]
    assert method.section("報告書作成", p, led)[0].startswith("上記の内容") and "[要確認：特記仕様書" in "".join(method.section("報告書作成", p, led))
    assert method.section("架空の節", p, led) == []
    H = outline.Heading
    heads = [H(1, "第1章", "業務概要", 1), H(2, "1.1", "実施方法", 1), H(3, "(1)", "環境整備", 1), H(2, "1.2", "環境整備", 1)]
    assert outline._in_method(heads, 2) and not outline._in_method(heads, 3)
