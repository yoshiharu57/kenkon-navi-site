"""「実施方法」の節の下書き（kenkon/method.py）と共通仕様書の条文の写し（kenkon/spectext.py）。"""

import re

import pytest

from kenkon import ledger, method, outline, report, roadwork, spectext


def _led(name, *items):
    return ledger.Ledger({"業務名": name, "業務内容": [{"項目": i} for i in items]}) if hasattr(ledger, "Ledger") else {
        "業務名": name, "業務内容": [{"項目": i} for i in items]}


def _spec(p, text):
    d = p / "input" / "_text"
    d.mkdir(parents=True, exist_ok=True)
    (d / "特記仕様書.txt").write_text("===== 特記仕様書.pdf p.1 =====\n" + text, encoding="utf-8")


def test_every_standard_item_has_article_text():
    missing = []
    for mode in ("設計", "環境調査"):
        for k in roadwork.load(mode=mode)[1]:
            for w in k.works:
                got = spectext.find(k.part, k.article, w)
                if got is None and k.follows:
                    got = spectext.find(k.part, re.match(r"第\d+条", k.follows).group(0), w)
                if got is None or not "".join(got.paras).strip():
                    missing.append((k.part, k.article, w))
    assert missing == []


def test_same_as_other_article_is_resolved():
    got = spectext.find("道路編", "第6413条", "現地踏査")     # 第6412条第2項(2)に準ずる。現地調査以降は省略
    text = "".join(got.paras)
    assert "現道状況" in text and "準ずる" not in text and "現地調査" not in text


def test_plain_changes_only_the_form():
    assert method.plain("受注者は、設計図書に基づき、設計を行うものとする。") == "設計図書に基づき、設計を行う。"
    assert method.plain("第1112条業務計画書による。") == "共通仕様書第1112条業務計画書による。"


def test_articles_when_spec_has_no_text(tmp_path):
    led = _led("道路詳細設計業務委託 ○○線", "道路詳細設計", "道路詳細設計")
    text = "\n".join(method.markdown(tmp_path, led))
    assert text.count("（１）設計計画") == 1 and text.count("**道路詳細設計**") == 1
    assert "第6408条" in text.splitlines()[0] and "受注者は" not in text and "ものとする" not in text
    assert "見当たらない" not in text      # 特記仕様書が項目を並べていなければ知らせない


def test_spec_text_comes_first_and_missing_items_are_flagged(tmp_path):
    _spec(tmp_path, """第４条（業務内容）
（１）設計計画
業務の目的を把握し、計画書を作成するものとする。
（２）現地踏査
○○橋の周辺の交通の状況を現地で確かめるもの
とする。
（３）数量計算
（４）照査
（５）標識の移設検討
第５条（成果品）
報告書 １部
""")
    text = "\n".join(method.markdown(tmp_path, _led("道路詳細設計業務委託", "道路詳細設計")))
    assert "○○橋の周辺の交通の状況を現地で確かめる。" in text
    assert "「舗装工設計」は特記仕様書の業務内容に見当たらない" in text
    assert "「報告書作成」は特記仕様書" not in text
    assert "[要確認：標識の移設検討の進め方（特記仕様書に説明がない）]" in text
    assert "成果品）" not in text


def test_repeated_small_headings_and_tables(tmp_path):
    _spec(tmp_path, """第４条 業務内容
１ 繁殖兆候調査
・調査方法
定点で観察し、記録する。
２ 繁殖確認調査
・調査方法
巣の中を観察し、記録する。
項目 地点数 回数
繁殖確認 ２地点 ３回
""")
    text = "\n".join(method.markdown(tmp_path, _led("環境調査業務委託", "鳥の調査")))
    assert "- 調査方法：定点で観察し、記録する。" in text and "）調査方法" not in text
    assert "２地点" not in text


def test_erosion_control_article_from_job_name(tmp_path):
    text = "\n".join(method.markdown(tmp_path, _led("砂防堰堤詳細設計業務委託 ○○沢", "砂防堰堤")))
    assert "第4304条" in text and "- 本堰堤、副堰堤、" in text
    assert "砂防堰堤の進め方" not in text


def test_nothing_to_write(tmp_path):
    assert method.markdown(tmp_path, _led("業務委託")) == []
    assert outline.prefill("実施方法", tmp_path, _led("業務委託")) is None


@pytest.mark.parametrize("title", ["実施方法", "業務実施方法", "点検の実施方法", "業務の実施方法"])
def test_prefill(tmp_path, title):
    assert "（１）設計計画" in outline.prefill(title, tmp_path, _led("道路詳細設計業務委託", "道路詳細設計"))


def test_method_is_not_counted_as_done(tmp_path):
    led = _led("道路詳細設計業務委託", "道路詳細設計")
    body = "\n".join(method.markdown(tmp_path, led))
    md = f"# 第1章 業務概要\n\n### 2-4 実施方法\n\n{body}\n\n### 2-5 その他\n\n本文\n"
    left = report.without_method(md)
    assert "舗装工設計" not in left and "### 2-5 その他" in left and "本文" in left
    # 業務計画書は、技術者が確かめて案内の行を消したあとは見る
    assert "舗装工設計" not in report.without_method(md, unconfirmed=True)
    done = "\n".join(x for x in md.splitlines() if method.CONFIRM not in x)
    assert "舗装工設計" in report.without_method(done, unconfirmed=True)
    d = tmp_path / "drafts"
    d.mkdir()
    (d / "報告書_第1章_業務概要.md").write_text(md, encoding="utf-8")
    assert "舗装工設計" not in "".join(t for _, t in roadwork._texts(tmp_path))


def test_purpose_from_work_article_and_spaced_title(tmp_path):
    _spec(tmp_path, "第２条（目  的）\n本業務は、○○橋の架け替えの設計を行うことを目的とする。\n第３条（業務内容）\n（１）設計計画\n")
    assert outline.spec_purpose(tmp_path) == ("本業務は、○○橋の架け替えの設計を行うことを目的とする。", "特記仕様書 第2条")
    _spec(tmp_path, "（総 則）\n第１条 本業務は、この仕様書による。\n（業務内容）\n第２条 本業務は、整備計画書を作成\nすることを目的とし、業務内容は次のとおりとする。\n（１） 整備計画書作成\n")
    assert outline.spec_purpose(tmp_path) == ("本業務は、整備計画書を作成することを目的とする。", "特記仕様書 第2条")


def test_purpose_from_article_when_spec_has_none(tmp_path):
    text = "\n".join(outline.prefill("業務の目的", tmp_path, _led("道路詳細設計業務委託", "道路詳細設計")))
    assert "工事発注に必要な図面・報告書を作成することを目的とする" in text and "第6408条" in text and "[要確認：特記仕様書に" in text
    assert outline.prefill("業務の目的", tmp_path, _led("業務委託")) is None


def test_policy_uses_ledger_standards(tmp_path):
    led = _led("道路詳細設計業務委託", "道路詳細設計")
    assert "適用基準が空欄" in "\n".join(outline.prefill("業務方針", tmp_path, led))
    getattr(led, "data", led)["適用基準"] = ["道路構造令"]
    text = "\n".join(outline.prefill("業務方針", tmp_path, led))
    assert "- 道路構造令" in text and "共通仕様書第1111条" in text and "[要確認：今回の業務で" in text


def test_guide_for_report_sections(tmp_path):
    led = _led("道路詳細設計業務委託", "道路詳細設計")
    assert method.guide("縦断計画", tmp_path, led).startswith("共通仕様書第6408条第2項(3)「平面・縦断設計」")
    assert method.guide("横断設計", tmp_path, led).startswith("共通仕様書第6408条第2項(4)")
    assert method.guide("設計速度", tmp_path, led) == "" and method.guide("概要", tmp_path, led) == ""
    _spec(tmp_path, "第４条（業務内容）\n（１）横断設計\n20ｍごとに横断図を作り、法面の形を決める[重要]。\n")
    g = method.guide("横断設計", tmp_path, led)
    assert g.startswith("特記仕様書の業務内容「横断設計」") and "]" not in g
