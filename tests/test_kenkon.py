import json
import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from kenkon import bridge, check, env, ledger, project, quantity
from kenkon.docx_writer import docx_text, markdown_to_docx, wareki_month

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"


@pytest.fixture
def sample(tmp_path):
    def copy(name):
        dest = tmp_path / name
        shutil.copytree(SAMPLES / name, dest)
        return dest
    return copy


# ---- 業務台帳 ----

def test_sample_ledger_is_valid(sample):
    led = ledger.load(sample("design"))
    assert led.issues == []
    assert led.period == (date(2026, 6, 1), date(2027, 2, 26))


def test_ledger_detects_problems():
    issues = ledger.validate({
        "業務名": "テスト業務", "業務区分": "測量",
        "履行期間": {"着手": "2027-03-01", "完了": "2027-01-01"},
        "体制": {"主任技術者": "山田", "照査技術者": "鈴木", "担当技術者": ["鈴木"] + [f"担当{i}" for i in range(8)]},
        "業務箇所": "[要確認：場所]",
    })
    text = "\n".join(map(str, issues))
    assert "業務番号" in text and "未入力" in text
    assert "測量" in text
    assert "着手日が完了日より後" in text
    assert "照査技術者を兼ねることはできません" in text
    assert "8名まで" in text
    assert "確認待ち" in text


# ---- 業務フォルダ ----

def test_create_project(tmp_path):
    p = project.create("R9-001", "テスト橋梁点検業務", "橋梁点検", base=tmp_path)
    assert (p / "bridge" / "inspection.yaml").exists()
    assert (p / "input").is_dir() and (p / "output").is_dir()
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    assert data["業務名"] == "テスト橋梁点検業務" and data["業務区分"] == "橋梁点検"
    assert "テスト橋梁点検業務" in (p / "CLAUDE.md").read_text(encoding="utf-8")
    with pytest.raises(FileExistsError):
        project.create("R9-001", "テスト橋梁点検業務", "橋梁点検", base=tmp_path)


# ---- 数量計算 ----

def test_evaluate_is_decimal_and_safe():
    v = {"A": Decimal("0.1"), "B": Decimal("0.2")}
    assert quantity.evaluate("A + B", v) == Decimal("0.3")
    assert quantity.evaluate("max(A, B) * 2", v) == Decimal("0.4")
    with pytest.raises(quantity.QuantityError):
        quantity.evaluate("__import__('os')", v)
    with pytest.raises(quantity.QuantityError, match="値がありません"):
        quantity.evaluate("A + C", v)
    with pytest.raises(quantity.QuantityError, match="0で割って"):
        quantity.evaluate("A / (B - B)", v)


def test_round_half_up():
    assert quantity.round_half_up(Decimal("21.75"), 1) == Decimal("21.8")
    assert quantity.round_half_up(Decimal("517.5"), 0) == Decimal("518")
    assert quantity.round_half_up(Decimal("2.345"), 2) == Decimal("2.35")


def test_sample_quantities(sample):
    p = sample("design")
    title, items = quantity.load(p / "quantities" / "土工.yaml")
    earth, wall = items
    assert earth.subtotal == Decimal("517.70")  # 268.00 + 251.50 - 1.80
    assert earth.total == Decimal("518")
    assert wall.total == Decimal("21.8")  # 11.25 + 10.50
    out = quantity.run(p)[0]
    ws = load_workbook(out)["総括表"]
    assert ws["F5"].value == 518 and ws["G5"].value == "図面No.12〜14 横断図"


def test_quantity_requires_basis(tmp_path):
    y = tmp_path / "q.yaml"
    y.write_text("工種一覧:\n  - {工種: 土工, 種別: 掘削, 単位: m3, 計算: [{式: '1'}]}\n", encoding="utf-8")
    with pytest.raises(quantity.QuantityError, match="根拠"):
        quantity.load(y)


# ---- 橋梁点検（道路橋定期点検要領 令和6年3月） ----

def test_bridge_sample(sample):
    out, insp = bridge.run(sample("bridge"))
    assert insp.soundness_draft == "III"
    ref = insp.bridge_evaluation_draft()
    assert ref == {"活荷重": "B", "地震": "B", "豪雨・出水": "A", "その他": None}
    text = "\n".join(insp.warnings)
    assert "前回から進行しています" in text
    assert "写真が紐付いていません" in text
    assert "技術者が記入" in text
    wb = load_workbook(out)
    assert {"様式1", "様式2", "様式3", "確認事項"} <= set(wb.sheetnames)
    # 区分の確定欄は技術者が記入するまで空欄
    rows = list(wb["様式1"].iter_rows(values_only=True))
    final = next(r for r in rows if r[0] == "確定（技術者記入）")
    assert final[1] in (None, "")
    events = {r[0]: r[1] for r in wb["様式3"].iter_rows(values_only=True) if r[0] in bridge.SPECIFIC_EVENTS}
    assert events["防食機能の低下"] == "有"


def _write(tmp_path, text):
    y = tmp_path / "i.yaml"
    y.write_text(text, encoding="utf-8")
    return y


def test_bridge_rejects_bad_values(tmp_path):
    y = _write(tmp_path, "橋梁: {橋梁名: X}\n構成要素:\n  - {構成要素: 上部構造, 技術的な評価（案）: {活荷重: D}}\n")
    with pytest.raises(bridge.BridgeError, match="A / B / C"):
        bridge.load(y)
    y = _write(tmp_path, "橋梁: {橋梁名: X}\n構成要素:\n  - {構成要素: 主桁}\n")
    with pytest.raises(bridge.BridgeError, match="構成要素は"):
        bridge.load(y)
    assert bridge.normalize_soundness("Ⅲ") == "III"
    assert bridge.normalize_eval("Ｂ") == "B"
    with pytest.raises(bridge.BridgeError):
        bridge.normalize_soundness("V")


def test_bridge_consistency_warnings(tmp_path):
    y = _write(tmp_path, """橋梁: {橋梁名: X}
構成要素:
  - 構成要素: 上部構造
    技術的な評価（案）: {活荷重: C}
    評価の根拠（案）: 主桁の破断
    状態の記録: [{部材番号: Mg01, 写真: [P1.jpg]}]
  - 構成要素: その他（伸縮装置）
    技術的な評価（案）: {地震: B}
    評価の根拠（案）: x
    状態の記録: [{部材番号: Ej01, 写真: [P2.jpg]}]
健全性の診断の区分（案）: II
区分の理由（案）: x
""")
    text = "\n".join(bridge.load(y).warnings)
    assert "C（上部構造）がありますが、区分（案）が II" in text
    assert "伸縮装置は「活荷重」" in text
    assert "構成要素「下部構造」の記録がありません" in text
    assert "特定事象「疲労」の有無が未記入" in text


def test_bridge_iv_warns_first(tmp_path):
    y = _write(tmp_path, "橋梁: {橋梁名: X}\n健全性の診断の区分（案）: IV\n区分の理由（案）: 支承破断\n措置の方針（案）: 通行止め検討\n")
    insp = bridge.load(y)
    assert "緊急措置段階" in insp.warnings[0]


# ---- 環境調査 ----

def test_normalize_name():
    assert env.normalize_name("おいかわ") == "オイカワ"
    assert env.normalize_name("カワ ムツ") == "カワムツ"
    assert env.normalize_name("ｵｲｶﾜ") == "オイカワ"
    assert env.normalize_name("ヤマメ", {"ヤマメ": "サクラマス"}) == "サクラマス"


def test_env_sample(sample):
    p = sample("env")
    out, n_species, n_important, has_rl = env.run(p, p / "redlist_sample.csv")
    assert (n_species, n_important, has_rl) == (3, 1, True)
    wb = load_workbook(out)
    names = [r[2] for r in wb["確認種リスト"].iter_rows(min_row=2, values_only=True)]
    assert names.count("オイカワ") == 1 and "カワムツ" in names


# ---- Word出力と照査チェック ----

def test_markdown_to_docx(tmp_path, sample):
    led = ledger.load(sample("design"))
    md = "# 見出し\n\n本文の**太字**です。\n\n- 箇条書き\n\n| 項目 | 内容 |\n|---|---|\n| 業務名 | テスト |\n"
    out = markdown_to_docx(md, tmp_path / "t.docx", ledger=led, title="業務計画書")
    text = docx_text(out)
    assert "業務計画書" in text and "本文の太字です。" in text and "・箇条書き" in text
    assert "業務名 | テスト" in text
    assert wareki_month(date(2026, 12, 1)) == "令和8年12月"
    assert wareki_month(date(2019, 5, 1)) == "令和元年5月"


def test_find_dates():
    assert check.find_dates("令和8年6月1日〜令和元年5月1日") == [date(2026, 6, 1), date(2019, 5, 1)]
    assert check.find_dates("着手 2026-06-01") == [date(2026, 6, 1)]


def test_check_finds_mismatches(sample):
    p = sample("design")
    (p / "drafts" / "誤り.md").write_text(
        "業務名：町道サンプル線道路設計業務\n"
        "履行期間：令和8年6月1日〜令和9年3月31日\n"
        "道路詳細設計 1.0km を行う。\n"
        "打ち合わせは3回行う。\n"
        "掘削 518 m3、盛土 20 m³\n",
        encoding="utf-8")
    _, issues, findings = check.run(p)
    msgs = [f.message for f in findings if f.file == "drafts/誤り.md"]
    joined = "\n".join(msgs)
    assert "業務名が業務台帳と異なります" in joined
    assert "履行期間" in joined and "2027-03-31" in joined
    assert "「道路詳細設計」の数量が業務台帳と異なります" in joined
    assert "「打ち合わせ」→「打合せ」" in joined
    assert "混在" in joined
    # 正しいサンプルの計画書には不一致の指摘が出ない
    ok = [f for f in findings if f.file == "drafts/業務計画書.md" and f.kind == "台帳との不一致"]
    assert ok == []
