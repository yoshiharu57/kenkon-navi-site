import json
import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from kenkon import bridge, bridge_mlit, check, loans, meeting_items, delivery, edelivery, env, ledger, photobook, progress, project, quantity, report, review_report, schedule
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
    earth, wall, fill = items
    assert fill.total == Decimal("20")  # 断面表から 8.00 + 12.00
    assert [r.name for r in fill.rows] == ["No.0〜No.1", "No.1〜No.2"]
    assert earth.subtotal == Decimal("517.70")  # 268.00 + 251.50 - 1.80
    assert earth.total == Decimal("518")
    assert wall.total == Decimal("21.8")  # 11.25 + 10.50
    out = quantity.run(p)[0]
    ws = load_workbook(out)["総括表"]
    assert ws["F5"].value == 518 and ws["G5"].value == "図面No.12〜14 横断図"


def test_quantity_summary(sample, tmp_path):
    p = sample("design")
    outs = quantity.run(p)
    assert outs[-1].name == "数量集計表.xlsx"
    rows = {r[2]: r for r in load_workbook(outs[-1])["数量集計表"].iter_rows(min_row=5, values_only=True)}
    assert rows["掘削"][5:8] == (518, None, 518) and rows["表層"][5:8] == (None, 283, 283)
    # 同じ種別は区間ごとに合計し、区間が書かれていなければ「（区間なし）」、単位・桁の違いは注意に出す
    q = tmp_path / "q"
    q.mkdir()
    (q / "a.yaml").write_text("""工種一覧:
  - {工種: 土工, 種別: 掘削, 規格: 土砂, 単位: m3, 丸め: 1, 根拠: 図1, 区間: 1工区, 計算: [{式: A, 値: {A: 10.04}}]}
  - {工種: 土工, 種別: 掘削, 規格: 土砂, 単位: m3, 丸め: 1, 根拠: 図2, 区間: 2工区, 計算: [{式: A, 値: {A: 5.06}}]}
  - {工種: 土工, 種別: 掘削, 規格: 土砂, 単位: m2, 根拠: 図3, 区間: 1工区, 計算: [{式: A, 値: {A: 1}}]}
""", encoding="utf-8")
    (q / "b.yaml").write_text("""工種一覧:
  - {工種: 土工, 種別: 掘削, 規格: 土砂, 単位: m3, 丸め: 2, 根拠: 図4, 区間: 1工区, 計算: [{式: A, 値: {A: 0.333}}]}
  - {工種: 舗装工, 種別: 表層, 単位: m2, 根拠: 図5, 計算: [{式: A, 値: {A: 3}}]}
""", encoding="utf-8")
    files = [(f.name, quantity.load(f)[1]) for f in sorted(q.glob("*.yaml"))]
    sections, rows, notes = quantity.summarize(files)
    assert sections == ["1工区", "2工区", quantity.NO_SECTION]
    m3 = next(r for r in rows if r["種別"] == "掘削" and r["単位"] == "m3")
    assert m3["区間"] == {"1工区": Decimal("10.33"), "2工区": Decimal("5.1")} and m3["合計"] == Decimal("15.43")
    assert m3["桁"] == 2
    text = "\n".join(notes)
    assert "単位がそろっていません" in text and "丸めの桁" in text and "区間」が書かれていない" in text


def _fill_checklist(path, marks, footer=None):
    wb = load_workbook(path)
    ws = wb["照査チェックリスト"]
    for r in range(9, ws.max_row + 1):
        item = ws.cell(row=r, column=3).value
        if item in marks:
            for c, v in zip((8, 9, 10), marks[item]):
                ws.cell(row=r, column=c).value = v
        if footer and ws.cell(row=r, column=1).value in footer:
            ws.cell(row=r, column=3).value = footer[ws.cell(row=r, column=1).value]
    return wb


def test_checklist_keeps_reviewer_entries(sample):
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    check.run(p)
    out = p / "output" / "照査チェックリスト.xlsx"
    wb = _fill_checklist(out, {"現地踏査": ("×", "排水の写真がない", None), "設計条件": ("○", None, None)},
                         {"照査技術者 所見": "おおむね良好"})
    ws = wb["照査チェックリスト"]
    ws.append([None, "9 廃止", "なくなった項目", None, None, None, None, "○", "前回のみ", None])
    wb.save(out)
    check.run(p)  # 作り直しても照査技術者の記入は消えない
    wb = load_workbook(out)
    ws = wb["照査チェックリスト"]
    got = {ws.cell(row=r, column=3).value: (ws.cell(row=r, column=8).value, ws.cell(row=r, column=9).value)
           for r in range(9, ws.max_row + 1)}
    assert got["現地踏査"] == ("×", "排水の写真がない") and got["設計条件"] == ("○", None)
    assert any(ws.cell(row=r, column=3).value == "おおむね良好" for r in range(9, ws.max_row + 1))
    lost = wb["前回の記入"]
    assert lost["B4"].value == "なくなった項目" and lost["D4"].value == "前回のみ"
    # review/ に入れた記入済みのものが優先
    (p / "review").mkdir()
    _fill_checklist(out, {"現地踏査": ("×", "排水の写真がない", "2026-07-01 写真を追加")}).save(p / "review" / "照査済.xlsx")
    check.run(p)
    ws = load_workbook(out)["照査チェックリスト"]
    assert any(ws.cell(row=r, column=10).value == "2026-07-01 写真を追加" for r in range(9, ws.max_row + 1))


def test_review_report(sample):
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)  # 手元で作った出力が残っていても同じ結果にする
    with pytest.raises(ValueError, match="照査チェックリストがありません"):
        review_report.run(p)
    check.run(p)
    out = p / "output" / "照査チェックリスト.xlsx"
    _fill_checklist(out, {"現地踏査": ("×", "排水の写真がない", None), "設計条件": ("○", None, None),
                          "使用する技術基準": ("－", None, None)}).save(out)
    res = review_report.run(p)
    assert res.counts["○"] == 1 and res.counts["×"] == 1 and res.counts["－"] == 1
    assert res.open_items == ["2 基本条件：現地踏査"] and res.counts["未記入"] == len(res.blank_items) > 0
    text = docx_text(res.path)
    assert "排水の写真がない" in text and "[要確認：対応]" in text and "[要確認：照査技術者の所見]" in text
    assert "照査 花子" in text and "下書き" in text
    res2 = review_report.run(p, stage="2")  # 節目ごとの照査報告書
    assert res2.path.name == "照査報告書_段階2.docx" and res2.stages == ["2 基本条件"]
    assert res2.counts == {"○": 1, "×": 1, "－": 1, "未記入": 0}
    with pytest.raises(ValueError, match="下書き表示を外せません"):
        review_report.run(p, stage="2", final=True)
    with pytest.raises(ValueError, match="段階「9」"):
        review_report.run(p, stage="9")


def test_delivery(sample):
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    quantity.run(p)  # 下書き表示つき
    res = delivery.run(p)  # 1回目はひな形を作るだけ（ZIPは作らない）
    assert res.created and res.zip_path is None
    raw = (p / delivery.FILE).read_text(encoding="utf-8")
    assert "名称: 照査報告書" in raw and "output/数量集計表.xlsx" in raw
    res = delivery.run(p)
    text = "\n".join(res.problems)
    assert res.zip_path is None and "数量計算書：output/数量計算書_土工.xlsx: 「下書き」の表示" in text and "照査報告書" not in raw.split("名称: 照査報告書")[0]
    assert "報告書：ファイルが指定されていません" in text
    # 技術者の確認後（下書き表示なし）。[要確認] が残っている Word、業務フォルダの外・input/ は指摘する
    quantity.run(p, draft=False)
    markdown_to_docx("# 報告書\n\n本文。\n", p / "output" / "報告書.docx", draft=False)
    markdown_to_docx("# 照査報告書\n\n所見：[要確認：照査技術者の所見]\n", p / "output" / "照査報告書.docx", draft=False)
    (p / "delivery" / "図面.pdf").write_bytes(b"%PDF-1.4 sample")
    (p / delivery.FILE).write_text("""成果品:
  - {名称: 報告書, 部数: 2, ファイル: [output/報告書.docx]}
  - {名称: 設計図, ファイル: [delivery/図面.pdf, ../ledger.json, input/x.pdf]}
  - {名称: 数量計算書, ファイル: [output/数量計算書_土工.xlsx, output/数量集計表.xlsx]}
  - {名称: 照査報告書, ファイル: [output/照査報告書.docx]}
""", encoding="utf-8")
    text = "\n".join(delivery.run(p).problems)
    assert "../ledger.json: 使えない場所" in text and "input/x.pdf: 使えない場所" in text
    assert "照査報告書.docx: [要確認] が 1件" in text and "下書き" not in text
    (p / delivery.FILE).write_text("""成果品:
  - {名称: 報告書, 部数: 2, ファイル: [output/報告書.docx]}
  - {名称: 設計図, ファイル: [delivery/図面.pdf]}
  - {名称: 数量計算書, ファイル: [output/数量計算書_土工.xlsx, output/数量集計表.xlsx]}
""", encoding="utf-8")
    res = delivery.run(p)
    assert res.problems == [] and res.zip_path.name == "成果品_R8-サンプル-001.zip"
    import zipfile
    names = zipfile.ZipFile(res.zip_path).namelist()
    assert names == ["01_報告書/報告書.docx", "02_設計図/図面.pdf", "03_数量計算書/数量計算書_土工.xlsx", "03_数量計算書/数量集計表.xlsx"]
    ws = load_workbook(res.list_path).active
    assert ws["A2"].value.startswith("ZIP：成果品_") and ws["E5"].value == "OK"
    # 指摘が出たら古い ZIP は消す
    quantity.run(p)
    assert delivery.run(p).zip_path is None and not res.zip_path.exists()


def test_progress(sample):
    import os
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)

    def status(label):
        return next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith(label))

    assert status("業務台帳").status == progress.DONE
    assert status("業務計画書").status == progress.CHECK  # 下書きはあるが Word がない
    assert status("写真台帳").status == progress.NA
    assert status("数量計算書").status == progress.TODO and status("数量計算書").button == "数量計算書を作る"
    quantity.run(p)
    assert status("数量計算書").status == progress.DONE
    assert status("整合チェック").status == progress.TODO
    # 成果より新しい元データは「要確認」
    (p / "output").mkdir(exist_ok=True)
    out = p / "output" / "業務工程表.xlsx"
    out.write_bytes(b"x")
    os.utime(out, (1_000_000_000, 1_000_000_000))
    assert status("業務工程表").status == progress.CHECK
    os.utime(out, None)
    assert status("業務工程表").status == progress.DONE
    # 照査技術者の記入が「照査」に入れば済
    (p / "review").mkdir(exist_ok=True)
    (p / "output" / "照査チェックリスト.xlsx").write_bytes(b"x")
    assert status("整合チェック").status == progress.CHECK
    (p / "review" / "照査チェックリスト_記入.xlsx").write_bytes(b"x")
    assert status("整合チェック").status == progress.DONE
    assert status("照査報告書").status == progress.TODO
    edelivery.run(p)  # ひな形のままなので要修正が残る
    assert status("電子納品").status == progress.CHECK and "要修正" in status("電子納品").detail
    # 台帳のエラーは「要確認」
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務名"] = ""
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert status("業務台帳").status == progress.CHECK
    # 業務区分ごとの手順
    b = sample("bridge")
    labels = [s.label for s in progress.steps(b, ledger.load(b))]
    assert "点検調書・国交省様式・点検結果総括表" in labels and "数量計算書・数量集計表" not in labels


def test_deadlines(sample):
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    led = ledger.load(p)  # 着手 2026-06-01、完了 2027-02-26、工程表に打合せ3回
    got = {d.label.split("（")[0]: d for d in progress.deadlines(p, led, today=date(2026, 6, 10))}
    plan = got["業務計画書の提出"]
    assert plan.day == date(2026, 6, 15) and plan.left == 5 and plan.level == "warn" and "着手日から" in plan.note
    assert got["履行期限"].left == (date(2027, 2, 26) - date(2026, 6, 10)).days and got["履行期限"].level == ""
    assert got["打合せ"].day >= date(2026, 6, 10)
    assert progress.next_deadline(progress.deadlines(p, led, today=date(2026, 6, 10))).label == "照査（1 実施体制・計画）"
    assert progress.next_deadline(progress.deadlines(p, led, today=date(2026, 6, 13))).label.startswith("業務計画書")
    # 契約日があればそこから数える。過ぎれば赤
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["契約日"] = "2026-05-28"
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    led = ledger.load(p)
    assert led.issues == []
    plan = progress.deadlines(p, led, today=date(2026, 6, 13))[0]
    assert plan.day == date(2026, 6, 11) and plan.text == "2日過ぎています" and plan.level == "err" and plan.note == ""
    # Word を作れば済（提出したかは技術者が確かめる）
    (p / "output").mkdir()
    (p / "output" / "業務計画書.docx").write_bytes(b"x")
    plan = progress.deadlines(p, ledger.load(p), today=date(2026, 6, 13))[0]
    assert plan.done and plan.level == "ok" and "技術者" in plan.note
    # 契約日の誤り
    data["契約日"] = "2026/05/28"
    assert any(i.item == "契約日" and i.level == "エラー" for i in ledger.validate(data))
    data["契約日"] = "2026-06-05"
    assert any(i.item == "契約日" and i.level == "警告" for i in ledger.validate(data))


MINUTES = """# 打合せ記録簿
発議年月日：令和8年6月3日
打合年月日：令和8年6月3日
打合場所：○○土木事務所

## 内容

| No. | 区分 | 協議・指示事項 | 回答 |
|---|---|---|---|
| 1 | 指示 | 起点側の取付位置は現道に合わせること | 承知しました。平面図に反映します |
| 2 | 協議 | 舗装構成は既設と同じでよいか | [要確認] |

次回までに縦断計画案を作成する。
"""


def test_meeting_items(sample):
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    with pytest.raises(meeting_items.MeetingItemsError):
        meeting_items.run(p)
    (p / "drafts" / "打合せ記録簿_第1回.md").write_text(MINUTES, encoding="utf-8")
    res = meeting_items.run(p)
    assert res.added == 2 and len(res.open_items) == 2 and res.notes == []
    it = res.items[0]
    assert (it.meeting, it.no, it.day, it.kind) == ("打合せ記録簿_第1回", "1", "令和8年6月3日", "指示")
    assert it.answer.startswith("承知しました")
    ws = load_workbook(res.path)["協議事項処理一覧"]
    assert ws["A2"].value.startswith("【下書き】全2件：未 2件") and ws["E5"].value.startswith("起点側") and ws["G5"].value == "未"
    # 技術者が対応状況を書く。作り直しても書き換えない
    path = p / "drafts" / meeting_items.LIST_NAME
    items = meeting_items.read_list(path)
    items[0].state, items[0].action = "済", "平面図（第2回打合せで確認）"
    items[1].state = "済"   # 対応内容が空欄 → 確認事項
    meeting_items.write_list(path, items)
    status = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label == "協議・指示事項の処理")  # noqa: E731
    res = meeting_items.run(p, draft=False)
    assert res.added == 0 and not res.open_items and any("対応内容・反映先が空欄" in n for n in res.notes)
    assert meeting_items.read_list(path)[0].action == "平面図（第2回打合せで確認）"
    assert load_workbook(res.path)["協議事項処理一覧"]["A2"].value.startswith("全2件")
    assert status().status == progress.DONE
    # 2回目の打合せの事項は末尾に足す。下書きから消えた事項は残して知らせる
    (p / "drafts" / "打合せ記録簿_第2回.md").write_text(
        MINUTES.replace("令和8年6月3日", "令和8年7月8日").replace("| 2 | 協議 | 舗装構成は既設と同じでよいか | [要確認] |\n", ""),
        encoding="utf-8")
    (p / "drafts" / "打合せ記録簿_第1回.md").write_text(MINUTES.replace("| 2 | 協議 | 舗装構成は既設と同じでよいか | [要確認] |\n", ""),
                                                   encoding="utf-8")
    res = meeting_items.run(p)
    assert res.added == 1 and res.items[-1].meeting == "打合せ記録簿_第2回" and len(res.open_items) == 1
    assert any("第1回 No.2: 打合せ記録簿の下書きにありません" in n for n in res.notes)
    assert status().status == progress.CHECK and "未処理（未・対応中）1件" in status().detail
    # 照査チェックリストの「打合せ記録」にも未処理が出る
    from kenkon import checklist
    ctx = checklist._Context(p, ledger.load(p), [(str(f), f.read_text(encoding="utf-8")) for f in meeting_items.minutes(p)], [])
    auto = checklist._meetings(ctx)
    assert auto.status == checklist.NG and any("未処理（未・対応中）1件" in d for d in auto.details)
    # 表の見出しがない下書き
    (p / "drafts" / "打合せメモ.md").write_text("# 打合せメモ\n\n## 内容\n\n口頭で確認した。\n", encoding="utf-8")
    assert any("協議・指示事項の表" in n for n in meeting_items.run(p).notes)


def test_report(sample):
    import zipfile
    p = sample("env")  # 成果品に「調査報告書」
    shutil.rmtree(p / "output", ignore_errors=True)
    with pytest.raises(report.ReportError):
        report.run(p)
    d = p / "drafts"
    d.mkdir(exist_ok=True)
    (d / "報告書_章立て.md").write_text("# 章立て\n- 第1章 業務概要\n- 第2章 調査結果\n- 第3章 考察\n", encoding="utf-8")
    (d / "報告書_第2章_調査結果.md").write_text("# 第2章 調査結果\n\n## 2.1 確認種\n\n確認種は [要確認：種数] 種である。\n", encoding="utf-8")
    (d / "報告書_第１章.md").write_text("# 第1章 業務概要\n\n本業務は 〔業務名〕 である。\n", encoding="utf-8")
    res = report.run(p)
    assert res.path.name == "調査報告書.docx" and [c.no for c in res.chapters] == [1, 2] and res.pending == 1
    assert any("第3章" in n for n in res.notes) and any("[要確認] が 1件" in n for n in res.notes)
    text = docx_text(res.path)
    assert text.index("第1章 業務概要") < text.index("第2章 調査結果")
    assert ledger.load(p).get("業務名") in text and "〔業務名〕" not in text
    with zipfile.ZipFile(res.path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
        footer = "".join(z.read(n).decode("utf-8") for n in z.namelist() if n.startswith("word/footer"))
        settings = z.read("word/settings.xml").decode("utf-8")
    assert 'TOC \\o "1-3"' in xml and 'w:val="Heading1"' in xml and "PAGE" in footer and "updateFields" in settings
    with pytest.raises(report.ReportError):
        report.run(p, final=True)  # [要確認] が残っている
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label == "調査報告書（Word）")
    assert st.status == progress.CHECK and "[要確認] が 1件" in st.detail
    # 直して確定。見出しのない章は知らせる
    (d / "報告書_第2章_調査結果.md").write_text("# 第2章 調査結果\n\n確認種は 52種である。\n", encoding="utf-8")
    (d / "報告書_第3章.md").write_text("考察を書く。\n", encoding="utf-8")
    res = report.run(p, title="報告書", final=True)
    assert res.path.name == "報告書.docx" and any("第3章.md: 最初の行" in n for n in res.notes)
    assert not any("飛んで" in n or "下書きがない章" in n for n in res.notes)


def test_basis(sample):
    from kenkon import basis, completion
    p = sample("design")  # 適用基準：道路構造令（架空版）、栃木県業務委託共通仕様書（令和2(2020)年度版…）
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("使用する技術基準"))  # noqa: E731
    assert step().status == progress.TODO and "一覧がまだ" in step().detail
    assert basis.core_name("道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局") == "道路橋定期点検要領"
    assert basis.core_name("道路土工要綱 平成21年度版") == "道路土工要綱" and basis.core_name("道路土工要綱平成21年度版") == "道路土工要綱"
    res = basis.run(p)
    assert res.added == 2 and len(res.open_items) == 2 and res.plan and res.plan.name == "業務計画書.md"
    assert any(n.startswith("道路構造令（架空版）: 版") for n in res.notes)
    assert not any(n.startswith("栃木県業務委託共通仕様書") and "版" in n.split(":")[1][:4] for n in res.notes)
    assert any("業務計画書の下書きに名前が見当たらない" in n and "道路構造令" in n for n in res.notes)
    ws = load_workbook(res.path)["使用する技術基準"]
    assert ws["A2"].value.startswith("【下書き】") and ws["G5"].value == basis.NOT_YET and ws["I5"].value == "なし"
    assert step().status == progress.CHECK and "承諾の記録なし 2件" in step().detail
    # 技術者が承諾の記録を書き、計画書に基準を書く。台帳に増えた基準は末尾に足し、書いた記録は残す
    path = p / "drafts" / basis.LIST_NAME
    a, b = basis.read_list(path)
    a.asked, a.approved, a.record = "2026-06-03", "2026/6/3", "打合せ記録簿 第1回"
    b.asked, b.approved = "2026-06-05", "2026-06-04"
    basis.write_list(path, [a, b])
    plan = p / "drafts" / "業務計画書.md"
    plan.write_text(plan.read_text(encoding="utf-8") + "\n## 使用する主な図書及び基準\n\n- 道路構造令\n- 栃木県 業務委託共通仕様書\n",
                    encoding="utf-8")
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["適用基準"].append("道路土工要綱（平成21年度版）")
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = basis.run(p, draft=False)
    assert res.added == 1 and [x.state for x in res.items] == [basis.APPROVED, basis.APPROVED, basis.NOT_YET]
    assert res.items[0].record == "打合せ記録簿 第1回"
    assert any("承諾日が申請日より前" in n for n in res.notes) and any("承諾の記録（打合せ記録簿" in n for n in res.notes)
    assert any("名前が見当たらない" in n and "道路土工要綱" in n and "道路構造令" not in n for n in res.notes)
    ws = load_workbook(res.path)["使用する技術基準"]
    assert ws["F5"].value == "令和8年6月3日" and ws["I5"].value == "あり" and not ws["A2"].value.startswith("【下書き】")
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["使用する技術基準の承諾"].state == completion.ACTION and "1件" in rows["使用する技術基準の承諾"].detail
    # 台帳にない基準（一覧の名前を直した）を知らせる
    c = basis.read_list(path)
    c[2].name, c[2].approved, c[2].record = "道路土工要綱", "2026-06-10", "協議書"
    basis.write_list(path, c)
    res = basis.run(p)
    assert res.added == 1 and [x.name for x in res.open_items] == ["道路土工要綱（平成21年度版）"]  # 台帳の基準を足し直す
    assert any("業務台帳の適用基準にない基準：道路土工要綱（台帳に" in n for n in res.notes)
    assert step().status == progress.CHECK and "承諾の記録なし 1件" in step().detail
    c = basis.read_list(path)
    c[3].approved, c[3].record = "2026-06-10", "協議書"
    basis.write_list(path, [x for x in c if x.name != "道路土工要綱"])
    res = basis.run(p)
    assert not res.open_items and not any("台帳の適用基準にない" in n for n in res.notes)
    assert step().status == progress.DONE
    # 適用基準のない業務
    data["適用基準"] = []
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    path.unlink()
    with pytest.raises(basis.BasisError):
        basis.run(p)
    assert step().status == progress.NA


def test_loans(sample):
    p = sample("design")  # 貸与資料：路線測量成果
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("貸与資料"))  # noqa: E731
    assert step().status == progress.TODO and "管理簿がまだ" in step().detail
    res = loans.run(p, today=date(2026, 7, 1))
    assert res.added == 1 and [x.name for x in res.loans] == ["路線測量成果"] and len(res.open_loans) == 1
    assert any("受領日が空欄" in n for n in res.notes)
    path = p / "drafts" / loans.LIST_NAME
    # 技術者が受領・返却を書く。台帳に増えた資料は末尾に足し、書いた記録は残す
    x = loans.read_list(path)[0]
    x.received, x.form, x.place = "2026-06-02", "電子", "社内サーバー（業務フォルダ）"
    loans.write_list(path, [x])
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["貸与資料"].append("既設道路台帳図")
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = loans.run(p, today=date(2027, 3, 1))  # 履行期限（2027-02-26）を過ぎた
    assert res.added == 1 and res.loans[0].place == "社内サーバー（業務フォルダ）" and res.loans[1].name == "既設道路台帳図"
    assert any("履行期限" in n and "2件" in n for n in res.notes)
    ws = load_workbook(res.path)["貸与資料管理簿"]
    assert ws["C5"].value == "令和8年6月2日" and ws["B6"].value == "既設道路台帳図" and ws["A2"].value.startswith("【下書き】")
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=date(2027, 2, 20))}
    assert dl["貸与資料の返却・消去（業務完了時）"].text == "あと6日" and not dl["貸与資料の返却・消去（業務完了時）"].done
    # 返却・消去を記録する
    a, b = loans.read_list(path)
    a.returned, a.method, a.checker = "2027-02-25", "返却", "建設 太郎"
    b.received, b.form, b.returned, b.method = "2026-06-02", "紙", "2026-05-01", "破棄"
    loans.write_list(path, [a, b])
    res = loans.run(p, draft=False, today=date(2027, 3, 1))
    assert not res.open_loans and not any("履行期限" in n for n in res.notes)
    assert any("電子データは返却のほか" in n for n in res.notes)
    assert any("既設道路台帳図: 返却等の日が受領日より前" in n for n in res.notes)
    assert any("既設道路台帳図: 返却・消去を確かめた人" in n for n in res.notes)
    assert step().status == progress.DONE
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=date(2027, 2, 20))}
    assert dl["貸与資料の返却・消去（業務完了時）"].done
    # 第1113条：着手後の受領（貸与時期の協議）、守秘義務の資料の複写、損傷の修復
    a, b = loans.read_list(path)
    b.received, b.returned, b.checker = "2026-07-10", "2027-02-25", "建設 太郎"
    b.secret, b.copied, b.damage = "○", "あり（作業用に1部）", "表紙の破れ"
    loans.write_list(path, [a, b])
    res = loans.run(p, today=date(2027, 3, 1))
    n = "\n".join(res.notes)
    assert "既設道路台帳図: 業務着手（令和8年6月1日）から7日を過ぎて受領しています" in n and "第1113条第1項" in n
    assert "既設道路台帳図: 守秘義務が求められる資料は複写してはならない（第1113条第4項）" in n
    assert "既設道路台帳図: 貸与資料を損傷した場合は、受注者の責任と費用負担で修復する（第1113条第3項）" in n
    assert "路線測量成果: 業務着手" not in n and "路線測量成果: 守秘" not in n
    ws = load_workbook(res.path)["貸与資料管理簿"]
    assert ws["I4"].value == "守秘義務" and ws["J6"].fill.fgColor.rgb.endswith("FDE2E2")
    b.note, b.copied, b.damage = "貸与時期を第1回打合せで協議", "なし", "表紙の破れ（補修テープで修復し、監督職員に報告）"
    loans.write_list(path, [a, b])
    n = "\n".join(loans.run(p, today=date(2027, 3, 1)).notes)
    assert "第1113条" not in n
    # 前の版の管理簿（第1113条の列がない）には列を足す。書いた記録はそのまま
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        f.write("資料名,受領日,形態,保管場所,返却等の日,返却等の方法,確認者,備考\n路線測量成果,2026-06-02,電子,社内サーバー,,,,前の版\n既設道路台帳図,2026-06-02,紙,,,,,\n")
    res = loans.run(p, today=date(2027, 3, 1))
    assert res.notes[0].startswith("管理簿に「守秘義務」「複写」「損傷・修復」の列を足しました")
    assert loans._header(path) == list(loans.COLUMNS) and loans.read_list(path)[0].note == "前の版"
    assert not loans.run(p, today=date(2027, 3, 1)).notes[0].startswith("管理簿に")
    # 貸与資料のない業務
    data["貸与資料"] = []
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    path.unlink()
    with pytest.raises(loans.LoansError):
        loans.run(p)
    assert step().status == progress.NA


def test_review_plan(sample):
    from kenkon import checklist, review_plan
    p = sample("design")
    led = ledger.load(p)
    md = review_plan.markdown(p, led)
    assert md.startswith("照査技術者：照査 花子")
    assert "| 1 実施体制・計画 | 令和8年6月12日 |" in md and "| 4 成果品 | 令和9年2月10日 |" in md
    assert "業務計画書の記載事項" in md and "赤黄チェック" in md and "第1108条" in md
    # Word にするとき 〔照査計画〕 と 〔業務工程表〕 を差し込む
    text = review_plan.expand_all("## 照査計画\n\n〔照査計画〕\n\n## 業務工程\n\n〔業務工程表〕\n", p)
    assert "〔" not in text and "| 照査 |" in text and "●：照査" in text
    # 工程データに照査の日がなければ [要確認]
    y = p / "schedule" / "工程表.yaml"
    y.write_text(y.read_text(encoding="utf-8").split("照査:")[0], encoding="utf-8")
    assert "[要確認：照査の時期]" in review_plan.markdown(p, ledger.load(p))
    # 工程データのひな形には照査の段階が入る（照査技術者がいる業務）
    y.unlink()
    schedule.run(p)
    raw = y.read_text(encoding="utf-8")
    assert "照査:" in raw and "{名称: 2 基本条件, 日: }" in raw
    assert checklist.stages(p, ledger.load(p)) == ["1 実施体制・計画", "2 基本条件", "3 細部条件", "4 成果品"]
    # 照査技術者がいない業務
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["照査技術者"] = ""
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert review_plan.markdown(p, ledger.load(p)).startswith("[要確認：照査技術者の配置")


def test_summary_check(sample):
    from kenkon import checklist, hikari
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    ctx = lambda: checklist._Context(p, ledger.load(p), [(str(f.relative_to(p)), f.read_text(encoding="utf-8"))  # noqa: E731
                                                          for f in (p / "drafts").glob("*.md")], [])
    assert checklist._summary(ctx()).status == checklist.NG
    body = "# 設計業務成果概要書\n\n## 1 業務概要\n\n" + "".join(
        f"## {i} {w}\n\n内容。\n\n" for i, w in enumerate(checklist.SUMMARY_ITEMS, 2))
    (p / "drafts" / "設計業務成果概要書.md").write_text(body.replace("美観\n\n内容。", "美観\n\n[要確認：記載の要否]"),
                                                     encoding="utf-8")
    auto = checklist._summary(ctx())
    assert auto.status == checklist.NG and auto.details == ["[要確認] が 1件 残っています"]
    (p / "drafts" / "設計業務成果概要書.md").write_text(body.replace("## 8 耐久性\n\n内容。\n\n", ""), encoding="utf-8")
    assert checklist._summary(ctx()).details == ["見出しが見つかりません: 耐久性"]
    (p / "drafts" / "設計業務成果概要書.md").write_text(body, encoding="utf-8")
    assert checklist._summary(ctx()).status == checklist.OK
    # Word にしても見出しを読める
    from kenkon.docx_writer import markdown_to_docx
    out = markdown_to_docx(body, p / "output" / "設計業務成果概要書.docx")
    (p / "drafts" / "設計業務成果概要書.md").unlink()
    c = checklist._Context(p, ledger.load(p), [("output/設計業務成果概要書.docx", docx_text(out))], [])
    assert checklist._summary(c).status == checklist.OK
    # 光AIの指示文に見出しが入っている
    assert all(w in hikari.DOCS["summary"]["body"]["*"] for w in checklist.SUMMARY_ITEMS)
    # 進み具合
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label == "設計業務成果概要書")
    assert st.status == progress.DONE


def test_bridge_many(sample):
    from kenkon import checklist, photobook
    p = sample("bridge")
    shutil.rmtree(p / "output", ignore_errors=True)
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    name = bridge.load(p / "bridge" / "inspection.yaml").bridge["橋梁名"]
    # 2橋目：別の橋梁名。診断を確定した橋とする
    second = src.replace(name, "第二サンプル橋", 1)
    data = __import__("yaml").safe_load(second)
    data["診断（技術者記入）"] = {"技術的な評価": {}, "健全性の診断の区分": "II", "確定者": "点検 次郎", "確定日": "2026-10-30"}
    data["橋梁"]["定期点検実施年月日"] = "2026-10-15"
    (p / "bridge" / "02_第二サンプル橋.yaml").write_text(__import__("yaml").safe_dump(data, allow_unicode=True, sort_keys=False),
                                                     encoding="utf-8")
    assert [f.name for f in bridge.data_files(p)] == ["02_第二サンプル橋.yaml", "inspection.yaml"]
    res = bridge.run_all(p)
    assert len(res.results) == 2 and (p / "output" / f"点検記録様式_{name}.xlsx").exists()
    assert (p / "output" / "点検記録様式_第二サンプル橋.xlsx").exists() and (p / "output" / "点検調書_第二サンプル橋.xlsx").exists()
    assert res.notes == ["点検データは 2橋です（業務台帳の業務内容は 1橋）"]
    ws = load_workbook(res.summary)["点検結果総括表"]
    assert ws["A2"].value.startswith("【下書き】")
    rows = {ws.cell(row=r, column=2).value: r for r in (5, 6)}
    r2 = rows["第二サンプル橋"]
    assert ws.cell(row=r2, column=8).value == "II" and ws.cell(row=r2, column=9).value == "点検 次郎　令和8年10月30日"
    assert ws.cell(row=r2, column=7).value == "令和8年10月15日"
    assert ws.cell(row=rows[name], column=8).value == "未確定"
    got = {ws.cell(row=r, column=2).value: ws.cell(row=r, column=3).value for r in range(8, 15)}
    assert got["II（予防保全段階）"] == 1 and got["未確定"] == 1 and got["合計"] == 2
    # 照査チェックリストの自動チェックは橋ごとに見る
    ctx = checklist._Context(p, ledger.load(p), [], [])
    auto = checklist._final(ctx)
    assert auto.status == checklist.NG and any(d.startswith(f"{name}：診断（技術者記入）の未記入") for d in auto.details)
    # 写真台帳の説明の初期値は全橋から
    assert photobook.bridge_captions(p)
    # 進み具合
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("点検調書"))
    assert st.status == progress.DONE and st.detail.startswith("2橋")
    # 橋梁名の重複は誤り
    (p / "bridge" / "03_重複.yaml").write_text(second, encoding="utf-8")
    with pytest.raises(bridge.BridgeError, match="重複"):
        bridge.run_all(p)
    assert [bridge.wareki_fiscal_year(y) for y in ("1978", "1989", "2019年度", "1926", "1927", "不明")] == \
        ["昭和53年度", "平成元年度", "令和元年度", "大正15年度", "昭和2年度", "不明"]



def test_bridge_list(tmp_path):
    import csv
    import yaml
    from kenkon import project as proj
    p = proj.create("B-01", "橋梁点検", "橋梁点検", base=tmp_path)
    lst = p / "bridge" / bridge.LIST_NAME
    assert lst.read_text(encoding="utf-8-sig").startswith("No.,橋梁名,")
    rows = [["1", "一の橋", "いちのはし", "町道一号線", "架空市一町", "", "", "", "", "1975", "12.0", "", "RC床版橋", "2021-10-01", "Ⅱ"],
            ["2", "二の橋", "", "町道二号線", "架空市二町", "", "", "", "", "", "30.5", "", "", "", "5"],
            ["3", "一の橋", "", "", "", "", "", "", "", "", "", "", "", "", ""],
            ["4", "", "", "x", "", "", "", "", "", "", "", "", "", "", ""]]
    with lst.open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存（Shift_JIS）
        w = csv.writer(f)
        w.writerow(bridge.LIST_COLUMNS)
        w.writerows(rows)
    res = bridge.sync_list(p)
    assert res.created == ["01_一の橋.yaml", "02_二の橋.yaml"]
    assert any("重複" in w for w in res.warnings) and any("橋梁名がありません" in w for w in res.warnings)
    assert any("前回の区分「5」" in w for w in res.warnings)
    one = bridge.load(p / "bridge" / "01_一の橋.yaml")
    assert one.bridge["路線名"] == "町道一号線" and one.bridge["架設年度"] == "1975" and one.bridge["橋梁形式"] == "RC床版橋"
    assert one.previous == {"実施年月日": "2021-10-01", "健全性の診断の区分": "Ⅱ"}
    assert "# 状態把握を行った末日" in (p / "bridge" / "01_一の橋.yaml").read_text(encoding="utf-8")  # 説明のコメントは残す
    # 記入済みの点検データは上書きしない
    data = yaml.safe_load((p / "bridge" / "01_一の橋.yaml").read_text(encoding="utf-8"))
    data["診断（技術者記入）"] = {"技術的な評価": {}, "健全性の診断の区分": "III", "確定者": "点検 太郎", "確定日": "2026-11-20"}
    (p / "bridge" / "01_一の橋.yaml").write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    all_ = bridge.run_all(p)
    assert all_.created == [] and len(all_.results) == 2  # 記入前のひな形 inspection.yaml は除く
    assert any("inspection.yaml は除きました" in n for n in all_.notes)
    assert bridge.load(p / "bridge" / "01_一の橋.yaml").final["確定者"] == "点検 太郎"
    ws = load_workbook(all_.summary)["点検結果総括表"]
    heads = [ws.cell(row=4, column=c).value for c in range(1, 15)]
    row = {ws.cell(row=r, column=2).value: r for r in (5, 6)}["一の橋"]
    got = {h: ws.cell(row=row, column=c).value for c, h in enumerate(heads, 1)}
    assert got["前回の区分"] == "II" and got["前回点検年月日"] == "令和3年10月1日"
    assert got["前回からの変化"] == "II→III（上がった）" and got["架設年度"] == "昭和50年度"
    assert bridge._change("III", "III") == "変化なし" and bridge._change("III", None) == ""
    # 一覧にない点検データは知らせる
    (p / "bridge" / "09_別の橋.yaml").write_text((p / "bridge" / "02_二の橋.yaml").read_text(encoding="utf-8")
                                              .replace("二の橋", "別の橋"), encoding="utf-8")
    assert any("09_別の橋.yaml" in w for w in bridge.sync_list(p).warnings)



def test_monthly(sample):
    from datetime import date
    from kenkon import monthly
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    res = monthly.run(p, month="2026-10")
    assert res.added == 7 and res.actual_total is None and res.path.name == "履行状況報告書_令和8年10月分.xlsx"
    plans = {x.task.name: x.plan for x in res.lines}
    assert plans["計画準備"] == 100 and plans["報告書作成"] == 0
    t = next(x.task for x in res.lines if x.task.name == "道路詳細設計")
    assert monthly.planned(t, date(2026, 10, 31)) == int(123 * 100 / 153 + 0.5) == 80
    assert monthly.planned(t, date(2026, 6, 30)) == 0 and monthly.planned(t, date(2026, 12, 1)) == 100
    path = p / "drafts" / monthly.LIST_NAME
    rows = monthly.read_list(path)
    assert [r.task for r in rows][:2] == ["計画準備", "現地踏査"] and all(r.month == "2026-10" for r in rows)
    # 9月の実績と10月の実績を書く（Excel の CSV 保存：Shift_JIS）
    acts = {"計画準備": "100", "現地踏査": "100", "道路詳細設計": "60", "擁壁工詳細設計": "30", "照査": "25", "報告書作成": "0", "成果品納入": "0"}
    new = [monthly.Row("2026/9", "道路詳細設計", "70", "線形検討")]
    for r in rows:
        r.actual, r.done = acts[r.task], ("" if r.task == "照査" else "作業")
    with path.open("w", encoding="cp932", newline="") as f:
        import csv
        w = csv.writer(f)
        w.writerow(monthly.COLUMNS)
        for r in new + rows:
            w.writerow(r.values())
    res = monthly.run(p, month="2026-10", draft=False)
    assert res.added == 0 and res.plan_total is not None and res.actual_total is not None
    assert any("道路詳細設計：実績進捗率 60% が前の月までの 70%" in n for n in res.notes)
    assert any("擁壁工詳細設計：実績 30% が予定" in n for n in res.notes)
    assert any("照査：当月に進んだ作業の実施内容が空欄" in n for n in res.notes)
    ws = load_workbook(res.path)["履行状況報告"]
    text = [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]
    assert "令和8年10月分（令和8年10月31日時点）" in text and not ws["A2"].value.startswith("【下書き】")
    assert "・打合せ（中間）　令和8年10月20日" in text and "・道路詳細設計" in text
    # 既定の報告月は今月（履行期間の外なら端の月）
    assert monthly.default_month(date(2026, 6, 1), date(2027, 2, 26), date(2027, 5, 1)) == "2027-02"
    with pytest.raises(monthly.MonthlyError, match="履行期間"):
        monthly.run(p, month="2027-04")
    with pytest.raises(monthly.MonthlyError, match="YYYY-MM"):
        monthly.run(p, month="10月")



def test_changes(sample):
    import csv
    from decimal import Decimal
    from kenkon import changes
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    res = changes.run(p)
    assert res.added == 3 and not res.changed and not res.notes
    path = p / "drafts" / changes.LIST_NAME
    items = changes.read_list(path)
    assert [(x.name, x.unit, x.before) for x in items] == [("道路詳細設計", "km", "0.8"), ("現地踏査", "式", "1"),
                                                           ("擁壁工詳細設計", "基", "2")]
    items[0].after, items[0].reason, items[0].basis = "0.95", "取付道路の追加", "令和8年10月20日 打合せ簿 No.3"
    items[2].after = "0"
    items.append(changes.Item("排水構造物設計", "箇所", "", "3", "側溝の追加", "令和8年10月20日 打合せ簿 No.4"))
    with path.open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(changes.COLUMNS)
        for x in items:
            w.writerow(x.values())
    res = changes.run(p, draft=False)
    kinds = {x.item.name: (x.kind, x.diff) for x in res.lines}
    assert kinds["道路詳細設計"] == ("増", Decimal("0.15"))  # 10進数で計算（0.95−0.8 の浮動小数の誤差なし）
    assert kinds["擁壁工詳細設計"] == ("削除", Decimal("-2")) and kinds["排水構造物設計"] == ("追加", Decimal("3"))
    assert kinds["現地踏査"] == ("変更なし", Decimal("0"))
    assert any("擁壁工詳細設計：変更理由が空欄" in n for n in res.notes)
    assert any("擁壁工詳細設計：根拠" in n and "第1121条第2項" in n for n in res.notes)
    assert not any(n.startswith("道路詳細設計") for n in res.notes)
    ws = load_workbook(res.path)["変更対比表"]
    row = {ws.cell(row=r, column=2).value: r for r in range(5, 9)}
    r = row["道路詳細設計"]
    assert ws.cell(row=r, column=6).value == 0.15 and ws.cell(row=r, column=6).number_format == "+0.00;-0.00;0"
    assert ws.cell(row=row["擁壁工詳細設計"], column=8).value == "[要確認：変更理由]"
    assert not ws["A2"].value.startswith("【下書き】")
    # 変更契約の後に台帳を変更数量に直しても、当初・変更のどちらかと合えば知らせない。どちらとも違えば知らせる
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    led["業務内容"][0]["数量"] = 0.95
    led["業務内容"][1]["数量"] = 2
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")
    notes = changes.run(p).notes
    assert not any(n.startswith("道路詳細設計：業務台帳") for n in notes)
    assert any(n.startswith("現地踏査：業務台帳の数量 2") for n in notes)
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label == "業務内容の変更対比表")
    assert st.status == progress.DONE



def test_extension(sample):
    from kenkon import extension
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    res = extension.run(p)
    assert res.created and res.days is None and res.plan.name == "変更工程表.xlsx"
    raw = (p / extension.FILE).read_text(encoding="utf-8")
    assert "当初の完了: 2027-02-26" in raw and "{名称: 擁壁工詳細設計, 変更後の開始: , 変更後の終了: }" in raw
    assert any("変更後の完了が空欄" in n for n in res.notes)
    raw = raw.replace("変更後の完了:            #", "変更後の完了: 2027-03-19  #")
    raw = raw.replace("  - 理由:                #", "  - 理由: 関係機関協議の遅れ  #").replace("    根拠:                #", "    根拠: 打合せ簿 No.3  #")
    raw = raw.replace("    影響日数:            #", "    影響日数: 14日  #")
    raw = raw.replace("{名称: 成果品納入, 変更後の開始: , 変更後の終了: }", "{名称: 成果品納入, 変更後の開始: 2027-03-08, 変更後の終了: 2027-03-19}")
    raw = raw.replace("{名称: 報告書作成, 変更後の開始: , 変更後の終了: }", "{名称: 報告書作成, 変更後の開始: , 変更後の終了: 2027-03-25}")
    raw += "  - {名称: 存在しない作業, 変更後の終了: 2027-03-01}\n"
    (p / extension.FILE).write_text(raw, encoding="utf-8")
    res = extension.run(p, draft=False)
    assert not res.created and res.days == 21 and res.reason_days == 14  # 2/26 → 3/19 は暦日で21日
    assert any("影響日数の合計（14日）と延長日数（21日）が違います" in n for n in res.notes)
    assert any("報告書作成：変更後の終了（2027-03-25）が変更後の完了より後" in n for n in res.notes)
    assert any("存在しない作業" in n for n in res.notes)
    ch = {t.name: t for t in res.tasks}
    assert ch["成果品納入"].after == (date(2027, 3, 8), date(2027, 3, 19)) and ch["計画準備"].after == ch["計画準備"].before
    ws = load_workbook(res.path).active
    text = [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]
    assert "21日間（暦日）" in text and "令和8年6月1日〜令和9年3月19日" in text and "+21日" in text
    plan = load_workbook(res.plan).active
    assert plan.title == "変更工程表" and "令和9年3月19日" in plan["A2"].value and plan["A3"].value is None
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("履行期間の変更"))
    assert st.status == progress.DONE
    # 台帳の完了が当初・変更のどちらとも違えば知らせる
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    led["履行期間"]["完了"] = "2027-03-31"
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")
    assert any("業務台帳の完了（2027-03-31）" in n for n in extension.run(p).notes)



def test_holidays():
    from kenkon import holidays as hd
    h = hd.holidays(2026)
    assert h[date(2026, 5, 6)] == "振替休日" and h[date(2026, 9, 22)] == "国民の休日" and h[date(2026, 3, 20)] == "春分の日"
    assert hd.holidays(2027)[date(2027, 3, 22)] == "振替休日" and hd.holidays(2021)[date(2021, 7, 23)] == "スポーツの日"
    assert len(h) == 18
    assert hd.closed_reason(date(2026, 12, 29)) == "年末年始" and hd.closed_reason(date(2026, 12, 12)) == "土曜日"
    assert hd.closed_reason(date(2026, 12, 14)) is None
    # 12/25(金) 完了 → 12/28 が1日目、年末年始・土日・成人の日（1/11）を除いて10日目は 1/15
    assert hd.add_business_days(date(2026, 12, 25), 10) == date(2027, 1, 15)


def test_sitework(sample):
    import csv
    from kenkon import sitework
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    res = sitework.run(p, today=date(2026, 7, 1))
    assert res.created == [sitework.WORK_NAME, sitework.ID_NAME] and not res.works and not res.notes
    rows = [["2026-06-16", "9:00", "16:30", "架空市一町", "現地踏査", "設計 太郎、点検 次郎", "有", "", ""],
            ["2026-06-20", "9:00", "15:00", "架空市一町", "現地踏査（補足）", "設計 太郎", "有", "2026-06-18", "土曜日"],
            ["2026/6/23", "19:00", "21:30", "架空市二町", "交通量の確認", "設計 太郎", "無", "", ""],
            ["2026-06-24", "9:00", "12:00", "架空市二町", "写真撮影", "測量 三郎", "有", "", ""]]
    with (p / "drafts" / sitework.WORK_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(sitework.WORK_COLUMNS)
        w.writerows(rows)
    with (p / "drafts" / sitework.ID_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(sitework.ID_COLUMNS)
        w.writerow(["設計 太郎", "2026-06-05", "2026-06-10", "", "", ""])
        w.writerow(["点検 次郎", "2026-06-05", "2026-06-17", "", "2026-06-22", ""])
    res = sitework.run(p, today=date(2026, 7, 10))
    off = {w.day: (w.closed, w.night) for w in res.off_hours}
    assert off == {date(2026, 6, 20): ("土曜日", False), date(2026, 6, 23): (None, True)}
    n = "\n".join(res.notes)
    assert "2026-06-23（架空市二町）：夜間の作業です。事前に理由を監督職員に提出" in n
    assert "2026-06-20" not in n  # 理由を事前に提出済み
    assert "2026-06-16 点検 次郎：身分証明書の交付日（2026-06-17）が立ち入りの日より後です" in n
    assert "2026-06-24 測量 三郎：第三者の土地に立ち入る作業者の身分証明書の記録がありません" in n
    cards = {c.name: c for c in res.cards}
    # 完了日は記録から 6/20（土）→ 休日等を除き10日目は 7/3（金）
    assert cards["設計 太郎"].finished == date(2026, 6, 20) and cards["設計 太郎"].derived
    assert cards["設計 太郎"].due == date(2026, 7, 3)
    assert "設計 太郎：身分証明書の返却期限（2026-07-03）を過ぎています" in n
    assert cards["点検 次郎"].due == date(2026, 6, 30) and "点検 次郎：身分証明書の返却期限" not in n
    ws = load_workbook(res.path)["現地作業記録"]
    assert ws["D7"].value == "夜間" and ws["I7"].value == "[要確認：理由の提出日]" and ws["C7"].value == "19:00〜21:30"
    st = load_workbook(res.path)["身分証明書"]
    assert st["E5"].value == "令和8年6月20日（記録から）" and st["H5"].value == "返却期限を過ぎている"
    assert sitework.id_deadlines(p, date(2026, 7, 1)) == [("設計 太郎", date(2026, 7, 3))]
    dl = progress.deadlines(p, ledger.load(p), date(2026, 7, 1))
    assert any(d.label == "身分証明書の返却（設計 太郎）" and d.day == date(2026, 7, 3) for d in dl)
    assert sitework.is_night(sitework.time(22, 0), sitework.time(2, 0)) and not sitework.is_night(sitework.time(8, 0), sitework.time(17, 0))



def test_submittals(sample):
    import csv
    from kenkon import submittals
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["契約日"] = "2026-05-28"
    data["契約金額"] = 9_350_000
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert ledger.load(p).issues == []
    res = submittals.run(p, today=date(2026, 6, 12))
    due = {x.name: x.due for x in res.items}
    # 5/28(木) から休日等を除いて15日目：5/29,6/1〜5,6/8〜12,6/15〜18 → 6/18
    assert due == {"業務計画書": date(2026, 6, 11), "業務の着手（着手時の打合せ）": date(2026, 6, 18),
                   "テクリス登録（受注時）": date(2026, 6, 18), "成果品・業務完了報告書": date(2027, 2, 26),
                   "テクリス登録（完了時）": date(2027, 3, 19)}  # 2/26(金)の後、休日等を除いて15日目
    assert res.added == 5 and any("業務計画書：期限（2026-06-11）を過ぎています" in n for n in res.notes)
    path = p / "drafts" / submittals.LIST_NAME
    rows = submittals.read_list(path)
    for r in rows:
        if r["書類"] == "業務計画書":
            r["提出日"] = "2026-06-12"
        if r["書類"] == "成果品・業務完了報告書":
            r["期限"] = "2027-02-19"  # 特記仕様書で早い
    rows.append({"書類": "テクリス登録（変更時）", "根拠": "第1110条第3項", "期限": "2026-12-25", "提出日": "", "提出先": "監督職員"})
    rows.append({"書類": "事故報告書", "根拠": "第1132条第8項", "期限": "", "提出日": ""})
    with path.open("w", encoding="cp932", newline="") as f:
        w = csv.DictWriter(f, fieldnames=submittals.COLUMNS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    res = submittals.run(p, today=date(2026, 6, 12))
    its = {x.name: x for x in res.items}
    assert its["業務計画書"].state(date(2026, 6, 12)) == "提出済み（期限後）"
    assert its["成果品・業務完了報告書"].due == date(2027, 2, 19) and "2027-02-26" in its["成果品・業務完了報告書"].how
    assert its["テクリス登録（変更時）"].due == date(2026, 12, 25) and any("事故報告書：期限が空欄" in n for n in res.notes)
    ws = load_workbook(res.path).active
    assert ws["B5"].value == "業務計画書" and ws["G5"].value == "提出済み（期限後）"
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=date(2026, 6, 12))}
    assert dl["業務計画書の提出（契約締結後14日以内）"].done and "提出書類管理簿" in dl["業務計画書の提出（契約締結後14日以内）"].note
    assert dl["業務の着手（契約締結後15日以内・休日等を除く）"].day == date(2026, 6, 18)
    assert dl["テクリス登録（変更時）の提出"].day == date(2026, 12, 25)
    # 着手の日は、記録がなければ打合せ記録簿の下書きの打合年月日から求める
    assert its["業務の着手（着手時の打合せ）"].submitted is None
    (p / "drafts" / "第1回打合せ記録簿.md").write_text(MINUTES.replace("令和8年6月3日", "令和８年６月１日"), encoding="utf-8")
    (p / "drafts" / "第2回打合せ記録簿.md").write_text(MINUTES.replace("令和8年6月3日", "令和8年10月20日"), encoding="utf-8")
    its = {x.name: x for x in submittals.run(p, today=date(2026, 6, 12)).items}
    st = its["業務の着手（着手時の打合せ）"]
    assert st.submitted == date(2026, 6, 1) and "第1回打合せ記録簿.md" in st.source
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=date(2026, 6, 12))}
    assert dl["業務の着手（契約締結後15日以内・休日等を除く）"].done
    assert submittals.wareki_day("令和元年5月1日") == date(2019, 5, 1) and submittals.wareki_day("令和8年2月30日") is None
    # 業務完了（成果品・業務完了報告書の提出日）を書くと、テクリス登録（完了時）はその日から数える（2/23 天皇誕生日を除く）
    rows = submittals.read_list(path)
    for r in rows:
        if r["書類"] == "成果品・業務完了報告書":
            r["提出日"] = "2027-02-18"
    submittals.write_list(path, rows)
    its = {x.name: x for x in submittals.run(p, today=date(2027, 2, 19)).items}
    assert its["テクリス登録（完了時）"].due == date(2027, 3, 12) and "提出日から数えた" in its["テクリス登録（完了時）"].how
    # 契約金額が100万円未満ならテクリス登録の行は作らない
    data["契約金額"] = 800_000
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert not any(x.name.startswith("テクリス登録（受") for x in submittals.standard(ledger.load(p)))
    data["契約金額"] = "九百万円"
    assert any(i.item == "契約金額" for i in ledger.validate(data))


def test_edelivery(sample):
    p = sample("design")
    res = edelivery.run(p)  # ひな形は業務台帳・会社情報から
    assert res.created
    raw = (p / edelivery.FILE).read_text(encoding="utf-8")
    assert '業務名称: "町道サンプル線道路詳細設計業務委託"' in raw and '受注者名: "株式会社ダイミック"' in raw
    errs = {(f.area, f.target) for f in res.errors}
    assert ("業務管理項目", "設計書コード") in errs and ("REPORT", "報告書") in errs and ("DRAWING", "図面") in errs
    d = p / "delivery"
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4")
    (d / "報告書.docx").write_bytes(b"x")
    for n in ("001D0PLZ-平面図.SFC", "002D0PL1.SFC", "平面図.SFC", "003D0CS2-横断図.dxf", "004D0LSZ-縦断図.sfc"):
        (d / n).write_bytes(b"x")
    raw = raw.replace('設計書コード: ""', '設計書コード: "205-010013"').replace('住所: ""', '住所: "架空市架空その1"')
    raw = raw.replace('対象水系路線名: ""', '対象水系路線名: "町道 サンプル線"').replace('業務名称: "町道', '業務名称: "旧町道')
    raw = raw.replace("報告書: []", "報告書: [delivery/報告書.pdf]").replace("オリジナル: []", "オリジナル: [delivery/報告書.docx]")
    raw = raw.replace("図面: []", "図面: [delivery/001D0PLZ-平面図.SFC, delivery/002D0PL1.SFC, delivery/平面図.SFC, "
                                  "delivery/003D0CS2-横断図.dxf, delivery/004D0LSZ-縦断図.sfc, ../ledger.json]")
    (p / edelivery.FILE).write_text(raw, encoding="utf-8")
    res = edelivery.run(p)
    got = {(f.target, f.status): f.message for f in res.findings if f.area != "DRAWING/CAD"}  # 中身の確認は test_cad_drawing
    assert "半角数字9桁" in got[("設計書コード", "要修正")]
    assert "業務台帳と違います" in got[("業務名称", "要確認")]
    assert got[("delivery/001D0PLZ-平面図.SFC", "OK")] == "ファイル名の規則に合っています"
    assert "改定履歴が「1」" in got[("delivery/002D0PL1.SFC", "要確認")] and "ユーザ定義領域" in got[("delivery/002D0PL1.SFC", "要確認")]
    assert "規則に合いません" in got[("delivery/平面図.SFC", "要修正")]
    assert "認められない" in got[("delivery/003D0CS2-横断図.dxf", "要修正")]
    assert "規則に合いません" in got[("delivery/004D0LSZ-縦断図.sfc", "要修正")]  # 拡張子は大文字
    assert "業務フォルダの外" in got[("../ledger.json", "要修正")]
    assert ("delivery/報告書.pdf", "OK") in got and not any(f.target == "住所" for f in res.errors)
    ws = load_workbook(res.path).active
    assert ws["D5"].value == "要修正"  # 要修正を先頭に並べる
    # 写真帳として整理するときは JPEG と画素数を見る
    (p / edelivery.FILE).write_text(raw.replace("写真の提出: 報告書に貼付け", "写真の提出: 写真帳"), encoding="utf-8")
    from PIL import Image
    (p / "photos").mkdir(exist_ok=True)
    Image.new("RGB", (640, 480)).save(p / "photos" / "小さい.jpg")
    res = edelivery.run(p)
    assert any(f.area == "PHOTO" and "31万画素" in f.message for f in res.findings)


def test_schedule(sample):
    p = sample("design")
    res = schedule.run(p)
    assert not res.created and res.notes == []
    md = res.md.read_text(encoding="utf-8")
    assert "| 道路詳細設計 |  | ■ | ■ | ■ | ■ | ■ |  |  |  |" in md and "| 打合せ | ◆ |  |  |  | ◆ |  |  |  | ◆ |" in md
    ws = load_workbook(res.xlsx).active
    assert ws["E4"].value == "令和8年6月" and ws["Z4"].value == "令和9年1月" and ws["E5"].value == "上"
    assert ws["E6"].fill.fgColor.rgb.endswith("14305A") and ws["G6"].fill.fgColor.rgb in (None, "00000000")
    assert ws["E13"].value == "◆" and ws["AE13"].value == "◆"  # 6月上旬・2月下旬
    # 下書きの 〔業務工程表〕 は Word にするとき表に置き換わる
    text = schedule.expand("## 3 業務工程\n\n〔業務工程表〕\n", p)
    assert "| 照査 |" in text and schedule.TOKEN not in text


def test_schedule_template_and_checks(sample):
    p = sample("bridge")
    res = schedule.run(p)  # ひな形は業務台帳から。日付は空欄（推測で埋めない）
    assert res.created
    raw = (p / schedule.FILE).read_text(encoding="utf-8")
    assert "計画準備" in raw and "成果品納入" in raw
    assert any("開始・終了が未記入" in n for n in res.notes)
    assert "[要確認]" in res.md.read_text(encoding="utf-8")
    led = ledger.load(p).data
    begin = led["履行期間"]["着手"]
    (p / schedule.FILE).write_text(f"""作業:
  - {{名称: 点検, 開始: 2000-01-01, 終了: {begin}}}
打合せ:
  - {{名称: 着手時, 日: {begin}}}
""", encoding="utf-8")
    notes = schedule.run(p).notes
    assert any("履行期間" in n and "外" in n for n in notes)
    (p / schedule.FILE).write_text("作業:\n  - {名称: 逆, 開始: 2026-07-01, 終了: 2026-06-01}\n", encoding="utf-8")
    with pytest.raises(schedule.ScheduleError, match="終了が開始より前"):
        schedule.run(p)


def test_photobook(sample):
    p = sample("bridge")
    (p / "photos" / photobook.LIST_NAME).unlink()
    # 撮影情報（Exif）の撮影日を読む
    from PIL import Image
    exif = Image.Exif()
    exif[306] = "2026:10:15 10:20:00"
    (p / "photos" / "sub").mkdir()
    Image.new("RGB", (640, 480), "gray").save(p / "photos" / "sub" / "Z900.jpg", exif=exif)
    res = photobook.run(p)
    assert res.photos == 7 and res.added[0] == "P000.jpg" and "sub/Z900.jpg" in res.added
    rows = {r.file: r for r in photobook.read_list(p / "photos" / photobook.LIST_NAME)}
    assert rows["sub/Z900.jpg"].date == "2026-10-15" and rows["sub/Z900.jpg"].number == "7"
    # 橋梁点検では点検データの部材番号・変状を説明の初期値にする（記録の転記のみ）
    assert rows["P001.jpg"].place == "第1径間" and rows["P001.jpg"].text.startswith("Mg0101 主桁 腐食")
    assert rows["P000.jpg"].text.endswith("全景")
    assert [n for n in res.notes if "説明が空" in n] == ["写真7：説明が空です（sub/Z900.jpg）"]
    assert len([n for n in res.notes if "撮影日が空" in n]) == 6
    wb = load_workbook(res.path)
    ws = wb["写真台帳"]
    assert len(ws._images) == 7 and ws["D1"].value == "写真1" and ws["D2"].value == "[要確認：撮影日]"
    assert ws["D18"].value == "写真2" and ws["D103"].value == "写真7" and ws["D104"].value == "令和8年10月15日"
    assert [b.id for b in ws.row_breaks.brk] == [51, 102]  # 3枚ごとに改ページ
    assert "下書き" in ws.oddHeader.right.text
    # 一覧の既存の行は書き換えず、手で直した説明・順序を使う。Shift_JIS の CSV も読む
    path = p / "photos" / photobook.LIST_NAME
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    lines[1] = "1,P000.jpg,2026-10-15,起点側,全景（手で直した説明）,"
    lines.append("8,../ledger.json,,,外のファイル,")
    path.write_bytes("\n".join(lines).encode("cp932"))
    res = photobook.run(p, draft=False)
    assert res.added == []
    ws = load_workbook(res.path)["写真台帳"]
    assert ws["D3"].value == "起点側" and ws["D5"].value == "全景（手で直した説明）"
    assert ws.oddHeader.right.text in (None, "") and any("photos/ の外" in n for n in res.notes)
    assert len(ws._images) == 7


def test_photobook_without_photos(sample):
    with pytest.raises(ValueError, match="写真"):
        photobook.run(sample("design"))


def test_quantity_parts(sample):
    title, items = quantity.load(sample("design") / "quantities" / "舗装工.yaml")
    surface, base = items
    assert surface.subtotal == Decimal("282.50") and surface.total == Decimal("283")
    assert surface.rows[1].expr == "(B1 + B2) ÷ 2 × L" and surface.rows[1].note == "台形面積"
    assert base.total == Decimal("34.2")


def _q(tmp_path, body):
    y = tmp_path / "q.yaml"
    y.write_text("工種一覧:\n  - 工種: 土工\n    種別: 掘削\n    単位: m3\n    根拠: 図面No.1\n" + body, encoding="utf-8")
    return y


@pytest.mark.parametrize("body, msg", [
    ("    計算: [{部品: 平均断面, 値: {A1: 1}}]\n", "部品「平均断面」はありません"),
    ("    計算: [{部品: 平均断面法, 値: {A1: 1, A2: 2}}]\n", "必要な値がありません: L"),
    ("    計算: [{部品: 平均断面法, 値: {A1: 1, A2: 2, L: 3, X: 4}}]\n", "使わない値があります: X"),
    ("    計算: [{部品: 延長, 式: L, 値: {L: 1}}]\n", "片方だけ"),
    ("    断面表: [{測点: No.0, 追加距離: 0, 掘削: 1}, {測点: No.1, 追加距離: 20, 掘削: 2}]\n", "断面積列"),
    ("    断面積列: 掘削\n    断面表: [{測点: No.0, 追加距離: 0, 掘削: 1}]\n", "2つ以上"),
    ("    断面積列: 掘削\n    断面表: [{測点: No.0, 追加距離: 20, 掘削: 1}, {測点: No.1, 追加距離: 20, 掘削: 2}]\n", "増えていません"),
    ("    断面積列: 掘削\n    断面表: [{測点: No.0, 追加距離: 0, 掘削: 1}, {測点: No.1, 追加距離: 20}]\n", "「掘削」がありません"),
])
def test_quantity_parts_errors(tmp_path, body, msg):
    with pytest.raises(quantity.QuantityError, match=msg):
        quantity.load(_q(tmp_path, body))


def test_section_table_with_deduction(tmp_path):
    y = _q(tmp_path, "    丸め: 2\n    断面積列: 掘削\n    断面表:\n"
                     "      - {測点: No.0, 追加距離: 0, 掘削: 10}\n      - {測点: No.0+15, 追加距離: 15, 掘削: 20}\n"
                     "    計算: [{名称: 既設, 部品: 直方体, 値: {B: 1, H: 1, L: 2}, 控除: true}]\n")
    item = quantity.load(y)[1][0]
    assert [r.rounded for r in item.rows] == [Decimal("225.00"), Decimal("-2.00")]
    assert item.total == Decimal("223.00")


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


def _mlit_cells(path, sheet, refs):
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        ws = load_workbook(path)[sheet]
    return {r: ws[r].value for r in refs}


def test_bridge_mlit_draft_has_no_ai_judgement(sample):
    """国交省様式：AIの案（区分 III・評価 B など）は差し込まず、諸元・写真番号・特定事象だけを入れる。"""
    import zipfile
    p = sample("bridge")
    out, insp = bridge.run(p)
    m = insp.mlit
    assert m.path.name == "点検記録様式_サンプル橋.xlsx" and not m.final
    s1 = _mlit_cells(m.path, "様式-1", ["A6", "S14", "O14", "AA15", "AJ15", "AR15", "Y18", "A14", "H24", "S24", "N25", "Y25"])
    assert s1["A6"] == "サンプル橋" and s1["S14"] == 24.5 and s1["O14"] == 1978
    assert s1["AA15"].startswith("121-") and s1["AJ15"] == "11-重力式橋台" and s1["AR15"] == "0-直接基礎"
    assert s1["Y18"] == "令和8年10月15日"
    assert s1["A14"] is None and s1["H24"] is None and s1["S24"] is None   # 未確定は空欄
    assert s1["N25"] == "1,2,3" and s1["Y25"] == "1,2"
    s2 = _mlit_cells(m.path, "様式-2", ["G7", "D8", "M8", "K24", "C25", "J6"])
    assert s2["G7"] == "上部構造" and s2["D8"] == "1-活荷重" and s2["M8"] is None and s2["K24"] == "Mg0101"
    assert "腐食" in s2["C25"]
    s3 = _mlit_cells(m.path, "様式-3", ["W10", "W14", "W12", "AA10", "AI14", "K21"])
    assert s3["W10"] == "有" and s3["W14"] == "有" and s3["W12"] == "－"   # 様式の「－」は上書きしない
    assert s3["AA10"] == "－" and "近接目視" in s3["AI14"] and "【上部構造】" in s3["K21"]
    assert "未確定" in m.warnings[0]
    # 様式の保護・プルダウン・画像はそのまま、印刷ヘッダーに下書き表示
    with zipfile.ZipFile(m.path) as z, zipfile.ZipFile(bridge_mlit.TEMPLATE) as t:
        assert set(t.namelist()) <= set(z.namelist())
        x = z.read("xl/worksheets/sheet2.xml").decode()
        assert "<sheetProtection" in x and "【下書き】" in x
        assert x.count("<x14:dataValidation ") == t.read("xl/worksheets/sheet2.xml").decode().count("<x14:dataValidation ")
    wb = load_workbook(out)
    assert "国交省様式への差し込み" in wb.sheetnames
    photos = [r for r in wb["国交省様式への差し込み"].iter_rows(values_only=True) if r[1] == "写真01"]
    assert photos and photos[0][2] == "P001.jpg" and photos[0][6] == "貼付済"
    assert m.pictures == 6   # 全景写真＋状況写真5枚


def test_bridge_mlit_pictures(sample):
    """写真を様式の枠に貼る：オブジェクト名・JPEG・回転の補正・見つからない写真・photos/ の外は読まない。"""
    import re
    import zipfile
    from PIL import Image
    p = sample("bridge")
    # 縦向きに撮った写真（回転情報 6 = 90度）を入れる
    im = Image.new("RGB", (400, 300), (200, 0, 0))
    exif = Image.Exif()
    exif[0x0112] = 6
    im.save(p / "photos" / "P010.jpg", "JPEG", exif=exif)
    (p / "photos" / "P020.jpg").unlink()
    y = p / "bridge" / "inspection.yaml"
    y.write_text(y.read_text(encoding="utf-8").replace("P030.jpg", "../ledger.json"), encoding="utf-8")
    _, insp = bridge.run(p)
    m = insp.mlit
    assert m.pictures == 4
    text = "\n".join(m.warnings)
    assert "P020.jpg" in text and "../ledger.json" in text
    with zipfile.ZipFile(m.path) as z:
        ct = z.read("[Content_Types].xml").decode()
        assert 'Extension="jpeg"' in ct and "kenkon_drawing" in ct
        d2 = z.read("xl/drawings/kenkon_drawing2.xml").decode()
        names = re.findall(r'name="([^"]+)"', d2)
        assert names == ["写真01", "写真02", "写真03"]
        assert "kenkon_drawing2.xml" in z.read("xl/worksheets/_rels/sheet3.xml.rels").decode()
        s3 = z.read("xl/worksheets/sheet3.xml").decode()
        assert '<drawing r:id="rIdKenkon2"/><extLst>' in s3 or s3.endswith('<drawing r:id="rIdKenkon2"/></worksheet>')
        assert re.findall(r'name="([^"]+)"', z.read("xl/drawings/kenkon_drawing1.xml").decode()) == ["全景写真"]
        # 回転が直って縦長（300x400）になっている
        third = [n for n in z.namelist() if n.startswith("xl/media/kenkon_2_03")][0]
        from io import BytesIO
        assert Image.open(BytesIO(z.read(third))).size == (300, 400)
    s2 = _mlit_cells(m.path, "様式-2", ["C10", "R10", "C29"])
    assert s2["C10"] is None and s2["R10"] is None and s2["C29"] is None
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        assert load_workbook(m.path)  # Excel として開ける


def test_bridge_mlit_uses_engineer_values(sample):
    import yaml
    p = sample("bridge")
    y = p / "bridge" / "inspection.yaml"
    d = yaml.safe_load(y.read_text(encoding="utf-8"))
    with pytest.raises(bridge.BridgeError, match="区分が確定していない"):
        bridge.run(p, final=True)
    d["診断（技術者記入）"] = {"技術的な評価": {"橋（全体として）": "活荷重B 地震B 豪雨・出水A", "上部構造": "活荷重B 地震Ｂ 豪雨･出水A",
                                              "その他（伸縮装置）": {"活荷重": "B", "地震": "－"}},
                             "健全性の診断の区分": "III", "確定者": "技術 太郎", "確定日": "2026-11-01"}
    y.write_text(yaml.safe_dump(d, allow_unicode=True), encoding="utf-8")
    _, insp = bridge.run(p, final=True)
    s1 = _mlit_cells(insp.mlit.path, "様式-1", ["A14", "H22", "S24", "AD24", "H32", "S32", "H26"])
    assert s1 == {"A14": "Ⅲ", "H22": "B", "S24": "B", "AD24": "A", "H32": "B", "S32": "－", "H26": None}
    assert _mlit_cells(insp.mlit.path, "様式-2", ["M8"])["M8"] == "B"
    import zipfile
    with zipfile.ZipFile(insp.mlit.path) as z:
        assert "【下書き】" not in z.read("xl/worksheets/sheet2.xml").decode()
    assert any("未記入の構成要素" in w and "下部構造" in w for w in insp.mlit.warnings)


def test_bridge_mlit_helpers():
    assert bridge_mlit.parse_confirmed_eval("活荷重B 地震:C 豪雨・出水 A その他－") == \
        {"活荷重": "B", "地震": "C", "豪雨・出水": "A", "その他": "－"}
    with pytest.raises(bridge.BridgeError):
        bridge_mlit.parse_confirmed_eval("よい")
    with pytest.raises(bridge.BridgeError):
        bridge_mlit.parse_confirmed_eval({"活荷重": "D"})
    types = bridge_mlit.structure_types()
    assert bridge_mlit.match_type(121, types["上部構造形式"]).startswith("121-")
    assert bridge_mlit.match_type("重力式橋台", types["下部構造形式"]) == "11-重力式橋台"
    assert bridge_mlit.match_type("なにか", types["下部構造形式"]) is None


def test_bridge_mlit_photo_limit(tmp_path):
    recs = "\n".join(f"      - {{部材番号: M{i}, 想定する状況: [活荷重], 写真: [P{i}.jpg]}}" for i in range(22))
    (tmp_path / "bridge").mkdir()
    (tmp_path / "bridge" / "inspection.yaml").write_text(
        f"橋梁: {{橋梁名: X}}\n構成要素:\n  - 構成要素: 上部構造\n    状態の記録:\n{recs}\n", encoding="utf-8")
    _, insp = bridge.run(tmp_path)
    assert len(insp.mlit.photos) == 22
    assert any("20 枚まで" in w for w in insp.mlit.warnings)
    s2 = _mlit_cells(insp.mlit.path, "様式-2", ["Z195", "K24"])
    assert s2 == {"Z195": "M19", "K24": "M0"}


# ---- 環境調査 ----

def test_normalize_name():
    assert env.normalize_name("おいかわ") == "オイカワ"
    assert env.normalize_name("カワ ムツ") == "カワムツ"
    assert env.normalize_name("ｵｲｶﾜ") == "オイカワ"
    assert env.normalize_name("ヤマメ", {"ヤマメ": "サクラマス"}) == "サクラマス"


def test_env_sample(sample):
    p = sample("env")
    out, n_species, n_important, has_rl = env.run(p, p / "redlist_sample.csv")
    assert (n_species, n_important, has_rl) == (4, 1, True)
    wb = load_workbook(out)
    names = [r[2] for r in wb["確認種リスト"].iter_rows(min_row=2, values_only=True)]
    assert names.count("オイカワ") == 1 and "カワムツ" in names
    # 標準の重要種リスト（栃木県版レッドリスト2023）ではホトケドジョウが重要種
    out, n_species, n_important, has_rl = env.run(p)
    assert (n_important, has_rl) == (1, True)
    rows = list(load_workbook(out)["重要種一覧"].iter_rows(values_only=True))
    hit = next(r for r in rows if r[2] == "ホトケドジョウ")
    assert hit[4] == "絶滅危惧ⅠB類" and hit[5] == "絶滅危惧Ⅱ類"
    assert any(str(r[0]).startswith("照合に使ったリスト") for r in rows)


def test_redlist_import(tmp_path):
    from openpyxl import Workbook
    from kenkon import redlist
    wb = Workbook()
    ws = wb.active
    ws.title = "魚類"
    ws.append(["魚類"])
    ws.append(["№", "科和名", "種和名", "学名", "栃木県カテゴリー", None, "環境省\n2020", "旧", None])
    ws.append([None, None, None, None, 2023, "選定理由", None, 2011, 2018])
    ws.append([1, "ドジョウ", "ホトケドジョウ", "Lefua echigonia", "Ⅱ類", "3", "ⅠB類", "Ⅱ類", "Ⅱ類"])
    ws.append([2, "ヤツメウナギ", "スナヤツメ種群\n\u3000スナヤツメ北方種", "Lethenteron sp.\n\u3000Lethenteron sp. N", "Ⅱ類", "3", "Ⅱ類", "", ""])
    ws.append([3, "トゲウオ", "イトヨ\n（福島県以南の太平洋系淡水型イトヨ）", "G. a.", "Ⅰ類", "3", "個体群", "", ""])
    ws.append([4, "コイ", "サンプルブナ", "Sample", "要注目", "3", "－", "", ""])
    ws.append(["※注記"])
    src = tmp_path / "魚類.xlsx"
    wb.save(src)
    out = tmp_path / "redlist.csv"
    # 手で書いた「その他」は取り込み直しても残る
    out.write_text("和名,学名,環境省RL,栃木県RDB,その他\nホトケドジョウ,,,,天然記念物（例）\n", encoding="utf-8")
    path, n, notes = redlist.run(src, out)
    rl = env.load_redlist(path)
    assert n == 6 and set(rl) == {"ホトケドジョウ", "スナヤツメ種群", "スナヤツメ北方種", "スナヤツメ", "イトヨ", "サンプルブナ"}
    assert rl["ホトケドジョウ"]["環境省RL"] == "絶滅危惧ⅠB類" and rl["ホトケドジョウ"]["その他"] == "天然記念物（例）"
    assert rl["スナヤツメ北方種"]["学名"] == "Lethenteron sp. N" and "種群" in rl["スナヤツメ北方種"]["備考"]
    assert rl["イトヨ"]["環境省RL"] == "絶滅のおそれのある地域個体群" and "福島県以南" in rl["イトヨ"]["備考"]
    assert rl["サンプルブナ"]["環境省RL"] == "" and rl["サンプルブナ"]["栃木県RDB"] == "要注目"
    assert (tmp_path / "redlist_出典.md").exists()
    with pytest.raises(redlist.RedlistError):
        redlist.run(tmp_path / "none", out)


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


# ---- 照査チェックリスト ----

def _checklist(p):
    ws = load_workbook(p / "output" / "照査チェックリスト.xlsx")["照査チェックリスト"]
    rows = {}
    for row in ws.iter_rows(min_row=9, values_only=True):
        if row[0] is None:
            break
        rows[row[2]] = row
    return ws, rows


def test_checklist_design(sample):
    p = sample("design")
    check.run(p)
    ws, rows = _checklist(p)
    assert "照査 花子" in [c.value for c in ws[3] + ws[4] + ws[5] + ws[6]]
    assert rows["業務計画書の記載事項"][5].startswith("指摘あり")
    assert "業務組織計画" in rows["業務計画書の記載事項"][6]
    assert rows["数量計算の根拠"][5] == "指摘なし"
    assert rows["未確定の箇所"][5] == "指摘あり（1件）"
    assert rows["赤黄チェック"][5] == "（目視で確認）"
    assert rows["赤黄チェック"][7] in (None, "")  # 照査結果は照査技術者が記入する
    assert "点検調書 様式1〜3" not in rows  # 橋梁点検の項目は出ない
    assert ws.data_validations.dataValidation[0].formula1 == '"○,×,－"'


def test_checklist_quantity_in_documents(sample):
    p = sample("design")
    (p / "drafts" / "報告書.md").write_text("掘削は 500 m3 とする。\n盛土 20 m3\n", encoding="utf-8")
    check.run(p)
    _, rows = _checklist(p)
    row = rows["報告書と数量計算書の数量"]
    assert row[5] == "指摘あり（1件）" and "数量計算書 土工.yaml: 518m3" in row[6]
    (p / "drafts" / "報告書.md").write_text("掘削は 518 m3 とする。\n", encoding="utf-8")
    check.run(p)
    assert _checklist(p)[1]["報告書と数量計算書の数量"][5] == "指摘なし"


def test_checklist_extra_items_and_bad_key(sample):
    p = sample("design")
    extra = p / "drafts" / "照査項目_追加.yaml"
    extra.write_text("- {段階: 3 細部条件, 項目: 排水計算, 確認内容: 特記仕様書の降雨強度式を使っているか, 根拠: 特記仕様書 p.3}\n"
                     "- {段階: 3 細部条件, 区分: [橋梁点検], 項目: 対象外, 確認内容: x}\n", encoding="utf-8")
    check.run(p)
    _, rows = _checklist(p)
    assert "排水計算（業務固有）" in rows and "対象外" not in rows
    extra.write_text("- {段階: 1, 項目: x, 確認内容: y, 自動: 存在しない}\n", encoding="utf-8")
    from kenkon import checklist
    with pytest.raises(checklist.ChecklistError, match="存在しない"):
        check.run(p)
    extra.write_text("- 段階: 1\n  項目: x\n 確認内容: y\n", encoding="utf-8")
    with pytest.raises(checklist.ChecklistError, match="書き方に誤り"):
        check.run(p)


def test_checklist_bridge_final_by_engineer(sample):
    p = sample("bridge")
    check.run(p)
    _, rows = _checklist(p)
    assert rows["診断の確定"][5] == "指摘あり（1件）"
    assert rows["前回点検との比較"][5].startswith("指摘あり")
    y = p / "bridge" / "inspection.yaml"
    text = y.read_text(encoding="utf-8").replace("健全性の診断の区分: null", "健全性の診断の区分: III")
    text = text.replace('確定者: ""', "確定者: 点検 太郎").replace('確定日: ""', "確定日: 2026-11-30")
    y.write_text(text, encoding="utf-8")
    check.run(p)
    _, rows = _checklist(p)
    assert rows["診断の確定"][5] == "指摘なし" and "点検 太郎" in rows["診断の確定"][6]


def test_checklist_env(sample):
    p = sample("env")
    check.run(p)
    _, rows = _checklist(p)
    assert rows["重要種の照合"][5] == "指摘なし" and "栃木県版レッドリスト" in rows["重要種の照合"][6]
    assert rows["調査の実施時期"][5] == "参考" and "春季" in rows["調査の実施時期"][6]
    assert "赤黄チェック" not in rows


# ---- 発注者指定の様式への差し込み ----

TOCHIGI_FORM = Path(__file__).resolve().parent.parent / "standards" / "tochigi" / "様式" / "打合せ簿.yaml"

MEETING = """# 打合せ記録簿

発議年月日：令和8年6月10日
発議事項：協議
打合年月日：令和8年6月12日
打合場所：〔発注者〕会議室
出席者（発注者）：監督 一郎
出席者（受注者）：〔主任技術者〕
路線・河川名：[要確認]

## 内容

| No. | 協議事項 | 回答 |
|---|---|---|
| 1 | 擁壁の基礎形式 | 直接基礎で検討します。 |

## 要確認事項
- なし
"""


def test_form_tochigi_meeting(sample):
    from kenkon import forms
    p = sample("design")
    (p / "drafts" / "打合せ記録簿_第1回.md").write_text(MEETING, encoding="utf-8")
    res = forms.fill(p, TOCHIGI_FORM, p / "drafts" / "打合せ記録簿_第1回.md")
    assert res.out.name == "打合せ簿_打合せ記録簿_第1回.xlsx"
    wb = load_workbook(res.out)
    ws = wb["工事打合簿"]
    assert ws["F16"].value == "町道サンプル線道路詳細設計業務委託" and ws["D16"].value == "R8-サンプル-001"
    assert ws["D18"].value == "　自　令和8年6月1日" and ws["D19"].value == "　至　令和9年2月26日"
    assert "■ 請負者" in ws["D11"].value and "□ 発注者" in ws["D11"].value
    assert "■ 協議" in ws["D13"].value and "□ 指示" in ws["D13"].value
    assert ws["F14"].value == "架空県架空土木事務所会議室"  # 伏せ字は台帳の値に戻す
    assert ws["J15"].value == "主任 太郎"
    assert ws["C21"].value == "No.　協議事項　回答"
    assert ws["A22"].value.startswith("1　擁壁の基礎形式")  # 結合セルは左上に書く
    assert ws["A23"].value is None  # 「要確認事項」の見出しの後は入れない
    assert ws.oddHeader.center.text.startswith("【下書き】") and "差し込みの記録" in wb.sheetnames
    assert any("D17" in w and "未確定" in w for w in res.warnings)
    res = forms.fill(p, TOCHIGI_FORM, p / "drafts" / "打合せ記録簿_第1回.md", final=True)
    wb = load_workbook(res.out)
    assert "差し込みの記録" not in wb.sheetnames and not wb["工事打合簿"].oddHeader.center.text


def test_form_project_definition(sample, tmp_path):
    from openpyxl import Workbook
    from kenkon import forms
    p = sample("design")
    (p / "forms").mkdir()
    wb = Workbook()
    ws = wb.active
    ws.title = "総括"
    ws.merge_cells("B2:D2")
    ws["A5"] = "□ 当初　□ 変更"
    wb.save(p / "forms" / "数量総括.xlsx")
    (p / "forms" / "数量総括.yaml").write_text(
        "名称: 数量総括（発注者様式）\n様式: 数量総括.xlsx\nシート: 総括\n区分: [設計]\n"
        "差し込み:\n  C2: {台帳: 業務名}\n  B3: {数量: 掘削}\n  C3: {数量: 土工.yaml/盛土, 単位: true}\n"
        "  B4: {台帳: 履行期間.着手, 和暦: false}\n  A5: {チェック: [当初]}\n  B6: {数量: 表層}\n"
        "  B7: {下書き本文: 内容, 範囲: B7:B8}\n", encoding="utf-8")
    keys = [k for k, d, e in forms.available(p, "設計")]
    assert "業務:forms/数量総括.yaml" in keys
    md = p / "drafts" / "m.md"
    md.write_text("## 内容\n1行目\n2行目\n3行目\n", encoding="utf-8")
    res = forms.fill(p, forms.resolve(p, "業務:forms/数量総括.yaml"), md)
    ws = load_workbook(res.out)["総括"]
    assert ws["B2"].value == "町道サンプル線道路詳細設計業務委託"  # 結合セルの中を指定しても左上に入る
    assert ws["B3"].value == 518 and ws["C3"].value == "20m3"
    assert ws["B4"].value == "2026-06-01" and ws["A5"].value == "■ 当初　□ 変更"
    assert ws["B6"].value == 283
    assert ws["B7"].value == "1行目" and ws["B8"].value == "2行目"
    assert any("入りきりません" in w for w in res.warnings)
    assert forms.available(p, "橋梁点検") and "業務:forms/数量総括.yaml" not in [k for k, d, e in forms.available(p, "橋梁点検")]


@pytest.mark.parametrize("body, msg", [
    ("名称: x\n様式: a.xls\n差し込み: {A1: {値: 1}}\n", "古い形式"),
    ("名称: x\n様式: a.xlsx\n差し込み: {ZZ: {値: 1}}\n", "セル番地"),
    ("名称: x\n様式: a.xlsx\n差し込み: {A1: {なにか: 1}}\n", "元のデータ"),
    ("名称: x\n差し込み: {A1: {値: 1}}\n", "「様式」がありません"),
    ("名称: x\n様式: a.xlsx\n差し込み: {A1: {値: 1}\n", "書き方に誤り"),
    ("名称: x\n様式: ../other/input/a.xlsx\n差し込み: {A1: {値: 1}}\n", "同じフォルダ"),
])
def test_form_definition_errors(tmp_path, body, msg):
    from kenkon import forms
    y = tmp_path / "f.yaml"
    y.write_text(body, encoding="utf-8")
    with pytest.raises(forms.FormError, match=msg):
        forms.load_def(y)


def test_completion(sample):
    import csv
    from kenkon import completion, loans, submittals
    p = sample("design")
    today = date(2026, 12, 12)
    # 報告月：着手 2026-06 から、終わった月（11月）まで。履行期限後は完了の月まで
    assert completion.report_months(date(2026, 6, 1), date(2027, 2, 26), today)[-1] == (2026, 11)
    assert completion.report_months(date(2026, 6, 1), date(2027, 2, 26), date(2027, 3, 5))[-1] == (2027, 2)
    assert len(completion.report_months(date(2026, 6, 1), date(2027, 2, 26), date(2026, 11, 30))) == 6

    res = completion.run(p, today=today)
    rows = {r.name: r for r in res.rows}
    assert res.path.name == completion.OUT_NAME and res.path.exists()
    assert rows["成果品の構成と内容"].state == completion.ACTION
    assert rows["照査報告書"].state == completion.ACTION  # 台帳に照査技術者がいる
    assert rows["業務計画書"].state == completion.ACTION
    assert rows["打合せ記録簿"].state == completion.ACTION
    assert "6か月のうち報告書がない月 6か月" in rows["履行状況報告"].detail
    assert rows["現地作業の記録"].state == completion.ENGINEER
    assert rows["貸与資料の返却等"].state == completion.ACTION  # 台帳に貸与資料があるのに管理簿がない
    assert "業務内容の変更" not in rows and "履行期間の変更" not in rows

    # 記録を書くと「そろっている」になる
    submittals.run(p, today=today)
    path = p / "drafts" / submittals.LIST_NAME
    rs = submittals.read_list(path)
    for r in rs:
        if r["書類"] in ("業務計画書", "テクリス登録（受注時）"):
            r["提出日"] = "2026-06-05"
    submittals.write_list(path, rs)
    (p / "drafts" / "打合せ記録簿_第1回.md").write_text("打合年月日：令和8年6月1日\n", encoding="utf-8")
    for y, m in completion.report_months(date(2026, 6, 1), date(2027, 2, 26), today):
        (p / "output" / f"履行状況報告書_{completion.wareki_month(y, m)}分.xlsx").write_bytes(b"x")
    loans.run(p, today=today)
    lp = p / "drafts" / loans.LIST_NAME
    with lp.open(encoding="utf-8-sig", newline="") as f:
        lr = list(csv.DictReader(f))
    for r in lr:
        r["返却等の日"], r["返却等の方法"] = "2026-12-10", "返却"
    with lp.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=loans.COLUMNS)
        w.writeheader()
        w.writerows(lr)
    (p / "delivery").mkdir(exist_ok=True)
    (p / "output" / "報告書.md").write_text("本文\n", encoding="utf-8")
    (p / "delivery" / "成果品.yaml").write_text("成果品:\n  - 名称: 報告書\n    ファイル: [output/報告書.md]\n", encoding="utf-8")

    res = completion.run(p, today=today)
    rows = {r.name: r for r in res.rows}
    assert rows["業務計画書"].state == completion.READY and "令和8年6月5日" in rows["業務計画書"].detail
    assert rows["業務の着手（着手時の打合せ）"].state == completion.READY  # 打合せ記録簿の下書きから
    assert rows["打合せ記録簿"].state == completion.ENGINEER  # 台帳の打合せ回数 3回に足りない
    assert rows["履行状況報告"].state == completion.READY
    assert rows["貸与資料の返却等"].state == completion.READY
    assert rows["成果品の構成と内容"].state == completion.READY
    # 下書き表示が残ると要対応
    (p / "output" / "報告書.md").write_text("【下書き】本文 [要確認：延長]\n", encoding="utf-8")
    res = completion.run(p, today=today)
    assert {r.name: r for r in res.rows}["成果品の構成と内容"].state == completion.ACTION
    assert any(n.startswith("成果品：報告書：output/報告書.md: 「下書き」") for n in res.notes)


def test_agenda(sample, tmp_path):
    from kenkon import agenda
    design = sample("design")
    root = design.parent
    res = agenda.collect(agenda.project_dirs(root), today=date(2027, 2, 10), days=30)
    labels = [(r.number, r.deadline.label, r.deadline.text) for r in res.rows]
    assert all(not r.deadline.done for r in res.rows)
    assert [r.deadline.day for r in res.rows] == sorted(r.deadline.day for r in res.rows)
    end = [x for x in labels if x[1] == "履行期限（成果品の納入）"]
    assert end and end[0][2] == "あと16日"  # 2027-02-26 まで
    assert len(res.overdue) == sum(1 for r in res.rows if r.deadline.left < 0)
    # 7日以内にすると履行期限は載らない（過ぎたものは残る）
    short = agenda.collect(agenda.project_dirs(root), today=date(2027, 2, 10), days=7)
    assert not any(r.deadline.label == "履行期限（成果品の納入）" for r in short.rows)
    assert len(short.overdue) == len(res.overdue)

    x = agenda.write_excel(res, tmp_path / "out" / agenda.XLSX_NAME)
    assert x.exists()
    text = agenda.ics_text(res)
    assert text.count("BEGIN:VEVENT") == len(res.rows) and "DTSTART;VALUE=DATE:20270226" in text
    assert all(len(line.encode("utf-8")) <= 75 for line in text.split("\r\n"))
    uids = [line for line in text.split("\r\n") if line.startswith("UID:")]
    assert uids == [line for line in agenda.ics_text(res).split("\r\n") if line.startswith("UID:")]  # 毎回同じ
    assert agenda._esc("a,b;c\nd") == r"a\,b\;c\nd"


def test_repairs(sample):
    import csv
    from kenkon import completion, progress, repairs
    p = sample("design")
    assert repairs.open_items(p) is None
    assert any(s.label.startswith("修補") and s.status == progress.NA for s in progress.steps(p, ledger.load(p)))
    res = repairs.run(p, today=date(2027, 3, 1))
    assert res.created and not res.repairs and res.path.exists()
    with (p / "drafts" / repairs.LIST_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(repairs.COLUMNS)
        w.writerow(["2027-03-02", "検査職員", "数量計算書の土工の集計に誤り", "数量計算書", "2027-03-09",
                    "集計の式を直した", "2027-03-05", "2027-03-08", ""])
        w.writerow(["2027/3/2", "検査職員", "報告書 第3章の図番号の重複", "報告書", "2027-03-09", "図番号を振り直した",
                    "2027-03-10", "", ""])
        w.writerow(["2027-03-02", "検査職員", "写真台帳の撮影日の抜け", "写真台帳", "", "", "", "", ""])
        w.writerow(["2027-03-02", "検査職員", "照査報告書の日付", "照査報告書", "2027-03-09", "", "", "", ""])
    today = date(2027, 3, 12)
    res = repairs.run(p, today=today)
    st = [r.state(today) for r in res.repairs]
    assert st == ["完了（確認済み）", "完了（確認待ち）", "修補中", "期限を過ぎている"]
    assert res.repairs[1].ordered == date(2027, 3, 2)
    n = "\n".join(res.notes)
    assert "修補2：修補期限（2027-03-09）より後に完了しています（2027-03-10）" in n
    assert "修補2：完了の確認日が空欄です" in n
    assert "修補3：修補期限が空欄です" in n
    assert "修補4：修補期限（2027-03-09）を過ぎています" in n
    assert len(res.open) == 3 and len(repairs.open_items(p)) == 3
    # 期限：完了していない修補だけ（確認待ちの修補2は完了しているので期限には出さない）
    dl = [d for d in progress.deadlines(p, ledger.load(p), today) if d.label.startswith("修補の期限")]
    assert [d.label for d in dl] == ["修補の期限：修補4（照査報告書の日付）"] and dl[0].left == -3
    step = next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith("修補"))
    assert step.status == progress.CHECK and "3件" in step.detail
    row = next(r for r in completion.run(p, today=today).rows if r.name == "修補")
    assert row.state == completion.ACTION and "3件" in row.detail
    assert repairs._day("2027-3", "x", notes := []) is None and notes


def test_subcontract(sample):
    import csv
    from decimal import Decimal
    from kenkon import completion, progress, subcontract
    p = sample("design")
    assert subcontract.open_items(p) is None
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["契約金額"] = 9_000_000
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = subcontract.run(p)
    assert res.created and not res.subs and res.ratio == Decimal("0.0")
    with (p / "drafts" / subcontract.LIST_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(subcontract.COLUMNS)
        w.writerow(["架空トレース", "図面のトレース", "軽微", "300,000", "", "", "2026-07-01", "無", "", ""])
        w.writerow(["架空測量", "現地測量（横断測量）", "承諾", "2,700,000", "2026-06-20", "2026-06-25", "2026/6/30", "有", "2026-06-24", ""])
        w.writerow(["架空解析", "解析の手法の決定", "承諾", "500,000", "2026-06-20", "", "", "有", "", ""])
        w.writerow(["架空調査", "地質の調査", "軽微", "", "", "", "2026-07-01", "", "", ""])
    res = subcontract.run(p)
    assert res.total == Decimal(3_500_000) and res.approved_total == Decimal(3_200_000)
    assert res.ratio == Decimal("35.6")  # 3,200,000 / 9,000,000
    assert [s.hint[:2] for s in res.subs] == ["軽微", "承諾", "主た", "承諾"]
    assert res.subs[1].contract == date(2026, 6, 30)
    n = "\n".join(res.notes)
    assert "再委託3（架空解析）：内容が主たる部分" in n and "再委託3（架空解析）：発注者の承諾日が空欄" in n
    assert "再委託3（架空解析）：書面の契約日が空欄" in n and "再委託3（架空解析）：入札参加資格がある協力者" in n
    assert "再委託4（架空調査）：区分が「軽微」ですが" in n
    assert "3分の1を超えています" in n
    assert "再委託1" not in n and "再委託2" not in n
    assert [s.partner for s in subcontract.open_items(p)] == ["架空解析"]
    step = next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith("再委託"))
    assert step.status == progress.CHECK and "1件" in step.detail
    row = next(r for r in completion.run(p, today=date(2027, 2, 1)).rows if r.name.startswith("再委託"))
    assert row.state == completion.ACTION and "架空解析" in row.detail


def test_liaison(sample):
    import csv
    from kenkon import completion, liaison, progress
    p = sample("design")
    assert liaison.open_items(p) is None
    res = liaison.run(p)
    assert res.created and not res.talks and res.path.exists()
    with (p / "drafts" / liaison.LIST_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(liaison.COLUMNS)
        w.writerow(["2026-07-01", "架空河川事務所", "交渉を受けた", "河川区域内の測量の手続き", "2026-07-03", "", "手続きは発注者が行う", "無", ""])
        w.writerow(["2026/7/10", "一町自治会長", "説明を求められた", "測量の目的と期間", "2026-07-10", "2026-07-11", "", "無", ""])
        w.writerow(["2026-08-05", "架空警察署", "交渉を受けた", "交通規制の相談", "", "", "", "無", ""])
        w.writerow(["2026-09-01", "地元説明会", "地元協議の立会", "線形の説明", "2026-09-02", "", "", "有", ""])
        w.writerow(["2026-09-15", "地権者", "相談", "境界の確認", "", "", "", "無", ""])
    res = liaison.run(p)
    assert [t.days_to_report for t in res.talks] == [2, 0, None, 1, None]
    assert res.talks[1].day == date(2026, 7, 10)
    n = "\n".join(res.notes)
    assert "協議2（一町自治会長）：監督職員の承諾日（2026-07-11）が日付より後です" in n
    assert "協議3（架空警察署）：関係官公庁等から交渉を受けたときは、遅滞なく" in n
    assert "協議4（地元説明会）：地元協議の立会では" in n and "協議4（地元説明会）：成果の内容の変更が必要なときは" in n
    assert "協議5（地権者）：種類は" in n
    assert "協議1" not in n
    assert [t.party for t in liaison.open_items(p)] == ["架空警察署"]
    step = next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith("関係官公庁"))
    assert step.status == progress.CHECK and "1件" in step.detail
    row = next(r for r in completion.run(p, today=date(2027, 2, 1)).rows if r.name.startswith("関係官公庁"))
    assert row.state == completion.ACTION and "架空警察署" in row.detail


def test_incidents(sample):
    import csv
    from openpyxl import load_workbook
    from kenkon import completion, incidents, progress
    p = sample("design")
    assert incidents.open_items(p) is None
    res = incidents.run(p, today=date(2026, 10, 1))
    assert res.created and not res.events
    wb = load_workbook(res.path)
    assert wb.sheetnames[:2] == ["事故・中止等の記録", "安全確認表"]
    assert wb["安全確認表"].cell(row=5 + len(incidents.SAFETY) - 1, column=2).value == "第1132条第8項"
    with (p / "drafts" / incidents.LIST_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(incidents.COLUMNS)
        w.writerow(["2026-07-15", "事故", "架空市一町", "測量中に転倒（軽傷）", "", "2026-07-15", "2026-07-17", "", "", ""])
        w.writerow(["2026/8/20", "臨機の措置", "架空川", "増水のため機材を撤収", "", "", "", "", "", ""])
        w.writerow(["2026-09-01", "一時中止", "架空市二町", "立ち入り許可が得られない", "", "2026-09-01", "", "", "2026-09-21", ""])
        w.writerow(["2026-09-25", "一時中止", "架空市三町", "関連業務の遅れ", "", "2026-09-25", "", "現場はそのまま", "", ""])
        w.writerow(["2026-09-28", "事故", "架空市一町", "車両の接触", "", "", "", "", "", ""])
    today = date(2026, 10, 1)
    res = incidents.run(p, today=today)
    ev = res.events
    assert [e.days_to_report for e in ev] == [0, None, 0, 0, None]
    assert [e.stopped_days(today) for e in ev] == [None, None, 20, 6, None]
    assert ev[1].day == date(2026, 8, 20)
    n = "\n".join(res.notes)
    assert "記録2（臨機の措置・令和8年8月20日）：臨機の措置をとったときは" in n
    assert "記録3（一時中止・令和8年9月1日）：一時中止の間の屋外の現場の保全は" in n
    assert "記録3（一時中止・令和8年9月1日）：一時中止 20日（再開済み）" in n
    assert "記録4（一時中止・令和8年9月25日）：一時中止 6日（中止中）" in n
    assert "記録5（事故・令和8年9月28日）：事故等が発生した場合は、直ちに" in n and "事故報告書を速やかに提出" in n
    assert "記録1" not in n
    assert [e.no for e in incidents.open_items(p)] == [2, 4, 5]
    step = next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith("事故"))
    assert step.status == progress.CHECK and "3件" in step.detail
    row = next(r for r in completion.run(p, today=today).rows if r.name.startswith("事故"))
    assert row.state == completion.ACTION and "2件" in row.detail and "一時中止 1件" in row.detail

    # 第1137条 不当介入：警察への通報と発注者への報告。前の版の表（警察への通報日の列がない）には列を足す
    path = p / "drafts" / incidents.LIST_NAME
    old_cols = [c for c in incidents.COLUMNS if c != incidents.POLICE] + ["メモ"]
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(old_cols)
        w.writerow(["2026-07-15", "事故", "架空市一町", "測量中に転倒（軽傷）", "2026-07-15", "2026-07-17", "", "", "", "残す"])
        w.writerow(["2026-09-10", "不当介入", "架空市一町", "下請負人が現場で不当な要求を受けた", "", "", "", "", "", ""])
    res = incidents.run(p, today=today)
    n = "\n".join(res.notes)
    assert "「警察への通報日」の列を足しました" in n
    head = next(csv.reader(path.read_text(encoding="utf-8-sig").splitlines()))
    assert head == list(incidents.COLUMNS) + ["メモ"]
    assert "残す" in path.read_text(encoding="utf-8-sig") and not res.events[0].open
    assert "記録2（不当介入・令和8年9月10日）：暴力団員等による不当介入は断固として拒否し" in n
    assert "第1137条第2項）。監督職員への報告日を書いてください" in n and "第1137条第4項" in n
    assert [e.no for e in res.open] == [2]
    with path.open("a", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerow(["2026-09-11", "不当介入", "架空市二町", "電話で不当な要求", "2026-09-10", "2026-09-12", "", "", "", "", ""])
    res = incidents.run(p, today=today)
    n = "\n".join(res.notes)
    assert "列を足しました" not in n and "記録3（不当介入・令和8年9月11日）：警察への通報日が日付より前です" in n
    assert res.events[2].police == date(2026, 9, 10) and not res.events[2].open
    wb = load_workbook(res.path)
    ws = wb["事故・中止等の記録"]
    assert ws.cell(row=4, column=6).value == "警察への通報日" and ws.cell(row=6, column=6).fill.fgColor.rgb.endswith("FDE2E2")
    assert ws.cell(row=7, column=6).value == "令和8年9月10日"
    row = next(r for r in completion.run(p, today=today).rows if r.name.startswith("事故"))
    assert row.basis.endswith("第1137条") and "通報" in row.detail



REF_TEXT = """===== 報告書.pdf p.1 =====
令和5年度 県道架空線 道路詳細設計業務委託
報告書
栃木県架空土木事務所
===== 報告書.pdf p.2 =====
目 次
第1章 業務概要 ………… 1
第2章 設計条件 ………… 5
===== 報告書.pdf p.3 =====
第1章 業務概要
本業務は一級河川架空川に架かる架空川大橋の詳細設計である。架空川大橋は架空市にある。
管理技術者 架空 一郎
===== 報告書.pdf p.4 =====
1. 位置
架空川大橋は栃木県架空市にあり、道路橋である。点検対象橋。
===== 報告書.pdf p.5 =====
第2章 設計条件
2.1 道路規格
第3種第3級
===== 報告書.pdf p.6 =====
===== 報告書.pdf p.7 =====
第三章 比較検討
"""


def test_references(sample, monkeypatch):
    import os
    from kenkon import check, pdftext, references
    p = sample("design")
    projects = p.parent
    res = references.prepare(projects)
    assert not res.refs and (projects / references.ROOT_NAME / "設計").is_dir()
    assert (projects / references.ROOT_NAME / references.README_NAME).exists()
    assert check.run(p)[2] == check.run(p)[2]  # 参考報告書がなくても動く
    d = projects / references.ROOT_NAME / "設計" / "参考A"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    calls = []

    def fake(path):
        calls.append(path)
        return REF_TEXT, [6]
    monkeypatch.setattr(pdftext, "extract", fake)
    res = references.prepare(projects)
    (ref,) = res.refs
    assert ref.kind == "設計" and ref.words_created
    doc = ref.docs[0]
    assert [(c.no, c.title, c.first_page, c.last_page) for c in doc.chapters] == [
        (1, "業務概要", 3, 4), (2, "設計条件", 5, 5), (3, "比較検討", 7, 7)]
    ch1 = (d / doc.chapters[0].file).read_text(encoding="utf-8")
    assert ch1.startswith("===== p.3 =====\n第1章 業務概要") and "===== p.4 =====" in ch1 and "第2章" not in ch1
    idx = (d / references.INDEX_NAME).read_text(encoding="utf-8")
    assert "| 第2章 | 設計条件 | p.5 | _text/報告書_第2章.txt |" in idx and "文字が取れないページ：p.6" in idx
    assert "令和5年度県道架空線道路詳細設計業務委託" in ref.words and "架空川大橋" in ref.words
    assert "架空土木事務所" in ref.words and "架空 一郎" in ref.words and "架空市" in ref.words
    assert "道路橋" not in ref.words and "点検対象橋" not in ref.words and "報告書" not in ref.words
    assert any("文字が取れないページがあります（p.6" in n for n in res.notes)
    # 2回目は PDF が新しくなければ取り出し直さない。写さない言葉は技術者の編集を残す
    words = d / references.WORDS_NAME
    words.write_text("# 説明\n架空川大橋\n架空 一郎\n架空市\n", encoding="utf-8-sig")
    res = references.prepare(projects)
    assert len(calls) == 1 and not res.refs[0].words_created and res.refs[0].words == ["架空川大橋", "架空 一郎", "架空市"]
    os.utime(d / "報告書.pdf", (2e9, 2e9))
    references.prepare(projects)
    assert len(calls) == 2
    # 整合チェック：下書きに残った言葉を知らせる（いまの業務の台帳・資料にある言葉は除く）
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_業務概要.md").write_text("# 第1章 業務概要\n\n本業務は架空川大橋の設計である。\n管理技術者は架空一郎とする（空白の有無は問わない）。\n", encoding="utf-8")
    led = ledger.load(p)
    led.data["業務名"] = str(led.data.get("業務名")) + "（架空市）"
    (p / "ledger.json").write_text(json.dumps(led.data, ensure_ascii=False), encoding="utf-8")
    out, _, findings = check.run(p)
    hits = [f for f in findings if f.kind == "参考報告書の言葉"]
    assert [(f.line, f.message.split("」")[0]) for f in hits] == [(3, "参考報告書（設計/参考A）の「架空川大橋"), (4, "参考報告書（設計/参考A）の「架空 一郎")]
    assert "参考報告書の言葉" in out.read_text(encoding="utf-8")
    # スキャンした PDF・読めない PDF・PDF のない参考報告書
    monkeypatch.setattr(pdftext, "extract", lambda path: ("===== b.pdf p.1 =====\n\n===== b.pdf p.2 =====\n", [1, 2]))
    e = projects / references.ROOT_NAME / "橋梁点検" / "参考B"
    e.mkdir()
    (e / "b.pdf").write_bytes(b"x")
    (projects / references.ROOT_NAME / "環境調査" / "参考C").mkdir()
    res = references.prepare(projects)
    n = "\n".join(res.notes)
    assert "橋梁点検/参考B/b.pdf：文字が取れません（スキャンした画像の PDF）" in n and "環境調査/参考C：報告書・業務計画書のファイルがありません" in n
    assert not (e / references.WORDS_NAME).exists()

    def broken(path):
        raise ValueError("bad")
    monkeypatch.setattr(pdftext, "extract", broken)
    res = references.prepare(projects, force=True)
    assert any("読めませんでした（ValueError）" in x for x in res.notes)
    s = {(x["kind"], x["name"]): x for x in references.summary(projects)}
    assert s[("設計", "参考A")]["pdfs"] == ["報告書.pdf"] and s[("設計", "参考A")]["words"] == 3


def test_reference_numbered_headings():
    from kenkon import references
    text = ("===== a.pdf p.1 =====\n点検業務報告書\n===== a.pdf p.2 =====\n1. 業務概要\n本業務は…\n"
            "===== a.pdf p.3 =====\n2. 点検結果\n表 1. 橋長 25 m\n3. 所見\n")
    chs, bodies = references.chapters(text)
    assert [(c.no, c.title, c.first_page) for c in chs] == [(1, "業務概要", 2), (2, "点検結果", 3), (3, "所見", 3)]
    assert references._num("十二") == 12 and references._num("２") == 2 and references._num("十") == 10


def test_privacy(sample):
    import csv
    from kenkon import completion, privacy, progress
    p = sample("design")
    assert privacy.open_count(p, ledger.load(p)) is None
    res = privacy.run(p, today=date(2026, 7, 1))
    assert res.created == [privacy.LIST_NAME, privacy.STAFF_NAME] and not res.records
    assert [(s.name, s.role) for s in res.staff] == [("主任 太郎", "主任技術者"), ("照査 花子", "照査技術者"), ("担当 一郎", "担当技術者")]
    assert "個人情報の管理の責任者が業務台帳" in res.notes[0]
    # 周知日を書く（書いた日は作り直しても残る）。台帳に増えた人は足される
    spath = p / "drafts" / privacy.STAFF_NAME
    rows = list(csv.reader(spath.read_text(encoding="utf-8-sig").splitlines()))
    rows[1][2] = "2026-06-05"
    with spath.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["担当技術者"].append("担当 二郎")
    data["体制"]["個人情報管理責任者"] = "主任 太郎"
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert ledger.load(p).issues == []
    with (p / "drafts" / privacy.LIST_NAME).open("w", encoding="cp932", newline="") as f:  # Excel の CSV 保存
        w = csv.writer(f)
        w.writerow(privacy.COLUMNS)
        w.writerow(["地権者名簿", "貸与", "2026-06-03", "氏名・住所", "社内サーバー（アクセス制限）", "無", "無", "", "2027/2/20", "返却", ""])
        w.writerow(["用地調書の写し", "貸与", "2026-06-03", "氏名・地番", "鍵付き書庫", "有", "無", "", "", "", ""])
        w.writerow(["聞き取り記録", "収集", "2026-07-10", "氏名・電話番号", "", "無", "有", "2026-07-01", "2027-02-25", "消去", ""])
    res = privacy.run(p, today=date(2027, 3, 5))
    assert res.manager == "主任 太郎"
    assert [s.name for s in res.staff] == ["主任 太郎", "照査 花子", "担当 一郎", "担当 二郎"]
    assert res.staff[0].told == date(2026, 6, 5) and len(res.untold) == 3
    assert res.records[0].returned == date(2027, 2, 20)
    n = "\n".join(res.notes)
    assert "用地調書の写し：発注者から提供を受けた個人情報の資料は、発注者の指示又は承諾がなければ複写" in n
    assert "用地調書の写し：契約の終了後は速やかに返却" in n
    assert "聞き取り記録：個人情報を取得するときは、あらかじめ本人に利用目的を明示" in n
    assert "聞き取り記録：保管場所が空欄" in n and "聞き取り記録：廃棄・消去は発注者の指示" in n
    assert "個人情報の管理の責任者" not in n and "地権者名簿：" not in n
    assert "照査 花子：個人情報の保護に関して必要な事項を周知した日が空欄" in n
    assert [r.name for r in res.open] == ["用地調書の写し"]
    led = ledger.load(p)
    assert privacy.open_count(p, led) == (1, 3, True)
    step = next(s for s in progress.steps(p, led) if s.label.startswith("個人情報"))
    assert step.status == progress.CHECK and "周知していない従事者 3人" in step.detail
    dl = [d for d in progress.deadlines(p, led, date(2027, 3, 5)) if d.label.startswith("個人情報")]
    assert len(dl) == 1 and dl[0].day == date(2027, 2, 26) and dl[0].left == -7
    row = next(r for r in completion.run(p, today=date(2027, 3, 5)).rows if r.name == "個人情報の管理")
    assert row.state == completion.ACTION and "資料 1件" in row.detail


def test_plancheck(sample):
    import pytest as _pytest
    from kenkon import plancheck, progress
    p = sample("design")
    full = """# 業務計画書

町道サンプル線道路詳細設計業務委託

## 1 業務概要
## 2 実施方針
個人情報の取扱いは第1131条による。安全等の確保に努める。行政情報の流出防止対策として…
道路詳細設計（道路編 第6408条）：現地踏査、平面・縦断設計、横断設計、道路付帯構造物設計、小構造物設計、仮設構造物設計、
用排水設計、舗装工設計、施工計画、設計図、数量計算、照査、報告書作成。
擁壁工詳細設計（道路編 第6424条）：設計条件の確認、基礎工設計、仮設設計、設計計算。
## 3 業務工程
〔業務工程表〕
## 4 業務組織計画
主任技術者 主任 太郎、照査技術者 照査 花子、担当技術者 担当 一郎
## 5 打合せ計画
打合せは3回（着手時・中間・成果品納入時）とする。
## 6 成果品の品質を確保するための計画
〔照査計画〕
## 7 成果品の内容、部数
## 8 使用する主な図書及び基準
## 9 連絡体制（緊急時を含む）
## 10 使用する主な機器
## 11 その他
"""
    (p / "drafts" / "業務計画書.md").write_text(full, encoding="utf-8")
    (p / "drafts" / "照査計画書.md").write_text("# 照査計画書\n", encoding="utf-8")
    assert plancheck.find_plan(p).name == "業務計画書.md"
    res = plancheck.run(p)
    assert {r.name: r for r in res.rows}["情報管理責任者（行政情報流出防止対策）"].state == plancheck.MISSING   # 台帳にない
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["情報管理責任者"] = "主任 太郎"
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = plancheck.run(p)
    rows = {r.name: r for r in res.rows}
    assert res.count(plancheck.MISSING) == 0, [r for r in res.rows if r.state == plancheck.MISSING]
    assert rows["成果品の内容、部数"].detail == "見出し「7 成果品の内容、部数」"  # 品質の見出しと取り違えない
    assert rows["個人情報の管理体制（管理の責任者）"].state == plancheck.NA
    assert res.pending == 0 and res.path.exists()
    step = next(s for s in progress.steps(p, ledger.load(p)) if s.label.startswith("業務計画書の記載事項"))
    assert step.status == progress.DONE
    # 抜けがあると「見当たらない」
    (p / "drafts" / "業務計画書.md").write_text(full.replace("## 9 連絡体制（緊急時を含む）\n", "")
                                               .replace("照査 花子", "照査 某").replace("3回", "数回")
                                               + "\n[要確認：機器]\n", encoding="utf-8")
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["個人情報管理責任者"] = "主任 太郎"
    data["特記事項"] = ["測量のため民地に立ち入る"]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = plancheck.run(p)
    miss = {r.name for r in res.rows if r.state == plancheck.MISSING}
    assert miss == {"連絡体制（緊急時含む）", "緊急時の連絡体制", "業務組織計画の氏名（業務台帳の体制と同じか）",
                    "照査技術者及び照査計画", "打合せの回数（業務台帳と同じか）", "地元関係者からの質疑への対応と連絡体制"}
    assert {r.name: r for r in res.rows}["個人情報の管理体制（管理の責任者）"].state == plancheck.FOUND
    assert res.pending == 1 and "[要確認] が 1件" in res.notes[0]
    # 設計種別の条：項目・条の番号の抜け
    (p / "drafts" / "業務計画書.md").write_text(full.replace("舗装工設計、", "").replace("（道路編 第6424条）", ""), encoding="utf-8")
    res = plancheck.run(p)
    krows = {r.name: r for r in res.rows if r.group == plancheck.KIND_GROUP}
    assert krows["道路詳細設計（道路詳細設計）"].state == plancheck.MISSING and "舗装工設計" in krows["道路詳細設計（道路詳細設計）"].detail
    assert krows["擁壁工詳細設計（一般構造物詳細設計）"].state == plancheck.MISSING
    assert "第6424条" in krows["擁壁工詳細設計（一般構造物詳細設計）"].detail
    assert load_workbook(res.path).active.max_row > len(res.rows)
    # 環境影響評価：条件つきの項目は抜けに数えない
    led = {"業務区分": "環境調査", "業務名": "県道サンプル線環境影響評価", "業務内容": [{"項目": "環境影響評価の調査"}]}
    r = plancheck.kind_rows("環境影響評価の調査（道路編 第6105条）：調査計画を作り、調査を行う。照査、報告書作成。", led)
    assert len(r) == 1 and r[0].state == plancheck.FOUND and "条件つき" in r[0].detail and "調査結果の解析" in r[0].detail
    assert plancheck.kind_rows("", {"業務区分": "橋梁点検", "業務内容": [{"項目": "橋梁定期点検"}]}) == []
    (p / "drafts" / "業務計画書.md").unlink()
    (p / "drafts" / "照査計画書.md").unlink()
    with _pytest.raises(plancheck.PlanCheckError):
        plancheck.run(p)


def test_staff(sample, tmp_path):
    from kenkon import agenda, staff
    root = tmp_path / "root"
    root.mkdir()
    for name in ("design", "bridge", "env"):
        shutil.copytree(SAMPLES / name, root / name)
    # 環境調査は完了した業務にする（配置の件数に数えない）
    data = json.loads((root / "env" / "ledger.json").read_text(encoding="utf-8"))
    data["履行期間"] = {"着手": "2025-06-01", "完了": "2026-03-19"}
    data["体制"]["照査技術者"] = "照査 次郎"
    (root / "env" / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    # 橋梁点検は照査技術者を名簿にない人にする
    data = json.loads((root / "bridge" / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["照査技術者"] = "点検 三郎"
    (root / "bridge" / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    today = date(2026, 7, 1)
    assert staff.ensure_roster(root) and not staff.ensure_roster(root)
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today)
    assert not res.quals and any("技術者名簿" in n and "書いてください" in n for n in res.notes)
    assert not any("名簿にありません" in n for n in res.notes)  # 名簿が空のうちは突き合わせない
    staff.write_roster(staff.roster_path(root), [
        staff.Qual("主任太郎", "技術士", "建設部門（道路）", "第12345号"),
        staff.Qual("主任 太郎", "RCCM", "鋼構造及びコンクリート", "第67890号", "2026/9/30"),
        staff.Qual("照査 花子", "RCCM", "道路", "第11111号", "2027-01-31"),
        staff.Qual("照査 花子", "技術士補", "建設部門"),
        staff.Qual("照査 花子", "2級土木技術者", "", "", "2026-06-30"),
    ])
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today)
    assert [q.kind for q in res.quals] == ["技術士", "RCCM", "RCCM", None, None]
    taro = next(c for c in res.counts if c.person.replace(" ", "") == "主任太郎")
    assert (taro.chief, taro.checker, taro.staff) == (2, 0, 0)   # 環境調査は完了
    hanako = next(c for c in res.counts if c.person == "照査 花子")
    assert hanako.checker == 1                                   # 設計だけ
    assert {a.state for a in res.assignments if a.folder == "env"} == {staff.ENDED}
    assert any("点検 三郎: 技術者名簿にありません" in n for n in res.notes)
    assert not any("照査 次郎" in n for n in res.notes)          # 完了した業務は確かめない
    # 照査 花子の RCCM は設計の履行期限（2027-02-26）より前に切れる
    assert any("照査 花子: 名簿の資格の有効期限（2027-01-31）が履行期限（2027-02-26）より前" in n for n in res.notes)
    assert not any("主任 太郎: 名簿の資格の有効期限" in n for n in res.notes)  # 技術士は期限なし
    assert [q.qual for q in res.expiring] == ["2級土木技術者"]     # 過ぎたもの・90日以内（RCCM は 91日先）
    more = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today, days=91)
    assert [q.qual for q in more.expiring] == ["2級土木技術者", "RCCM"]   # 期限の順
    assert any("RCCM・鋼構造及びコンクリート）: 有効期限 2026-09-30（あと91日）" in n for n in more.notes)
    assert any("2級土木技術者）: 有効期限 2026-06-30（1日過ぎています）" in n for n in res.notes)
    # 技術士補・２級土木技術者は第1107条に挙げる資格に当たらない
    staff.write_roster(staff.roster_path(root), [staff.Qual("照査 花子", "技術士補", "建設部門"),
                                                 staff.Qual("主任 太郎", "上級土木技術者", "橋梁")])
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today)
    assert any("照査 花子: 第1107条に挙げる資格" in n for n in res.notes)
    assert not any("主任 太郎: 第1107条" in n for n in res.notes)
    out = staff.write_excel(res, root / staff.OUT_NAME)
    wb = load_workbook(out)
    assert wb.sheetnames == ["技術者ごとの件数", "配置", "資格", "定期点検の体制", "確認事項"]
    assert wb["資格"]["F5"].value == "（挙げられていない）" and wb["資格"]["F6"].value == "土木学会認定土木技術者"
    # 定期点検の体制（道路橋定期点検要領 3.）：点検データの定期点検者と道路橋に関する資格
    assert [(i.person, i.bridges, i.status) for i in res.inspectors] == [("担当 一郎", ["サンプル橋"], staff.NOT_LISTED)]
    assert any("定期点検者 担当 一郎（サンプル橋）: 技術者名簿にありません" in n for n in res.notes)
    ins = root / "bridge" / "bridge" / "inspection.yaml"
    ins.write_text(ins.read_text(encoding="utf-8").replace("定期点検者: 担当 一郎", "定期点検者: 担当 一郎、点検 四郎"), encoding="utf-8")
    staff.write_roster(staff.roster_path(root), [staff.Qual("担当 一郎", "道路橋点検士", "", "", "2027-03-31"),
                                                 staff.Qual("点検 四郎", "技術士", "建設部門（道路）")])
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today)
    st = {i.person: i for i in res.inspectors}
    assert st["担当 一郎"].status == staff.HAS_QUAL and st["担当 一郎"].quals[0].qual == "道路橋点検士"
    assert st["点検 四郎"].status == staff.NO_QUAL
    assert any("点検 四郎（サンプル橋）: 道路橋に関する資格" in n and "3. 定期点検の体制" in n for n in res.notes)
    staff.write_roster(staff.roster_path(root), [staff.Qual("点検 四郎", "RCCM", "鋼構造及びコンクリート")])
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), today=today)
    assert {i.person: i.status for i in res.inspectors}["点検 四郎"] == staff.HAS_QUAL


def test_planchange(sample):
    from kenkon import completion, planchange, submittals
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("業務計画書の変更"))  # noqa: E731
    assert step().status == progress.NA
    with pytest.raises(planchange.PlanChangeError):
        planchange.run(p)
    # 業務計画書を提出した
    submittals.run(p, today=date(2026, 6, 5))
    sp = p / "drafts" / submittals.LIST_NAME
    rows = submittals.read_list(sp)
    next(r for r in rows if r["書類"] == submittals.PLAN)["提出日"] = "2026-06-10"
    submittals.write_list(sp, rows)
    assert step().status == progress.TODO
    res = planchange.run(p, today=date(2026, 6, 10))
    assert not res.diffs and res.base["区分"] == "業務計画書" and res.base["日付"] == "2026-06-10"
    assert step().status == progress.DONE
    snap = json.loads((p / "drafts" / planchange.SNAP_NAME).read_text(encoding="utf-8"))
    assert snap["基準"][0]["内容"]["主任技術者"] == "主任 太郎"
    # 提出後に台帳が変わった（照査技術者・履行期間）
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["照査技術者"] = "照査 次郎"
    data["履行期間"]["完了"] = "2027-03-19"
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = planchange.run(p, today=date(2026, 9, 1))
    assert [d.item for d in res.diffs] == ["履行期間", "照査技術者"]
    assert "第1108条第3項" in res.diffs[1].why and "第1123条" in res.diffs[0].why
    assert any("2項目が変わっています" in n for n in res.notes)
    st = step()
    assert st.status == progress.CHECK and "履行期間、照査技術者" in st.detail
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["変更業務計画書"].state == completion.ENGINEER
    wb = load_workbook(res.path)
    ws = wb["変わった項目"]
    assert ws["A2"].value.startswith("【下書き】") and ws["D11"].value == "変わった" and ws["C11"].value == "照査 次郎" and ws["D7"].value == "変わった"
    # 変更業務計画書を提出した（理由なし）→ その日の台帳が基準になる
    lp = p / "drafts" / planchange.LIST_NAME
    planchange.write_list(lp, [planchange.Record("2026/9/2", "提出", "照査技術者の変更・履行期間の延長")])
    res = planchange.run(p, today=date(2026, 9, 2))
    assert not res.diffs and res.base["区分"] == "変更業務計画書" and res.base["日付"] == "2026-09-02"
    assert any("理由が空欄" in n for n in res.notes)
    assert step().status == progress.DONE
    hist = load_workbook(res.path)["提出・判断の記録"]
    assert hist["B6"].value == "変更業務計画書" and hist["C6"].value == "照査技術者の変更・履行期間の延長"
    # 打合せ回数が変わった → 不要と判断（判断した人なし）
    data["打合せ"]["回数"] = 4
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert planchange.run(p, today=date(2026, 10, 1)).diffs[0].item == "打合せ回数"
    recs = planchange.read_list(lp) + [planchange.Record("2026-10-01", "不要と判断", "打合せ回数", "協議で1回追加。計画書の重要な内容ではない"),
                                       planchange.Record("2026-10-02", "あとで", "x", "y")]
    planchange.write_list(lp, recs)
    res = planchange.run(p, today=date(2026, 10, 2))
    assert not res.diffs and res.base["区分"] == "変更業務計画書は不要と判断"
    assert any("不要と判断した人が空欄" in n for n in res.notes) and any("区分は 提出／不要と判断" in n for n in res.notes)
    assert len(res.history) == 3


def test_envplan(sample):
    from kenkon import completion, envplan
    p = sample("env")   # 確認記録：魚類 春季（St.1・St.2）・夏季（St.1・St.2）・秋季（St.2）、底生動物 夏季（St.2）
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label == "調査計画と実施状況")  # noqa: E731
    assert step().status == progress.TODO
    today = date(2026, 12, 1)
    res = envplan.run(p, today=today)
    assert res.created and [(x.group, x.season) for x in res.plans] == [
        ("底生動物", "夏季"), ("魚類", "春季"), ("魚類", "夏季"), ("魚類", "秋季")]
    assert all(x.state == envplan.DONE for x in res.plans) and res.plans[1].sites == "St.1、St.2"
    assert any("手法が空欄" in n for n in res.notes)
    # 技術者が計画を書く：冬季を足し、魚類 秋季は St.1 も計画、底生動物 春季は予定期間を過ぎて記録なし
    path = p / "drafts" / envplan.LIST_NAME
    plans = envplan.read_plan(path)
    for x in plans:
        x.method = "投網・タモ網" if x.group == "魚類" else "コドラート"
    plans[3].sites = "St.1、St.2"
    plans.append(envplan.Plan("底生動物", "春季", "2026-05-10", "2026-05-31", "St.2", "コドラート"))
    plans.append(envplan.Plan("魚類", "冬季", "2027-01-10", "2027-01-31", "St.1、St.2", "投網・タモ網"))
    plans.append(envplan.Plan("鳥類", "冬季", "2026-11-25", "2026/12/10", "全地点", "ラインセンサス"))
    envplan.write_plan(path, plans)
    res = envplan.run(p, today=today)
    st = {(x.group, x.season): x for x in res.plans}
    assert st[("底生動物", "春季")].state == envplan.LATE and st[("魚類", "冬季")].state == envplan.LATER
    assert st[("鳥類", "冬季")].state == envplan.NOW and st[("魚類", "秋季")].missing_sites == ["St.1"]
    assert any("魚類・秋季: 計画の地点のうち確認記録がない地点：St.1" in n for n in res.notes)
    assert any("底生動物・春季: 予定期間（2026-05-31まで）を過ぎました" in n for n in res.notes)
    assert step().status == progress.CHECK and "底生動物・春季" in step().detail
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=today)}
    assert dl["調査：魚類・冬季（開始）"].left == 40 and dl["調査：底生動物・春季（予定期間の終わり）"].left < 0
    assert dl["調査：鳥類・冬季（予定期間の終わり）"].left == 9
    rows = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows["調査計画のとおりの実施"].state == completion.ACTION and "3件" in rows["調査計画のとおりの実施"].detail
    wb = load_workbook(res.path)
    assert wb["早見表"]["B4"].value == "×" and wb["調査計画と実施状況"]["A2"].value.startswith("【下書き】")
    # 計画にない調査時期・分類群の記録
    with (p / "env" / "observations.csv").open("a", encoding="utf-8") as f:
        f.write("冬季,St.1,両生類,ニホンアカガエル,,1,\n")
    res = envplan.run(p, today=today)
    assert res.extra == [("冬季", "両生類", 1)] and any("計画にない調査時期・分類群の確認記録：両生類・冬季" in n for n in res.notes)
    # 実施日を書くと実施済み（記録がなくても）
    plans = envplan.read_plan(path)
    next(x for x in plans if x.group == "底生動物" and x.season == "春季").done = "2026-06-05"
    envplan.write_plan(path, plans)
    res = envplan.run(p, today=today)
    assert not res.late and any("実施日（2026-06-05）が予定期間" in n for n in res.notes)


def test_tecris_change(sample):
    from kenkon import completion, planchange, submittals
    p = sample("design")   # 履行期間 2026-06-01〜2027-02-26
    today = date(2026, 9, 1)
    submittals.run(p, today=today)
    sp = p / "drafts" / submittals.LIST_NAME
    rows = submittals.read_list(sp)
    next(r for r in rows if r["書類"] == submittals.PLAN)["提出日"] = "2026-06-10"
    submittals.write_list(sp, rows)
    planchange.run(p, today=date(2026, 6, 10))
    # 古い記録（契約金額を比べていなかったころ）でも契約金額を違いにしない
    snap = p / "drafts" / planchange.SNAP_NAME
    data = json.loads(snap.read_text(encoding="utf-8"))
    data["基準"][0]["内容"].pop("契約金額", None)
    snap.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert not planchange.run(p, today=today).diffs
    # 照査技術者が変わった → テクリスの変更時登録を知らせる
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    led["体制"]["照査技術者"] = "照査 次郎"
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")
    res = planchange.run(p, today=today)
    assert any("テクリスの登録内容に当たる項目（照査技術者）" in n for n in res.notes)
    assert any("テクリス登録（変更時）" in n for n in submittals.run(p, today=today).notes)
    # 行を足す（起算日なし → 知らせる。起算日あり → 期限を計算）
    rows = submittals.read_list(sp)
    rows.append({"書類": "テクリス登録（変更時）：照査技術者の変更"})
    submittals.write_list(sp, rows)
    res = submittals.run(p, today=today)
    assert any("起算日（登録内容の変更があった日）を書いて" in n for n in res.notes)
    rows = submittals.read_list(sp)
    rows[-1]["起算日"] = "2026-08-20"
    submittals.write_list(sp, rows)
    res = submittals.run(p, today=today)
    it = next(x for x in res.items if x.name.startswith(submittals.TECRIS_CHANGE))
    assert it.due == date(2026, 9, 10) and it.basis == "第1110条第3項" and it.state(today) == "未提出"
    assert not any("テクリスの登録内容に当たる項目" in n for n in res.notes)
    assert not any("テクリスの登録内容" in n for n in planchange.run(p, today=today).notes)
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=today)}
    assert dl["テクリス登録（変更時）：照査技術者の変更の提出"].left == 9
    rows_c = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows_c["そのほかの提出書類"].state == completion.ACTION
    # 業務完了の直前の変更は省略できる（成果品・業務完了報告書の提出日 2027-02-20、変更 2027-02-10）
    rows = submittals.read_list(sp)
    rows[-1]["起算日"] = "2027-02-10"
    next(r for r in rows if r["書類"] == submittals.PRODUCTS)["提出日"] = "2027-02-20"
    submittals.write_list(sp, rows)
    res = submittals.run(p, today=date(2027, 3, 10))
    it = next(x for x in res.items if x.name.startswith(submittals.TECRIS_CHANGE))
    assert it.optional and it.state(date(2027, 3, 10)) == "省略できる" and "省略できる" in it.note
    assert not any("照査技術者の変更：期限" in n for n in res.notes)
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=date(2027, 3, 10))}
    assert dl["テクリス登録（変更時）：照査技術者の変更"].done
    rows_c = {r.name: r for r in completion.run(p, today=date(2027, 3, 10)).rows}
    assert "照査技術者の変更" not in rows_c["そのほかの提出書類"].detail
    # 契約金額が100万円未満なら知らせない
    led["契約金額"] = 800000
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")
    assert planchange.tecris_hint(p, ledger.load(p)) == ""


def test_inquiries(sample):
    from kenkon import completion, inquiries
    p = sample("design")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("質疑応答"))  # noqa: E731
    assert step().status == progress.NA
    today = date(2026, 7, 27)   # 月曜。7/20 は海の日
    res = inquiries.run(p, today=today)
    assert res.created and not res.items and inquiries.open_items(p) == []
    I = inquiries.Inquiry  # noqa: E741
    inquiries.write_list(p / "drafts" / inquiries.LIST_NAME, [
        I("2026-07-17", inquiries.ASKED, "監督職員", "既設側溝の位置の確認"),
        I("2026-07-24", inquiries.ASKED, "監督職員", "概算工事費の内訳", "2026-07-29"),
        I("2026-07-10", inquiries.ASK, "監督職員", "計画交通量の採用値"),
        I("2026-07-01", inquiries.ASK, "監督職員", "設計速度", "", "2026/7/3", "40km/hとする", "第1回"),
        I("2026-07-06", inquiries.ASKED, "監督職員", "現地踏査の日程", "", "2026-07-06"),
        I("2026-07-07", "電話", "監督職員", "その他"),
    ])
    res = inquiries.run(p, today=today)
    assert [x.day for x in res.items][:3] == ["2026-07-01", "2026-07-06", "2026-07-07"]
    by = {x.text: x for x in res.items}
    assert inquiries.days_to_answer(by["設計速度"], today) == 2
    assert inquiries.days_to_answer(by["既設側溝の位置の確認"], today) == 5     # 7/20（祝日）を除く
    assert by["既設側溝の位置の確認"].state(today) == "未対応" and by["概算工事費の内訳"].state(today) == "対応中（回答期限あり）"
    assert any("既設側溝の位置の確認: 発注者からの問合せに5日（休日等を除く）回答していません" in n for n in res.notes)
    assert any("計画交通量の採用値: 質問の回答を10日" in n for n in res.notes)
    assert any("現地踏査の日程: 回答の内容が空欄" in n for n in res.notes)
    assert any("区分は 受注者から質問／発注者から問合せ" in n for n in res.notes)
    assert not any("概算工事費の内訳" in n for n in res.notes)
    st = step()
    assert st.status == progress.CHECK and "未回答 2件" in st.detail and "回答待ち 1件" in st.detail
    dl = {d.label: d for d in progress.deadlines(p, ledger.load(p), today=today)}
    assert dl["問合せへの回答：概算工事費の内訳"].left == 2
    # 回答期限を過ぎた
    res = inquiries.run(p, today=date(2026, 7, 30))
    assert any("概算工事費の内訳: 回答期限（2026-07-29）を過ぎています" in n for n in res.notes)
    assert res.items[-1].state(date(2026, 7, 30)) == "回答期限を過ぎている"
    rows = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows["質疑応答（質問・問合せの回答）"].state == completion.ENGINEER
    ws = load_workbook(res.path)["質疑応答の記録"]
    assert ws["B5"].value == "令和8年7月1日" and ws["H5"].value == 2 and ws["A2"].value.startswith("【下書き】")


def test_thirdparty(sample):
    from kenkon import completion, thirdparty
    p = sample("bridge")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("第三者被害"))  # noqa: E731
    assert step().status == progress.NA
    # 区分（案）IV で特記事項のない2橋目
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    iv = (src.replace("橋梁名: サンプル橋", "橋梁名: 第二サンプル橋").replace("健全性の診断の区分（案）: III", "健全性の診断の区分（案）: IV")
          .replace("特記事項: 応急措置なし。", "特記事項: \"\""))
    (p / "bridge" / "second.yaml").write_text(iv, encoding="utf-8")
    st = step()
    assert st.status == progress.CHECK and "第二サンプル橋" in st.detail
    today = date(2026, 10, 20)
    res = thirdparty.run(p, today=today)
    assert res.created and not res.records
    assert [(w.bridge, w.draft, w.reported) for w in res.watch] == [("第二サンプル橋", "IV", "")]   # サンプル橋は III で C なし
    assert any("第二サンプル橋: 区分（案）が IV です" in n for n in res.notes)
    R = thirdparty.Record
    thirdparty.write_list(p / "drafts" / thirdparty.LIST_NAME, [
        R("サンプル橋", "2026-10-15", "G1桁端部", "塗膜片・腐食片の浮き", "たたき落とし", "2026-10-15", "浮きなし", "", "次回点検までの措置は不要"),
        R("第二サンプル橋", "2026-10-15", "地覆 外側", "コンクリートのうき（路下は市道）", "なし"),
        R("第二サンプル橋", "2026-10-16", "", "区分（案）IV の報告", "なし", "", "", "2026-10-16", "道路管理者が判断"),
        R("架空橋", "2026/10/15", "高欄", "高欄のゆるみ", "ボルトの締め直し"),
    ])
    res = thirdparty.run(p, today=today)
    by = {(x.bridge, x.part): x for x in res.records}
    assert by[("サンプル橋", "G1桁端部")].status() == "応急措置済み" and not by[("サンプル橋", "G1桁端部")].open
    assert by[("第二サンプル橋", "地覆 外側")].status() == "措置なし・未報告"
    assert any("地覆 外側: 第三者被害のおそれがあり、応急措置をしていません。発見から3日" in n for n in res.notes)
    assert any("架空橋 高欄: 橋梁名「架空橋」の点検データ" in n for n in res.notes)
    assert any("架空橋 高欄: 応急措置（ボルトの締め直し）の措置日が空欄" in n for n in res.notes)
    assert any(n.startswith("第二サンプル橋: 第三者被害の記録がありますが") for n in res.notes)
    assert not any(n.startswith("サンプル橋: 第三者被害の記録がありますが") for n in res.notes)
    assert not any("第二サンプル橋: 区分（案）が IV です" in n for n in res.notes)   # 報告日の記録がある
    assert res.watch[0].reported == "2026-10-16"
    assert thirdparty.open_count(p) == 2
    st = step()
    assert st.status == progress.CHECK and "2件" in st.detail
    rows = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows["第三者被害・応急措置の記録"].state == completion.ENGINEER
    wb = load_workbook(res.path)
    ws = wb["第三者被害・応急措置"]
    assert ws["A2"].value.startswith("【下書き】") and ws["C5"].value == "令和8年10月15日"
    assert "報告の要否を確かめる橋" in wb.sheetnames and "確認事項" in wb.sheetnames


def test_sensitive(sample):
    from kenkon import completion, delivery, sensitive
    p = sample("env")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("重要種の位置"))  # noqa: E731
    assert step().status == progress.TODO
    body = ("# 第3章 調査結果\n\nホトケドジョウは St.2 で確認した。\n\nホトケドジョウ（St.20）は誤記の例。\n\n"
            "| 種名 | 位置 |\n|---|---|\n| ほとけどじょう | 36.55551, 139.88882 |\n\nオイカワは St.1 で多い。\n")
    (p / "drafts").mkdir(exist_ok=True)   # 空のフォルダは Git に入らない
    (p / "drafts" / "報告書_第3章.md").write_text(body, encoding="utf-8")
    (p / "drafts" / "報告書_第3章_公開.md").write_text(body, encoding="utf-8")
    res = sensitive.run(p)
    assert res.species == {"ホトケドジョウ": {"St.2"}}
    pub = [(h.where, h.clue) for h in res.public_hits]
    assert pub == [("3行目", "地点 St.2"), ("9行目", "位置 36.55551、位置 139.88882")]   # St.20 は別の地点
    assert len(res.hits) == 4 and all(not h.public for h in res.hits if h.file == "drafts/報告書_第3章.md")
    assert any("公開版に重要種「ホトケドジョウ」" in n for n in res.notes)
    ws = load_workbook(res.path)["重要種の位置の確認"]
    assert "取扱注意" in ws["A2"].value and ws["B5"].value == "要修正"
    st = step()
    assert st.status == progress.CHECK and "2箇所" in st.detail
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["重要種の位置の取扱い（公開版）"].state == completion.ACTION
    # 成果品の確認でも、公開版の位置の手がかりを指摘する
    (p / "delivery").mkdir(exist_ok=True)
    (p / "delivery" / "報告書_公開.md").write_text(body, encoding="utf-8")
    assert any("公開版に重要種の位置の手がかりが 2箇所" in x for x in delivery.check_file(p, "delivery/報告書_公開.md"))
    # 伏せると要修正がなくなる
    hidden = body.replace("St.2 で", "調査地区内で").replace("36.55551, 139.88882", "（位置は伏せる）")
    for f in ("drafts/報告書_第3章_公開.md", "delivery/報告書_公開.md"):
        (p / f).write_text(hidden, encoding="utf-8")
    res = sensitive.run(p)
    assert not res.public_hits and len(res.public_files) == 2
    assert step().status == progress.DONE
    assert completion.run(p).rows and {r.name: r for r in completion.run(p).rows}["重要種の位置の取扱い（公開版）"].state == completion.READY
    assert not delivery.check_file(p, "delivery/報告書_公開.md")


def test_bridgestatus(sample):
    import csv
    from kenkon import bridgestatus, completion
    p = sample("bridge")
    today = date(2026, 11, 10)
    with (p / "bridge" / bridge.LIST_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, bridge.LIST_COLUMNS)
        w.writeheader()
        w.writerow({"No.": "1", "橋梁名": "サンプル橋", "前回点検年月日": "2021-10-20", "点検予定日": "2026-10-10"})
        w.writerow({"No.": "2", "橋梁名": "二の橋", "点検予定日": "2026-11-01"})
        w.writerow({"No.": "3", "橋梁名": "三の橋", "前回点検年月日": "2021-06-01", "点検予定日": "2026-12-01"})
        w.writerow({"No.": "4", "橋梁名": "四の橋", "点検予定日": "11月"})
    (p / "photos" / "P020.jpg").unlink()
    import os
    (p / "output").mkdir(exist_ok=True)
    for name in ("点検調書_サンプル橋.xlsx", "点検記録様式_サンプル橋.xlsx"):   # 点検データより古い様式があるものとする
        (p / "output" / name).write_bytes(b"old")
        os.utime(p / "output" / name, (0, 0))
    res = bridgestatus.build(p, today)
    by = {r.name: r for r in res.rows}
    assert [r.name for r in res.rows] == ["サンプル橋", "二の橋", "三の橋", "四の橋"]
    s = by["サンプル橋"]
    assert s.state == bridgestatus.DRAFT and s.draft == "III" and s.inspected == date(2026, 10, 15) and s.records == 5
    assert s.missing_photos == ["P020.jpg"] and s.sheets.startswith("作り直す")   # サンプルの output は古い
    assert not any("5年" in n for n in s.notes)   # 2021-10-20 から 2026-10-15 は5年以内
    assert by["二の橋"].state == bridgestatus.NO_DATA and [r.name for r in res.late] == ["二の橋"]
    assert any("三の橋: 前回点検（2021-06-01）から5年を超えます（今回の予定（2026-12-01）" in n for n in res.notes)
    assert any("点検予定日は YYYY-MM-DD" in n for n in res.notes)
    st = next(x for x in progress.steps(p, ledger.load(p)) if x.label == "橋ごとの点検の進み具合")
    assert st.status == progress.CHECK and "二の橋" in st.detail
    dl = [d for d in progress.deadlines(p, ledger.load(p), today=today) if d.label.startswith("橋梁点検の予定")]
    assert dl and dl[0].label == "橋梁点検の予定：二の橋 ほか（予定あり 1橋）" and dl[0].left == -9
    # 点検データを作り、区分を確定する
    bridge.run_all(p)
    import yaml
    f = p / "bridge" / "inspection.yaml"
    data = yaml.safe_load(f.read_text(encoding="utf-8"))
    data["診断（技術者記入）"] = {"技術的な評価": {}, "健全性の診断の区分": "III", "確定者": "点検 太郎", "確定日": "2026-11-05"}
    f.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    later = (p / "output" / "点検調書_サンプル橋.xlsx").stat().st_mtime + 60
    os.utime(f, (later, later))   # 様式を作ったあとで点検データを直した
    res = bridgestatus.run(p, today=today)
    by = {r.name: r for r in res.rows}
    assert by["サンプル橋"].state == bridgestatus.CONFIRMED and by["サンプル橋"].sheets.startswith("作り直す")
    assert any("区分が確定しています。点検調書・国交省様式を作り直す" in n for n in by["サンプル橋"].notes)
    assert by["二の橋"].state == bridgestatus.NOT_YET and by["二の橋"].file == "02_二の橋.yaml"
    rows = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows["全橋の点検・区分の確定・様式の作成"].state == completion.ACTION
    ws = load_workbook(res.path)["橋ごとの進み具合"]
    assert ws["B5"].value == "サンプル橋" and ws["I5"].value == "III" and ws["A2"].value.startswith("【下書き】")


def test_conditions(sample):
    from kenkon import completion, conditions
    p = sample("design")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("設計条件の承諾"))  # noqa: E731
    assert step().status == progress.TODO
    res = conditions.run(p, today=date(2026, 8, 1))
    assert res.created and not res.items and not res.rough
    assert res.notes[0].startswith("設計条件がまだありません")
    assert any(n.startswith("リサイクル計画書（") for n in res.notes)
    assert not any(n.startswith("生産性向上の提案") for n in res.notes)   # 詳細設計なので対象外
    C = conditions.Condition
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        C(conditions.CONDITION, "設計速度", "40km/h", "特記仕様書 p.2", conditions.SHOWN, "2026-07-10", "2026-07-15", "第1回打合せ記録簿"),
        C(conditions.CONDITION, "計画交通量", "800台/日", "", conditions.NOT_SHOWN),
        C(conditions.CONDITION, "擁壁の背面土", "砂質土", "地質調査報告書 p.12", ""),
        C(conditions.METHOD, "擁壁の安定計算", "FEM", "", "", "2026/7/20"),
        C(conditions.PROGRAM, "擁壁の計算", "市販ソフト", "", "", "", "", conditions.NOT_NEEDED),
        C(conditions.NEWTECH, "残存型枠", "", "NETIS 登録技術"),
        C("工法", "その他の項目"),
    ])
    (p / "drafts" / "リサイクル計画書.md").write_text("# リサイクル計画書\n", encoding="utf-8")
    res = conditions.run(p, today=date(2026, 8, 1))
    by = {x.item: x for x in res.items}
    assert by["設計速度"].state() == "承諾済み" and by["擁壁の安定計算"].state() == "申請中"
    assert by["擁壁の計算"].state() == "協議不要（技術者の判断）" and not by["擁壁の計算"].open
    assert len(res.open_items) == 5
    n = res.notes
    assert any("計画交通量」: 図書等に示されていない設計条件です" in x for x in n)
    assert any("計画交通量」: 根拠" in x for x in n)
    assert any("擁壁の背面土」: 「図書等に」は" in x for x in n)
    assert any("擁壁の安定計算」: 理由" in x for x in n)
    assert any("残存型枠」: 監督職員と協議して" in x and "第12項）" in x for x in n)
    assert any("区分は 設計条件／" in x for x in n)
    assert not any(x.startswith("リサイクル計画書（") for x in n)
    assert any(x.startswith("新技術・新工法の活用の検討") for x in n)   # 下書きに NETIS／新技術の言葉がない
    st = step()
    assert st.status == progress.CHECK and "5件" in st.detail
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["設計条件の承諾"].state == completion.ENGINEER
    assert rows["リサイクル計画書"].state == completion.READY
    wb = load_workbook(res.path)
    ws = wb["設計条件の一覧"]
    assert ws["A2"].value.startswith("【下書き】") and ws["H5"].value == "令和8年7月15日"
    assert wb["あわせて作るもの"]["D6"].value == "対象外"
    # 概略設計・予備設計の業務では生産性向上の提案が要る
    led = ledger.load(p)
    assert conditions.is_rough({"業務名": "○○線道路予備設計業務委託"}) and not conditions.is_rough(led.data)
    # 第1209条第2項・第3項：現地踏査・資料収集の調査対象項目と、貸与資料との相違
    assert not any("調査対象項目（現地踏査・資料収集）」の行がありません" in x for x in res.notes)
    (p / "drafts" / "現地踏査報告書.md").write_text("# 現地踏査報告書\n", encoding="utf-8")
    res = conditions.run(p, today=date(2026, 8, 1))
    assert any("drafts/現地踏査報告書.md）がありますが、区分「調査対象項目（現地踏査・資料収集）」の行がありません" in x and "第2項）" in x
               for x in res.notes)
    items = conditions.read_list(p / "drafts" / conditions.LIST_NAME) + [
        C(conditions.SURVEY, "既設擁壁の変状", "起点側の擁壁の高さ・変状", "貸与資料 擁壁台帳 p.3"),
        C(conditions.SURVEY, "埋設物", "上下水道の位置", "設計図書 平面図", "", "2026-07-01", "2026-07-03", "第1回打合せ記録簿"),
        C(conditions.DIFF, "擁壁の延長", "台帳 L=20 m、現地 L=24 m"),
        C(conditions.DIFF, "水路の位置", "", "貸与資料 平面図 p.2 と現地で位置が違う", "", "", "2026-07-20", "第2回打合せ記録簿"),
    ]
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, items)
    res = conditions.run(p, today=date(2026, 8, 1))
    by = {x.item: x for x in res.items}
    assert by["埋設物"].state() == "承諾済み" and by["水路の位置"].state() == "協議済み"
    assert by["擁壁の延長"].state() == "承諾の記録なし" and by["擁壁の延長"].open
    n = "\n".join(res.notes)
    assert "調査対象項目（現地踏査・資料収集）」の行がありません" not in n
    assert "「既設擁壁の変状」: 現地踏査・資料収集の前に、調査対象項目・資料収集対象項目について監督職員の承諾を得て" in n
    assert "第1209条第2項）" in n and "「擁壁の延長」: 相違の内容（貸与資料の名前とページ" in n
    assert "「擁壁の延長」: 貸与資料と相違する事項は、調査対象項目・資料収集対象項目を監督職員と協議し" in n and "第1209条第3項）" in n
    assert "水路の位置」: 貸与資料と相違" not in n



def test_conditions_study(sample):
    """調査業務（環境調査・橋梁点検）は第1207条の調査条件の一覧。図書等に示されている調査条件は確認だけ。"""
    from kenkon import completion, conditions
    for name in ("env", "bridge"):
        p = sample(name)
        led = ledger.load(p)
        assert conditions.mode_for(led) is conditions.STUDY
        step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("調査条件の確認と承諾"))  # noqa: E731
        assert step().status == progress.TODO and conditions.open_count(p, led) is None
        assert not any(x.label.startswith("設計条件") for x in progress.steps(p, led))
        res = conditions.run(p, today=date(2026, 8, 1))
        assert res.created and res.path.name == conditions.SURVEY_OUT_NAME and not res.deliverables
        assert res.notes[0].startswith("調査条件がまだありません。業務の着手にあたり調査条件を確認し、drafts/調査条件.csv")
        assert not (p / "drafts" / conditions.LIST_NAME).exists()
    C = conditions.Condition
    conditions.write_list(p / "drafts" / conditions.SURVEY_LIST_NAME, [
        C(conditions.COND_SURVEY, "点検の方法", "近接目視", "特記仕様書 p.1", conditions.SHOWN),
        C(conditions.COND_SURVEY, "交通規制", "片側交互通行", "", conditions.NOT_SHOWN),
        C(conditions.SURVEY, "点検の対象部材", "上部構造・下部構造・支承", "設計図書 橋梁一覧"),
        C(conditions.NEWTECH, "点検支援技術", "ドローン", "NETIS 登録技術"),
        C(conditions.CONDITION, "設計速度", "40km/h", "特記仕様書 p.2", conditions.SHOWN),
    ])
    res = conditions.run(p, today=date(2026, 8, 1))
    by = {x.item: x for x in res.items}
    assert by["点検の方法"].state() == "確認（図書等に示されている）" and not by["点検の方法"].open
    assert by["交通規制"].open and by["点検の対象部材"].open and by["点検支援技術"].open
    n = "\n".join(res.notes)
    assert "「交通規制」: 図書等に示されていない調査条件です。設定する前に監督職員の指示または承諾を受ける（栃木県 業務委託共通仕様書（令和2年度版）第1207条第1項）" in n
    assert "「点検の対象部材」: 現地踏査・資料収集の前に" in n and "第1207条第2項" in n
    assert "「点検支援技術」: 監督職員と協議して" in n and "第1139条）" in n
    assert "区分は 調査条件／" in n          # 設計条件は調査業務の区分にない
    assert "点検の方法" not in n
    wb = load_workbook(res.path)
    assert wb.sheetnames[0] == "調査条件の一覧" and "あわせて作るもの" not in wb.sheetnames
    assert "第1207条第1項" in wb["調査条件の一覧"]["A2"].value
    assert conditions.open_count(p, ledger.load(p)) == 4
    st = step()
    assert st.status == progress.CHECK and "4件" in st.detail
    row = next(r for r in completion.run(p).rows if r.name == "調査条件の確認と承諾")
    assert row.state == completion.ENGINEER and row.basis == "第1207条"


def test_infosec(sample):
    from kenkon import completion, infosec, subcontract
    p = sample("design")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("行政情報の流出防止対策"))  # noqa: E731
    assert step().status == progress.TODO
    (p / "drafts").mkdir(exist_ok=True)
    with (p / "drafts" / subcontract.LIST_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        f.write("協力者,再委託の内容\n架空測量株式会社,現地測量\n")
    today = date(2026, 8, 1)
    res = infosec.run(p, today=today)
    assert sorted(res.created) == sorted([infosec.DEVICE_NAME, infosec.MOVE_NAME, infosec.STAFF_NAME])
    assert [(s.name, s.role) for s in res.staff] == [("主任 太郎", "主任技術者"), ("照査 花子", "照査技術者"),
                                                     ("担当 一郎", "担当技術者"), ("架空測量株式会社", infosec.SUB_ROLE)]
    assert any("情報管理責任者が業務台帳" in n for n in res.notes)
    assert any("パソコン・記録媒体の記録がありません" in n for n in res.notes)
    assert any("架空測量株式会社（再委託先（確認・指導））: 流出防止対策に関する確認・指導をした日" in n for n in res.notes)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"]["情報管理責任者"] = "主任 太郎"
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    D, M = infosec.Device, infosec.Move
    infosec._write(p / "drafts" / infosec.DEVICE_NAME, infosec.DEVICE_COLUMNS, [
        D("設計用PC-01", "パソコン", "担当 一郎", "暗号化・ウイルス対策", "2026-07-01").row(),
        D("USBメモリ-03", "記録媒体", "担当 一郎", "", "2026-07-01").row(),
        D("私物のPC", "ノート", "担当 一郎").row()])
    infosec._write(p / "drafts" / infosec.MOVE_NAME, infosec.MOVE_COLUMNS, [
        M("2026-07-20", "平面図データ", "暗号化USB", "暗号化", "照査 花子", "主任 太郎").row(),
        M("2026/7/25", "数量計算書", "メール", "", "協力会社", "担当 一郎").row()])
    staff = infosec.load_staff(p / "drafts" / infosec.STAFF_NAME)
    for s in staff:
        s.told = "2026-07-01" if s.role != infosec.SUB_ROLE else ""
    infosec._write(p / "drafts" / infosec.STAFF_NAME, infosec.STAFF_COLUMNS, [s.row() for s in staff])
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n行政情報の流出防止策を講じる。\n", encoding="utf-8")
    res = infosec.run(p, today=today)
    n = res.notes
    assert not any("情報管理責任者が業務台帳" in x for x in n)
    assert any("業務計画書の下書きに情報管理責任者「主任 太郎」の名前が見当たりません" in x for x in n)
    assert not any("流出防止策（「流出」の言葉）" in x for x in n)
    assert any("USBメモリ-03」: セキュリティ機能" in x for x in n)
    assert any("私物のPC」: 種類は" in x for x in n) and any("私物のPC」: 情報管理責任者が使用を認めた日が空欄" in x for x in n)
    assert any("数量計算書」: 許可した人「担当 一郎」が情報管理責任者「主任 太郎」と違います" in x for x in n)
    assert any("数量計算書」: 移送のセキュリティ対策" in x for x in n)
    assert not any("平面図データ" in x for x in n)
    assert len(res.staff) == 4   # 書いた周知日は残り、人は増えない
    assert infosec.open_count(p, ledger.load(p), today) == len(n)
    st = step()
    assert st.status == progress.CHECK and f"確認事項 {len(n)}件" in st.detail
    # 業務完了後は消去日を求める
    res = infosec.run(p, today=date(2027, 4, 1))
    assert any("設計用PC-01」: 業務が完了しています" in x for x in res.notes)
    rows = {r.name: r for r in completion.run(p, today=today).rows}
    assert rows["行政情報の流出防止対策"].state == completion.ACTION
    wb = load_workbook(res.path)
    assert wb.sheetnames[:3] == ["機器・媒体", "重要情報の移送", "社員等への周知"]
    assert "情報管理責任者：主任 太郎" in wb["機器・媒体"]["A2"].value


def test_ecodesign(sample):
    from kenkon import completion, ecodesign
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("環境配慮"))  # noqa: E731
    assert step().status == progress.TODO and step().action == "eco"
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["環境配慮・維持管理への配慮の検討"].state == completion.ACTION
    res = ecodesign.run(p)
    assert res.created and len(res.items) == 5 and len(res.open_items) == 5
    assert [x.basis for x in res.items] == ["第1212条第1項", "第1212条第2項", "第1212条第3項", "第1212条第4項", "第1213条第1項"]
    assert any("5件" in n and "第1212条・第1213条" in n for n in res.notes)
    ws = load_workbook(res.path)["環境配慮・維持管理"]
    assert ws["A2"].value.startswith("【下書き】") and ws["I5"].value == ecodesign.TODO and ws["K5"].value is None
    assert step().status == progress.CHECK and "未検討・協議待ち 5件" in step().detail
    # 技術者が書く：エコマテリアルは反映するが協議日なし、建設汚泥は対象外、維持管理は検討済み（下書きに言葉なし）
    path = p / "drafts" / ecodesign.LIST_NAME
    a, b, c, d, e = ecodesign.read_list(path)
    a.study, a.reflect = "掘削土を盛土材に流用する案を比較した", "盛土材に流用"
    b.study, b.where = "再生アスファルト混合物を指定", "第5章"
    c.study, c.where = "再生砕石を路盤材に使う", "第5章"
    d.excluded = "汚泥が発生する工種がない"
    e.study = "点検通路を設ける"
    (p / "drafts" / "報告書_第5章_設計.md").write_text("# 第5章\n\n再生アスファルト混合物（グリーン購入法の特定調達品目）を指定する。\n再生砕石 を使う。\n",
                                                   encoding="utf-8")
    ecodesign.write_list(path, [a, b, c, d, e])
    res = ecodesign.run(p)
    assert not res.created and [x.state for x in res.items] == [ecodesign.WAIT, ecodesign.DONE, ecodesign.DONE, ecodesign.OUT, ecodesign.DONE]
    assert any("協議日がありません" in n and "第1212条第1項" in n for n in res.notes)
    assert any(n.startswith("維持管理の方法") and "記載箇所" in n for n in res.notes)
    assert any(n.startswith("維持管理の方法") and "言葉が見当たりません" in n for n in res.notes)
    assert not any(n.startswith("環境物品等") and "言葉が見当たりません" in n for n in res.notes)
    ws = load_workbook(res.path)["環境配慮・維持管理"]
    assert ws["K6"].value == "あり" and ws["K9"].value == "なし" and ws["I8"].value == ecodesign.OUT
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["環境配慮・維持管理への配慮の検討"].state == completion.ENGINEER and "1件" in rows["環境配慮・維持管理への配慮の検討"].detail
    # 協議の記録と記載箇所を書く。行を消すと知らせる
    a.consulted, a.record = "2026/7/3", "打合せ記録簿 第2回"
    e.where = "第6章"
    ecodesign.write_list(path, [a, b, c, e])
    res = ecodesign.run(p, draft=False)
    assert not res.open_items and any("建設汚泥" in n and "行がありません" in n for n in res.notes)
    ws = load_workbook(res.path)["環境配慮・維持管理"]
    assert ws["G5"].value == "令和8年7月3日" and not ws["A2"].value.startswith("【下書き】")
    assert step().status == progress.DONE
    # 設計業務以外では作らない
    b2 = sample("bridge")
    with pytest.raises(ecodesign.EcoError):
        ecodesign.run(b2)
    assert not any(x.label.startswith("環境配慮") for x in progress.steps(b2, ledger.load(b2)))


def test_studyresults(sample):
    from kenkon import completion, studyresults
    p = sample("env")  # 業務内容：動植物調査、成果品：調査報告書・確認種リスト・写真台帳、確認記録あり
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("調査業務の成果"))  # noqa: E731
    assert step().status == progress.TODO and "章の下書きができたら" in step().detail
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["調査業務の成果（調査項目・写真・文献・成果品）"].state == completion.ACTION
    assert studyresults._keys("動植物調査") == ["動植物調査", "動植物"] and studyresults._keys("橋梁定期点検") == ["橋梁定期点検", "橋梁"]
    res = studyresults.run(p)
    assert res.chapters == 0 and len(res.missing) == 4 and any("章の下書き" in n for n in res.notes)
    # 章を書く：項目名・写真・文献あり。写真はまだない
    d = p / "drafts"
    d.mkdir(exist_ok=True)
    (d / "報告書_第2章_調査結果.md").write_text("# 第2章 調査結果\n\n## 2.1 動植物 の確認状況\n\n現地の状況を写真-1に示す。\n", encoding="utf-8")
    (d / "報告書_第5章_参考.md").write_text("# 第5章 参考文献\n\n- 架空の図鑑（令和元年）\n", encoding="utf-8")
    res = studyresults.run(p)
    st = {r.basis: r for r in res.rows}
    assert res.chapters == 2 and st["第2項"].state == studyresults.FOUND and "報告書_第2章_調査結果.md" in st["第2項"].where
    assert st["第3項"].state == studyresults.MISSING and "写真（photos/" in st["第3項"].note and "env/observations.csv" in st["第3項"].note
    assert st["第4項"].state == studyresults.FOUND and st["第5項"].state == studyresults.MISSING
    ws = load_workbook(res.path)["調査業務の成果"]
    assert ws["A2"].value.startswith("【下書き】") and ws["B5"].value == "第1210条第2項" and ws["D6"].value == studyresults.MISSING
    assert step().status == progress.CHECK and "見当たらない 2件" in step().detail
    # 写真と成果品の構成を足す。台帳の成果品のうち構成にないものを知らせる
    (p / "photos").mkdir(exist_ok=True)
    (p / "photos" / "p1.jpg").write_bytes(b"\xff\xd8\xff\xd9")
    (p / "delivery").mkdir(exist_ok=True)
    (p / "delivery" / "成果品.yaml").write_text("成果品:\n  - 名称: 調査報告書\n    ファイル: [output/a.docx]\n  - 名称: 写真台帳\n    ファイル: [output/b.xlsx]\n",
                                             encoding="utf-8")
    res = studyresults.run(p, draft=False)
    st = {r.basis: r for r in res.rows}
    assert st["第3項"].state == studyresults.FOUND and st["第5項"].state == studyresults.MISSING and "確認種リスト" in st["第5項"].note
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["調査業務の成果（調査項目・写真・文献・成果品）"].state == completion.ENGINEER
    (p / "delivery" / "成果品.yaml").write_text(
        "成果品:\n  - 名称: 調査報告書\n    ファイル: [output/a.docx]\n  - 名称: 確認種 リスト\n    ファイル: [output/c.xlsx]\n"
        "  - 名称: 写真台帳\n    ファイル: [output/b.xlsx]\n", encoding="utf-8")
    res = studyresults.run(p, draft=False)
    assert not res.missing and not load_workbook(res.path)["調査業務の成果"]["A2"].value.startswith("【下書き】")
    assert step().status == progress.DONE
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["調査業務の成果（調査項目・写真・文献・成果品）"].state == completion.READY
    # 設計業務では使わない
    dz = sample("design")
    with pytest.raises(studyresults.ResultsError):
        studyresults.run(dz)
    assert not any(x.label.startswith("調査業務の成果") for x in progress.steps(dz, ledger.load(dz)))


def test_inquiries_design_documents(sample):
    from kenkon import completion, inquiries
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("設計図書の点検"))  # noqa: E731
    assert step().status == progress.TODO
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["設計図書の点検と疑義の報告"].state == completion.ACTION
    res = inquiries.run(p, today=date(2026, 6, 20))
    assert any("設計図書（特記仕様書・設計書・図面など）を点検した記録がありません" in n and "第1105条第2項" in n for n in res.notes)
    # 疑義を報告した（指示待ち・7日）、点検の行（内容なし・回答日あり）
    path = p / "drafts" / inquiries.LIST_NAME
    inquiries.write_list(path, [
        inquiries.Inquiry("2026-06-05", inquiries.DOUBT, "監督職員", "図面と特記仕様書で幅員が違う"),
        inquiries.Inquiry("2026-06-04", inquiries.CHECKED, "", "", "", "2026-06-04"),
    ])
    res = inquiries.run(p, today=date(2026, 6, 16))
    assert [x.kind for x in res.open_items] == [inquiries.DOUBT]
    assert not any("点検した記録がありません" in n for n in res.notes)
    assert any("指示を受けていません" in n and "7日" in n for n in res.notes)
    assert any("点検した設計図書" in n for n in res.notes) and any("疑義がなかった行には" in n for n in res.notes)
    ws = load_workbook(res.path)["質疑応答の記録"]
    assert "設計図書の疑義で指示待ち 1件" in ws["A2"].value and ws["I5"].value == "点検済み（疑義なし）" and ws["I6"].value == "指示待ち"
    assert ws["H5"].value is None and ws["H6"].value == 7
    st = step()
    assert st.status == progress.CHECK and "指示を受けていない疑義 1件" in st.detail
    # 指示を受けた。内容が空欄なら知らせる
    a, b = inquiries.read_list(path)
    a.due, b.answered = "2026-06-12", ""
    inquiries.write_list(path, [a, b])
    dl = [d for d in progress.deadlines(p, ledger.load(p), today=date(2026, 6, 10)) if d.label.startswith("設計図書の疑義の指示")]
    assert dl and "第1105条第2項" in dl[0].note
    a.answered = "2026-06-11"
    b.text = "特記仕様書・設計書・図面一式"
    inquiries.write_list(path, [a, b])
    res = inquiries.run(p, today=date(2026, 6, 16))
    assert not res.open_items and any("指示の内容が空欄" in n for n in res.notes)
    assert load_workbook(res.path)["質疑応答の記録"]["I6"].value == "指示を受けた"
    assert step().status == progress.DONE
    rows = {r.name: r for r in completion.run(p).rows}
    assert rows["設計図書の点検と疑義の報告"].state == completion.READY


def test_submittals_events(sample):
    from kenkon import submittals
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    submittals.run(p, today=date(2026, 6, 1))
    path = p / "drafts" / submittals.LIST_NAME
    rows = submittals.read_list(path)
    rows += [
        {"書類": "部分使用同意書（道路予備設計の成果）"},
        {"書類": "成果品の公表の承諾（学会発表）", "起算日": "2026-09-10", "提出日": "2026-09-12"},
        {"書類": "第三者の権利の補償交渉の承諾", "起算日": "2026/8/1", "提出日": "2026-07-20", "備考": "2026-07-25 承諾（文書番号 架空第1号）"},
        {"書類": "成果品の公表の承諾（社外の事例紹介）"},
    ]
    submittals.write_list(path, rows)
    res = submittals.run(p, today=date(2026, 7, 1))
    it = {x.name: x for x in res.items}
    a = it["部分使用同意書（道路予備設計の成果）"]
    assert a.basis == "第1127条第2項" and a.due is None and "契約書第34条" in a.how
    assert any(n.startswith("部分使用同意書") and "監督職員と確かめて" in n for n in res.notes)
    b = it["成果品の公表の承諾（学会発表）"]
    assert b.basis == "第1129条第1項" and b.due == date(2026, 9, 10)
    assert any(n.startswith("成果品の公表の承諾（学会発表）") and "公表の前に承諾" in n for n in res.notes)
    assert any(n.startswith("成果品の公表の承諾（学会発表）") and "備考に書いて" in n for n in res.notes)
    c = it["第三者の権利の補償交渉の承諾"]
    assert c.basis == "第1129条第2項" and c.due == date(2026, 8, 1) and c.state(res.today) == "提出済み"
    assert not any(n.startswith("第三者の権利") for n in res.notes)
    assert any(n.startswith("成果品の公表の承諾（社外の事例紹介）") and "公表の予定日" in n for n in res.notes)
    assert not any("期限が空欄です" == n.split("：", 1)[1][:7] for n in res.notes if n.startswith("成果品の公表"))
    ws = load_workbook(res.path)["起きたときに足す書類"]
    assert [ws.cell(row=r, column=1).value for r in range(4, 8)] == [
        submittals.TECRIS_CHANGE, submittals.PARTIAL, submittals.PUBLISH, submittals.RIGHTS]


def test_articles(tmp_path):
    import argparse
    from kenkon import articles, cli
    items = articles.load()
    nos = [a.no for a in items]
    assert nos == list(range(1101, 1140)) + list(range(1201, 1214))  # 第1章・第2章の条文がそろって並んでいる
    assert all(a.title and a.page.startswith("3-1-") and a.group in articles.GROUPS and a.tool for a in items)
    # コマンドがすべて実在する（対応表が古くならないように）
    seen = {}
    real = argparse.ArgumentParser.add_subparsers

    def spy(self, *a, **k):
        sp = real(self, *a, **k)
        seen["sub"] = sp
        return sp
    try:
        argparse.ArgumentParser.add_subparsers = spy
        with pytest.raises(SystemExit):
            cli.main(["--help"])
    finally:
        argparse.ArgumentParser.add_subparsers = real
    names = set(seen["sub"].choices)
    unknown = sorted({c for a in items for c in a.commands} - names)
    assert not unknown, unknown
    # 扱わない条文はコマンドが空で「扱わない」と書く
    assert all(articles.NOT_HANDLED in a.tool for a in items if not a.handled)
    d = {a.no: a for a in items}
    assert d[1212].commands == ["eco"] and d[1210].group == "調査" and d[1105].commands[0] == "inquiries"
    design = articles.for_kind(items, "設計")
    assert 1209 in [a.no for a in design] and 1207 not in [a.no for a in design] and 1210 not in [a.no for a in design]
    bridge = articles.for_kind(items, "橋梁点検")
    assert 1207 in [a.no for a in bridge] and 1212 not in [a.no for a in bridge]
    out = articles.write_excel(design, tmp_path / "a.xlsx", "設計")
    ws = load_workbook(out)["条文の対応表"]
    assert ws["A5"].value == "第1101条" and "（設計）" in ws["A1"].value
    cli.main(["articles", "--kind", "環境調査", "--out", str(tmp_path / "b.xlsx")])
    assert load_workbook(tmp_path / "b.xlsx")["条文の対応表"]["A1"].value.endswith("（環境調査）")


def test_roadwork(sample):
    from kenkon import completion, roadwork
    _, kinds = roadwork.load()
    names = [k.name for k in kinds]
    assert len(kinds) == 29 + 12 + 6 + 10 + 14 and "道路予備修正設計(B)" in names and "落石防護柵詳細設計" in names and "橋梁拡幅詳細設計" in names
    assert all(k.article.startswith(("第64", "第65", "第66", "第67", "第68", "第23")) and k.page.startswith(("3-6-", "3-2-")) and k.works and k.loans for k in kinds)
    assert all(set(k.conditional) <= set(k.works) for k in kinds)
    assert all(k.works[0] in ("設計計画", "計画準備") and k.works[-1] == "報告書作成" and "照査" in k.works for k in kinds)
    by = {k.name: k for k in kinds}
    assert "縦断設計" in by["道路予備設計(B)"].works and "縦断設計" not in by["道路予備修正設計(B)"].works  # 第6407条：縦断設計を除く
    # 修正設計を予備設計より先に、別名・全角の括弧も同じ種別として見る
    m, rest = roadwork.match(["道路予備修正設計（Ｂ）", "道路予備設計(B)", "トランペット型IC詳細設計", "函渠詳細設計 1基", "測量"], kinds)
    assert [k.name for _, k, _ in m] == ["道路予備修正設計(B)", "道路予備設計(B)", "トランペット・クローバー型IC詳細設計", "一般構造物詳細設計"]
    assert rest == ["測量"]
    # 探す言葉と貸与資料の芯
    assert roadwork.words("平面・縦断設計") == [["平面・縦断設計"], ["平面", "縦断設計"]]
    assert roadwork.received("地質調査成果一式", ["地質調査報告書", "路線測量成果"]) == ["地質調査報告書"]
    assert roadwork.received("測量成果一式", ["路線測量成果"]) == ["路線測量成果"]
    assert roadwork.received("交通量関係の資料", ["地質調査報告書"]) == []
    p = sample("design")  # 業務内容：道路詳細設計・現地踏査・擁壁工詳細設計。貸与資料：路線測量成果
    shutil.rmtree(p / "output", ignore_errors=True)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("設計種別の業務内容"))  # noqa: E731
    assert step().status == progress.TODO
    res = roadwork.run(p)
    assert [k.name for _, k, _ in res.kinds] == ["道路詳細設計", "一般構造物詳細設計"] and res.unmatched == ["現地踏査"]
    rows = {(r.kind.name, r.group, r.item): r for r in res.rows}
    detail = ("道路詳細設計", roadwork.WORK)
    assert rows[(*detail, "設計計画")].state == roadwork.FOUND and "業務計画書" in rows[(*detail, "設計計画")].where
    assert rows[(*detail, "数量計算")].state == roadwork.FOUND and "quantities/" in rows[(*detail, "数量計算")].where
    assert rows[(*detail, "横断設計")].state == roadwork.MISSING  # 業務計画書は予定なので見ない
    assert rows[(*detail, "照査")].state == roadwork.MISSING
    assert rows[("道路詳細設計", roadwork.LOAN, "測量成果一式")].state == roadwork.GOT
    assert rows[("道路詳細設計", roadwork.LOAN, "地質調査成果一式")].state == roadwork.NOT_GOT
    assert any("擁壁工詳細設計" in n and "一般構造物詳細設計" in n for n in res.notes)
    assert any("貸与資料管理簿" in n and "まだありません" in n for n in res.notes)
    ws = load_workbook(res.path)["業務内容と貸与資料"]
    assert ws["A2"].value.startswith("【下書き】") and ws["E5"].value == "設計計画"
    n_miss = len(res.missing)
    assert step().status == progress.CHECK and f"{n_miss}件" in step().detail
    # 報告書の章・照査チェックリスト・図面・貸与資料管理簿を足す
    (p / "drafts" / "報告書_第2章_設計.md").write_text(
        "# 第2章 設計\n\n平面・縦断設計は設計図書に基づき行った。横断設計は20m毎とした。\n"
        "## 設計概要書\n計画の概要、各種検討の経緯とその結果を示す。\n", encoding="utf-8")
    (p / "review").mkdir()
    (p / "review" / "照査チェックリスト.xlsx").write_bytes(b"PK")
    (p / "drawings").mkdir()
    (p / "drawings" / "01_平面図.pdf").write_bytes(b"%PDF-1.4")
    (p / "drafts" / "貸与資料管理簿.csv").write_text("資料名,受領日\n地質調査報告書,2026-06-01\n", encoding="utf-8-sig")
    res = roadwork.run(p, draft=False)
    rows = {(r.kind.name, r.group, r.item): r for r in res.rows}
    for item in ("平面・縦断設計", "横断設計", "照査", "報告書作成", "設計図"):
        assert rows[(*detail, item)].state == roadwork.FOUND, item
    assert rows[("道路詳細設計", roadwork.SUMMARY, "各種検討の経緯とその結果")].state == roadwork.FOUND
    assert rows[("道路詳細設計", roadwork.SUMMARY, "設計計算書（排水計算、設計計算等）")].state == roadwork.MISSING
    assert rows[("一般構造物詳細設計", roadwork.LOAN, "地質調査報告書")].where == "地質調査報告書"
    assert len(res.missing) < n_miss
    rows_c = {r.name: r for r in completion.run(p).rows}
    assert rows_c["設計種別の業務内容と設計概要書"].state == completion.ENGINEER
    # 「設計図書」は「設計図」と見ない
    (p / "drawings" / "01_平面図.pdf").unlink()
    (p / "drafts" / "報告書_第2章_設計.md").write_text("設計図書に基づき行った。", encoding="utf-8")
    rows = {(r.kind.name, r.group, r.item): r for r in roadwork.run(p).rows}
    assert rows[(*detail, "設計図")].state == roadwork.MISSING
    # 道路編の種別がない設計業務・設計以外の業務
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "下水道管渠詳細設計", "数量": 1, "単位": "式", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = roadwork.run(p)
    assert not res.rows and any("道路編・河川編の設計種別" in n for n in res.notes)
    assert roadwork.missing_count(p, ledger.load(p)) is None
    assert not any(x.label.startswith("設計種別の業務内容") for x in progress.steps(p, ledger.load(p)))
    with pytest.raises(roadwork.RoadworkError):
        roadwork.run(sample("bridge"))


def test_bridge_design(sample):
    """橋梁設計（道路編 第8章 第6803条〜第6811条）：業務内容・条件つきの項目・成果品一覧表（表6.8.1〜6.8.3）。"""
    from kenkon import deliverables, roadwork
    _, kinds = roadwork.load()
    by = {k.name: k for k in kinds}
    assert by["橋梁詳細設計"].article == "第6804条" and "動的照査" in by["橋梁詳細設計"].conditional
    assert "既設橋の照査" in by["橋梁補強予備設計"].works and "復元設計" in by["橋梁補強予備設計"].conditional
    m, rest = roadwork.match(["橋梁耐震補強詳細設計", "橋梁補強予備設計", "橋梁詳細設計", "橋梁補修設計"], kinds)
    assert [k.name for _, k, _ in m] == ["橋梁補強詳細設計", "橋梁補強予備設計", "橋梁詳細設計"] and rest == ["橋梁補修設計"]
    _, dkinds = deliverables.load()
    d = {k.name: k for k in dkinds}
    assert d["橋梁補強詳細設計"].table == "表6.8.3" and d["橋梁補強詳細設計"].page == "3-6-184"
    assert any(x.name == "下部工構造詳細図" and "橋脚巻立" in x.note for x in d["橋梁補強詳細設計"].products)
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "橋梁詳細設計", "数量": 1, "単位": "橋", "備考": ""},
                    {"項目": "橋梁補修設計", "数量": 1, "単位": "橋", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (p / "drafts" / "報告書_第3章_設計計算.md").write_text("# 第3章 設計計算\n\n動的照査は特記仕様書により実施した。\n", encoding="utf-8")
    res = roadwork.run(p)
    rows = {(r.group, r.item): r for r in res.rows}
    assert rows[(roadwork.WORK, "動的照査")].state == roadwork.FOUND
    assert rows[(roadwork.WORK, "景観検討")].state == roadwork.OPTIONAL and "数量総括表" in rows[(roadwork.WORK, "景観検討")].where
    assert rows[(roadwork.WORK, "座標計算")].state == roadwork.MISSING   # 条件つきでない項目は抜けとして数える
    assert all(r.item != "景観検討" for r in res.missing) and len(res.optional) == 4
    assert roadwork.missing_count(p, ledger.load(p)) == len(res.missing)
    assert any("補修設計" in n and "特記仕様書" in n for n in res.notes)
    assert any("条件つき" in n and "竣工図書" in n for n in res.notes)
    ws = load_workbook(res.path)["業務内容と貸与資料"]
    assert "条件つき 4件" in ws["A2"].value
    dres = deliverables.run(p)
    assert [x.kind.name for x in dres.matches] == ["橋梁詳細設計"] and dres.unmatched == ["橋梁補修設計"]
    assert any(r.product.name == "上部工構造詳細図" for r in dres.rows)
    assert any("補修設計" in n and "表6.8.3" in n for n in dres.notes)


def test_river_design(sample):
    """河川構造物設計（河川編 第2303条〜第2323条）：業務内容・貸与資料と成果品一覧表（表2.3.1・2.3.2）。"""
    from kenkon import deliverables, roadwork
    from kenkon import articles
    arts = {x.no: x for x in articles.load()}
    assert "roadwork" in arts[1206].commands and "設計種別" in arts[1206].tool and "河川水辺" not in arts[1206].tool   # 設計業務の内容
    assert "河川水辺" in arts[1204].tool   # 調査業務の内容は河川水辺環境調査
    assert not any(c in ("deliverables", "eco") for x in arts.values() if x.group == "調査" for c in x.commands)
    _, kinds = roadwork.load()
    by = {k.name: k for k in kinds}
    assert by["樋門詳細設計"].part == "河川編" and by["樋門詳細設計"].article == "第2310条" and not by["樋門詳細設計"].summary
    assert "水理実験" in by["床止め予備設計"].conditional and "パース作成" in by["護岸予備設計"].works
    m, rest = roadwork.match(["樋管詳細設計", "堤防詳細設計", "排水機場予備設計", "下水道管渠詳細設計"], kinds)
    assert [k.name for _, k, _ in m] == ["樋門詳細設計", "築堤詳細設計", "排水機場予備設計"] and rest == ["下水道管渠詳細設計"]
    _, dkinds = deliverables.load()
    d = {k.name: k for k in dkinds}
    assert "築堤詳細設計" not in d   # 築堤は表2.3.1・2.3.2 にない
    names = lambda k: [x.name for x in d[k].products]  # noqa: E731
    assert "機電設備詳細図" in names("樋門詳細設計") and "建屋構造詳細図" in names("排水機場詳細設計")
    assert "機電設備詳細図" not in names("護岸詳細設計") and "機電設備工一般図" not in names("床止め予備設計")
    assert d["護岸予備設計"].table == "表2.3.1" and d["護岸詳細設計"].page == "3-2-100"
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "護岸詳細設計", "数量": 200, "単位": "m", "備考": ""},
                    {"項目": "築堤詳細設計", "数量": 1, "単位": "式", "備考": ""}]
    data["貸与資料"] = ["護岸予備設計報告書", "地質調査報告書"]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (p / "drawings").mkdir()
    (p / "drawings" / "05_本体工構造詳細図.pdf").write_bytes(b"%PDF-1.4")
    res = roadwork.run(p)
    assert [k.name for _, k, _ in res.kinds] == ["護岸詳細設計", "築堤詳細設計"]
    rows = {(r.kind.name, r.group, r.item): r for r in res.rows}
    assert rows[("護岸詳細設計", roadwork.LOAN, "護岸の予備設計報告書")].state == roadwork.GOT
    assert rows[("護岸詳細設計", roadwork.LOAN, "設計範囲の地質調査報告書")].state == roadwork.GOT
    assert not any(r.group == roadwork.SUMMARY for r in res.rows)   # 河川編には設計概要書の項目がない
    ws = load_workbook(res.path)["業務内容と貸与資料"]
    assert ws["C5"].value.startswith("護岸詳細設計\n河川編 第2307条")
    dres = deliverables.run(p)
    assert [x.kind.name for x in dres.matches] == ["護岸詳細設計"] and dres.unmatched == ["築堤詳細設計"]
    drows = {r.product.name: r for r in dres.rows}
    assert drows["本体工構造詳細図"].state == deliverables.FOUND and drows["配筋図"].state == deliverables.MISSING
    assert any("築堤" in n and "表2.3.1" in n for n in dres.notes)


def test_river_env_survey(sample):
    """河川水辺環境調査（河川編 第2111条〜第2121条）：調査種別の業務内容と条文が求めること。"""
    from kenkon import articles, completion, roadwork
    arts = {x.no: x for x in articles.load()}
    assert "roadwork" in arts[1204].commands
    _, kinds = roadwork.load(mode=roadwork.ENV)
    by = {k.name: k for k in kinds}
    assert len([k for k in kinds if k.series == roadwork.RIVERSIDE]) == 9 and by["魚類調査"].article == "第2112条" and by["魚類調査"].part == "河川編"
    assert "室内分析" in by["底生動物調査"].works and "室内分析" not in by["鳥類調査"].works
    assert not any(k.loans or k.summary for k in kinds)
    m, rest = roadwork.match(["魚介類調査", "両生類・爬虫類・哺乳類調査", "動植物調査"], kinds)
    assert [k.name for _, k, _ in m] == ["魚類調査", "両生類・爬虫類・哺乳類調査"] and rest == ["動植物調査"]
    p = sample("env")
    res = roadwork.run(p)   # 業務内容「動植物調査」：河川水辺の国勢調査の種別ではない
    assert not res.rows and res.path.name == "調査種別の業務内容の確認.xlsx" and any("河川水辺環境調査の調査種別" in n for n in res.notes)
    assert roadwork.missing_count(p, ledger.load(p)) is None
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "魚類調査", "数量": 1, "単位": "式", "備考": ""},
                    {"項目": "底生動物調査", "数量": 1, "単位": "式", "備考": ""}]
    data["適用基準"] = ["河川水辺の国勢調査 基本調査マニュアル【河川版】（平成28年1月）"]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n現地調査計画は監督職員の承諾を得る。学識経験者の助言を受ける。\n", encoding="utf-8")
    (p / "drafts" / "報告書_第2章.md").write_text("# 第2章\n事前調査として文献を整理した。\n", encoding="utf-8")
    res.path.unlink()
    step = lambda: next((x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("調査種別の業務内容")), None)  # noqa: E731
    assert step() is not None and step().status == progress.TODO
    res = roadwork.run(p)
    assert [k.name for _, k, _ in res.kinds] == ["魚類調査", "底生動物調査"]
    rows = {(r.kind.name, r.group, r.item): r for r in res.rows}
    assert rows[("魚類調査", roadwork.WORK, "計画準備")].state == roadwork.FOUND   # 業務計画書で確かめる
    assert rows[("魚類調査", roadwork.WORK, "事前調査")].state == roadwork.FOUND
    assert rows[("底生動物調査", roadwork.WORK, "室内分析")].state == roadwork.MISSING
    checks = {(k, i): r for (k, g, i), r in rows.items() if g == roadwork.CHECK}
    assert any(r.state == roadwork.FOUND and "基本調査マニュアル" in i for (k, i), r in checks.items())   # 業務台帳の適用基準
    assert any(r.state == roadwork.FOUND and "学識経験者" in i for (k, i), r in checks.items())
    assert any(r.state == roadwork.OPTIONAL and "標本" in i for (k, i), r in checks.items())
    assert not any(r.group == roadwork.LOAN for r in res.rows)
    ws = load_workbook(res.path)["業務内容と確かめること"]
    assert "調査種別の業務内容" in ws["A1"].value and ws["A2"].value.startswith("【下書き】") and "第2111条" in ws["A2"].value
    assert step().status == progress.CHECK
    assert roadwork.missing_count(p, ledger.load(p)) == len(res.missing)
    assert any(r.action == "roadwork" for r in completion.run(p).rows)


def test_environmental_impact_assessment(sample):
    """環境影響評価（道路編 第6101条〜第6110条・河川編 第2102条〜第2110条）：業務内容・技術指針省令・成果品（表6.1.1・表2.1.1）。"""
    from kenkon import roadwork
    _, kinds = roadwork.load(mode=roadwork.ENV)
    eia = [k for k in kinds if k.series == roadwork.EIA]
    assert len(eia) == 16 and {k.part for k in eia} == {"道路編", "河川編"}
    road = {k.name: k for k in eia if k.part == "道路編"}
    river = {k.name: k for k in eia if k.part == "河川編"}
    assert road["方法書（案）の作成"].article == "第6103条" and road["方法書（案）の作成"].page == "3-6-2"
    assert river["評価書の補正等"].article == "第2110条" and river["準備書（案）の作成"].page == "3-2-6"
    assert "環境影響評価の選定" in river["方法書（案）の作成"].works   # 原本の表記（道路編は「項目の選定」）
    assert "事後調査の検討" in road["予測及び評価並びに環境保全措置の検討"].conditional
    led = {"業務名": "県道サンプル線環境影響評価", "業務内容": [{"項目": x} for x in
           ["方法書（案）作成", "調査、予測及び評価の手法の選定", "予測及び評価", "準備書作成", "評価書の補正", "環境影響評価調査", "動植物調査"]]}
    m, rest = roadwork.match(roadwork._works(led), roadwork.pick(kinds, led))
    assert [k.name for _, k, _ in m] == ["方法書（案）の作成", "環境影響評価の項目並びに調査、予測及び評価の手法の選定",
                                         "予測及び評価並びに環境保全措置の検討", "準備書（案）の作成", "評価書の補正等", "環境影響評価の調査"]
    assert {k.part for _, k, _ in m} == {"道路編"} and rest == ["動植物調査"]
    assert roadwork.eia_part({"業務名": "サンプル川放水路環境影響評価", "業務内容": []}) == "河川編"
    p = sample("env")
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務名"] = "サンプル川堰環境影響評価"
    data["業務内容"] = [{"項目": "方法書（案）の作成", "数量": 1, "単位": "式", "備考": ""},
                    {"項目": "準備書（案）の作成", "数量": 1, "単位": "式", "備考": ""}]
    data["成果品"] = ["方法書（案）", "準備書（案）・要約書（案）"]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第3章.md").write_text("# 第3章\n事業特性と地域特性を整理し、環境影響評価の項目の選定を行った。概要版を作成した。\n",
                                                encoding="utf-8")
    res = roadwork.run(p)
    assert {k.part for _, k, _ in res.kinds} == {"河川編"}
    rows = {(r.kind.name, r.group, r.item): r for r in res.rows}
    assert rows[("方法書（案）の作成", roadwork.WORK, "対象事業内容（事業特性）の把握")].state == roadwork.FOUND
    assert rows[("方法書（案）の作成", roadwork.WORK, "環境影響評価の選定")].state == roadwork.FOUND
    assert rows[("方法書（案）の作成", roadwork.WORK, "環境影響を受ける範囲であると認められる地域の設定")].state == roadwork.MISSING
    checks = {(k, i): r for (k, g, i), r in rows.items() if g == roadwork.CHECK}
    assert checks[("準備書（案）の作成", "成果品：準備書（案）（要約書（案）を含む。表2.1.1 ※2）")].state == roadwork.FOUND   # 業務台帳の成果品
    assert checks[("方法書（案）の作成", "方法書（案）を要約した概要版を作成する")].state == roadwork.FOUND
    assert any("堰・湖沼水位調節施設・放水路" in i and r.state == roadwork.MISSING for (k, i), r in checks.items())
    assert any("河川編の条として見ました" in n for n in res.notes) and any("表2.1.1" in n for n in res.notes)
    assert not any("河川水辺の国勢調査" in n for n in res.notes)


def test_kinds(tmp_path):
    """設計種別・調査種別の一覧：roadwork・deliverables の写しを種別ごとに並べる。"""
    from kenkon import cli, kinds, roadwork
    es = kinds.load()
    by = {(e.kind, e.name): e for e in es}
    assert len([e for e in es if e.kind == "設計"]) == 71 and len([e for e in es if e.kind == "環境調査"]) == 25
    road = by[("設計", "道路詳細設計")]
    assert road.series == "道路設計" and road.table.startswith("道路編 第6433条 表6.4.1") and road.loans and road.summary
    assert any("縦断図" in x for x in road.products)
    assert by[("設計", "橋梁詳細設計")].series == "橋梁設計" and "第6811条" in by[("設計", "橋梁詳細設計")].table
    assert by[("設計", "護岸詳細設計")].table.startswith("河川編 第2323条 表2.3.2")
    assert not by[("設計", "築堤詳細設計")].products   # 築堤は表2.3.1・2.3.2 にない
    assert by[("環境調査", "魚類調査")].series == roadwork.RIVERSIDE and any("標本" in c for c in by[("環境調査", "魚類調査")].checks)
    assert kinds.load("橋梁点検") == []
    out = tmp_path / "k.xlsx"
    cli.main(["kinds", "--out", str(out)])
    wb = load_workbook(out)
    assert wb.sheetnames == ["設計種別", "調査種別"]
    ws = wb["設計種別"]
    assert ws["A1"].value.startswith("設計種別") and ws["B5"].value.startswith("道路概略設計")
    cli.main(["kinds", "--kind", "橋梁点検", "--out", str(tmp_path / "b.xlsx")])
    assert "道路橋定期点検要領" in load_workbook(tmp_path / "b.xlsx").active["A1"].value


def test_deliverables(sample):
    from kenkon import completion, deliverables
    _, kinds = deliverables.load()
    names = [k.name for k in kinds]
    assert "道路詳細設計" in names and "一般構造物詳細設計" in names and "橋梁補強詳細設計" in names and len(kinds) == 23 + 12 + 12 + 6 + 10
    assert all(k.table.startswith(("表6.4.", "表6.5.", "表6.6.", "表6.7.", "表6.8.", "表2.3.")) and k.page.startswith(("3-6-", "3-2-")) and k.products for k in kinds)
    # 修正設計・別名・全角の括弧も同じ種別として見る。長い名前を先に見る
    m, rest = deliverables.match(["道路予備修正設計（Ｂ）", "歩道詳細設計", "函渠詳細設計 1基", "測量"], kinds)
    assert [x.kind.name for x in m] == ["道路予備設計(B)", "歩道詳細設計", "一般構造物詳細設計"] and rest == ["測量"]
    p = sample("design")  # 業務内容：道路詳細設計・現地踏査・擁壁工詳細設計
    shutil.rmtree(p / "output", ignore_errors=True)
    (p / "output").mkdir()
    (p / "output" / "数量計算書_土工.xlsx").write_bytes(b"PK")
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.label.startswith("設計種別の成果品一覧表"))  # noqa: E731
    assert step().status == progress.TODO
    res = deliverables.run(p)
    assert [x.kind.name for x in res.matches] == ["道路詳細設計", "一般構造物詳細設計"] and res.unmatched == ["現地踏査"]
    rows = {(r.kind, r.product.name): r for r in res.rows}
    assert rows[("道路詳細設計", "数量計算書")].state == deliverables.FOUND and "数量計算書_" in rows[("道路詳細設計", "数量計算書")].where
    assert rows[("道路詳細設計", "縦断図")].state == deliverables.MISSING and "V=1:200" in rows[("道路詳細設計", "縦断図")].product.scale
    assert any("擁壁工詳細設計" in n and "一般構造物詳細設計" in n for n in res.notes)
    ws = load_workbook(res.path)["成果品一覧表との照合"]
    assert ws["A2"].value.startswith("【下書き】") and ws["E5"].value == "路線図"
    n_miss = len(res.missing)
    assert step().status == progress.CHECK and f"{n_miss}件" in step().detail
    # 図面と成果品の構成を足す
    (p / "drawings").mkdir()
    for f in ("01_路線図.pdf", "02_平面図.pdf", "03_縦断図.pdf"):
        (p / "drawings" / f).write_bytes(b"%PDF-1.4")
    (p / "delivery").mkdir(exist_ok=True)
    (p / "delivery" / "成果品.yaml").write_text("成果品:\n  - 名称: 報告書\n    ファイル: [output/報告書.docx]\n", encoding="utf-8")
    res = deliverables.run(p, draft=False)
    rows = {(r.kind, r.product.name): r for r in res.rows}
    assert rows[("道路詳細設計", "縦断図")].state == deliverables.FOUND and rows[("道路詳細設計", "縦断図")].where == "drawings/03_縦断図.pdf"
    assert "成果品の構成「報告書」" in rows[("一般構造物詳細設計", "報告書")].where
    assert len(res.missing) == n_miss - 3 * 1 - 2  # 路線図・平面図・縦断図（道路詳細設計）と報告書（2種別）
    rows_c = {r.name: r for r in completion.run(p).rows}
    assert rows_c["設計種別の成果品一覧表（図面・計算書）"].state == completion.ENGINEER
    # 図面の SFC から縮尺を読み、表の縮尺と比べる（文字だけの目安）
    txt = lambda s: f"text_string_feature('1','8','1','{s}','0','0','3.5','3.5','0','0','0','1','0')"  # noqa: E731
    (p / "drawings" / "002D0PLZ-平面図.SFC").write_bytes(_sfc(["D-TTL"], [txt("縮　尺"), txt("Ｓ＝１：５００"), txt("1:1.5")]))
    (p / "drawings" / "003D0LSZ-縦断図.SFC").write_bytes(_sfc(["D-TTL"], [txt("V=1:100 H=1:2000")]))
    (p / "drawings" / "004D0PLZ-路線図.SFC").write_bytes(_sfc(["D-TTL"], [txt("路線図")]))
    res = deliverables.run(p)
    rows = {(r.kind, r.product.name): r for r in res.rows}
    assert "002D0PLZ-平面図.SFC：1:500（表の範囲内）" in rows[("道路詳細設計", "平面図")].drawing_scale
    r = rows[("道路詳細設計", "縦断図")]
    assert r.scale_out and "H=1:2000 は表の範囲外" in r.drawing_scale and "03_縦断図.pdf" not in r.drawing_scale
    assert "縮尺の文字が見当たらない" in rows[("道路詳細設計", "路線図")].drawing_scale
    assert any("縮尺の範囲に入らない成果品が 1件" in n for n in res.notes)
    ws = load_workbook(res.path)["成果品一覧表との照合"]
    assert ws["J4"].value == "図面の縮尺（SFC）"
    # 道路編の種別がない設計業務・設計以外の業務
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "下水道管渠詳細設計", "数量": 1, "単位": "式", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = deliverables.run(p)
    assert not res.rows and any("道路編・河川編の設計種別" in n for n in res.notes)
    assert not any(x.label.startswith("設計種別の成果品一覧表") for x in progress.steps(p, ledger.load(p)))
    with pytest.raises(deliverables.DeliverablesError):
        deliverables.run(sample("env"))


def test_underground_structures(sample):
    """道路編 第5章 地下構造物設計（第6503条〜第6516条）と成果品一覧表（第6517条 表6.5.1〜6.5.12）。"""
    from kenkon import deliverables, kinds, roadwork
    _, ks = roadwork.load()
    under = [k for k in ks if k.article.startswith("第65")]
    assert [k.article for k in under] == ["第6503条", "第6504条", "第6505条", "第6507条", "第6508条", "第6509条", "第6510条",
                                          "第6511条", "第6512条", "第6513条", "第6515条", "第6516条"]
    by = {k.name: k for k in under}
    assert by["地下横断歩道等予備設計"].conditional["景観検討"].startswith("特記仕様書又は数量総括表")
    assert "特殊設計・検討・協議" in by["電線共同溝詳細設計"].conditional and "試掘調査報告書" in by["電線共同溝予備設計"].loans
    assert by["電線共同溝予備設計"].checks[0].cond == "監督職員が指示した場合"
    # 「地下横断歩道詳細設計」を歩道詳細設計と取り違えない。立坑を先に、無電柱化は電線共同溝として見る
    works = ["地下横断歩道詳細設計", "電線共同溝詳細設計（L=500m）", "シールド共同溝立坑予備設計", "無電柱化予備設計", "歩道詳細設計"]
    m, rest = roadwork.match(works, ks)
    assert [k.name for _, k, _ in m] == ["地下横断歩道等詳細設計", "電線共同溝詳細設計", "シールド共同溝立坑予備設計",
                                         "電線共同溝予備設計", "歩道詳細設計"] and not rest
    _, dks = deliverables.load()
    dm, _ = deliverables.match(works, dks)
    assert [(x.kind.name, x.kind.table) for x in dm][:3] == [("地下横断歩道等詳細設計", "表6.5.3"), ("電線共同溝詳細設計", "表6.5.12"),
                                                             ("シールド共同溝立坑予備設計", "表6.5.8")]
    e = {x.name: x for x in kinds.load("設計")}["電線共同溝予備設計"]
    assert e.series == "地下構造物設計" and e.table.startswith("道路編 第6517条 表6.5.11") and any("ケーブル収容図" in x for x in e.products)
    # 業務で確かめる
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "電線共同溝予備設計", "数量": 1, "単位": "式", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = roadwork.run(p)
    rows = {(r.group, r.item): r for r in res.rows}
    assert [k.name for _, k, _ in res.kinds] == ["電線共同溝予備設計"]
    check = (roadwork.CHECK, by["電線共同溝予備設計"].checks[0].item)
    assert rows[check].state == roadwork.OPTIONAL and rows[(roadwork.WORK, "管路部設計")].state == roadwork.MISSING
    assert rows[(roadwork.LOAN, "試掘調査報告書")].state == roadwork.NOT_GOT
    assert any("公益事業者との相互打合せ" in n for n in res.notes)
    (p / "drafts" / "第2回打合せ記録簿.md").write_text("# 打合せ記録簿\n\n特殊部の配置について各公益事業者と相互打合せを行った。\n", encoding="utf-8")
    (p / "drafts" / "報告書_第3章_管路部設計.md").write_text("# 第3章 管路部設計\n\n管路口径と条数を定めた。\n", encoding="utf-8")
    res = roadwork.run(p)
    rows = {(r.group, r.item): r for r in res.rows}
    assert rows[check].state == roadwork.FOUND and "打合せ記録簿" in rows[check].where
    assert rows[(roadwork.WORK, "管路部設計")].state == roadwork.FOUND
    got = deliverables.run(p)
    goods = {r.product.name: r for r in got.rows}
    assert goods["ケーブル収容図"].state == deliverables.MISSING and goods["ケーブル収容図"].product.scale == "1:10"
    (p / "drawings").mkdir(exist_ok=True)
    (p / "drawings" / "05_ケーブル収容図.pdf").write_bytes(b"%PDF-1.4")
    goods = {r.product.name: r for r in deliverables.run(p).rows}
    assert goods["ケーブル収容図"].state == deliverables.FOUND


def test_tunnel_design(sample):
    """道路編 第7章 トンネル設計（第6703条〜第6715条）と成果品一覧表（第6716条 表6.7.1〜6.7.10）。"""
    from kenkon import deliverables, kinds, roadwork
    _, ks = roadwork.load()
    tun = [k for k in ks if k.article.startswith("第67")]
    assert [k.article for k in tun] == ["第6703条", "第6704条", "第6706条", "第6707条", "第6708条", "第6709条", "第6711条",
                                        "第6712条", "第6714条", "第6715条"]
    by = {k.name: k for k in tun}
    assert by["山岳トンネル予備設計"].conditional["景観検討"].startswith("特記仕様書又は数量総括表")
    assert "ITV設備設計" in by["トンネル設備詳細設計"].conditional and "ずり捨場の検討" in by["山岳トンネル詳細設計"].works
    # 「トンネル詳細設計」は山岳トンネル、設備・シールド・立坑は長い名前を先に。共同溝の立坑と取り違えない
    works = ["○○トンネル詳細設計", "トンネル設備予備設計", "シールドトンネル予備設計", "立坑詳細設計", "シールド共同溝立坑詳細設計"]
    m, rest = roadwork.match(works, ks)
    assert [(k.name, a) for _, k, a in m] == [("山岳トンネル詳細設計", "トンネル詳細設計"), ("トンネル設備予備設計", ""),
                                              ("シールドトンネル予備設計", ""), ("立坑詳細設計", ""), ("シールド共同溝立坑詳細設計", "")]
    _, dks = deliverables.load()
    dm, _ = deliverables.match(works, dks)
    assert [x.kind.table for x in dm] == ["表6.7.2", "表6.7.9", "表6.7.3", "表6.7.6", "表6.5.10"]
    e = {x.name: x for x in kinds.load("設計")}["山岳トンネル詳細設計"]
    assert e.series == "トンネル設計" and e.table.startswith("道路編 第6716条 表6.7.2") and any("支保工詳細図" in x for x in e.products)
    # 業務で確かめる
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "○○トンネル詳細設計", "数量": 1, "単位": "式", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    res = roadwork.run(p)
    rows = {(r.group, r.item): r for r in res.rows}
    assert any("山岳トンネル詳細設計" in n and "トンネル詳細設計" in n for n in res.notes)
    assert rows[(roadwork.WORK, "景観検討")].state == roadwork.OPTIONAL and rows[(roadwork.WORK, "ずり捨場の検討")].state == roadwork.MISSING
    check = (roadwork.CHECK, by["山岳トンネル詳細設計"].checks[0].item)
    assert rows[check].state == roadwork.MISSING
    (p / "drafts" / "第3回打合せ記録簿.md").write_text("# 打合せ記録簿\n\nずり捨場の検討の結果を報告し、指示を受けた。\n", encoding="utf-8")
    rows = {(r.group, r.item): r for r in roadwork.run(p).rows}
    assert rows[check].state == roadwork.FOUND and rows[(roadwork.WORK, "ずり捨場の検討")].state == roadwork.FOUND
    goods = {r.product.name: r for r in deliverables.run(p).rows}
    assert goods["支保工詳細図"].state == deliverables.MISSING and goods["本体工補強鉄筋図"].product.scale == "1:50～1:100"


def test_underground_parking(sample):
    """道路編 第6章 地下駐車場計画・設計（第6603条〜第6610条）と成果品一覧表（第6611条 表6.6.1）。"""
    from kenkon import deliverables, kinds, roadwork
    _, ks = roadwork.load()
    park = [k for k in ks if k.article.startswith("第66")]
    assert [(k.name, k.article) for k in park] == [
        ("地下駐車場基本調査", "第6603条"), ("地下駐車場基本計画", "第6604条"), ("地下駐車場本体予備設計", "第6606条"),
        ("地下駐車場設備予備設計", "第6607条"), ("地下駐車場本体詳細設計", "第6609条"), ("地下駐車場設備詳細設計", "第6610条")]
    by = {k.name: k for k in park}
    assert by["地下駐車場基本調査"].works[0] == "計画準備" and "交通実態調査" in by["地下駐車場基本調査"].conditional
    assert "採算性" in by["地下駐車場基本計画"].summary and by["地下駐車場本体詳細設計"].summary == []
    assert "機械式駐車装置" in by["地下駐車場設備詳細設計"].conditional
    _, dks = deliverables.load()
    dm, _ = deliverables.match(["○○地下駐車場本体詳細設計", "地下駐車場基本計画"], dks)
    assert [(x.kind.name, x.kind.table) for x in dm] == [("地下駐車場本体詳細設計", "表6.6.1"), ("地下駐車場基本計画", "表6.6.1")]
    e = {x.name: x for x in kinds.load("設計")}["地下駐車場本体詳細設計"]
    assert e.series == "地下駐車場計画・設計" and e.table.startswith("道路編 第6611条 表6.6.1") and any("本体耐震設計計算書" in x for x in e.products)
    p = sample("design")
    shutil.rmtree(p / "output", ignore_errors=True)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["業務内容"] = [{"項目": "地下駐車場基本調査", "数量": 1, "単位": "式", "備考": ""}]
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    rows = {(r.group, r.item): r for r in roadwork.run(p).rows}
    assert rows[(roadwork.WORK, "計画準備")].state == roadwork.FOUND   # 業務計画書の下書き
    assert rows[(roadwork.WORK, "交通実態調査")].state == roadwork.OPTIONAL
    assert rows[(roadwork.LOAN, "資料収集整理（第6603条第2項(2)）に必要な資料一式")].state == roadwork.NOT_GOT


def _sfc(layers, feats):
    """テスト用の SFC（SXF の簡易形式）。"""
    lines = ["ISO-10303-21;", "HEADER;", "FILE_DESCRIPTION(('SCADEC level2 feature_mode'),'2;1');", "ENDSEC;", "DATA;"]
    for n, f in enumerate([f"layer_feature('{x}','1')" for x in layers] + feats, 1):
        lines += ["/*SXF", f"#{n * 10} = {f}", "SXF*/"]
    return "\n".join(lines + ["ENDSEC;", "END-ISO-10303-21;"]).encode("cp932")


def test_cad_drawing(sample):
    from kenkon import cad
    assert cad.allowed_scales("V=1:50～1:100 H=1:200～1:1000") == [("V", 50, 100), ("H", 200, 1000)]
    assert cad.allowed_scales("1:2500～1:50,000") == [("", 2500, 50000)] and cad.allowed_scales("適宜") == []
    assert cad.allowed_scales("1:50 または 1:100") == [("", 50, 50), ("", 100, 100)]
    sf = cad.Sfc([], ["S=1:500", "法勾配1:1.5", "1:1.5", "Ｖ＝１：１００　Ｈ＝１：５００", "縮尺 1/250"], [], "ascii")
    assert cad.scales(sf) == [("", 500), ("V", 100), ("H", 500), ("", 250)]
    assert cad.scale_fits([("V", 100), ("H", 2000)], "V=1:50～1:100 H=1:200～1:1000") == [("H", 2000)]
    assert cad.scale_fits([("", 250)], "適宜") == []
    from kenkon import cad
    p = sample("design")
    d = p / "delivery"
    d.mkdir(exist_ok=True)
    txt = lambda layer, s: f"text_string_feature('{layer}','8','1','{s}','0','0','3.5','3.5','0','0','0','1','0')"  # noqa: E731
    title = [txt(1, w) for w in ("工 事 名", "令和8年度 町道サンプル線道路詳細設計業務委託", "図 面 名", "平面図", "作成年月日",
                                 "縮　尺", "図面番号", "会 社 名", "事務所名")]
    good = _sfc(["D-TTL", "D-STR", "D-BGD-HTXT-既設道路", "S-SUV"],
                ["line_feature('1','5','1','1','0','0','100','0')", "line_feature('2','2','1','1','0','0','100','0')"] + title)
    (d / "001D0PLZ-平面図.SFC").write_bytes(good)
    bad = _sfc(["0", "D-STR", "D-ABC", "C-STR", "D-ORD", "D-STR-TOOLONG"],
               [txt(2, "①擁壁 10㎡ It''s"), "line_feature('2','2','1','1','0','0','1','0')"])
    (d / "002D0STZ-擁壁構造図.SFC").write_bytes(bad)
    import zipfile
    with zipfile.ZipFile(d / "003D0LSZ-縦断図.SFZ", "w") as z:
        z.writestr("003D0LSZ.SFC", good)
    (d / "004D0CSZ-横断図.SFC").write_bytes(b"not sxf")
    res, sfc = cad.check("x", d / "001D0PLZ-平面図.SFC", {"業務名": "町道サンプル線道路詳細設計業務委託", "業務区分": "設計"})
    assert [s for s, _, _ in res] == ["OK"] and [ly.name for ly in sfc.layers] == ["D-TTL", "D-STR", "D-BGD-HTXT-既設道路", "S-SUV"]
    assert sfc.layers[0].count == 10 and sfc.layers[0].colours == {5, 8} and cad.colour_name(2) == "赤"
    res, sfc = cad.check("x", d / "002D0STZ-擁壁構造図.SFC", {"業務名": "町道サンプル線道路詳細設計業務委託", "業務区分": "設計"})
    got = {s: [] for s, _, _ in res}
    for s, m, _ in res:
        got[s].append(m)
    ng = " ".join(got["要修正"])
    assert "「0」" in ng and "「D-ABC」" in ng and "「D-STR-TOOLONG」" in ng and "「D-STR」" not in ng
    assert "①㎡" in ng and "It's" in ng
    info = " ".join(got["要確認"])
    assert "D-ORD" in info and "C-STR" in info and "TTL" in info and "図面名" in info and "業務名" in info and "擁壁構造図" in info
    assert "OK" not in got
    assert cad.nbytes("D-STR-あ") == 8
    res, _ = cad.check("x", d / "003D0LSZ-縦断図.SFZ", {})
    assert any("縦断図" in m for _, m, _ in res)  # SFZ の中の SFC を読む。図面名は縦断図ではない
    res, sfc = cad.check("x", d / "004D0CSZ-横断図.SFC", {})
    assert sfc is None and res[0][0] == "要修正" and "SFC" in res[0][1]
    # 電子納品の事前確認に組み込まれる
    edelivery.run(p)
    raw = (p / edelivery.FILE).read_text(encoding="utf-8").replace(
        "図面: []", "図面: [delivery/001D0PLZ-平面図.SFC, delivery/002D0STZ-擁壁構造図.SFC, delivery/003D0LSZ-縦断図.SFZ]")
    (p / edelivery.FILE).write_text(raw, encoding="utf-8")
    r = edelivery.run(p)
    cadf = [f for f in r.findings if f.area == "DRAWING/CAD"]
    assert {f.target for f in cadf if f.status == "要修正"} == {"delivery/002D0STZ-擁壁構造図.SFC"}
    assert any(f.target == "基準点情報" and "左上と右下" in f.message for f in r.findings)
    wb = load_workbook(r.path)
    ws = wb["図面のレイヤ"]
    rows = [tuple(c.value for c in row) for row in ws.iter_rows(min_row=5)]
    assert ("delivery/002D0STZ-擁壁構造図.SFC", "0", "合わない", 0, None) in rows
    assert ("delivery/001D0PLZ-平面図.SFC", "D-TTL", "合う", 10, "黄・白") in rows
    assert ws.cell(row=5, column=1).value == "delivery/001D0PLZ-平面図.SFC"


def test_word_excel_text(sample, tmp_path):
    """Word（.docx）・Excel（.xlsx）からも文字を取り出す（発注者資料・参考報告書）。"""
    from docx import Document
    from docx.enum.text import WD_BREAK
    from openpyxl import Workbook
    from kenkon import pdftext, references
    doc = Document()
    doc.add_paragraph("令和5年度 架空道路詳細設計業務委託 報告書")
    doc.add_paragraph("").add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("業務概要", level=1)          # 自動の章番号の見出し：「第1章」を補う
    doc.add_paragraph("本業務は架空町の道路詳細設計である。")
    t = doc.add_table(rows=2, cols=3)
    t.cell(0, 0).text, t.cell(0, 1).text, t.cell(0, 2).text = "項目", "数量", "単位"
    t.cell(1, 0).text, t.cell(1, 1).text, t.cell(1, 2).text = "道路詳細設計", "1.0", "km"
    doc.add_paragraph("").add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("第2章 設計条件", level=1)     # 本文に「第2章」があればそのまま
    doc.add_paragraph("設計速度は 40km/h とした。")
    w = tmp_path / "報告書.docx"
    doc.save(w)
    text, empty = pdftext.extract(w)
    assert "===== 報告書.docx p.3 =====" in text and "p.4" not in text and empty == []
    assert "第1章 業務概要" in text and "第2章 設計条件" in text and "第2章 第2章" not in text
    assert "道路詳細設計｜1.0｜km" in text
    wb = Workbook()
    wb.active.title = "数量総括"
    wb.active.append(["工種", "数量", None])
    wb.active.append(["掘削", 120.5])
    wb.create_sheet("空")
    x = tmp_path / "数量.xlsx"
    wb.save(x)
    text, empty = pdftext.extract(x)
    assert "===== 数量.xlsx p.1 =====\n［数量総括］\n工種\t数量\n掘削\t120.5" in text and empty == [2]
    assert pdftext.text_stem(w) == "報告書_docx" and pdftext.text_stem(tmp_path / "a.pdf") == "a"
    # 発注者資料の取り出し（input/）：PDF と同じ名前でも重ならない。古い形式は読まない
    p = sample("design")
    (p / "input").mkdir(exist_ok=True)
    shutil.copy(w, p / "input" / "特記仕様書.docx")
    (p / "input" / "古い.doc").write_bytes(b"x")
    (p / "input" / "~$特記仕様書.docx").write_bytes(b"x")
    res = pdftext.extract_dir(p / "input", p / "input" / "_text")
    names = [d.name for d, _ in res]
    assert "特記仕様書_docx.txt" in names and not any("古い" in n or "~$" in n for n in names)
    assert [o.name for o in pdftext.old_formats(p / "input")] == ["古い.doc"]
    # 参考報告書：Word を章ごとに分ける
    projects = p.parent
    d = references.ensure_root(projects) / "設計" / "参考A"
    d.mkdir(parents=True)
    shutil.copy(w, d / "報告書.docx")
    shutil.copy(x, d / "数量.xlsx")
    (d / "旧.xls").write_bytes(b"x")
    res = references.prepare(projects)
    ref = next(r for r in res.refs if r.name == "参考A")
    docs = {x.pdf.name: x for x in ref.docs}
    assert [c.title for c in docs["報告書.docx"].chapters] == ["業務概要", "設計条件"]
    assert (d / "_text" / "報告書_docx_第1章.txt").read_text(encoding="utf-8").count("道路詳細設計｜1.0｜km") == 1
    idx = (d / "目次.md").read_text(encoding="utf-8")
    assert "_text/報告書_docx.txt（3ページ（Word のページは目安））" in idx and "_text/数量_xlsx.txt（2シート）" in idx
    assert any("旧.xls" in n and "古い形式" in n for n in res.notes)
    assert any("架空" in wd for wd in ref.words)  # 表紙の業務名・地名は写さない言葉の候補
    s = next(x for x in references.summary(projects) if x["name"] == "参考A")
    assert s["pdfs"] == ["報告書.docx", "数量.xlsx"] and not s["stale"]


OUTLINE_TEXT = """===== 報告書.pdf p.1 =====
令和5年度 県道架空線 道路詳細設計業務委託
報告書
===== 報告書.pdf p.2 =====
目 次
第1章 業務概要 ………… 1
1.1 業務目的 ………… 1
===== 報告書.pdf p.3 =====
第1章 業務概要
1.1 業務目的
本業務は架空川大橋の詳細設計である。
1.2 架空川大橋の位置
1.5 m の余裕を見込む。
1.4 飛んだ番号
===== 報告書.pdf p.4 =====
1.3 業務内容
1.3.1 設計計画
1.3.2 現地踏査
2.1 別の章の節
===== 報告書.pdf p.5 =====
第2章 設計条件
2.1 道路規格
第3種第3級（V=40km/h）。
2.2 幅員構成
===== 報告書.pdf p.6 =====
第3章 比較検討
表 3.1 比較表
"""


def test_outline(sample, monkeypatch):
    """参考報告書の章・節の見出しから報告書の下書きのひな形を作る（本文は写さない）。"""
    from kenkon import outline, pdftext, references, report
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    with pytest.raises(outline.OutlineError):
        outline.run(p)  # 参考報告書がない
    d = references.ensure_root(p.parent) / "設計" / "参考A"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    (d / "業務計画書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (OUTLINE_TEXT.replace("報告書.pdf", Path(path).name), []))
    references.prepare(p.parent)
    (d / references.WORDS_NAME).write_text("架空川大橋\n", encoding="utf-8-sig")
    res = outline.run(p)
    assert res.ref == "設計/参考A/報告書.pdf" and any("業務計画書.pdf" in n for n in res.notes)
    assert [(h.number, h.title, h.page) for h in res.headings] == [
        ("第1章", "業務概要", 3), ("1.1", "業務目的", 3), ("1.2", "[要確認：今回の名称]の位置", 3),
        ("1.3", "業務内容", 4), ("1.3.1", "設計計画", 4), ("1.3.2", "現地踏査", 4),
        ("第2章", "設計条件", 5), ("2.1", "道路規格", 5), ("2.2", "幅員構成", 5), ("第3章", "比較検討", 6)]
    ch1 = (p / "drafts" / "報告書_第1章_業務概要.md").read_text(encoding="utf-8")
    assert ch1.startswith("# 第1章 業務概要\n\n## 1.1 業務目的\n\n[要確認：この節の本文を")
    assert "### 1.3.1 設計計画" in ch1 and "## 1.3 業務内容\n\n### 1.3.1" in ch1  # 子の見出しがある節には [要確認] を置かない
    assert "本業務は" not in ch1 and "1.5 m" not in ch1 and "飛んだ番号" not in ch1 and "架空川大橋" not in ch1
    assert "報告書.pdf」p.4" in ch1
    ch3 = (p / "drafts" / "報告書_第3章_比較検討.md").read_text(encoding="utf-8")
    assert ch3.startswith("# 第3章 比較検討\n\n[要確認：この章の本文を") and "表 3.1" not in ch3
    toc = (p / "drafts" / report.OUTLINE).read_text(encoding="utf-8")
    assert "- 第2章 設計条件\n  - 2.1 道路規格" in toc and "    - 1.3.1 設計計画" in toc and "【下書き】" in toc
    assert "設計/参考A/報告書.pdf 第1章〜第3章" in (p / "drafts" / outline.RECORD).read_text(encoding="utf-8")
    # report でそのままつなげる（[要確認] が残っていることを知らせる）
    rep = report.run(p)
    assert [c.no for c in rep.chapters] == [1, 2, 3] and any("[要確認] が" in n for n in rep.notes)
    # 既にある下書きは書き換えない
    (p / "drafts" / "報告書_第1章_業務概要.md").write_text("# 第1章 業務概要\n\n書いた本文\n", encoding="utf-8")
    res = outline.run(p)
    assert not res.written and "書いた本文" in (p / "drafts" / "報告書_第1章_業務概要.md").read_text(encoding="utf-8")
    assert any("書き換えていません" in n for n in res.notes)
    assert (p / "drafts" / outline.RECORD).read_text(encoding="utf-8").count("kenkon outline") == 1
    # ファイルを選ぶ・作り直す
    res = outline.run(p, ref="設計/参考A", file="業務計画書.pdf", force=True)
    assert res.ref == "設計/参考A/業務計画書.pdf" and "書いた本文" not in (p / "drafts" / "報告書_第1章_業務概要.md").read_text(encoding="utf-8")
    with pytest.raises(outline.OutlineError):
        outline.run(p, ref="設計/参考Z")
    # 見出しの書き方の違い（「1.1.」「1.2業務内容」全角）。数値の行は拾わない
    got = [(h.number, h.title) for h in outline.sections(1, ["1.1. 業務目的", "1.2業務内容", "１．３　設計計画", "1.4 m とする", "1-4 照査"])]
    assert got == [("1.1", "業務目的"), ("1.2", "業務内容"), ("1.3", "設計計画"), ("1.4", "照査")]


PLAN_TEXT = """===== 業務計画書.pdf p.1 =====
令和5年度 県道架空線 道路詳細設計業務委託
業務計画書
===== 業務計画書.pdf p.2 =====
1. 業務概要
1.1 業務目的
架空川大橋の架替えに伴う設計である。
1.2 業務内容
===== 業務計画書.pdf p.3 =====
2. 実施方針
3. 業務工程
4. 業務組織計画
管理技術者 架空 一郎
===== 業務計画書.pdf p.4 =====
5. 打合せ計画
6. 成果品の内容、部数
7. 本業務は、架空川大橋の架替えに伴う詳細設計である
"""


def test_outline_plan(sample, monkeypatch):
    """参考の業務計画書の見出しから drafts/業務計画書.md のひな形を作り、第1112条の記載事項を補う。"""
    from kenkon import outline, pdftext, plancheck, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考A"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (OUTLINE_TEXT, []))
    references.prepare(p.parent)
    res = outline.run(p, doc_kind="業務計画書")  # 業務計画書も業務計画書に当たる章もない：第1112条の記載事項の標準のひな形
    assert any("標準のひな形" in n for n in res.notes)
    assert "業務計画書.md" in [w.name for w in res.written]
    (p / "drafts" / "業務計画書.md").unlink()
    (d / "業務計画書.pdf").write_bytes(b"%PDF-1.4 dummy")
    (d / "変更業務計画書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (
        (PLAN_TEXT if "計画書" in Path(path).name else OUTLINE_TEXT).replace("業務計画書.pdf", Path(path).name), []))
    references.prepare(p.parent, force=True)
    (d / references.WORDS_NAME).write_text("架空川大橋\n架空 一郎\n", encoding="utf-8-sig")
    res = outline.run(p, doc_kind="業務計画書")
    assert res.ref == "設計/参考A/業務計画書.pdf" and [w.name for w in res.written] == ["業務計画書.md"]
    md = (p / "drafts" / "業務計画書.md").read_text(encoding="utf-8")
    assert md.startswith("# 業務計画書\n") and "業務名：町道サンプル線道路詳細設計業務委託" in md
    assert "## 1. 業務概要\n\n### 1.1 業務目的\n\n[要確認：この節を" in md and "## 6. 成果品の内容、部数" in md and "## 7. 本業務は" not in md
    assert "架空" not in md and "架替え" not in md  # 本文・氏名は写さない
    # 第1112条の記載事項のうち見出しにないものを章として補う
    for k, item in enumerate(["成果品の品質を確保するための計画", "使用する主な図書及び基準", "連絡体制（緊急時含む）",
                              "使用する主な機器", "その他"], 7):
        assert f"## {k}. {item}" in md
    assert any("補いました" in n for n in res.notes)
    # 補った章でも、記録から作れる表の印を入れる
    assert "## 10. 使用する主な機器\n\n[要確認：" in md and "〔使用する主な機器〕" in md and "〔使用する技術基準〕" in md
    assert not [r for r in plancheck.run(p).rows if r.group.startswith("第1112条") and r.state == plancheck.MISSING]
    assert not any((p / "drafts").glob("報告書_第*章*.md"))
    # 既にあれば書き換えない
    res = outline.run(p, doc_kind="業務計画書")
    assert not res.written and any("書き換えていません" in n for n in res.notes)
    with pytest.raises(outline.OutlineError):
        outline.run(p, doc_kind="照査報告書")


def test_outline_tables(sample):
    """Word の参考報告書の表は、見出しの行（列の名前）だけを表の形としてひな形に入れる。"""
    from docx import Document
    from kenkon import outline, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考W"
    d.mkdir()
    doc = Document()
    doc.add_paragraph("令和5年度 架空線道路詳細設計業務委託 報告書")
    doc.add_heading("第1章 業務概要", level=1)
    t = doc.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "項目", "内容"
    t.cell(1, 0).text, t.cell(1, 1).text = "業務名", "架空線道路詳細設計"
    doc.add_paragraph("1.1 業務数量")
    t = doc.add_table(rows=3, cols=3)
    for r, row in enumerate([("工種", "数量", "単位"), ("道路詳細設計", "1.2", "km"), ("擁壁", "120", "m")]):
        for c, v in enumerate(row):
            t.cell(r, c).text = v
    t = doc.add_table(rows=1, cols=2)          # 1行目が数値の表は使わない
    t.cell(0, 0).text, t.cell(0, 1).text = "延長 120m", "幅員 5.5m"
    doc.add_paragraph("1.2 架空川の概要")
    t = doc.add_table(rows=1, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "架空川", "流域面積"
    doc.add_heading("第2章 設計条件", level=1)
    doc.add_paragraph("2.1 道路規格")
    doc.save(d / "報告書.docx")
    references.prepare(p.parent)
    (d / references.WORDS_NAME).write_text("架空川\n", encoding="utf-8-sig")
    res = outline.run(p)
    ch1 = (p / "drafts" / "報告書_第1章_業務概要.md").read_text(encoding="utf-8")
    assert ch1.startswith("# 第1章 業務概要\n\n参考の表の形（p.1。") and "| 項目 | 内容 |\n|---|---|\n| [要確認：今回の値] |  |" in ch1
    assert "## 1.1 業務数量\n\n参考の表の形" in ch1 and "| 工種 | 数量 | 単位 |\n|---|---|---|\n| [要確認：今回の値] |  |  |" in ch1
    assert "道路詳細設計" not in ch1 and "120" not in ch1 and "1.2 km" not in ch1 and "延長" not in ch1
    assert "## 1.2 [要確認：今回の名称]の概要" in ch1 and "| [要確認：今回の名称] | 流域面積 |" in ch1
    assert any("表 3個の見出しの行" in n for n in res.notes)
    assert outline.table_head("令和5年度｜報告") is None and outline.table_head("a") is None and outline.table_head("工種｜数量") == ["工種", "数量"]
    # Word にしても表になる
    from kenkon import report
    out = report.run(p).path
    from docx import Document as D
    assert len(D(out).tables) >= 3


COPY_REF = """===== 報告書.pdf p.1 =====
第1章 業務概要
===== 報告書.pdf p.2 =====
本設計では、既設擁壁の背面に湧水が多く見られたため、排水工として水抜きパイプを
2m 間隔で千鳥に配置し、背面に透水マットを全面に設置する計画とした。
===== 報告書.pdf p.3 =====
本業務は、栃木県 業務委託共通仕様書に基づき実施するものであり、成果品は電子納品とする。
"""


def test_reference_copies(sample, monkeypatch):
    from kenkon import check, pdftext, references
    p = sample("design")
    projects = p.parent
    d = projects / references.ROOT_NAME / "設計" / "参考A"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (COPY_REF, []))
    references.prepare(projects)
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第3章_設計.md").write_text(
        "# 第3章 設計\n\n"
        # 1. 参考報告書の文をそのまま写した（PDF の改行・空白は無視して比べる）
        "本設計では、既設擁壁の背面に湧水が多く見られたため、排水工として水抜きパイプを 2m間隔で千鳥に配置した。\n"
        # 2. 短い一致（書き方を参考にした程度）は知らせない
        "本設計では、既設擁壁の背面の状況を[要確認：今回の踏査結果]から整理した。\n"
        # 3. [要確認] をまたいだ一致は数えない
        "本設計では、既設擁壁の背面に湧水が多く見られたため、[要確認：今回の値]排水工として水抜きパイプを配置した。\n",
        encoding="utf-8")
    cs = references.copies(p, __import__("kenkon.ledger", fromlist=["load"]).load(p))
    assert [(c.file, c.line, c.ref, c.source, c.page) for c in cs] == [
        ("drafts/報告書_第3章_設計.md", 3, "設計/参考A", "報告書.pdf", 2)]
    assert cs[0].length >= references.COPY_MIN and cs[0].excerpt.endswith("…")
    # いまの業務の資料にも同じ文があれば写しとしない（特記仕様書の引用など）
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text("本設計では、既設擁壁の背面に湧水が多く見られたため、排水工として水抜きパイプを2m間隔で千鳥に配置した。", encoding="utf-8")
    assert references.copies(p, __import__("kenkon.ledger", fromlist=["load"]).load(p)) == []
    (t / "特記仕様書.txt").unlink()
    out, _, findings = check.run(p)
    hits = [f for f in findings if f.kind == "参考報告書の写し"]
    assert [(f.file, f.line) for f in hits] == [("drafts/報告書_第3章_設計.md", 3)]
    assert "参考報告書（設計/参考A「報告書.pdf」p.2）と同じ文が" in hits[0].message
    assert "参考報告書の写し" in out.read_text(encoding="utf-8")


def test_wordstyle(sample):
    """Word の参考報告書から書式の見本（本文・ヘッダーの文字を消したもの）を作り、報告書をその書式で作る。"""
    import zipfile
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt
    from kenkon import docx_writer, outline, references, report, wordstyle
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考W"
    d.mkdir()
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.left_margin, sec.right_margin, sec.bottom_margin = Mm(30), Mm(30), Mm(20), Mm(25)
    normal = doc.styles["Normal"]
    normal.font.size = Pt(11)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "ＭＳ 明朝")
    h1 = doc.styles["Heading 1"]
    num = OxmlElement("w:numPr")
    nid = OxmlElement("w:numId")
    nid.set(qn("w:val"), "1")
    num.append(nid)
    h1.element.get_or_add_pPr().append(num)   # 見出し 1 に自動の番号
    sec.header.paragraphs[0].text = "令和5年度 架空線道路詳細設計業務委託"
    docx_writer._field(sec.footer.paragraphs[0], "PAGE", "3")
    doc.core_properties.title = "架空線道路詳細設計"
    doc.core_properties.author = "架空 一郎"
    doc.add_heading("第1章 業務概要", level=1)
    doc.add_paragraph("1.1 業務の目的")
    doc.add_paragraph("本業務は架空川に架かる架空川大橋の詳細設計である。")
    doc.add_heading("第2章 設計条件", level=1)
    doc.save(d / "報告書.docx")
    references.prepare(p.parent)
    res = outline.run(p)
    style = p / wordstyle.DIR / "報告書.docx"
    assert style in res.written and any("書式の見本（書式/報告書.docx" in n for n in res.notes)
    assert any("余白 上30・下25・左30・右20mm" in n and "ＭＳ 明朝 11pt" in n and "自動の番号" in n for n in res.notes)
    s = Document(style)
    assert not [q for q in s.paragraphs if q.text.strip()] and not s.tables
    assert "架空" not in s.sections[0].header.paragraphs[0].text
    assert any("PAGE" in (t.text or "") for t in s.sections[0].footer._element.iter(qn("w:instrText")))
    assert s.core_properties.title == "" and s.core_properties.author == ""
    # 2回目は作り直さない
    res = outline.run(p)
    assert style not in res.written and any("既にあるので作り直していません" in n for n in res.notes)
    # 報告書はその書式で作る（下書き表示はヘッダーに足す。ページ番号は見本のものを使い、足さない）
    r = report.run(p)
    assert any("書式の見本（書式/報告書.docx）" in n for n in r.notes)
    out = Document(r.path)
    sec = out.sections[-1]
    assert round(sec.top_margin / Mm(1)) == 30 and round(sec.left_margin / Mm(1)) == 30
    assert docx_writer.DRAFT_MARK in sec.header.paragraphs[0].text
    pages = [t for t in sec.footer._element.iter(qn("w:instrText")) if "PAGE" in (t.text or "")]
    assert len(pages) == 1
    heads = [q for q in out.paragraphs if q.style.name == "Heading 1"]
    assert heads and heads[0].text == "業務概要"   # 自動の番号と二重にしない
    with zipfile.ZipFile(r.path) as z:
        for n in z.namelist():
            if n.endswith(".xml"):
                assert "架空線道路" not in z.read(n).decode("utf-8"), n
    # 書式の見本がなければ会社の標準の書式（A4・余白 25mm）
    style.unlink()
    sec = Document(report.run(p).path).sections[-1]
    assert round(sec.top_margin / Mm(1)) == 25
    # PDF の参考報告書からは作れない。会社の書式の Word を指定して作れる
    assert wordstyle.kind_of("業務計画書") == "業務計画書" and wordstyle.kind_of("照査報告書") == "" and wordstyle.kind_of("報告書") == "報告書"
    w = wordstyle.run(p, "業務計画書", src=d / "報告書.docx")
    assert w.path == p / wordstyle.DIR / "業務計画書.docx" and w.removed_body == 4 and w.removed_header > 0
    with pytest.raises(ValueError):
        wordstyle.run(p, "業務計画書", src=d / "報告書.docx")


def test_wordstyle_cover(sample):
    """参考報告書の表紙（最初の改ページまで）を書式の見本に残し、業務名などを今回の業務台帳の値にする。"""
    import zipfile
    from docx import Document
    from docx.enum.text import WD_BREAK
    from kenkon import docx_writer, ledger, outline, references, report, wordstyle
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考C"
    d.mkdir()
    doc = Document()
    doc.add_paragraph("令和5年度 架空線道路詳細設計業務委託")
    doc.add_paragraph("報 告 書")
    doc.add_paragraph("業務番号　第R5-12号")
    t = doc.add_table(rows=1, cols=1)
    t.cell(0, 0).text = "栃木県 架空土木事務所"
    doc.add_paragraph("令和6年3月")
    doc.add_paragraph("架空川大橋")
    last = doc.add_paragraph("株式会社ダイミック")
    last.add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("第1章 業務概要", level=1)
    doc.add_paragraph("本業務は架空川大橋の詳細設計である。")
    doc.add_heading("第2章 設計条件", level=1)
    doc.save(d / "報告書.docx")
    references.prepare(p.parent)
    res = outline.run(p)
    assert any("表紙（7段落・表）を残しました" in n and "業務名・書名・業務番号・発注者・年月・名称" in n for n in res.notes)
    s = Document(p / wordstyle.DIR / "報告書.docx")
    texts = [q.text for q in s.paragraphs]
    assert texts[:3] == ["〔業務名〕", "〔書名〕", "業務番号　〔業務番号〕"] and "〔年月〕" in texts and "[要確認：今回の名称]" in texts
    assert s.tables[0].cell(0, 0).text == "〔発注者〕" and "株式会社ダイミック" in texts
    assert not any("業務概要" in x or "架空" in x for x in texts)
    # 報告書の表紙は見本の表紙に台帳の値を入れる（会社の標準の表紙は作らない）
    led = ledger.load(p)
    out = Document(report.run(p).path)
    texts = [q.text for q in out.paragraphs]
    assert texts[0] == led.get("業務名") and texts[1] == "報告書" and texts[2] == f"業務番号　{led.get('業務番号')}"
    assert out.tables[0].cell(0, 0).text == led.get("発注者")
    assert docx_writer.wareki_month(__import__("datetime").date.today()) in texts
    assert sum(1 for x in texts if x == led.get("業務名")) == 1      # 表紙は1つ
    assert docx_writer.DRAFT_MARK in out.sections[0].header.paragraphs[0].text   # 下書き表示（見本にヘッダーがなくても足す）
    assert docx_writer.DRAFT_MARK in out.sections[0].first_page_header.paragraphs[0].text
    r = report.run(p)
    assert any("表紙に [要確認] が 1件" in n for n in r.notes)
    for f in (p / "drafts").glob("報告書_第*章*.md"):
        body = __import__('re').sub(r"\[要確認[^\]]*\]", "本文", f.read_text(encoding="utf-8"))
        f.write_text(__import__('re').sub(r"〔[^〕]+〕", "本文", body), encoding="utf-8")   # 表の差し込みも本文にする
    with pytest.raises(report.ReportError, match="表紙に"):
        report.run(p, final=True)
    assert texts.index("株式会社ダイミック") < next(i for i, x in enumerate(texts) if "目" in x and "次" in x)
    with zipfile.ZipFile(report.run(p).path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert "架空線道路" not in xml and "架空川大橋" not in xml and "〔" not in xml
    # 業務計画書の見本も表紙を使う（書名は「業務計画書」）
    w = wordstyle.run(p, "業務計画書", src=d / "報告書.docx")
    assert w.cover
    (p / "drafts" / "業務計画書.md").write_text("# 1. 業務概要\n\n本文\n", encoding="utf-8")
    out = p / "output" / "業務計画書.docx"
    docx_writer.markdown_to_docx("# 1. 業務概要\n\n本文\n", out, ledger=led, title="業務計画書",
                                 style=wordstyle.find(p, wordstyle.kind_of("業務計画書")))
    assert [q.text for q in Document(out).paragraphs][1] == "業務計画書"
    # 改ページより前に章が来る Word には表紙がない
    doc = Document()
    doc.add_heading("第1章 概要", level=1)
    doc.add_paragraph("x").add_run().add_break(WD_BREAK.PAGE)
    doc.save(p / "x.docx")
    assert not wordstyle.run(p, "報告書", src=p / "x.docx", force=True).cover


KADO_TEXT = """===== 報告書.pdf p.1 =====
河道詳細設計業務委託　架空川その9(安全川補)
栃　木　県　 架空土木事務所
一級河川　架空川　架空市上田外
報　告　書
===== 報告書.pdf p.2 =====
第１章　設計計画
１－１　業務の目的
　本業務は､一級河川架空川の架空市上田地先～架空市下田地先において河道詳細設計を行う。
１－２　業務概要
（１） 河道詳細設計業務委託　架空川その9(安全川補)業務名
（２） 一級河川　架空川　架空市上田外設計箇所
２．実施方針
２－１　基本方針
（１）河道詳細設計　L=2083.0m(区間延長)
（２）護岸詳細設計　L=1280.0m(片岸延長)
===== 報告書.pdf p.3 =====
第２章　資料調査及び現地調査
２-１　資料調査
２-２　現地踏査
２-３　資料調査・現地調査の結果
２-３　資料調査・現地調査の結果
（１）河川の状況
　架空川は左岸橋の付近で大河川に合流する。無名橋がある。
（２）現況流下能力
（３）河川標準横断（低水路幅、小段高等）
===== 報告書.pdf p.4 =====
第３章　計画高水位の検討
３-１　検討結果
（１）横断100ｍピッチでの検討（橋脚嵩上げ考慮）
３-２　樋門-1(2K348.2右岸)
第４章　照　　査
４-１　照査計画
"""


def test_outline_paren_headings(sample, monkeypatch):
    """実際の河道詳細設計の報告書の形：「２-１」の節、「（１）」の項、字間の空白、測点・値、表の中の（１）。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考K"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (KADO_TEXT, []))
    res = outline.run(p)
    got = [(h.level, h.number, h.title) for h in res.headings]
    assert (3, "（1）", "河川の状況") in got and (3, "（2）", "現況流下能力") in got
    # 「、」を含む見出しは使わない。表の中の「（１） 業務名…」・番号の続かない節の下の（１）は使わない
    assert not any("低水路幅" in t or "業務名" in t or "L=" in t for _, _, t in got)
    assert (2, "1.2", "業務概要") in got and not [x for x in got if x[1] == "（1）" and x[2].startswith("河道")]
    # 値・測点は今回のもの、字間の空白は詰める
    assert (3, "（1）", "横断[要確認：今回の値]ピッチでの検討(橋脚嵩上げ考慮)") in got
    assert (2, "3.2", "樋門-1([要確認：今回の測点]右岸)") in got
    assert (1, "第4章", "照査") in got
    ch2 = (p / "drafts" / "報告書_第2章_資料調査及び現地調査.md").read_text(encoding="utf-8")
    assert "## 2.3 資料調査・現地調査の結果\n\n### （1） 河川の状況" in ch2 and "### （2） 現況流下能力" in ch2
    # 写さない言葉：地先・外の地名を拾い、一般的な言葉（大河川・左岸橋・無名橋）は拾わない
    words = (d / references.WORDS_NAME).read_text(encoding="utf-8-sig")
    assert "上田" in words and "下田" in words and "架空土木事務所" in words
    assert "大河川" not in words and "左岸橋" not in words and "無名橋" not in words


def test_outline_contrast_with_spec(sample, monkeypatch):
    """章立てと特記仕様書の業務内容（第n条 業務内容 の項目）を比べ、合わない章・見出しにない項目を章立ての最後に書く。
    本文中の「第 5 章 2.2.3」（基準の引用）は章の見出しにしない。自社の住所・一般的な言葉は写さない言葉にしない。"""
    from kenkon import outline, pdftext, references
    text = KADO_TEXT.replace("第４章　照　　査", "第４章　照　　査\n　｢河川砂防技術基準 調査編 第 5章 第 2節｣を参考とする。\n第 5 章 2.2.3")
    text += "\n===== 報告書.pdf p.5 =====\n受注者　株式会社ダイミック　栃木県宇都宮市御幸ヶ原町81-14\n重力式橋と鋼溶接橋の重力式橋、鋼溶接橋。多自然型川、多自然型川。\n"
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第５条（業務内容）\n本業務の内容は以下のとおりとする。\n１ 設計計画\n業務計画書を作成する。\n"
        "２ 現地踏査\n３ 基本事項の決定\n法線等の見直し、護岸の配置計画を行う。\n４ 付帯施設設計\n５ 報告書作成\n"
        "第６条（打合せ協議）\n１ 業務着手時\n", encoding="utf-8")
    d = references.ensure_root(p.parent) / "設計" / "参考K"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    res = outline.run(p)
    assert [h.number for h in res.headings if h.level == 1] == ["第1章", "第2章", "第3章", "第4章"]   # 「第 5 章 2.2.3」は章にしない
    assert outline.work_items(p)[0] == ["設計計画", "現地踏査", "基本事項の決定", "付帯施設設計"]       # 報告書作成・他の条は除く
    ol = (p / "drafts" / "報告書_章立て.md").read_text(encoding="utf-8")
    assert "## 特記仕様書の業務内容との対比" in ol
    assert "業務内容の項目にない章（今回の業務にあるか確かめ、なければ消す）：第3章 計画高水位の検討" in ol   # 照査は共通の章
    assert "見出しにない業務内容の項目（章・節を足すか、どの章に書くかを決める）：基本事項の決定、付帯施設設計" in ol
    assert any("特記仕様書（特記仕様書.txt）の業務内容と章立てを比べました" in n for n in res.notes)
    words = (d / references.WORDS_NAME).read_text(encoding="utf-8-sig")
    assert "宇都宮市" not in words and "御幸ヶ原町" not in words
    assert "重力式橋" not in words and "鋼溶接橋" not in words and "多自然型川" not in words


def test_pdf_parallel_pages(tmp_path):
    """大きな PDF はページを分けて読む（結果は1ページずつ読んだときと同じ）。"""
    from pypdf import PdfWriter
    from kenkon import pdftext
    w = PdfWriter()
    for _ in range(pdftext.PARALLEL_PAGES + 2):
        w.add_blank_page(width=200, height=200)
    f = tmp_path / "大きい.pdf"
    with f.open("wb") as fp:
        w.write(fp)
    text, empty = pdftext.extract(f)
    assert len(empty) == pdftext.PARALLEL_PAGES + 2 and f"===== 大きい.pdf p.{pdftext.PARALLEL_PAGES + 2} =====" in text
    got = pdftext._parallel(f, 3)
    assert got is None or got == ["", "", ""]


BRIDGE_TEXT = """===== 報告書.pdf p.1 =====
一般国道９９９号外 　架空市　仮名橋外
橋梁定期点検業務委託　９９９号外その１（道路メンテ）
報　告　書
===== 報告書.pdf p.2 =====
目          次
第１編 橋梁点検概要
 1.業務概要                      ------------------------------ 1-  1
第２編 橋梁点検結果
2.1 橋梁点検結果一覧       ------------------------------ 2-  1
===== 報告書.pdf p.3 =====
第３編 参考資料
3.1 業務計画書
第４編 打合せ記録簿
===== 報告書.pdf p.4 =====
１．業務概要
１-１ 業務の目的
　本業務は、仮名橋外の橋梁定期点検を実施する。仮名橋は架空市にある。仮名跨線橋、仮名跨線橋。中空床版橋、中空床版橋。宇都宮仮名線橋梁、宇都宮仮名線橋梁。
１-２ 業務概要
２．実施方針
２-１　業務方針
===== 報告書.pdf p.5 =====
第２編　橋梁点検結果
2.1　橋梁点検結果一覧
2.2　橋梁点検結果
1. 橋梁緒元
2. 点検・調査履歴
3. 補修・補強履歴
===== 報告書.pdf p.6 =====
第３編　参考資料
3.1 業務計画書
1. 裏込砕石(RC40) t=20cm
2. 均しｺﾝｸﾘｰﾄ (18-8-25)
===== 報告書.pdf p.7 =====
第４編　打合せ記録簿
"""


def test_outline_hen_bridge(sample, monkeypatch):
    """「第n編」で分ける報告書（本文に「第１編」の見出しがなく目次にだけある。目次は2ページ）、
    「１．業務概要」の下の「１-１」、節の下の「1. 橋梁緒元」…、数字を含む材料の行は見出しにしない。"""
    from kenkon import outline, pdftext, references
    p = sample("bridge")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "橋梁点検" / "参考B"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (BRIDGE_TEXT, []))
    res = references.prepare(p.parent)
    (ref,) = [r for r in res.refs if r.name == "参考B"]
    assert [(c.no, c.title, c.unit, c.first_page) for c in ref.docs[0].chapters] == [
        (1, "橋梁点検概要", "編", 4), (2, "橋梁点検結果", "編", 5), (3, "参考資料", "編", 6), (4, "打合せ記録簿", "編", 7)]
    assert "| 第2編 | 橋梁点検結果 |" in (d / references.INDEX_NAME).read_text(encoding="utf-8")
    res = outline.run(p, ref="橋梁点検/参考B")
    got = [(h.level, h.number, h.title) for h in res.headings]
    assert got[:6] == [(1, "第1編", "橋梁点検概要"), (2, "1.", "業務概要"), (3, "1-1", "業務の目的"), (3, "1-2", "業務概要"),
                       (2, "2.", "実施方針"), (3, "2-1", "業務方針")]
    assert (3, "1.", "橋梁緒元") in got and (3, "3.", "補修・補強履歴") in got
    assert not any("裏込" in t or "均し" in t for _, _, t in got)
    ch1 = (p / "drafts" / "報告書_第1章_橋梁点検概要.md").read_text(encoding="utf-8")
    assert ch1.startswith("# 第1編 橋梁点検概要\n\n## 1. 業務概要\n\n### 1-1 業務の目的")
    words = references.read_words(d / references.WORDS_NAME)
    assert "仮名橋" in words and "仮名跨線橋" in words and "架空市" in words
    assert "中空床版橋" not in words and "宇都宮仮名線橋" not in words and not any(w.startswith("梁") for w in words)
    assert outline._near("新技術等の活用の検討", "新技術の活用の検討") and not outline._near("計画準備", "業務計画書")


SABO_TEXT = """===== 報告書.pdf p.1 =====
砂 防 全 体 計 画 策 定 業 務 委 託
仮名一号沢その９（砂防調査）
仮名一号沢
架空町上田島
報　告　書
===== 報告書.pdf p.2 =====
＜　目　　次　＞
§１．計画準備 ……………………………………
§２．渓流調査 ……………………………………
===== 報告書.pdf p.3 =====
§１．計画準備
１．業務概要
１-１ 業務の目的
　本業務は、仮名一号沢の対策工を検討する。仮名一号沢は架空町にある。人口集中地区、人口集中地区。指定都市、指定都市。
１-２ 業務概要
２．実施方針
２-１ 業務方針
===== 報告書.pdf p.4 =====
§２．渓流調査
１．崩壊地調査
２．流木調査
§３．打ち合わせ記録簿
"""


def test_outline_sabo_section_mark(sample, monkeypatch):
    """「§１．計画準備」で分ける報告書、2行に分かれた表紙の業務名と表紙の業務箇所、
    「第n章 業務内容」の各条の題名を業務内容の項目とする特記仕様書。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第１章 総則\n第１条 適用範囲\n第２章 業務内容\n第１条（計画準備）\n業務計画書を作成する。\n"
        "第２条（渓流調査）\n１ 崩壊地調査\n２ 流木調査\n第３条（設備配置検討）\n第４条（既存資料）\n第３章 成果品等\n第１条（成果品）\n",
        encoding="utf-8")
    d = references.ensure_root(p.parent) / "設計" / "参考S"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (SABO_TEXT, []))
    res = outline.run(p, ref="設計/参考S")
    got = [(h.level, h.number, h.title) for h in res.headings]
    assert got[:4] == [(1, "第1章", "計画準備"), (2, "1.", "業務概要"), (3, "1-1", "業務の目的"), (3, "1-2", "業務概要")]
    assert (2, "1.", "崩壊地調査") in got and (1, "第3章", "打ち合わせ記録簿") in got
    assert outline.work_items(p)[0] == ["計画準備", "渓流調査", "崩壊地調査", "流木調査", "設備配置検討"]
    ol = (p / "drafts" / "報告書_章立て.md").read_text(encoding="utf-8")
    assert "見出しにない業務内容の項目（章・節を足すか、どの章に書くかを決める）：設備配置検討" in ol
    assert "業務内容の項目にない章" not in ol          # 打ち合わせ記録簿は共通の章
    words = references.read_words(d / references.WORDS_NAME)
    assert "砂防全体計画策定業務委託仮名一号沢その９（砂防調査）" in words and "仮名一号沢" in words and "架空町上田島" in words
    assert "人口集中地区" not in words and "指定都市" not in words


def test_reference_divider_chapters_and_caption_spec(sample, tmp_path):
    """章の扉のページ（「１．業 務 概 要」だけのページ）で章に分ける。扉の題名が2行に分かれていればつなぐ。
    特記仕様書の「（業務内容）」が条の前の行にある形と、項目の後の「２ …については、次の事項を…」の説明を読み分ける。"""
    from kenkon import outline, references
    text = ("===== a.pdf p.1 =====\n報告書\n===== a.pdf p.2 =====\n目 次\n§１．業務概要\n§２．整備計画書\n"
            "===== a.pdf p.3 =====\n１．業  務  概  要\n===== a.pdf p.4 =====\n１．業務概要\n1-1．業務の目的\n本業務は整備計画書を作る。\n"
            "2． 実施方針\n2-1．業務方針\n===== a.pdf p.5 =====\n２．電線共同溝整備計画書\n===== a.pdf p.6 =====\n２-１．現地踏査\n"
            "===== a.pdf p.7 =====\n３．一般国道 999 号仮名町電線共同溝\n整備計画について（回答）\n===== a.pdf p.8 =====\n回答の写し\n")
    chs, _ = references.chapters(text)
    assert [(c.no, c.title, c.first_page) for c in chs] == [
        (1, "業務概要", 3), (2, "電線共同溝整備計画書", 5), (3, "一般国道 999 号仮名町電線共同溝整備計画について（回答）", 7)]
    assert outline._mask("一般国道 999 号仮名町電線共同溝", []).startswith("[要確認：今回の路線]")
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n（総 則）\n第１条 本業務は…\n（業務内容）\n第２条 本業務は、整備計画書を作成する。\n"
        "（１） 整備計画書作成\n（２） 敷設計画書作成\n２ 整備計画書の作成については、次の事項を記載するものとする。\n（１）名称\n（２）位置\n"
        "（協議等）\n第３条 協議打合せは…\n（１）業務着手時\n", encoding="utf-8")
    assert outline.work_items(p)[0] == ["整備計画書作成", "敷設計画書作成"]


def test_reference_allowed_words(sample, monkeypatch):
    """_参考報告書/写してよい言葉.txt と技術者名簿の氏名は、写さない言葉の候補にせず、整合チェックでも知らせない。"""
    from kenkon import check, pdftext, references
    p = sample("design")
    projects = p.parent
    root = references.ensure_root(projects)
    (root / references.ALLOWED_NAME).write_text("# 社内\n架空 一郎\n", encoding="utf-8")
    (projects / "技術者名簿.csv").write_text("氏名,資格\n仮名 次郎,技術士\n", encoding="utf-8")
    d = root / "設計" / "参考A"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = REF_TEXT + "\n===== 報告書.pdf p.9 =====\n照査技術者　仮名 次郎\n"
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    references.prepare(projects)
    words = references.read_words(d / references.WORDS_NAME)
    assert "架空 一郎" not in words and "仮名 次郎" not in words and "架空川大橋" in words
    # 写さない言葉.txt に残っていても、写してよい言葉なら知らせない
    (d / references.WORDS_NAME).write_text("架空 一郎\n架空川大橋\n", encoding="utf-8-sig")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_業務概要.md").write_text("# 第1章 業務概要\n\n照査技術者は架空 一郎とする。架空川大橋。\n", encoding="utf-8")
    hits = [f.message for f in check.run(p)[2] if f.kind == "参考報告書の言葉"]
    assert len(hits) == 1 and "架空川大橋" in hits[0]


def test_outline_split_number_and_bullets(sample):
    """「２－１」だけの行の次の行が題名の節、「、」を含む短い節の題名、本文にない節を1つ飛ばした続きの節、
    特記仕様書の「（１）電線共同溝詳細設計」の下の「・設計計画」などの業務内容の項目。"""
    from kenkon import outline
    body = ["===== p.3 =====", "２．設計区間の現況", "２－１ ", "計画路線の位置づけ  ", "本文。", "２－２ 周辺状況",
            "２－３ 管路部、特殊部、地上機器部", "２－５ コスト縮減計画"]
    got = [(h.number, h.title) for h in outline.sections(2, body)]
    assert got == [("2.1", "計画路線の位置づけ"), ("2.2", "周辺状況"), ("2.3", "管路部、特殊部、地上機器部"), ("2.5", "コスト縮減計画")]
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第３条 業務内容\n【設計業務】\n（１） 電線共同溝詳細設計\n   図面で明示した範囲の設計を行う。\n"
        "   ・設計計画\n   ・管路部設計\n   ・平面、縦断線形設計\n第４条 打合せ協議\n・業務着手時\n", encoding="utf-8")
    assert outline.work_items(p)[0] == ["電線共同溝詳細設計", "設計計画", "管路部設計"]


def test_work_items_plain_numbered_spec(sample):
    """「第n条」のない特記仕様書（「３ 業務内容」の下に「○歩道詳細設計」「（１）設計計画」…）の業務内容の項目。"""
    from kenkon import outline
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n１ 定義\n（１）この仕様書は、設計業務委託に適用する。\n２ 業務目的\n本業務は…\n"
        "３ 業務内容\n○歩道詳細設計\n（１）設計計画\n（２）平面設計\n○電線共同溝予備設計\n（１）設計計画\n（２）管路部設計\n"
        "○その他、担当者との打合せによる\n４ 打合せ協議\n（１）業務着手時\n", encoding="utf-8")
    assert outline.work_items(p)[0] == ["歩道詳細設計", "設計計画", "平面設計", "電線共同溝予備設計", "管路部設計"]


ROAD_TEXT = """===== 報告書.pdf p.1 =====
道路概略設計業務委託 仮名線その９(道路調査)
報 告 書
===== 報告書.pdf p.2 =====
§１．設計条件
§２．ルート案選定
第２編　道路概略設計
目　　　　　　次
----------------------------------------- 1-1
----------------------------------------- 2-1
第１編　業務概要
----------------------------------------- 2-9
===== 報告書.pdf p.3 =====
第１編　業務概要
===== 報告書.pdf p.4 =====
１．業務概要
１-１ 業務の目的
２．実施方針
２-１ 設計条件
===== 報告書.pdf p.5 =====
第２編　道路概略設計
§１．設計条件
（１）事業概要
（２）基本条件
3.1土地利用に関する主要な都市計画の決定の方針
§２．ルート案選定
（１）ルート案の検討
（２）ルート案の概要
§３　平面縦断計画
１．平面計画
（１）設計条件
２．縦断設計
"""


def test_outline_hen_with_section_marks(sample, monkeypatch):
    """2段組みで「目　次」がページの途中にある目次、「第n編」の中の「§１．設計条件」の節と、その下の「（１）」か「１．」の項。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考R"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    monkeypatch.setattr(pdftext, "extract", lambda path: (ROAD_TEXT, []))
    res = outline.run(p, ref="設計/参考R")
    got = [(h.level, h.number, h.title) for h in res.headings]
    assert got[0] == (1, "第1編", "業務概要") and (2, "1.", "業務概要") in got and (3, "2-1", "設計条件") in got
    i = got.index((1, "第2編", "道路概略設計"))
    assert got[i + 1:] == [(2, "§1", "設計条件"), (3, "（1）", "事業概要"), (3, "（2）", "基本条件"),
                           (2, "§2", "ルート案選定"), (3, "（1）", "ルート案の検討"), (3, "（2）", "ルート案の概要"),
                           (2, "§3", "平面縦断計画"), (3, "1.", "平面計画"), (3, "2.", "縦断設計")]
    assert outline._tidy("整備計画及 びAB表") == "整備計画及びAB表"


def test_reference_copies_slightly_changed_quote(sample, monkeypatch):
    """特記仕様書の文を少し変えて書いた文（「…を行う。」→「…を行うものである。」）は参考報告書の写しとしない。"""
    from kenkon import ledger, pdftext, references
    p = sample("design")
    d = references.ensure_root(p.parent) / "設計" / "参考Q"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    sentence = "本業務は、仮名線の仮名町地内において、今後の道路計画策定のため、ルート検討を含む道路概略設計を行うものである。"
    monkeypatch.setattr(pdftext, "extract", lambda path: (f"===== 報告書.pdf p.1 =====\n第1章 概要\n{sentence}\n===== 報告書.pdf p.2 =====\n第2章 設計\n", []))
    references.prepare(p.parent)
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text("本業務は、仮名線の仮名町地内において、今後の道路計画策定のため、ルート検討を含む道路概略設計を行う。", encoding="utf-8")
    assert references.copies(p, ledger.load(p), [("drafts/a.md", sentence)]) == []
    (t / "特記仕様書.txt").unlink()
    assert len(references.copies(p, ledger.load(p), [("drafts/a.md", sentence)])) == 1


def test_reference_words_generic_and_fragments():
    """写さない言葉の候補から、一般的な言葉（平面交差点・鋼桁橋・風致地区・年度市など）と、
    長い名前の後ろのかけら（「仮名岡市」の「岡市」）を外す。「水系仮名川」は「仮名川」にする。"""
    from kenkon import references
    text = ("仮名岡市と仮名岡市。平面交差点、平面交差点。起点交差点、起点交差点。鋼桁橋、鋼桁橋。風致地区、風致地区。"
            "令和5年度市、令和5年度市。利根水系仮名川、利根水系仮名川。仮名橋と仮名橋。")
    words = references.candidates(text)
    assert "仮名岡市" in words and "仮名川" in words and "仮名橋" in words
    for w in ("岡市", "平面交差点", "起点交差点", "鋼桁橋", "風致地区", "年度市", "水系仮名川"):
        assert w not in words, w


def test_work_items_circled_numbers(sample):
    """特記仕様書の「（２）道路詳細設計（Ｂ）」の下の「① 設計計画及び施工計画」のような丸数字の項目。"""
    from kenkon import outline
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第３条 業務内容\n（１）道路詳細設計（Ｂ）\n  ① 設計計画及び施工計画\n   ② 現地踏査\n"
        "第４条 赤黄チェックの実施\n① 成果品をとりまとめるにあたって、設計図を確認する。\n", encoding="utf-8")
    assert outline.work_items(p)[0] == ["道路詳細設計（Ｂ）", "設計計画及び施工計画", "現地踏査"]


def test_work_items_katakana_and_changed_spec(sample):
    """「ア．設計計画及び施工計画」のようなカタカナの項目。変更の特記仕様書があればそちらを先に読む。"""
    from kenkon import outline, references
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    spec = "===== {n} p.1 =====\n第３条 業務内容\n（１）道路詳細設計（Ｂ）\n  ア．設計計画及び施工計画\n   イ．現地踏査\n{extra}第４条 赤黄チェックの実施\n"
    (t / "特記仕様書.txt").write_text(spec.format(n="特記仕様書.pdf", extra=""), encoding="utf-8")
    (t / "特記仕様書_変更.txt").write_text(spec.format(n="特記仕様書_変更.pdf", extra="   ウ．路線選定\n"), encoding="utf-8")
    items, name = outline.work_items(p)
    assert name == "特記仕様書_変更.txt" and items == ["道路詳細設計（Ｂ）", "設計計画及び施工計画", "現地踏査", "路線選定"]
    # 本文に見出しのない「第３編」（扉が画像）を1つ飛ばして章に分ける
    text = ("===== a.pdf p.1 =====\n表紙\n===== a.pdf p.2 =====\n第１編　業務概要\n本文\n===== a.pdf p.3 =====\n第２編　現地踏査\n本文\n"
            "===== a.pdf p.4 =====\n函渠の本文\n===== a.pdf p.5 =====\n第４編　数量計算書\n本文\n")
    chs, _ = references.chapters(text)
    assert [(c.no, c.title) for c in chs] == [(1, "業務概要"), (2, "現地踏査"), (4, "数量計算書")]


def test_reference_weir_names_and_station_case():
    """「○○堰」を写さない言葉の候補にする（「砂防堰堤」のかけら・本堰は除く）。見出しの測点は大文字の「NO.」も伏せる。"""
    from kenkon import outline, references
    words = references.candidates("仮名東堰と仮名東堰。透過型砂防堰堤、透過型砂防堰堤。本堰、本堰。管理橋、管理橋。積算地区、積算地区。")
    assert "仮名東堰" in words
    assert not any("砂防堰" in w for w in words) and "本堰" not in words and "管理橋" not in words and "積算地区" not in words
    assert outline._mask("河道諸元（樋門位置NO.93+11.4）", []) == "河道諸元(樋門位置[要確認：今回の測点])"


def test_outline_choose_nearest_reference(sample, monkeypatch):
    """同じ業務区分に参考報告書が多いとき、業務名の種別（「道路詳細設計」など）と特記仕様書の業務内容が近いものを選ぶ。
    業務名に種別がない（「設計業務委託 ○○号その31」）ときは業務内容の大きな項目（「仮名共同溝予備設計」）と比べる。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    root = references.ensure_root(p.parent)
    texts = {
        "樋管": "===== 報告書.pdf p.1 =====\n樋管詳細設計業務委託 仮名川その1\n報告書\n" + "".join(
            f"===== 報告書.pdf p.{i} =====\n第{i - 1}章 樋管の検討{i}\n本文\n" for i in range(2, 12)),
        "道路": "===== 報告書.pdf p.1 =====\n道路詳細設計業務委託 仮名線その2\n報告書\n"
                "===== 報告書.pdf p.2 =====\n第1章 業務概要\n平面縦断設計を行う。\n===== 報告書.pdf p.3 =====\n第2章 道路設計\n",
        "共同溝": "===== 報告書.pdf p.1 =====\n仮名共同溝詳細設計業務委託 仮名線その3\n報告書\n"
                  "===== 報告書.pdf p.2 =====\n第1章 業務概要\n管路部設計を行う。\n===== 報告書.pdf p.3 =====\n第2章 共同溝設計\n",
    }
    for k in texts:
        d = root / "設計" / f"参考_{k}"
        d.mkdir(parents=True)
        (d / "報告書.pdf").write_bytes(k.encode())
    monkeypatch.setattr(pdftext, "extract", lambda path: (texts[Path(path).parent.name.split("_")[1]], []))
    led = ledger.load(p)
    led.data["業務名"] = "道路詳細設計業務委託 仮名線その9"
    (p / "ledger.json").write_text(json.dumps(led.data, ensure_ascii=False), encoding="utf-8")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text("第３条 業務内容\n（１）平面縦断設計\n第４条 疑義\n", encoding="utf-8")
    why: list[str] = []
    r, doc, others = outline.choose(p.parent, "設計", project=p, why=why)
    assert r.name == "参考_道路" and "「道路詳細設計」と「道路詳細設計」" in why[0] and "1/1件" in why[0]
    led.data["業務名"] = "設計業務委託 仮名号その31"
    (p / "ledger.json").write_text(json.dumps(led.data, ensure_ascii=False), encoding="utf-8")
    (t / "特記仕様書.txt").write_text("３ 業務内容\n○仮名共同溝予備設計\n（１）管路部設計\n４ 打合せ協議\n", encoding="utf-8")
    assert outline.choose(p.parent, "設計", project=p)[0].name == "参考_共同溝"
    # 指定がなく今回の業務がわからないときは、これまでどおり章の多いもの
    assert outline.choose(p.parent, "設計")[0].name == "参考_樋管"


def test_outline_plan_from_report_chapter(sample, monkeypatch):
    """参考の業務計画書のファイルがなければ、報告書の中の業務計画書に当たる章（第1112条の記載事項の見出しが多い章）から
    業務計画書のひな形を作る。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考P"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　設計計画\n１．業務概要\n１－１ 業務の目的\n"
            "２．実施方針\n２－１ 基本方針\n３．業務工程\n４．業務組織計画\n５．打合せ計画\n"
            "===== 報告書.pdf p.3 =====\n第２章　護岸設計\n2.1 護岸工法の選定\n2.2 護岸配置計画\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    res = outline.run(p, ref="設計/参考P", doc_kind="業務計画書")
    plan = (p / "drafts" / "業務計画書.md").read_text(encoding="utf-8")
    assert "## 1. 業務概要\n" in plan and "### 1.1 業務の目的" in plan and "## 2. 実施方針" in plan and "## 5. 打合せ計画" in plan
    assert "護岸" not in plan.split("## 6.")[0]
    assert any("業務計画書に当たる章" in n for n in res.notes) and any("「第1章 業務概要」から" in n for n in res.notes)
    # 業務計画書に当たる章がない報告書：指定したときはエラー、指定しないときは同じ業務区分のほかの参考報告書から探す
    assert outline.plan_part([outline.Heading(1, "第1章", "護岸設計", 1), outline.Heading(2, "1.1", "工法", 1)]) == []
    q = d.parent / "参考Q"
    q.mkdir()
    (q / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    other = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　護岸設計\n1.1 護岸工法の選定\n1.2 護岸配置計画\n"
             "1.3 根固工\n===== 報告書.pdf p.3 =====\n第２章　数量計算\n2.1 数量\n2.2 集計\n===== 報告書.pdf p.4 =====\n第３章　照査\n3.1 照査\n3.2 記録\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (other if Path(path).parent.name == "参考Q" else text, []))
    references.prepare(p.parent, force=True)
    with pytest.raises(outline.OutlineError):
        outline.run(p, ref="設計/参考Q", doc_kind="業務計画書", force=True)
    monkeypatch.setattr(outline, "score", lambda project, r, d: (1.0 if r.path.name == "参考Q" else 0.0, ""))
    res = outline.run(p, doc_kind="業務計画書", force=True)
    assert any("業務計画書に当たる章がないので、設計/参考P/報告書.pdf" in n for n in res.notes), res.notes
    assert "## 5. 打合せ計画" in (p / "drafts" / "業務計画書.md").read_text(encoding="utf-8")
    shutil.rmtree(d)
    res = outline.run(p, doc_kind="業務計画書", force=True)   # どの参考報告書にもなければ第1112条の記載事項の標準のひな形
    assert any("標準のひな形" in n for n in res.notes)
    assert "打合せ計画" in (p / "drafts" / "業務計画書.md").read_text(encoding="utf-8")


def test_outline_prefill_from_spec_and_ledger(sample, monkeypatch):
    """ひな形の「業務の目的」「業務概要」「業務項目」「貸与資料」などは、特記仕様書と業務台帳から写して埋める（写すだけ。[要確認] を残す）。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第１条 適用範囲\n本仕様書は本業務に適用する。\n第２条 業務目的\n本業務は、仮名川の河道詳細設計を行い、\n"
        "工事に必要な資料を作成することを目的とする。\n第３条 業務内容\n（１）設計計画\n（２）現地踏査\n第４条 打合せ協議\n", encoding="utf-8")
    d = references.ensure_root(p.parent) / "設計" / "参考F"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 業務の目的\n1.2 業務概要\n1.3 業務項目\n"
            "1.4 貸与資料\n1.5 位置図\n===== 報告書.pdf p.3 =====\n第２章　設計\n2.1 検討\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    led = ledger.load(p)
    led.data["貸与資料"] = ["令和5年度 測量業務委託 仮名川その1"]
    (p / "ledger.json").write_text(json.dumps(led.data, ensure_ascii=False), encoding="utf-8")
    res = outline.run(p, ref="設計/参考F")
    ch1 = next((p / "drafts").glob("報告書_第1章*.md")).read_text(encoding="utf-8")
    assert "## 1.1 業務の目的\n\n本業務は、仮名川の河道詳細設計を行い、工事に必要な資料を作成することを目的とする。（特記仕様書 第2条）" in ch1
    assert "## 1.2 業務概要\n\n〔業務概要〕" in ch1
    from kenkon import plantables
    ov = plantables.overview_markdown(p)
    assert f"| 業務名 | {led.get('業務名')} |" in ov and "| 受注者 | 株式会社ダイミック |" in ov and "令和8年6月1日 から" in ov
    # 業務台帳に業務内容があれば 〔業務項目〕（特記仕様書の項目は確かめる行に出す）、貸与資料は 〔貸与資料〕
    assert "## 1.3 業務項目\n\n〔業務項目〕" in ch1 and "特記仕様書（特記仕様書）の業務内容の項目：設計計画、現地踏査。" in ch1
    assert "## 1.4 貸与資料\n\n〔貸与資料〕" in ch1
    from kenkon import loans, review_plan
    body = review_plan.expand_all(ch1, p)
    assert "| 1 | 道路詳細設計 | 0.8 | km | 2車線 |" in body and "| 2 | 現地踏査 | 1 | 式 |  |" in body
    assert "| 1 | 令和5年度 測量業務委託 仮名川その1 |  |  |  |" in body and "業務台帳の貸与資料から" in body
    loans.write_list(p / "drafts" / loans.LIST_NAME, [loans.Loan("架空の測量成果", "2026-06-03", "電子データ")])
    assert "| 1 | 架空の測量成果 | 電子データ | 令和8年6月3日 |  |" in review_plan.expand_all("〔貸与資料〕", p)
    # 業務台帳に業務内容がなければ、これまでどおり特記仕様書の項目の表
    led2 = ledger.load(p)
    led2.data["業務内容"] = []
    assert "| 1 | 設計計画 | [要確認] | [要確認] |" in "\n".join(outline.prefill("業務項目", p, led2))
    assert "## 1.5 位置図\n\n〔位置図〕" in ch1
    assert res.filled == 5 and any("5節を、特記仕様書と業務台帳から写して埋めました" in n for n in res.notes)
    assert outline.prefill("地形概要", p, led) is None


def test_outline_prefill_schedule_team_place(sample):
    """「業務工程」は〔業務工程表〕、「照査計画」は照査技術者と〔照査計画〕、「担当技術者」は体制の表、「業務場所」は会社の住所。"""
    from kenkon import outline
    p = sample("design")
    led = ledger.load(p)
    led.data["体制"] = {"主任技術者": "建設 太郎", "照査技術者": "照査 花子", "担当技術者": ["担当 一郎"]}
    assert outline.prefill("業務工程", p, led)[0] == "〔業務工程表〕"
    sc = outline.prefill("照査計画", p, led)
    assert "照査技術者（〔照査技術者〕）" in sc[0] and "〔照査計画〕" in sc
    assert outline.prefill("担当技術者", p, led)[0] == "〔業務組織計画〕"
    place = "\n".join(outline.prefill("業務場所", p, led))
    assert "| 住所 | 栃木県宇都宮市御幸ヶ原町81-14 |" in place
    # 〔業務組織計画〕：氏名は業務台帳の体制、資格は技術者名簿（有効期限内）
    from kenkon import plancheck, review_plan, staff
    staff.write_roster(p.parent / staff.ROSTER_NAME, [
        staff.Qual("建設 太郎", "技術士", "建設部門", "", ""),
        staff.Qual("建設太郎", "RCCM", "道路", "", "2020-03-31"),          # 期限切れは出さない
        staff.Qual("照査 花子", "ＲＣＣＭ", "道路", "", "2099-03-31")])
    table = staff.markdown(p, led)
    assert "| 主任技術者 | 建設 太郎 | 技術士（建設部門） |" in table and "RCCM" not in table
    assert "| 照査技術者 | 照査 花子 | ＲＣＣＭ（道路） |" in table
    assert "| 担当技術者 | 担当 一郎 | [要確認：資格（技術者名簿にない）] |" in table
    led.data["体制"]["情報管理責任者"] = "建設 太郎"
    assert "| 情報管理責任者 | 建設 太郎 | 行政情報流出防止対策の責任者（第1136条） |" in staff.markdown(p, led)
    led.data["体制"] = {}
    assert "| 主任技術者 | [要確認：主任技術者（業務台帳の体制）] |" in staff.markdown(p, led)
    # 業務計画書の記載事項の確認では、〔業務組織計画〕 を台帳の氏名の表として見る
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n## 業務組織計画\n\n〔業務組織計画〕\n", encoding="utf-8")
    rows = {r.name: r for r in plancheck.run(p).rows}
    assert rows["業務組織計画の氏名（業務台帳の体制と同じか）"].state == plancheck.FOUND
    assert "〔業務組織計画〕" not in review_plan.expand_all("〔業務組織計画〕", p)


def test_outline_prefill_safety_contact_other(sample):
    """「安全管理」は第1132条の要点、「連絡体制」は発注者・受注者の表、「その他」は第1131条・第1132条・第1136条の事項。"""
    from kenkon import outline
    p = sample("design")
    led = ledger.load(p)
    safety = "\n".join(outline.prefill("安全管理", p, led))
    assert "第1132条" in safety and "事故報告書" in safety and "[要確認：この業務の現地作業に応じた安全対策" in safety
    contact = "\n".join(outline.prefill("連絡体制（緊急時含む）", p, led))
    assert contact.startswith("〔連絡体制〕") and "〔緊急連絡体制〕" in contact
    from kenkon import plantables
    assert "| 受注者 | 株式会社ダイミック | 主任技術者 " in plantables.contact_markdown(p, led)
    assert outline.prefill("その他", p, led)[0] == "〔その他の事項〕"
    from kenkon import plantables
    other = plantables.others_markdown(p, led)
    assert "個人情報の取扱い（第1131条）：[要確認" in other and "行政情報流出防止対策（第1136条）：[要確認" in other
    assert "再委託（第1128条）：[要確認" in other
    led.data["体制"] = dict(led.data.get("体制") or {}, 情報管理責任者="情報 一郎", 個人情報管理責任者="個人 花子")
    other = plantables.others_markdown(p, led)
    assert "管理の責任者は 個人 花子" in other and "情報管理責任者は 情報 一郎" in other


def test_outline_hints_from_input(sample):
    """ひな形の埋められない節に、見出しの言葉が出てくる今回の資料のページを手がかりとしてつける（[要確認] の中。成果品に残らない）。"""
    from kenkon import outline
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    (t / "特記仕様書.txt").write_text("===== 特記仕様書.pdf p.2 =====\n第４条（渓流調査）\n１ 崩壊地調査\n流域内の崩壊地について調査する。\n", encoding="utf-8")
    hs = outline.hints("崩壊地調査", p)
    assert hs == ["特記仕様書 p.2「１崩壊地調査流域内の崩壊地について調査する。」"]
    assert outline.hints("位置図", p) == [] and outline.hints("（1） 崩壊地調査の結果", p) == hs   # 「の」で分けた「崩壊地調査」で探す


def test_progress_report_and_plan_pending(sample):
    """進み具合：章の下書きの [要確認] の残り（多い章）、下書きがなく参考報告書があればひな形のボタンを次に示す。"""
    from kenkon import progress, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    led = ledger.load(p)
    (references.ensure_root(p.parent) / "設計" / "参考A").mkdir(parents=True)
    st = {x.label: x for x in progress.steps(p, led)}
    rep = next(v for k, v in st.items() if k.endswith("（Word）") and "計画書" not in k)
    assert rep.action == "outline" and "参考報告書の章立てからひな形を作れます" in rep.detail
    assert st["業務計画書（Word）"].action == "outline_plan"
    d = p / "drafts"
    d.mkdir()
    (d / "報告書_第1章_概要.md").write_text("# 第1章 概要\n\n本文\n", encoding="utf-8")
    (d / "報告書_第2章_設計.md").write_text("# 第2章 設計\n\n[要確認：a]\n\n[要確認：b]\n", encoding="utf-8")
    (d / "業務計画書.md").write_text("# 業務計画書\n\n[要確認：c]\n", encoding="utf-8")
    st = {x.label: x for x in progress.steps(p, led)}
    rep = next(v for k, v in st.items() if k.endswith("（Word）") and "計画書" not in k)
    assert "2章のうち 1章は書き終わり、[要確認] が 2件 残っています（多い章：第2章 2件）" in rep.detail
    assert "[要確認] 1件" in st["業務計画書（Word）"].detail


def test_reference_merge_split_pdfs(tmp_path, monkeypatch):
    """容量のため分けて入れた「報告書_1.pdf」「報告書_2.pdf」は、順につないで「報告書.pdf」にして読む（元は _分割/ へ）。
    1 から順にそろっていなければつながない。"""
    from pypdf import PdfReader, PdfWriter
    from kenkon import pdftext, references
    d = references.ensure_root(tmp_path) / "設計" / "参考Z"
    d.mkdir(parents=True)

    def pdf(name, n):
        w = PdfWriter()
        for _ in range(n):
            w.add_blank_page(width=100, height=100)
        with (d / name).open("wb") as fp:
            w.write(fp)
    pdf("報告書_1.pdf", 2)
    pdf("報告書_3.pdf", 1)
    assert references.merge_parts(d) == []            # 2 がないのでつながない
    pdf("報告書_2.pdf", 3)
    notes = references.merge_parts(d)
    assert "報告書_1.pdf・報告書_2.pdf・報告書_3.pdf を順につないで 報告書.pdf にしました" in notes[0]
    assert len(PdfReader(str(d / "報告書.pdf")).pages) == 6
    assert [p.name for p in pdftext.sources(d, references.TEXT_DIR)] == ["報告書.pdf"]    # _分割/ は読まない
    assert sorted(p.name for p in (d / pdftext.PARTS_DIR).iterdir()) == ["報告書_1.pdf", "報告書_2.pdf", "報告書_3.pdf"]


def test_outline_binder_chapters(sample, monkeypatch):
    """数量計算書・打合せ記録簿・照査記録簿・参考資料の章は、本文を書かずに建コンナビの成果を綴じる章として示し、
    中に綴じた資料の見出しは使わない。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考B2"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 業務の目的\n"
            "===== 報告書.pdf p.3 =====\n第２章　数量計算書\n2.1 土工\n===== 報告書.pdf p.4 =====\n第３章　打合せ記録簿\n3.1 第1回打合せ\n"
            "===== 報告書.pdf p.5 =====\n第４章　照　　査\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    res = outline.run(p, ref="設計/参考B2")
    files = {f.name: f.read_text(encoding="utf-8") for f in (p / "drafts").glob("報告書_第*章*.md")}
    ch2 = next(v for k, v in files.items() if k.startswith("報告書_第2章"))
    ch3 = next(v for k, v in files.items() if k.startswith("報告書_第3章"))
    ch4 = next(v for k, v in files.items() if k.startswith("報告書_第4章"))
    assert "本文を書かず、数量計算書" in ch2 and "土工" not in ch2
    assert "本文を書かず、打合せ記録簿" in ch3 and "第1回打合せ" not in ch3
    assert "本文を書かず、照査報告書" in ch4
    assert outline.binder("業務概要") is None
    assert any("3章は、本文を書かずに" in n for n in res.notes) and any("見出し 2個" in n for n in res.notes)
    # 報告書をまとめるとき、綴じる成果があるかを知らせる
    from kenkon import report
    shutil.rmtree(p / "output", ignore_errors=True)
    (p / "output").mkdir()
    (p / "output" / "照査報告書.docx").write_bytes(b"x")
    notes = report.run(p).notes
    assert any("第2章" in n and "綴じる成果（数量計算書" in n and "まだありません" in n for n in notes)
    assert any("第3章" in n and "綴じる成果（打合せ記録簿" in n and "まだありません" in n for n in notes)
    assert any("第4章" in n and "綴じる成果があります（照査報告書.docx）" in n for n in notes)


def test_outline_force_moves_old_chapters(sample, monkeypatch):
    """--force で作り直したとき、新しい章立てにない前の章の下書きは drafts/_前のひな形/ に移す（消さない）。"""
    from kenkon import outline, pdftext, references, report
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    (p / "drafts").mkdir()
    (p / "drafts" / "報告書_第3章_前の章.md").write_text("# 第3章 前の章\n\n技術者が書いた本文\n", encoding="utf-8")
    d = references.ensure_root(p.parent) / "設計" / "参考O"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = "===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n===== 報告書.pdf p.3 =====\n第２章　設計\n"
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    outline.run(p, ref="設計/参考O")                     # --force なしでは動かさない
    assert (p / "drafts" / "報告書_第3章_前の章.md").exists()
    res = outline.run(p, ref="設計/参考O", force=True)
    moved = p / "drafts" / outline.OLD_DIR / "報告書_第3章_前の章.md"
    assert moved.exists() and "技術者が書いた本文" in moved.read_text(encoding="utf-8")
    assert [c.no for c in report.chapters(p)] == [1, 2] and any("_前のひな形" in n for n in res.notes)


def test_bridge_report_tables(sample):
    from kenkon import bridgetables, outline, review_plan, thirdparty
    p = sample("bridge")
    led = ledger.load(p)
    # ひな形：橋梁点検の業務では、点検結果の一覧・応急措置・点検調書の節を表の差し込みと綴じる節にする
    assert outline.prefill("橋梁点検結果一覧", p, led)[0] == bridgetables.RESULTS
    assert outline.prefill("応急措置", p, led)[0] == bridgetables.THIRDPARTY
    assert "なし" in outline.prefill("緊急的な対策が必要と判断される損傷", p, led)[0]
    assert "この節は本文を書かず" in outline.prefill("橋梁点検調査資料", p, led)[0]
    assert outline.binder_of("点検調書")[2] == ("output/点検調書_*.xlsx", "output/点検記録様式_*.xlsx")
    assert outline.prefill("応急措置", p, ledger.load(sample("design"))) is None   # 設計業務では差し込まない
    # 区分が確定していなければ [要確認]（区分（案）III は書かない）
    text = review_plan.expand_all(f"## 点検結果\n\n{bridgetables.RESULTS}\n\n## 応急措置\n\n{bridgetables.THIRDPARTY}\n", p)
    row = next(x for x in text.splitlines() if x.startswith("| 1 |"))
    assert "サンプル橋" in row and "町道サンプル線" in row and "24.5m" in row and "昭和53年度" in row
    assert "[要確認：健全性の診断の区分" in row and "III" not in row.replace("[要確認", "")
    assert "区分が確定していない橋：1橋" in text
    assert "[要確認：第三者被害の記録（drafts/第三者被害の記録.csv）がない" in text
    # 技術者が確定し、記録を書くと表になる
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    src = src.replace("  健全性の診断の区分: null\n  確定者: \"\"", "  健全性の診断の区分: III\n  確定者: 点検 太郎")
    (p / "bridge" / "inspection.yaml").write_text(src, encoding="utf-8")
    thirdparty.write_list(p / "drafts" / thirdparty.LIST_NAME, [
        thirdparty.Record("サンプル橋", "2026-10-15", "G1桁端部", "腐食片の浮き", "たたき落とし", "2026-10-15", "浮きなし", "", "不要")])
    text = review_plan.expand_all(f"{bridgetables.RESULTS}\n\n{bridgetables.THIRDPARTY}\n", p)
    row = next(x for x in text.splitlines() if x.startswith("| 1 | サンプル橋 | 町道"))
    assert "| III | II | II→III（上がった） |" in row
    assert "点検した橋：1橋（III 1橋）" in text and "[要確認" not in text
    assert "| 1 | サンプル橋 | G1桁端部 | 腐食片の浮き | たたき落とし | 令和8年10月15日 | 浮きなし | 不要 |" in text
    # 諸元・点検履歴・補修履歴（点検データの「前回点検」と「履歴」）
    assert outline.prefill("1. 橋梁緒元", p, led)[0] == bridgetables.SPECS
    assert outline.prefill("2. 点検・調査履歴", p, led)[0] == bridgetables.INSPECTIONS
    assert outline.prefill("3. 補修・補強履歴", p, led)[0] == bridgetables.REPAIRS
    text = review_plan.expand_all(f"{bridgetables.SPECS}\n\n{bridgetables.INSPECTIONS}\n\n{bridgetables.REPAIRS}\n", p)
    assert "| サンプル橋 | 町道サンプル線 | 架空県架空市 | 昭和53年度 | 24.5m | 7.0m | 鋼単純鈑桁橋 | 河川 | 指定無し | 水道管 |" in text
    assert "| サンプル橋 | 点検 | 令和3年10月20日 | 定期点検（健全性の診断の区分 II） | 前回の点検調書 |" in text
    assert "| サンプル橋 | 補修 | 平成24年度 | 伸縮装置の取替え | 架空の補修工事の記録 |" in text
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    (p / "bridge" / "inspection.yaml").write_text(src.replace("  - {区分: 補修", "  - {区分: 塗装"), encoding="utf-8")
    with pytest.raises(bridge.BridgeError, match="区分は 点検 / 調査 / 補修 / 補強"):
        bridge.load(p / "bridge" / "inspection.yaml")
    (p / "bridge" / "inspection.yaml").write_text(src.replace("履歴:\n  - {区分: 補修", "履歴: []\n#  - {区分: 補修"), encoding="utf-8")
    text = review_plan.expand_all(bridgetables.REPAIRS, p)
    assert "| サンプル橋 | [要確認：補修・補強の履歴" in text
    # 損傷の一覧（状態の記録 様式2）
    assert outline.prefill("損傷状況一覧", p, led)[0] == bridgetables.DAMAGES
    text = review_plan.expand_all(bridgetables.DAMAGES, p)
    assert text.count("| サンプル橋 |") == 5 and "| サンプル橋 | 上部構造 |" in text and "| 進行 |" in text


def test_report_conditions_table(sample):
    from kenkon import conditions, outline, review_plan
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("設計条件の整理", p, led)[0] == "〔設計条件〕"
    assert outline.prefill("調査条件", p, led) is None
    assert "がない。「設計条件の一覧を作る」" in review_plan.expand_all("〔設計条件〕", p)
    C = conditions.Condition
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        C(conditions.CONDITION, "設計速度", "40km/h", "道路構造令 第20条", conditions.SHOWN, "", "2026-06-20"),
        C(conditions.CONDITION, "樋管の函体の土被り", "", "特記仕様書 p.2", conditions.NOT_SHOWN, note="樋管"),
        C(conditions.PROGRAM, "計算プログラム", "（架空の計算ソフト）", "", "", "", "", conditions.NOT_NEEDED),
    ])
    text = review_plan.expand_all("〔設計条件〕\n\n〔設計条件：樋管〕\n", p)
    assert "| 1 | 設計速度 | 40km/h | 道路構造令 第20条 | 承諾 令和8年6月20日 |" in text
    assert "| 2 | 樋管の函体の土被り | [要確認：設定値（技術者が決める）] | 特記仕様書 p.2 | [要確認：承諾（第1209条第1項）] |" in text
    assert "計算プログラム" not in text   # 設計条件の区分だけ
    assert "| 1 | 樋管の函体の土被り |" in text   # 言葉で絞った表
    bp = sample("bridge")
    assert outline.prefill("調査条件", bp, ledger.load(bp))[0] == "〔調査条件〕"
    assert "drafts/調査条件.csv）がない" in review_plan.expand_all("〔調査条件〕", bp)


def test_final_guard_counts_table_placeholders(sample):
    from kenkon import conditions, report
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_設計条件.md").write_text("# 第1章 設計条件\n\n## 1.1 設計条件\n\n〔設計条件〕\n", encoding="utf-8")
    notes = report.check(p, report.chapters(p))
    assert any("表の差し込み" in n and "1件 出ます" in n for n in notes)
    with pytest.raises(report.ReportError, match="表の差し込み.*から 1件"):
        report.run(p, final=True)
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        conditions.Condition(conditions.CONDITION, "設計速度", "40km/h", "道路構造令 第20条", conditions.SHOWN, "", "2026-06-20")])
    assert not any("表の差し込み" in n for n in report.check(p, report.chapters(p)))
    res = report.run(p, final=True)
    assert res.path.is_file()
    # 下書き1つを Word にする（docx）でも同じ
    (p / "drafts" / "メモ.md").write_text("# メモ\n\n〔調査条件〕\n", encoding="utf-8")
    from kenkon import cli
    with pytest.raises(SystemExit, match="下書き表示を外せません"):
        cli.main(["docx", str(p), "drafts/メモ.md", "--final"])
    assert not (p / "output" / "メモ.docx").exists()


def test_progress_counts_table_placeholders(sample):
    import os
    from kenkon import conditions, report
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_設計条件.md").write_text("# 第1章 設計条件\n\n〔設計条件〕\n", encoding="utf-8")
    led = ledger.load(p)
    step = lambda: next(x for x in progress.steps(p, ledger.load(p)) if x.action == "report")  # noqa: E731
    st = step()
    assert "[要確認] が 1件" in st.detail and "うち表の差し込みから 1件" in st.detail
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        conditions.Condition(conditions.CONDITION, "設計速度", "40km/h", "道路構造令 第20条", conditions.SHOWN, "", "2026-06-20")])
    report.run(p)
    assert step().status == progress.DONE
    # Word を作ったあとで表のもとの記録（設計条件の一覧）が新しくなれば作り直す
    later = (p / "output" / f"{report.default_title(led)}.docx").stat().st_mtime + 10
    os.utime(p / "drafts" / conditions.LIST_NAME, (later, later))
    assert step().status == progress.CHECK and "作り直して" in step().detail


def test_basis_table(sample):
    from kenkon import basis, outline, review_plan
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("使用する主な図書及び基準", p, led)[0] == basis.TOKEN
    names = basis.ledger_names(led)
    text = review_plan.expand_all(basis.TOKEN, p)
    assert f"| 1 | {names[0]} |  |  |" in text and "業務台帳の適用基準から" in text
    basis.write_list(p / "drafts" / basis.LIST_NAME, [basis.Standard("架空の設計要領（令和5年3月）", "架空県", "設計計算", approved="2026-06-20")])
    text = review_plan.expand_all(basis.TOKEN, p)
    assert "| 1 | 架空の設計要領（令和5年3月） | 架空県 | 設計計算 |" in text and "drafts/使用する技術基準.csvから" in text
    # 業務計画書の下書きが 〔使用する技術基準〕 なら、一覧の名前は計画書にあるものとして見る
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text(f"# 業務計画書\n\n## 使用する主な図書及び基準\n\n{basis.TOKEN}\n", encoding="utf-8")
    res = basis.run(p)
    assert not any(n.startswith("業務計画書の下書きに名前が見当たらない") for n in res.notes)


def test_deliverables_table(sample):
    from kenkon import delivery, outline, review_plan
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("成果品の内容、部数", p, led)[0] == delivery.TOKEN
    text = review_plan.expand_all(delivery.TOKEN, p)
    assert "| 1 | 報告書 | [要確認：部数（特記仕様書）] |  |" in text and "業務台帳の成果品から" in text
    (p / "output").mkdir(exist_ok=True)
    for name in ("写真台帳.xlsx", "照査報告書.docx"):
        (p / "output" / name).write_bytes(b"x")
    data = dict(led.data, 成果品=["報告書", "現地写真", "照査の記録"])
    tpl = delivery.template(p, data)
    assert "      - output/写真台帳.xlsx" in tpl and "      - output/照査報告書.docx" in tpl   # 写真・照査の言い換え
    (p / "delivery").mkdir(exist_ok=True)
    (p / "delivery" / "成果品.yaml").write_text("成果品:\n  - {名称: 報告書, 部数: 2部, ファイル: [output/報告書.docx]}\n"
                                               "  - {名称: 電子媒体, 部数: 1式, ファイル: [], 備考: CD-R}\n", encoding="utf-8")
    text = review_plan.expand_all(delivery.TOKEN, p)
    assert "| 1 | 報告書 | 2部 |  |" in text and "| 2 | 電子媒体 | 1式 | CD-R |" in text and "[要確認" not in text


def test_meetings_table(sample):
    from kenkon import outline, plancheck, review_plan, schedule
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("打合せ計画", p, led)[0] == schedule.MEETINGS_TOKEN
    text = review_plan.expand_all(schedule.MEETINGS_TOKEN, p)
    assert "| 第1回 | 着手時 | 令和8年6月5日 |" in text and "| 第3回 | 成果品納入時 | 令和9年2月24日 |" in text
    assert "打合せ協議は計3回とし" in text and "工程データ（schedule/工程表.yaml）の打合せから" in text
    (p / "schedule" / "工程表.yaml").unlink()
    text = review_plan.expand_all(schedule.MEETINGS_TOKEN, p)
    assert "| 第2回 | 中間 |  |" in text and "業務台帳の打合せから" in text and "[要確認" not in text
    # 業務計画書の記載事項の確認では、表の回数を台帳の回数として見る
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text(f"# 業務計画書\n\n## 打合せ計画\n\n{schedule.MEETINGS_TOKEN}\n", encoding="utf-8")
    rows = {r.name: r for r in plancheck.run(p).rows}
    assert rows["打合せの回数（業務台帳と同じか）"].state == plancheck.FOUND


def test_tables_preview(sample):
    from kenkon import tables
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_概要.md").write_text("# 第1章 概要\n\n〔業務項目〕\n\n〔設計条件：樋管〕\n", encoding="utf-8")
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n〔業務項目〕\n\n〔打合せ計画〕\n", encoding="utf-8")
    res = tables.run(p)
    by = {u.token: u for u in res.uses}
    assert list(by) == ["〔業務項目〕", "〔打合せ計画〕", "〔設計条件：樋管〕"]
    assert set(by["〔業務項目〕"].files) == {"drafts/業務計画書.md", "drafts/報告書_第1章_概要.md"} and by["〔業務項目〕"].pending == 0
    assert by["〔設計条件：樋管〕"].pending == 1 and "設計条件の一覧" in by["〔設計条件：樋管〕"].source
    avail = [t for t, _, _ in res.available]
    assert "〔使用する技術基準〕" in avail and "〔設計条件〕" not in avail and "〔橋梁点検結果一覧〕" not in avail   # 設計業務には橋の印を出さない
    text = res.path.read_text(encoding="utf-8")
    assert text.startswith("# 表の差し込みの確認") and "| 1 | 道路詳細設計 | 0.8 | km | 2車線 |" in text
    from kenkon import delivery
    assert "表の差し込みの確認" not in delivery.template(p, ledger.load(p).data)   # 成果品の候補にしない


def test_env_report_tables(sample):
    from kenkon import envplan, envtables, outline, review_plan, sensitive
    p = sample("env")
    led = ledger.load(p)
    assert outline.prefill("確認種一覧", p, led)[0] == envtables.SPECIES
    assert outline.prefill("重要種", p, led)[0] == envtables.IMPORTANT
    assert outline.prefill("調査計画", p, led)[0] == envtables.PLAN
    assert outline.prefill("確認種一覧", p, ledger.load(sample("design"))) is None
    text = review_plan.expand_all("\n\n".join(envtables.TOKENS), p)
    assert "| 1 | 魚類 | オイカワ | Opsariichthys platypus | 春季・夏季 |  |" in text   # 表記ゆれ（おいかわ）をそろえる
    assert "| 4 | 底生動物 | サンプルトンボ |" in text and "| 3 | 魚類 | ホトケドジョウ | Lefua echigonia | 夏季 | ○ |" in text
    assert "| 魚類 | 1 | 3 | 1 | 3 |" in text and "| 合計 | 1 | 4 | 1 | 4 |" in text
    assert "| 1 | 魚類 | ホトケドジョウ | Lefua echigonia | 夏季 | 絶滅危惧ⅠB類 | 絶滅危惧Ⅱ類 |  |" in text
    assert "St.2" not in text   # 重要種の確認地点を出さない
    assert "drafts/調査計画.csv）がない" in text
    envplan.write_plan(p / "drafts" / envplan.LIST_NAME, [envplan.Plan("魚類", "夏季", "2026-07-01", "2026-07-31", "St.1、St.2", "投網・タモ網",
                                                                       "各地点1日", "2026-07-15")])
    text = review_plan.expand_all(envtables.PLAN, p)
    assert "| 魚類 | 夏季 | 令和8年7月1日〜令和8年7月31日 | St.1、St.2 | 投網・タモ網 | 各地点1日 | 令和8年7月15日 |" in text
    # 重要種の一覧の表を公開版に入れても、位置の手がかりは出ない
    (p / "drafts" / "報告書_第3章_公開.md").write_text("# 第3章\n\n" + review_plan.expand_all(envtables.IMPORTANT, p), encoding="utf-8")
    assert not sensitive.run(p).public_hits


def test_quantity_summary_table(sample, tmp_path):
    from kenkon import outline, quantity, review_plan
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("工事数量総括表", p, led)[0] == quantity.TOKEN
    assert outline.prefill("数量計算書", p, led) is None or quantity.TOKEN not in outline.prefill("数量計算書", p, led)[0]
    text = review_plan.expand_all(quantity.TOKEN, p)
    # Excel の数量集計表と同じ値（プログラムで集計）
    sections, rows, _ = quantity.summarize([(y.name, quantity.load(y)[1]) for y in sorted((p / "quantities").glob("*.yaml"))])
    for r in rows:
        assert f"| {r['種別']} | {r['規格']} | {r['単位']} |" in text and quantity._num(r["合計"], r["桁"]) + " |" in text
    assert "| 第1工区 | 第2工区 | 合計 |" in text and "[要確認" not in text
    empty = tmp_path / "空"
    (empty / "quantities").mkdir(parents=True)
    assert "数量計算データ（quantities/*.yaml）がない" in quantity.summary_markdown(empty)


def test_record_tables(sample):
    import csv as _csv
    from kenkon import liaison, meeting_items, outline, recordtables, review_plan
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("協議事項", p, led)[0] == recordtables.ITEMS
    assert outline.prefill("関係機関との協議", p, led)[0] == recordtables.LIAISON
    assert outline.prefill("関係機関協議資料", p, led) is None   # 資料は本文の表にしない
    text = review_plan.expand_all(f"{recordtables.ITEMS}\n\n{recordtables.LIAISON}", p)
    assert "協議事項一覧.csv）がない" in text and "関係者との協議.csv）がない" in text
    (p / "drafts").mkdir(exist_ok=True)
    meeting_items.write_list(p / "drafts" / meeting_items.LIST_NAME, [
        meeting_items.Item("第1回打合せ", "1", "2026-06-05", "指示", "擁壁の形式を比較する", "比較表を提出する", "済", "第4章に反映", "2026-07-01"),
        meeting_items.Item("第1回打合せ", "2", "2026-06-05", "協議", "設計速度の確認", "", "", "")])
    with (p / "drafts" / liaison.LIST_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        w = _csv.writer(f)
        w.writerow(liaison.COLUMNS)
        w.writerow(["2026-07-10", "架空河川事務所", liaison.RECEIVED, "占用の条件", "2026-07-11", "", "条件を設計に反映する", "", ""])
    text = review_plan.expand_all(f"{recordtables.ITEMS}\n\n{recordtables.LIAISON}", p)
    assert "| 第1回打合せ | 1 | 令和8年6月5日 | 指示 | 擁壁の形式を比較する | 比較表を提出する | 済 | 第4章に反映 |" in text
    assert "| 第1回打合せ | 2 | 令和8年6月5日 | 協議 | 設計速度の確認 |  | [要確認：対応状況（技術者が書く）] |  |" in text
    assert "| 1 | 令和8年7月10日 | 架空河川事務所 | 交渉を受けた | 占用の条件 | 令和8年7月11日 | 条件を設計に反映する |" in text


def test_outline_chapter_without_sections_gets_table(sample, monkeypatch):
    """節のない章でも、題名が表の差し込みに当たれば印を入れる（その他の章の文は入れない）。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "設計" / "参考T"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 業務の目的\n"
            "===== 報告書.pdf p.3 =====\n第２章　設計条件\n===== 報告書.pdf p.4 =====\n第３章　その他\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    outline.run(p, ref="設計/参考T")
    files = {f.name: f.read_text(encoding="utf-8") for f in (p / "drafts").glob("報告書_第*章*.md")}
    ch2 = next(v for k, v in files.items() if k.startswith("報告書_第2章"))
    ch3 = next(v for k, v in files.items() if k.startswith("報告書_第3章"))
    assert "〔設計条件〕" in ch2
    assert "第1131条" not in ch3 and "この章の本文を" in ch3


def test_leftover_tokens(sample):
    from kenkon import report, review_plan, tables
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_概要.md").write_text("# 第1章 概要\n\n〔業務名〕の概要。\n\n〔設計条件書〕\n\n〔業務項目〕\n", encoding="utf-8")
    assert review_plan.leftover(review_plan.render((p / "drafts" / "報告書_第1章_概要.md").read_text(encoding="utf-8"), p)) == ["〔設計条件書〕"]
    assert any("置き換わらない印があります：〔設計条件書〕" in n for n in report.check(p, report.chapters(p)))
    with pytest.raises(report.ReportError, match="置き換わらない印.*〔設計条件書〕"):
        report.run(p, final=True)
    res = tables.run(p)
    assert res.unknown == {"〔設計条件書〕": ["drafts/報告書_第1章_概要.md"]}
    assert "## 置き換わらない印" in res.path.read_text(encoding="utf-8")


def test_delivery_finds_leftover_tokens(sample):
    from kenkon import delivery
    from kenkon.docx_writer import markdown_to_docx
    p = sample("design")
    (p / "output").mkdir(exist_ok=True)
    markdown_to_docx("# 報告書\n\n〔設計条件書〕\n", p / "output" / "報告書.docx", ledger=ledger.load(p), title="報告書", draft=False)
    probs = delivery.check_file(p, "output/報告書.docx")
    assert any("置き換わっていない印が残っています：〔設計条件書〕" in x for x in probs)
    markdown_to_docx("# 報告書\n\n本文\n", p / "output" / "報告書2.docx", ledger=ledger.load(p), title="報告書", draft=False)
    assert not any("印" in x for x in delivery.check_file(p, "output/報告書2.docx"))


def test_check_finds_leftover_tokens(sample):
    from kenkon import check
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_概要.md").write_text("# 第1章 概要\n\n〔業務名〕の概要。\n\n〔設計条件書〕\n\n〔設計条件〕\n", encoding="utf-8")
    _, _, findings = check.run(p)
    hit = [f for f in findings if f.kind == "置き換わらない印"]
    assert len(hit) == 1 and "〔設計条件書〕" in hit[0].message and hit[0].line == 5


def test_completion_report_freshness(sample):
    import os
    from kenkon import completion, conditions, report
    p = sample("design")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第1章_設計条件.md").write_text("# 第1章 設計条件\n\n〔設計条件〕\n", encoding="utf-8")
    row = lambda: {r.name: r for r in completion.run(p).rows}["報告書（章の下書きと表の記録）"]  # noqa: E731
    assert row().state == completion.ACTION and "まだありません" in row().detail
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        conditions.Condition(conditions.CONDITION, "設計速度", "40km/h", "道路構造令", conditions.SHOWN, "", "2026-06-20")])
    out = report.run(p).path
    assert row().state == completion.READY
    later = out.stat().st_mtime + 10
    os.utime(p / "drafts" / conditions.LIST_NAME, (later, later))
    assert row().state == completion.ACTION and "drafts/設計条件.csv" in row().detail


def test_articles_table(sample):
    from kenkon import outline, plancheck, review_plan, roadwork
    p = sample("design")
    led = ledger.load(p)
    pf = outline.prefill("実施方針", p, led)
    assert pf[0] == roadwork.TOKEN and any("何を・どの基準で・どう進めるか" in x for x in pf)
    e = sample("env")
    assert outline.prefill("実施方針", e, ledger.load(e)) is None   # 当たる調査種別がない
    text = review_plan.expand_all(roadwork.TOKEN, p)
    assert "| 道路詳細設計 | 道路詳細設計 | 道路編 第6408条 第2項 | 設計計画、現地踏査、平面・縦断設計" in text
    assert "| 擁壁工詳細設計 | 一般構造物詳細設計 | 道路編 第6424条 第2項 |" in text and "上の表のほかの業務内容：現地踏査" in text
    # 業務計画書の記載事項の確認では、表の条と項目を計画書にあるものとして見る
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text(f"# 業務計画書\n\n## 2 実施方針\n\n{roadwork.TOKEN}\n", encoding="utf-8")
    rows = [r for r in plancheck.run(p).rows if r.group == plancheck.KIND_GROUP]
    assert rows and all(r.state == plancheck.FOUND for r in rows)


def test_docx_table_header_repeats(tmp_path):
    from docx import Document
    from docx.oxml.ns import qn
    from kenkon.docx_writer import markdown_to_docx
    md = "# 表\n\n| " + " | ".join(f"列{i}" for i in range(8)) + " |\n|" + "---|" * 8 + "\n" + \
         "".join("| " + " | ".join(str(r * 10 + c) for c in range(8)) + " |\n" for r in range(60))
    doc = Document(markdown_to_docx(md, tmp_path / "t.docx", draft=False))
    t = doc.tables[-1]
    assert t.rows[0]._tr.trPr.find(qn("w:tblHeader")) is not None          # 見出しの行を繰り返す
    assert all(r._tr.trPr.find(qn("w:cantSplit")) is not None for r in t.rows)
    assert t.rows[1]._tr.trPr.find(qn("w:tblHeader")) is None
    assert t.cell(0, 0).paragraphs[0].runs[-1].font.size.pt == 8            # 列の多い表は小さめ


def test_outline_lists_sibling_reference_headings(sample, monkeypatch):
    """同じ種別のもう1つの参考報告書にあって、今回の章立てにない章・節を章立ての最後に並べる。"""
    from kenkon import outline, pdftext, references
    p = sample("design")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    root = references.ensure_root(p.parent)
    texts = {
        "道路詳細設計_サンプル1": ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 業務の目的\n"
                             "===== 報告書.pdf p.3 =====\n第２章　道路設計\n2.1 平面線形\n===== 報告書.pdf p.4 =====\n第３章　打合せ記録簿\n"),
        "道路詳細設計_サンプル2": ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 業務の目的\n"
                             "1.2 受託者：株式会社ダイミック\n===== 報告書.pdf p.3 =====\n第２章　道路設計\n2.1 平面線形\n2.2 交差点設計\n"
                             "===== 報告書.pdf p.4 =====\n第３章　土質調査\n3.1 調査方法\n===== 報告書.pdf p.5 =====\n第４章　打合せ簿\n"),
        "樋管詳細設計_サンプル1": ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　業務概要\n1.1 樋管の諸元\n"),
    }
    for name in texts:
        d = root / "設計" / name
        d.mkdir(parents=True)
        (d / "報告書.pdf").write_bytes(name.encode())
    monkeypatch.setattr(pdftext, "extract", lambda path: (texts[path.parent.name], []))
    res = outline.run(p, ref="設計/道路詳細設計_サンプル1")
    text = (p / "drafts" / outline.OUTLINE).read_text(encoding="utf-8")
    part = text.split("## もう1つの参考報告書（設計/道路詳細設計_サンプル2/報告書.pdf）")[1]
    assert "- 第2章 道路設計 の 2.2 交差点設計" in part and "- 第3章 土質調査" in part and "第3章 土質調査 の 3.1 調査方法" in part
    assert "受託者" not in part and "打合せ簿" not in part and "樋管" not in part and "平面線形" not in part
    assert any("もう1つの参考報告書" in n for n in res.notes)


def test_table_tokens_document_lists_all():
    from kenkon import hikari, tables
    text = (ROOT / "standards" / "company" / "表の差し込みの印.md").read_text(encoding="utf-8")
    for t, *_ in tables.CATALOG:
        assert f"| {t} |" in text, f"{t} を standards/company/表の差し込みの印.md に書く"
    assert "standards/company/表の差し込みの印.md" in dict(hikari.STANDARD_FILES)


def test_bridge_tables_per_bridge(sample):
    from kenkon import review_plan
    p = sample("bridge")
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    (p / "bridge" / "second.yaml").write_text(src.replace("橋梁名: サンプル橋", "橋梁名: 第二サンプル橋").replace("橋長: 24.5m", "橋長: 12.0m"),
                                               encoding="utf-8")
    both = review_plan.expand_all("〔橋梁諸元〕", p)
    assert "| サンプル橋 |" in both and "| 第二サンプル橋 |" in both
    one = review_plan.expand_all("〔橋梁諸元：第二サンプル橋〕", p)
    assert "| 第二サンプル橋 |" in one and "| サンプル橋 |" not in one and "12.0m" in one
    assert "| 第二サンプル橋 |" in review_plan.expand_all("〔損傷一覧：第二サンプル橋〕", p)
    assert "橋梁名「架空橋」の点検データ" in review_plan.expand_all("〔点検・調査履歴：架空橋〕", p)
    assert "「架空橋」の記録がない" in review_plan.expand_all("〔第三者被害の記録：架空橋〕", p) or \
        "第三者被害の記録（drafts/第三者被害の記録.csv）がない" in review_plan.expand_all("〔第三者被害の記録：架空橋〕", p)
    assert not review_plan.leftover(review_plan.expand_all("〔橋梁点検結果一覧：第二サンプル橋〕", p))


def test_equipment_table(sample):
    import csv as _csv
    from kenkon import conditions, infosec, outline, review_plan
    from kenkon.plantables import EQUIPMENT
    p = sample("design")
    led = ledger.load(p)
    assert outline.prefill("使用する主な機器", p, led)[0] == EQUIPMENT
    assert "機器の一覧 drafts/情報管理_機器.csv" in review_plan.expand_all(EQUIPMENT, p)
    (p / "drafts").mkdir(exist_ok=True)
    with (p / "drafts" / infosec.DEVICE_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        w = _csv.writer(f)
        w.writerow(infosec.DEVICE_COLUMNS)
        w.writerow(["業務用ノートPC 1", "パソコン", "担当 一郎", "暗号化・ウイルス対策", "2026-06-01", "", ""])
    conditions.write_list(p / "drafts" / conditions.LIST_NAME, [
        conditions.Condition(conditions.PROGRAM, "擁壁の安定計算", "架空の計算ソフト Ver.1", record=conditions.NOT_NEEDED),
        conditions.Condition(conditions.CONDITION, "設計速度", "40km/h")])
    text = review_plan.expand_all(EQUIPMENT, p)
    assert "| パソコン・記録媒体 | 業務用ノートPC 1 | パソコン | 暗号化・ウイルス対策 |" in text
    assert "| 計算プログラム | 架空の計算ソフト Ver.1 | 擁壁の安定計算 |" in text and "設計速度" not in text


def test_quality_plan_prefill(sample):
    from kenkon import outline
    p = sample("design")
    led = ledger.load(p)
    pf = outline.prefill("成果品の品質を確保するための計画", p, led)
    assert "〔照査計画〕" in pf and any("主任技術者が業務の技術上の管理を行い" in x and "第1107条・第1108条" in x for x in pf)
    assert outline.prefill("品質", p, led) is None


def test_outline_repeats_bridge_sections(sample, monkeypatch):
    """複数の橋を点検する業務では、橋ごとの節（諸元・履歴・損傷など）を橋の数だけ繰り返し、印に橋梁名をつける。"""
    from kenkon import outline, pdftext, references, review_plan
    p = sample("bridge")
    src = (p / "bridge" / "inspection.yaml").read_text(encoding="utf-8")
    (p / "bridge" / "second.yaml").write_text(src.replace("橋梁名: サンプル橋", "橋梁名: 第二サンプル橋"), encoding="utf-8")
    shutil.rmtree(p / "drafts", ignore_errors=True)
    d = references.ensure_root(p.parent) / "橋梁点検" / "参考P"
    d.mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = ("===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n第１章　橋梁点検結果\n1.1 橋梁点検結果一覧\n"
            "===== 報告書.pdf p.3 =====\n1.2 橋梁点検結果\n（１）橋梁諸元\n（２）点検・調査履歴\n（３）応急措置\n1.3 点検調書\n"
            "===== 報告書.pdf p.4 =====\n第２章　参考資料\n2.1 業務計画書\n")
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    res = outline.run(p, ref="橋梁点検/参考P")
    ch1 = next((p / "drafts").glob("報告書_第1章*.md")).read_text(encoding="utf-8")
    assert ch1.count("〔橋梁点検結果一覧〕") == 1                                   # 全橋の一覧は1つ
    assert "〔橋梁諸元：サンプル橋〕" in ch1 and "〔橋梁諸元：第二サンプル橋〕" in ch1 and "〔橋梁諸元〕" not in ch1
    assert "〔第三者被害の記録：第二サンプル橋〕" in ch1
    assert any("橋の数だけ繰り返し" in n for n in res.notes)
    body = review_plan.expand_all(ch1, p)
    assert not review_plan.leftover(body)


def test_sitework_table(sample):
    import csv as _csv
    from kenkon import outline, recordtables, review_plan, sitework
    p = sample("design")
    led = ledger.load(p)
    assert recordtables.SITEWORK in outline.prefill("安全管理", p, led)
    assert "現地作業.csv。「現地作業の管理表を作る」で作る" in review_plan.expand_all(recordtables.SITEWORK, p)
    (p / "drafts").mkdir(exist_ok=True)
    with (p / "drafts" / sitework.WORK_NAME).open("w", encoding="utf-8-sig", newline="") as f:
        w = _csv.writer(f)
        w.writerow(sitework.WORK_COLUMNS)
        w.writerow(["2026-06-20", "9:00", "16:00", "No.0〜No.10", "現地踏査", "担当 一郎、担当 二郎", "有", "2026-06-15", ""])
        w.writerow(["2026-06-22", "19:00", "22:00", "交差点部", "交通量の確認", "担当 一郎", "無", "", ""])
    text = review_plan.expand_all(recordtables.SITEWORK, p)
    assert "| 令和8年6月20日 | 09:00〜16:00 | No.0〜No.10 | 現地踏査 | 2名 | 有 | 休日等（土曜日） |" in text
    assert "| 令和8年6月22日 | 19:00〜22:00 | 交差点部 | 交通量の確認 | 1名 | 無 | 夜間 |" in text


def test_scan_spaced_headings_and_masks():
    """「1 業務の目的」（点のない番号）の見出し、日付の見出しを伏せる、協議相手の「○○氏」・契約番号を写さない言葉の候補にする。"""
    from kenkon import outline, references
    body = ["===== p.3 =====", "第2章 環境調査", "1 作業計画", "1-1 現地踏査", "本文。", "2 現地調査実施概要",
            "2-1 実施日", "3 月中に実施予定", "2-2 結果概要", "3 オオタカ調査", "3-1 調査項目"]
    heads, _ = outline.scan(2, body)
    assert [(h.number, h.title) for h in heads] == [("1.", "作業計画"), ("1-1", "現地踏査"), ("2.", "現地調査実施概要"),
                                                    ("2-1", "実施日"), ("2-2", "結果概要"), ("3.", "オオタカ調査"), ("3-1", "調査項目")]
    # 「１．」の形の見出しがある章では、「1 直線」のような表の行を見出しにしない
    heads, _ = outline.scan(3, ["第3章 線形", "1. 線形計画", "1 直線", "2 円曲線", "2. 縦断計画"])
    assert [h.title for h in heads] == ["線形計画", "縦断計画"]
    assert outline._mask("令和8年9月25日", []) == "[要確認：今回の日付]"
    text = "契約番号 207-012345\n協議には山田氏、川上氏が出席した。\n主要地方道大田原氏\n家線\n"
    got = references.candidates(text, "契約番号 207-012345\n令和7年度 環境調査業務委託\n", [])
    assert "207-012345" in got and "山田" in got and "川上" in got and "大田原" not in got


def test_hen_with_subnumbers_and_bare_section_marks():
    """「第2-1編 線形計算書（上部工）」「第2-2編 …（下部工）」は1つの編、「§１．」だけの行は次の行を題名にする。一般的な「○○橋」は候補にしない。"""
    from kenkon import outline, references
    pg = [(1, ["表紙"]), (2, ["第１編 設計概要"]), (3, ["本文"]), (4, ["第2-1編 線形計算書（上部工）"]), (5, ["本文"]),
          (6, ["第2-2編 線形計算書（下部工）"]), (7, ["本文"]), (8, ["第３編 上部工設計計算書"]), (9, ["本文"])]
    heads = references._headings(pg, references._HEN)
    assert [(h[2], h[3]) for h in heads] == [(1, "設計概要"), (2, "線形計算書"), (3, "上部工設計計算書")]
    secs, _ = outline.scan(2, ["第2編 線形計算書", "§１．", "大座標", "本文", "§２． ラインの設定"])
    assert [(h.number, h.title) for h in secs] == [("§1", "大座標"), ("§2", "ラインの設定")]
    got = references.candidates("新柳原橋の架設後橋と斜角橋、上部工橋は新柳原橋である。足利市市", "", [])
    assert "新柳原橋" in got and not {"架設後橋", "斜角橋", "上部工橋", "足利市市"} & set(got)


def test_chapter_one_only_in_toc_and_core_near():
    """第１章の見出しが目次にだけあるときは補う。業務内容の「下部工詳細設計」は見出しの「下部工設計計算書」と近い。
    写してよい氏名の名から始まるかけら（「一之那珂川」）は候補にしない。"""
    from kenkon import outline, references
    pg = [(1, ["表紙"]), (2, ["目次", "第１章　設計概要書 …… 1-", "第２章　設計計画 …… 2-", "第３章　線形計算書 …… 3-"]),
          (3, ["１．業務概要", "本文"]), (4, ["第２章　設計計画"]), (5, ["本文"]), (6, ["第３章　線形計算書"])]
    heads = references._hen(pg, references._CHAPTER)
    assert [(h[2], h[3]) for h in heads] == [(1, "設計概要書"), (2, "設計計画"), (3, "線形計算書")]
    assert outline._near("下部工詳細設計", "下部工設計計算書") and not outline._near("橋梁詳細設計", "上部工設計計算書")
    got = references.candidates("江田 一之那珂川警察署。久那川橋と久那川橋。農道橋。", "", ["江田 一之"])
    assert "一之那珂川" not in got and "農道橋" not in got and "久那川橋" in got
    got = references.candidates("主要地方道宇都宮今市線と主要地方道宇都宮今市線。", "", [])
    assert not any(w.startswith("方道") for w in got)   # 「地方道」のかけら


def test_toc_dotted_continuation_and_numbered_chapter_sections():
    """題名が画像で点線だけ残った目次の続きのページは目次とみなす。「１．業務概要」の下に「１-１…」があり、
    「２．位置図」以下に項がない章も「１．」を節・「１-１」を項にする。読点を含む見出し（20文字まで）も章にする。"""
    from kenkon import outline, references
    dots = ["………………………… -"] * 8 + ["概算工事費……… -", "5.", "130"]
    pg = [(1, ["表紙"]), (2, ["＜目次＞", "第１章 業務概要 …… 1", "第２章 計画 …… 2"]), (3, dots + ["第９章　施工計画"]),
          (4, ["第１章 業務概要"]), (5, ["本文"]), (6, ["第２章 付替用、管理用及び工事用道路計画"]), (7, ["本文"])]
    assert 3 in references._toc_pages(pg)
    assert [(h[2], h[3]) for h in references._hen(pg, references._CHAPTER)] == [(1, "業務概要"), (2, "付替用、管理用及び工事用道路計画")]
    body = ["第1章 業務概要", "１．業務概要", "１-１ 業務の目的", "１-２ 業務概要", "２．位置図", "３．業務のフローチャート", "４．業務工程"]
    heads, _ = outline.scan(1, body)
    assert [(h.number, h.title) for h in heads] == [("1.", "業務概要"), ("1-1", "業務の目的"), ("1-2", "業務概要"),
                                                    ("2.", "位置図"), ("3.", "業務のフローチャート"), ("4.", "業務工程")]


def test_work_items_article_with_no(sample):
    """「第３条（業務の内容）」の「１）砂防堰堤 １基」も業務内容の項目として読む。"""
    from kenkon import outline
    p = sample("design")
    t = p / "input" / "_text"
    t.mkdir(parents=True, exist_ok=True)
    for f in t.glob("*特記*.txt"):
        f.unlink()
    (t / "特記仕様書.txt").write_text("第３条（業務の内容）\n業務の内容は次のとおりとする。\n １ 設計内容\n１）砂防堰堤 １基\n"
                                      "２）付替用道路 １箇所\n第４条（疑義）\n", encoding="utf-8")
    assert outline.work_items(p)[0] == ["砂防堰堤", "付替用道路"]


def test_two_line_section_title_and_generic_crossings():
    """「２－１ 計画路線の」「位置づけ」のように2行に分かれた節の題名をつなぐ。「T字交差点」「一丁目交差点」は候補にしない。"""
    import re
    from kenkon import outline, references
    heads, _ = outline.scan(2, ["２．設計区間の現況", "２－１ 計画 路線の", "位置づけ ", "本文。", "２－２ 周辺状況"])
    assert [re.sub(r"\s", "", h.title) for h in heads] == ["計画路線の位置づけ", "周辺状況"]
    got = references.candidates("No.4付近T字交差点、T字交差点、しらさぎ一丁目交差点、一丁目交差点。", "", [])
    assert "字交差点" not in got and "一丁目交差点" not in got


def test_marked_dash_items_and_numbered_title():
    """「§１ 業務概要及び適用基準」の下の「１-１ 業務の目的」を項にし、「§２ ２次選定…」も節にする。"""
    from kenkon import outline, references
    body = ["§１ 業務概要及び適用基準", "１-１ 業務の目的", "本文。", "１ - ２ 業務概要", "本文。",
            "§２　２次選定及び実施案の選定", "本文。", "§３ 概算工費"]
    heads, _ = outline.scan(3, body)
    assert [(h.level, h.number, h.title) for h in heads][:4] == [
        (2, "§1", "業務概要及び適用基準"), (3, "1-1", "業務の目的"), (3, "1-2", "業務概要"), (2, "§2", "２次選定及び実施案の選定")]
    assert references._SECTION_MARK.match("§２　２次選定").group("title") == "２次選定"
    for w in ("部現橋", "歩道単独橋", "設橋", "号線交差点", "合成橋", "事業六美町", "北部土地区"):
        assert references._GENERIC.search(w), w


def test_score_uses_reference_folder_name(tmp_path):
    """表紙の業務名に工種がない参考報告書（「予備設計業務委託 ○○線その22」）は、参考業務の名前の種別とも比べる。"""
    from types import SimpleNamespace
    from kenkon import outline, references
    proj = tmp_path / "R1_試し"
    proj.mkdir()
    (proj / "ledger.json").write_text('{"業務番号": "1", "業務名": "道路予備設計業務委託 試行線その1", "業務区分": "設計"}', encoding="utf-8")
    ref = tmp_path / "_参考報告書" / "設計" / "道路予備設計_サンプル1"
    (ref / references.TEXT_DIR).mkdir(parents=True)
    (ref / references.TEXT_DIR / "報告書.txt").write_text("===== 報告書.pdf p.1 =====\n予備設計業務委託 試験線その22\n", encoding="utf-8")
    pt, why = outline.score(proj, SimpleNamespace(path=ref), SimpleNamespace(pdf=ref / "報告書.pdf"))
    assert pt >= 2 and "道路予備設計」と「道路予備設計" in why


def test_toc_binders_adds_bound_chapters_only_in_toc(tmp_path):
    """目次にあって PDF に入っていない後ろの綴じる章（「第５編 打合せ記録簿」）を足す。中身のわからない章は足さない。"""
    from types import SimpleNamespace
    from kenkon import outline, references
    ref = tmp_path / "道路予備設計_サンプル1"
    (ref / references.TEXT_DIR).mkdir(parents=True)
    toc = ["目　次", "第１編 設計概要------------1-1", "第２編 道路予備設計--------2-1",
           "第３編 打合せ記録簿--------3-1", "第４編 照査記録------------4-1", "第５編 付図--------5-1"]
    text = "===== 報告書.pdf p.1 =====\n" + "\n".join(toc) + "\n===== 報告書.pdf p.2 =====\n第１編 設計概要\n本文。\n"
    (ref / references.TEXT_DIR / "報告書.txt").write_text(text, encoding="utf-8")
    doc = SimpleNamespace(pdf=ref / "報告書.pdf", chapters=[references.Chapter(1, "設計概要", 2, 2, "", "編"),
                                                            references.Chapter(2, "道路予備設計", 3, 3, "", "編")])
    got = outline.toc_binders(SimpleNamespace(path=ref), doc)
    assert [(c.no, c.title, c.unit) for c in got] == [(3, "打合せ記録簿", "編"), (4, "照査記録", "編")]


def test_reference_words_review(tmp_path, capsys):
    """写さない言葉を見直したと記録し、後で言葉が変わったら知らせる（references --reviewed）。"""
    import pytest
    from kenkon import cli, references
    d = references.root(tmp_path) / "設計" / "架空設計_サンプル1"
    d.mkdir(parents=True)
    assert not references.review_status(d)["reviewed"]
    with pytest.raises(FileNotFoundError):
        references.mark_reviewed(d, "試験 太郎")
    (d / references.WORDS_NAME).write_text("# 説明\n架空川\n", encoding="utf-8-sig")
    with pytest.raises(SystemExit):
        cli.main(["references", "--root", str(tmp_path), "--reviewed", "設計/架空設計_サンプル1"])   # 氏名がない
    cli.main(["references", "--root", str(tmp_path), "--reviewed", "設計/架空設計_サンプル1", "--by", "試験 太郎"])
    assert "試験 太郎 が見直したと記録しました" in capsys.readouterr().out
    st = references.review_status(d)
    assert st["reviewed"] and st["by"] == "試験 太郎"
    (d / references.WORDS_NAME).write_text("# 説明は変えてもよい\n架空川\n", encoding="utf-8-sig")
    assert references.review_status(d)["reviewed"]       # 説明の行だけの変更は見直しのやり直しにしない
    (d / references.WORDS_NAME).write_text("架空川\n架空町\n", encoding="utf-8-sig")
    st = references.review_status(d)
    assert not st["reviewed"] and st["changed"]


def test_add_allowed_words_drops_from_reference_words(tmp_path, capsys):
    """写してよい言葉に足すと、各参考報告書の写さない言葉の同じ言葉の行を消す（「高橋」で「高橋東堰」は消さない）。"""
    from kenkon import cli, references
    d = references.root(tmp_path) / "設計" / "架空設計_サンプル1"
    d.mkdir(parents=True)
    (d / references.WORDS_NAME).write_text("# 説明\n試験 一郎\n高橋\n高橋東堰\n架空川\n", encoding="utf-8-sig")
    references.mark_reviewed(d, "試験 次郎")
    cli.main(["references", "--root", str(tmp_path), "--allow", "試験　一郎", "--allow", "高橋"])
    out = capsys.readouterr().out
    assert "2語を足しました" in out and "試験 一郎、高橋 を消しました" in out
    assert references.read_words(d / references.WORDS_NAME) == ["高橋東堰", "架空川"]
    allowed = references.read_words(references.root(tmp_path) / references.ALLOWED_NAME)
    assert allowed == ["試験 一郎", "高橋"]
    assert references.review_status(d)["changed"]           # 見直した後に言葉が変わった
    added, gone = references.add_allowed(tmp_path, ["高橋"])  # 2度目は足さない
    assert added == [] and gone == {}


def test_marked_items_keep_reference_separator():
    """§の下の項の番号は参考報告書の区切りのまま（「3.1 縦断設計」は「3.1」、「１-１ 業務の目的」は「1-1」）。"""
    from kenkon import outline
    heads, _ = outline.scan(3, ["§１．設計条件", "本文。", "§２.縦横断設計", " 2.1 縦断設計", "本文。", "2.2 横断設計", "本文。", "§３．舗装設計"])
    assert [(h.number, h.title) for h in heads][1:4] == [("§2", "縦横断設計"), ("2.1", "縦断設計"), ("2.2", "横断設計")]
    heads, _ = outline.scan(1, ["§１ 概要", "１-１ 業務の目的", "本文。", "１-２ 業務概要", "§２ 条件"])
    assert [h.number for h in heads][:3] == ["§1", "1-1", "1-2"]


def test_outline_contrast_with_standard_items_without_spec(tmp_path):
    """特記仕様書がないときは、業務台帳の業務内容に当たる共通仕様書の条（橋梁詳細設計：道路編 第6804条）の
    業務内容の項目と見出しを比べる（照査・報告書作成など章にしない項目と条件つきの項目は除く）。"""
    import json
    from kenkon import outline
    p = tmp_path / "R1_試し"
    p.mkdir()
    (p / "ledger.json").write_text(json.dumps({"業務番号": "1", "業務名": "橋梁詳細設計業務委託 試行橋", "業務区分": "設計",
                                                "業務内容": [{"項目": "橋梁詳細設計", "数量": 1, "単位": "橋"}]},
                                               ensure_ascii=False), encoding="utf-8")
    heads = [outline.Heading(1, "第1章", "設計条件", 1), outline.Heading(2, "1.1", "架設計画", 1)]
    extra, missing, name = outline.contrast(p, heads)
    assert name.startswith(outline.STANDARD) and "第6804条" in name and extra == []
    assert "設計図" in missing and "架設計画" not in missing
    assert not any(w in m for m in missing for w in ("照査", "報告書作成", "現地踏査", "設計計画"))
    (p / "ledger.json").write_text(json.dumps({"業務番号": "1", "業務名": "試し", "業務区分": "設計", "業務内容": []},
                                               ensure_ascii=False), encoding="utf-8")
    assert outline.contrast(p, heads) == ([], [], "")


def test_report_chapter_is_not_meeting_minutes(sample):
    """報告書の章の下書き「報告書_第5章_打合せ記録簿.md」（打合せ記録簿を綴じる章）は打合せ記録簿の下書きに数えない。"""
    from kenkon import meeting_items, progress
    p = sample("design")
    d = p / "drafts"
    d.mkdir(exist_ok=True)
    for f in d.glob("*打合せ*.md"):
        f.unlink()
    (d / "報告書_第5章_打合せ記録簿.md").write_text("# 第5章 打合せ記録簿\n\n[要確認：綴じる]\n", encoding="utf-8")
    assert meeting_items.minutes(p) == []
    from kenkon import ledger
    st = {x.label: x for x in progress.steps(p, ledger.load(p))}
    assert st["打合せ記録簿"].detail.startswith("下書き 0件") and st["打合せ記録簿"].status == progress.TODO
    (d / "打合せ記録簿_第1回.md").write_text("# 打合せ記録簿\n", encoding="utf-8")
    assert [f.name for f in meeting_items.minutes(p)] == ["打合せ記録簿_第1回.md"]
    assert meeting_items.is_report_chapter("報告書_第12章_打合せ記録.docx") and not meeting_items.is_report_chapter("打合せ記録簿_報告書.md")
    # 「現地踏査」「設計概要書」「整備計画書」の章も、現地踏査報告書・設計業務成果概要書・業務計画書の下書きに数えない
    from kenkon import plancheck, wordstyle
    for name in ("報告書_第2章_現地踏査.md", "報告書_第1章_設計概要書.md", "報告書_第3章_電線共同溝整備計画書.md"):
        (d / name).write_text("# 章\n", encoding="utf-8")
    for f in d.glob("*計画書*.md"):
        if not f.name.startswith("報告書_第"):
            f.unlink()
    st = {x.label: x for x in progress.steps(p, ledger.load(p))}
    assert "報告書_第2章" not in st["現地踏査報告書"].detail and st["現地踏査報告書"].status == progress.TODO
    assert st["設計業務成果概要書"].status == progress.TODO
    assert plancheck.find_plan(p) is None
    assert wordstyle.kind_of("報告書_第3章_電線共同溝整備計画書.md") == "報告書" and wordstyle.kind_of("業務計画書.md") == "業務計画書"


def test_reference_word_contexts(tmp_path):
    """写さない言葉の見直し用に、言葉ごとの回数とページつきの前後の文字を出す（空白の入り方が違っても見つける）。"""
    from kenkon import references
    d = references.root(tmp_path) / "設計" / "架空設計_サンプル1"
    (d / references.TEXT_DIR).mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    (d / references.TEXT_DIR / "報告書.txt").write_text(
        "===== 報告書.pdf p.1 =====\n架空川大橋の設計\n===== 報告書.pdf p.2 =====\n地図　試験　一郎　宅\n架空川大橋\n", encoding="utf-8")
    got = references.word_contexts(d, ["架空川大橋", "試験 一郎", "無い言葉"])
    assert got["架空川大橋"]["count"] == 2 and got["架空川大橋"]["contexts"][0].startswith("報告書.pdf p.1：")
    assert got["試験 一郎"]["count"] == 1 and "p.2" in got["試験 一郎"]["contexts"][0]
    assert got["無い言葉"] == {"count": 0, "contexts": []}


def test_reference_person_like_words(tmp_path):
    """本文の「姓 名」の形の言葉（よくある姓で始まるもの）を、写さない言葉・写してよい言葉にないものだけ候補に出す。
    「関 連」「荒川 縦断図」のような言葉のかけらは出さない。"""
    from kenkon import references
    d = references.root(tmp_path) / "設計" / "架空設計_サンプル1"
    (d / references.TEXT_DIR).mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    (d / references.TEXT_DIR / "報告書.txt").write_text(
        "===== 報告書.pdf p.1 =====\n地図 佐藤 試郎 宅\n関 連法規\n荒川 縦断図\n高橋 試一\n===== 報告書.pdf p.2 =====\n佐藤　試郎\n", encoding="utf-8")
    got = references.person_like(d, existing=["高橋 試一"], allowed=["高橋"])
    assert [(g["word"], g["count"]) for g in got] == [("佐藤 試郎", 2)] and got[0]["context"].startswith("報告書.pdf p.1：")
    assert references.person_like(d, existing=[], allowed=["佐藤試郎"])[0]["word"] == "高橋 試一"   # 姓だけが写してよい言葉でも氏名は出す


def test_references_notes_person_like(tmp_path, monkeypatch):
    """読み込みのとき、氏名らしい言葉の候補が残っている参考報告書を知らせる。"""
    from kenkon import pdftext, references
    d = references.ensure_root(tmp_path) / "設計" / "架空設計_サンプル1"
    d.mkdir()
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    text = "===== 報告書.pdf p.1 =====\n第１章 業務概要\n地図 佐藤 試郎 宅\n===== 報告書.pdf p.2 =====\n第２章 設計\n本文\n"
    monkeypatch.setattr(pdftext, "extract", lambda path: (text, []))
    res = references.prepare(tmp_path)
    assert any("氏名らしい言葉" in n and "設計/架空設計_サンプル1（1件）" in n for n in res.notes)
    references.add_allowed(tmp_path, ["佐藤 試郎"])
    assert not any("氏名らしい言葉" in n for n in references.prepare(tmp_path).notes)


def test_marked_section_stops_at_restarted_mark():
    """「§9 概算工事費」の後ろに綴じた別の資料の「§1.積算用鋼材数量」から先の「(2)規格エキストラ」などは §9 の項にしない。
    ページの頭にくり返す同じ番号の「§2 設計条件」では切らない。"""
    from kenkon import outline
    body = ["§1. 事業概要", "本文。", "§2 設計条件", "2-1．一般条件", "本文。", "2-2．線形条件", "本文。",
            "§2 設計条件", "2-3．交差条件", "本文。", "§3. 概算工事費", "本文。", "■数量内訳書", "§1.積算用鋼材数量",
            "(1)パネル本体質量", "W = 9.280 t", "(2)規格エキストラ", "W = 0.000 t", "§4. 橋梁一般図", "本文。"]
    heads, _ = outline.scan(4, body)
    got = [(h.number, h.title) for h in heads]
    assert ("2-3", "交差条件") in got and ("§3", "概算工事費") in got and ("§4", "橋梁一般図") in got
    assert not any("規格エキストラ" in t or "パネル本体質量" in t for _, t in got)


def test_marked_section_stops_at_attached_first_chapter():
    """「§11 上部工概略設計」の後ろに綴じた計算書の「第 1 章 設計条件」から先の「(1) コンクリート」などは §11 の項にしない。"""
    from kenkon import outline
    body = ["§1. 概要", "本文。", "§2. 上部工概略設計", "第 1 章 設計条件", "(1) コンクリート", "値", "(2) 横断面図", "図",
            "§3. 下部工概略設計", "(1) 設計条件", "本文。", "(2) 安定計算", "本文。"]
    got = [(h.number, h.title) for h in outline.scan(4, body)[0]]
    assert ("§2", "上部工概略設計") in got and not any(t in ("コンクリート", "横断面図") for _, t in got)
    assert ("（1）", "設計条件") in got and ("（2）", "安定計算") in got


def test_outline_summary_checklist_and_roadwork_ignores_placeholders(tmp_path):
    """「設計概要書」「総合検討」の章の頭に、業務内容に当たる条の設計概要書の項目を [要確認] の一覧で入れる。
    業務内容の確認（roadwork）は、まだ書いていない一覧（「- 設計条件：[要確認]」）と [要確認：…] の言葉を書いたものに数えない。"""
    import json
    from kenkon import ledger, outline, roadwork
    p = tmp_path / "R1_試し"
    (p / "drafts").mkdir(parents=True)
    (p / "ledger.json").write_text(json.dumps({"業務番号": "1", "業務名": "橋梁詳細設計業務委託 試行橋", "業務区分": "設計",
                                                "業務内容": [{"項目": "橋梁詳細設計", "数量": 1, "単位": "橋"}]},
                                               ensure_ascii=False), encoding="utf-8")
    led = ledger.load(p)
    lines = outline.summary_checklist("設計概要書", led)
    assert "第6804条" in lines[0] and "- 設計条件：[要確認]" in lines and "- 主要材料、工事数量の総括：[要確認]" in lines
    assert outline.summary_checklist("線形計算書", led) == [] and outline.summary_checklist("総合検討", None) == []
    (p / "drafts" / "報告書_第1章_設計概要書.md").write_text("# 第1章 設計概要書\n\n" + "\n".join(lines) + "\n", encoding="utf-8")
    texts = roadwork._texts(p, summary_only=True)
    assert texts and "主要材料" not in texts[0][1] and "第6804条" not in texts[0][1]
    (p / "drafts" / "報告書_第1章_設計概要書.md").write_text("# 第1章 設計概要書\n\n主要材料、工事数量の総括は表-1のとおりである。\n", encoding="utf-8")
    assert "主要材料" in roadwork._texts(p, summary_only=True)[0][1]


def test_written_text_ignores_placeholders(tmp_path):
    """言葉の有無で書いたかを見るチェックは、ひな形の [要確認：…] の案内・手がかりと「- 項目：[要確認]」の一覧の言葉を数えない。"""
    import json
    from kenkon import conditions, ledger, report
    assert report.written("本文。\n- 設計条件：[要確認]\n[要確認：今回の資料の手がかり：特記 p.1「NETIS」]\nNETIS を検討した。") \
        == "本文。\n\nNETIS を検討した。"
    p = tmp_path / "R1_試し"
    (p / "drafts").mkdir(parents=True)
    (p / "ledger.json").write_text(json.dumps({"業務番号": "1", "業務名": "道路予備設計業務委託 試行線", "業務区分": "設計"},
                                               ensure_ascii=False), encoding="utf-8")
    (p / "drafts" / "報告書_第1章_設計.md").write_text("# 第1章\n\n[要確認：今回の資料の手がかり：特記 p.2「新技術（NETIS）の活用」]\n",
                                                   encoding="utf-8")
    found = {d.name: d.found for d in conditions.deliverables(p, ledger.load(p))}
    assert not found["新技術・新工法の活用の検討（NETIS 等）"]
    (p / "drafts" / "報告書_第1章_設計.md").write_text("# 第1章\n\n新技術（NETIS）の活用を比較した。\n", encoding="utf-8")
    assert {d.name: d.found for d in conditions.deliverables(p, ledger.load(p))}["新技術・新工法の活用の検討（NETIS 等）"]


def test_plancheck_ignores_placeholder_words(sample):
    """業務計画書の記載事項チェックは、ひな形の [要確認：緊急時（事故・災害）の連絡…] の「緊急」を書いたものに数えない。"""
    from kenkon import plancheck
    p = sample("design")
    d = p / "drafts"
    for f in d.glob("*計画書*.md"):
        f.unlink()
    (d / "業務計画書.md").write_text("# 業務計画書\n\n## 連絡体制\n\n[要確認：緊急時（事故・災害）の連絡の順番と夜間・休日の連絡先]\n", encoding="utf-8")
    row = next(r for r in plancheck.run(p).rows if r.name == "緊急時の連絡体制")
    assert row.state == plancheck.MISSING
    (d / "業務計画書.md").write_text("# 業務計画書\n\n## 連絡体制\n\n緊急時は主任技術者から監督職員へ電話で連絡する。\n", encoding="utf-8")
    assert next(r for r in plancheck.run(p).rows if r.name == "緊急時の連絡体制").state == plancheck.FOUND


def test_blank_quantity_template_is_not_counted(tmp_path):
    """業務フォルダを作ったときの記入前の数量計算のひな形は、数量集計表・進み具合・業務内容の確認に数えない。"""
    from kenkon import ledger, progress, project, quantity, roadwork
    p = project.create("1", "架空道路詳細設計", "設計", tmp_path)
    y = p / "quantities" / "sample.yaml"
    assert quantity.is_blank(y) and quantity.run(p) == [] and "[要確認" in quantity.summary_markdown(p)
    st = {s.label: s for s in progress.steps(p, ledger.load(p))}["数量計算書・数量集計表"]
    assert st.status == progress.TODO and roadwork._glob(p, "quantities/*.yaml") == []
    text = y.read_text(encoding="utf-8")
    y.write_text(text.replace("[__]", "3"), encoding="utf-8")             # 根拠を書けば（0 でも）数える
    assert quantity.data_files(p) == [y]
    y.write_text(text.replace("A1: 0.0, A2: 0.0", "A1: 1.0, A2: 3.0"), encoding="utf-8")   # 寸法を書けば数える
    assert quantity.data_files(p) == [y] and "40" in quantity.summary_markdown(p)
    y.write_text("こわれた: [", encoding="utf-8")                          # 読めないファイルは黙って除かない
    assert quantity.data_files(p) == [y]


def test_extension_uses_ledger_when_template_dates_are_blank(sample):
    """台帳が空のうちに作った履行期間の変更のひな形（当初の日付が空欄・[要確認]）は、業務台帳の履行期間を使って知らせる。"""
    from kenkon import extension
    p = sample("design")
    f = p / extension.FILE
    f.parent.mkdir(exist_ok=True)
    f.write_text("当初の着手: [要確認：契約書の着手日]\n当初の完了:\n変更後の完了:\n延長の理由: []\n作業の変更: []\n", encoding="utf-8")
    res = extension.run(p)
    assert res.begin and res.finish and sum("業務台帳の" in n and "を使いました" in n for n in res.notes) == 2
    f.write_text("当初の着手: 2026/6/1\n当初の完了:\n", encoding="utf-8")   # 書き違いは黙って台帳の値にしない
    with pytest.raises(extension.ExtensionError):
        extension.run(p)


def test_empty_privacy_list_is_not_personal_information(tmp_path):
    """見出しだけの個人情報管理台帳では、個人情報を扱う業務とみなさない。"""
    from kenkon import privacy
    d = tmp_path / "drafts"
    d.mkdir()
    assert not privacy.has_records(tmp_path)
    head = "資料名,入手の区分,入手日,含まれる個人情報,保管場所,複製,再委託先での取扱い,発注者の承諾日,返却等の日,返却等の方法,備考\n"
    (d / privacy.LIST_NAME).write_text(head, encoding="utf-8-sig")
    assert not privacy.has_records(tmp_path)
    (d / privacy.LIST_NAME).write_text(head + "地権者名簿,貸与,,氏名,,,,,,,\n", encoding="utf-8-sig")
    assert privacy.has_records(tmp_path)


def test_blank_env_observations_are_not_zero_species(tmp_path):
    """確認記録が見出しだけのとき、「0種」の表や「該当する種がない」を出さず、進み具合も済にしない。"""
    from kenkon import env, envtables, ledger, progress, project
    p = project.create("1", "架空環境調査", "環境調査", tmp_path)
    obs = p / "env" / "observations.csv"
    assert env.is_empty(obs)
    for fn in (envtables.species_markdown, envtables.counts_markdown, envtables.important_markdown):
        assert fn(p).startswith("[要確認：確認記録") and "記録がない" in fn(p)
    for name in ("確認種リスト.xlsx", "重要種の位置の確認.xlsx"):
        (p / "output" / name).write_bytes(b"x")
    st = {s.label: s.status for s in progress.steps(p, ledger.load(p))}
    assert st["確認種リスト・重要種の照合"] == progress.TODO and st["重要種の位置の確認（公開版）"] == progress.TODO
    with obs.open("a", encoding="utf-8") as f:
        f.write("春季,St.1,鳥類,スズメ,Passer montanus,2,\n")
    assert not env.is_empty(obs) and "| 鳥類 |" in envtables.counts_markdown(p)


def test_blank_bridge_template_is_not_done(tmp_path):
    """記入前の点検データのひな形だけでは、点検調書・第三者被害の記録を済にしない。ほかに点検データがあればひな形は数えない。"""
    from kenkon import bridge, ledger, progress, project, thirdparty
    p = project.create("1", "架空橋梁点検", "橋梁点検", tmp_path)
    bridge.run_all(p)
    thirdparty.run(p)
    label, tp = "点検調書・国交省様式・点検結果総括表", "第三者被害・応急措置の記録（様式3 特記事項）"
    st = {s.label: s.status for s in progress.steps(p, ledger.load(p))}
    assert bridge.filled_files(p) == [] and st[label] == progress.TODO and st[tp] == progress.TODO
    for f in (p / "output").glob("*.xlsx"):
        f.unlink()
    blank = p / "bridge" / "inspection.yaml"
    text = blank.read_text(encoding="utf-8").replace('橋梁名: "[橋梁名]"', '橋梁名: "架空橋"', 1)
    (p / "bridge" / "架空橋.yaml").write_text(text.replace('定期点検実施年月日: ""', '定期点検実施年月日: "2026-10-01"', 1), encoding="utf-8")
    bridge.run_all(p)
    thirdparty.run(p)
    st = {s.label: s for s in progress.steps(p, ledger.load(p))}
    assert [f.name for f in bridge.filled_files(p)] == ["架空橋.yaml"]
    assert st[label].status == progress.DONE and st[label].detail.startswith("1橋") and st[tp].status == progress.DONE


def test_blank_records_are_not_ready(tmp_path):
    """見出しだけの記録の表では、進み具合を済に・完了検査準備表を「そろっている」にしない。書けばそろう。"""
    import json
    from kenkon import (changes, completion, conditions, extension, incidents, inquiries, ledger, liaison, monthly, progress, project,
                        records, repairs, schedule, sitework, subcontract)
    p = project.create("1", "架空道路設計", "設計", tmp_path)
    f = p / "ledger.json"
    d = json.loads(f.read_text(encoding="utf-8"))
    d.update({"契約日": "2026-10-01", "履行期間": {"着手": "2026-10-02", "完了": "2027-03-19"},
              "業務内容": [{"項目": "道路詳細設計", "数量": 1, "単位": "km"}]})
    f.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    for m in (schedule, changes, conditions, extension, incidents, inquiries, liaison, repairs, sitework, subcontract, monthly):
        m.run(p)
    made = ("業務工程表", "業務内容の変更対比表", "設計条件の承諾（第1209条）", "履行期間の変更（延長理由書・変更工程表）",
            "事故・臨機の措置・一時中止・不当介入", "質疑応答（ワンデーレスポンス。第1111条）", "関係官公庁・地元関係者との協議",
            "修補（検査職員の指示）", "現地作業の管理（休日・夜間、身分証明書）", "再委託（承諾・書面の契約）", "履行状況報告（毎月）")
    st = {s.label: s.status for s in progress.steps(p, ledger.load(p))}
    assert all(st[x] != progress.DONE for x in made), {x: st[x] for x in made}
    got = {r.name: r for r in completion.run(p).rows}
    assert got["修補"].state == completion.ENGINEER and "1件もありません" in got["修補"].detail
    assert got["設計条件の承諾"].state == completion.ACTION
    assert not [r.name for r in got.values() if r.group == completion.MANAGE and r.state == completion.READY]
    path = p / "drafts" / repairs.LIST_NAME
    assert records.is_blank(path)
    with path.open("a", encoding="utf-8") as g:
        g.write(",,,,,,,,\n")                                      # 空欄だけの行は書いたものに数えない
    assert records.is_blank(path)
    with path.open("a", encoding="utf-8") as g:
        g.write("2027-03-20,検査 花子,表題の誤り,報告書,2027-03-25,直した,2027-03-22,2027-03-23,\n")
    repairs.run(p)
    assert {r.name: r.state for r in completion.run(p).rows}["修補"] == completion.READY
    assert {s.label: s.status for s in progress.steps(p, ledger.load(p))}["修補（検査職員の指示）"] == progress.DONE


def test_blank_cells_in_report_tables_are_marked(tmp_path):
    """報告書・業務計画書に入る表で、必ず書く欄の空欄は [要確認] にする（空欄を「なし」「無」と断定しない・行を黙って落とさない）。"""
    import csv
    from kenkon import conditions, envplan, envtables, liaison, project, recordtables, review_plan, sitework, thirdparty
    d = project.create("1", "架空設計", "設計", tmp_path)
    e = project.create("2", "架空環境", "環境調査", tmp_path)
    b = project.create("3", "架空橋梁", "橋梁点検", tmp_path)

    def put(p, name, **kw):
        with (p / "drafts" / name).open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(kw)
            w.writerow(kw.values())

    put(b, thirdparty.LIST_NAME, 橋梁名="架空橋")
    row = review_plan.expand_all("〔第三者被害の記録〕", b).splitlines()[2]
    assert "| なし |" not in row and "[要確認：応急措置" in row and "[要確認：部位・部材番号]" in row
    put(b, thirdparty.LIST_NAME, **{"橋梁名": "架空橋", "部位・部材番号": "床版1", "状態": "うき", "応急措置": "なし"})
    assert "| なし |" in review_plan.expand_all("〔第三者被害の記録〕", b)
    put(d, sitework.WORK_NAME, 作業日="2026-10-05")
    row = recordtables.sitework_markdown(d).splitlines()[2]
    assert "| 無 |" not in row and "[要確認：第三者の土地への立入" in row and "[要確認：場所]" in row
    put(d, sitework.WORK_NAME, 作業日="2026-10-05", 場所="架空町", 作業内容="踏査", 第三者の土地への立入="無")
    assert "要確認" not in recordtables.sitework_markdown(d) and "| 無 |" in recordtables.sitework_markdown(d)
    put(d, liaison.LIST_NAME, 相手="架空警察署", 種類=liaison.OURS)
    row = recordtables.liaison_markdown(d).splitlines()[2]
    assert "[要確認：日付]" in row and "[要確認：内容]" in row and "[要確認：監督職員への報告日]" in row
    put(d, conditions.LIST_NAME, 項目="設計速度")          # 区分が空欄でも表から落とさない
    assert "設計速度" in conditions.markdown(d) and "[要確認：設定値" in conditions.markdown(d)
    put(e, envplan.LIST_NAME, 分類群="魚類")
    row = envtables.plan_markdown(e).splitlines()[2]
    assert all(f"[要確認：{x}]" in row for x in ("調査時期", "期間", "地点", "手法"))
    (e / "env" / "observations.csv").write_text("調査時期,地点,分類群,和名,学名,個体数,備考\n,,,スズメ,,,\n", encoding="utf-8")
    assert "[要確認：分類群]" in envtables.species_markdown(e) and "[要確認：調査時期]" in envtables.counts_markdown(e)


def test_todo_list(tmp_path):
    """[要確認] の一覧：件数は --final を止めるものと同じ。章節・どこ・もとの記録を示し、担当などの記入は作り直しても引き継ぐ。"""
    from openpyxl import load_workbook
    from kenkon import ledger, project, review_plan, todo
    p = project.create("1", "架空設計", "設計", tmp_path)
    with pytest.raises(todo.TodoError):
        todo.run(p)
    f = p / "drafts" / "報告書_第1章_概要.md"
    f.write_text("# 第1章 概要\n\n## 1.1 目的\n\n[要確認：この節の本文を今回の業務台帳と資料から書く。]\n\n## 1.2 条件\n\n〔設計条件〕\n\n"
                 "| No. | 項目 | 値 |\n|---|---|---|\n| 1 | 設計速度 | [要確認] |\n| 2 | 幅員 | [要確認] |\n\n〔書き違い〕\n", encoding="utf-8")
    (p / "drafts" / "報告書_章立て.md").write_text("[要確認：数えない]", encoding="utf-8")
    res = todo.run(p)
    assert len(res.items) == review_plan.pending(review_plan.render(f.read_text(encoding="utf-8"), p, ledger.load(p))) == 4
    a, b, c, d = res.items
    assert (a.section, a.way) == ("第1章 概要 ＞ 1.1 目的", todo.WRITE)
    assert b.way == todo.RECORD and "設計条件.csv" in b.source and res.by_source()[0][1] == 1
    assert (c.place, d.place) == ("設計速度／値", "幅員／値") and c.section.endswith("1.2 条件")
    for name in ("報告書_第10章_照査.md", "報告書_第2章_設計.md", "業務計画書.md"):
        (p / "drafts" / name).write_text("書いた。\n", encoding="utf-8")
    assert [x.name for x in todo.drafts(p)] == ["業務計画書.md", f.name, "報告書_第2章_設計.md", "報告書_第10章_照査.md"]
    # 記入（担当・メモ）は残っている行に引き継ぐ。書き終えた行は消える
    wb = load_workbook(res.path)
    ws = wb[todo.MAIN]
    assert [ws.cell(5, x).value for x in (2, 5)] == [f.name, a.text]
    ws.cell(5, 8, "消える 一郎")
    ws.cell(8, 8, "試験 二郎")
    ws.cell(8, 10, "図面で確かめる")
    wb.save(p / "drafts" / todo.OUT_NAME)          # 画面では「下書き」にアップロードする
    f.write_text(f.read_text(encoding="utf-8").replace("[要確認：この節の本文を今回の業務台帳と資料から書く。]", "目的を書いた。"), encoding="utf-8")
    res = todo.run(p)
    assert (res.before, len(res.items), res.kept) == (4, 3, 1)
    assert res.items[2].notes == ("試験 二郎", "", "図面で確かめる") and res.items[1].notes == ("", "", "")
    assert todo.run(p).kept == 1                    # output/ の新しい一覧からも引き継ぐ


def test_todo_fill(tmp_path):
    """一覧から選んだ [要確認] だけを下書きの中で書き換える。表・文の途中は1行に、消して空になった行は行ごと消す。"""
    from kenkon import ledger, project, todo
    p = project.create("1", "架空設計", "設計", tmp_path)
    f = p / "drafts" / "報告書_第1章_概要.md"
    f.write_text("# 第1章\n\n[要確認：この節の本文を今回の業務台帳と資料から書く。]\n\n[要確認：今回の資料の手がかり：特記 p.1]\n\n〔設計条件〕\n\n"
                 "| 項目 | 値 | 根拠 |\n|---|---|---|\n| 幅員 | [要確認] | [要確認：根拠] |\n\n本業務は[要確認：目的]である。\n", encoding="utf-8")
    items = [i for i in todo.collect(p, f, ledger.load(p))]
    assert [i.pos for i in items] == [0, 1, -1, 2, 3, 4]
    seen = todo.digest(f)
    assert todo.fill(f, {0: "一段落目。\r\n\r\n二段落目。", 2: "7.0 m | 片側\n歩道別", 4: "道路の\n設計"}, {1}, seen) == (3, 1)
    text = f.read_text(encoding="utf-8")
    assert text == ("# 第1章\n\n一段落目。\n\n二段落目。\n\n〔設計条件〕\n\n| 項目 | 値 | 根拠 |\n|---|---|---|\n"
                    "| 幅員 | 7.0 m ／ 片側 歩道別 | [要確認：根拠] |\n\n本業務は道路の 設計である。\n")
    with pytest.raises(todo.TodoError):          # 画面を開いたあとに書き換わっていれば書かない
        todo.fill(f, {0: "x"}, set(), seen)
    assert f.read_text(encoding="utf-8") == text and todo.fill(f, {0: " "}, set(), todo.digest(f)) == (0, 0)


def test_schedule_template_with_punctuated_names(tmp_path):
    """業務内容の項目名に「,」「:」「[」「#」があっても、工程データのひな形が読める（名前が切れない）。"""
    from kenkon import schedule
    names = ["橋梁設計, 下部工", "設計: 本線", "[要確認：項目]", "A #1", "道路詳細設計（A）", "12", "はい", "{x}", 'a"b']
    led = {"履行期間": {"着手": "2026-10-01", "完了": "2027-03-19"}, "業務内容": [{"項目": n} for n in names]}
    f = tmp_path / schedule.FILE
    f.parent.mkdir()
    f.write_text(schedule.template(led), encoding="utf-8")
    assert [t.name for t in schedule.load(tmp_path, led).tasks][1:len(names) + 1] == names


def test_photo_tokens(sample):
    """〔写真：…〕 は写真と写真台帳の番号・説明の題に、〔写真番号：…〕 は番号になる。番号を振り直しても本文とずれない。"""
    from docx import Document
    from kenkon import photobook, photofig, review_plan, tables, todo
    from kenkon.docx_writer import docx_text, markdown_to_docx
    p = sample("bridge")
    path = p / "photos" / photobook.LIST_NAME
    photobook.sync_list(p)
    photos = photobook.read_list(path)
    first, second = photos[1], photos[2]
    text = f"# 1 現地踏査\n\n腐食を〔写真番号：{first.file}〕に示す。\n\n〔写真：{first.file}〕\n\n続き\n〔写真：{first.file}、{second.file}〕\n"
    body = review_plan.render(text, p, ledger.load(p))
    assert f"腐食を写真{first.number}に示す。" in body and body.count(f"![写真{first.number}　{first.text}](photos/{first.file})") == 2
    assert not review_plan.leftover(body) and not review_plan.pending(body)
    out = markdown_to_docx(body, p / "output" / "写真入り.docx", photos=p)
    doc = Document(str(out))
    assert len(doc.element.xpath("//pic:pic")) == 3 and len(doc.tables) == 1
    assert not doc.tables[0]._tbl.xpath(".//w:keepNext") and doc.tables[0]._tbl.xpath(".//w:cantSplit")     # 段ごとにページを分けられる
    assert f"写真{second.number}　{second.text}" in docx_text(out) and "photos/" not in docx_text(out)
    # 番号を振り直すと、印の番号も変わる
    first.number = "77"
    photobook.write_list(path, photos)
    assert "写真77に示す" in review_plan.expand_all(text, p)
    # 一覧にない・説明や番号が空・台帳に入れない・ファイル名なし・壊れた写真は [要確認]
    first.number, first.text, second.book = "", "", photobook.SKIP
    photobook.write_list(path, photos)
    for t, why in ((f"〔写真：{first.file}〕", "の写真番号]　[要確認：写真の説明]"), (f"〔写真番号：{second.file}〕", "台帳に入れない"), ("〔写真：ない.jpg〕", "写真一覧にない"),
                   ("〔写真〕", "ファイル名をつける"), ("〔写真番号〕", "ファイル名をつける"), ("〔写真：〕", "ファイル名をつける")):
        got = review_plan.expand_all(t, p)
        assert why in got and not review_plan.leftover(got), t
    (p / "photos" / photos[3].file).write_bytes(b"x")
    got = review_plan.expand_all(f"〔写真：{photos[3].file}〕", p)
    assert "見つからないか読めない" in got and "![" not in got
    photos[3].file = "../ledger.json"
    photobook.write_list(path, photos)
    assert "見つからないか読めない" in review_plan.expand_all("〔写真：ledger.json〕", p)
    # 確認の一覧・件数・作り直しの目安にも入る
    d = p / "drafts" / "報告書_第1章_踏査.md"
    d.parent.mkdir(exist_ok=True)
    d.write_text(f"# 第1章 踏査\n\n〔写真：{first.file}〕\n\n写真 3 のとおり\n", encoding="utf-8")
    assert f"〔写真：{first.file}〕" in tables.find(p) and path in review_plan.table_sources(p, [d.read_text(encoding="utf-8")])
    assert len(todo.collect(p, d, ledger.load(p))) == 2 == review_plan.table_pending(p, d.read_text(encoding="utf-8"))
    assert photofig.direct_numbers(p) == [d.name]


def test_figure_tokens(sample):
    """〔図：…｜題〕 は図と題に、〔図番号：…〕 は番号になる。番号は出てくる順で、章をつないでも通し。"""
    from io import BytesIO
    from docx import Document
    from PIL import Image
    from kenkon import photobook, photofig, report, review_plan, tables, todo
    from kenkon.docx_writer import docx_text
    p = sample("design")
    d = p / "figures"
    (d / "平面").mkdir(parents=True)
    Image.new("RGBA", (3000, 1500), (0, 0, 0, 0)).save(d / "位置図.png")
    Image.new("RGB", (800, 600), "white").save(d / "平面" / "平面図 1.jpg")
    (d / "図面.pdf").write_bytes(b"%PDF")
    assert photofig.figures(p) == ["位置図.png", "平面/平面図 1.jpg"]
    with Image.open(BytesIO(photobook.line_image(d / "位置図.png"))) as im:      # 透明なところは白。線がにじまない PNG のまま
        assert im.format == "PNG" and im.size == (2400, 1200) and im.getpixel((5, 5)) == (255, 255, 255)
    for f in (p / "drafts").glob("報告書_*.md"):
        f.unlink()
    one, two = p / "drafts" / "報告書_第1章_概要.md", p / "drafts" / "報告書_第2章_設計.md"
    one.write_text("# 第1章 概要\n\n位置を〔図番号：位置図.png〕、平面を〔図番号：平面/平面図 1.jpg〕に示す。\n\n〔図：位置図.png｜業務位置図〕\n", encoding="utf-8")
    two.write_text("# 第2章 設計\n\n〔図：平面/平面図 1.jpg、位置図.png|再掲〕\n", encoding="utf-8")
    led = ledger.load(p)
    single = review_plan.render(one.read_text(encoding="utf-8"), p, led)
    assert "![図1　業務位置図](figures/位置図.png)" in single and photofig.ELSEWHERE in single and not review_plan.pending(single)
    with pytest.raises(ValueError, match="ほかの下書き"):
        review_plan.final_guard(single, "")
    text = docx_text(report.run(p).path)
    assert "位置を図1、平面を図2に示す。" in text and "図1　業務位置図" in text and "図2　平面図 1" in text and "図1　再掲" in text and "figures/" not in text
    assert len(Document(str(report.run(p).path)).element.xpath("//pic:pic")) == 3
    # 前に図を足しても、本文の番号はずれない
    both = "〔図：平面/平面図 1.jpg〕\n\n" + one.read_text(encoding="utf-8")
    assert "位置を図2、平面を図1に示す。" in review_plan.render(both, p, led)
    # 見つからない・PDF・フォルダの外・印だけ・入れていない図は [要確認]
    for t, why in (("〔図：ない.png〕", "見つからないか読めない"), ("〔図：図面.pdf｜平面図〕", "PNG・JPEG"), ("〔図：../ledger.json〕", "見つからないか"),
                   ("〔図〕", "題をつける"), ("〔図：〕", "題をつける"), ("〔図番号〕", "題をつける"), ("〔図番号：図面.pdf〕", "下書きに入っていない")):
        got = review_plan.expand_all(t, p)
        assert why in got and review_plan.pending(got) == 1 and "![" not in got and not review_plan.leftover(got), t
    assert "〔図：位置図.png｜業務位置図〕" in tables.find(p) and d / "位置図.png" in review_plan.table_sources(p, ["〔図：a.png〕"])
    assert not todo.collect(p, one, led)


def _map_pdf(path, pages=3, map_page=2):
    """架空の設計書（1ページ目は文章、map_page に位置図の枠と赤い丸）。"""
    from io import BytesIO
    from pypdf import PdfWriter
    from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject
    w = PdfWriter()
    for n in range(1, pages + 1):
        page = w.add_blank_page(400, 600)
        s = DecodedStreamObject()
        s.set_data(b"4 w 100 200 200 250 re S 1 0 0 rg 180 300 40 40 re f" if n == map_page else b"1 w 50 50 m 60 60 l S")
        page[NameObject("/Contents")] = w._add_object(s)
        page[NameObject("/Resources")] = DictionaryObject()
    buf = BytesIO()
    w.write(buf)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(buf.getvalue())


def test_locmap(sample):
    """設計書の PDF から位置図を切り出すと、業務計画書と報告書の両方の Word に入る。差し替えればどちらも変わる。"""
    from io import BytesIO
    from docx import Document
    from PIL import Image
    from kenkon import locmap, report, review_plan, tables
    from kenkon.docx_writer import docx_text, markdown_to_docx
    p = sample("design")
    pdf = p / "input" / "設計書.pdf"
    _map_pdf(pdf)
    assert "input/設計書.pdf" in locmap.pdfs(p) and [x.no for x in locmap.pages(pdf)] == [2, 1, 3]
    whole = Image.open(BytesIO(locmap.cut(pdf, 2, trim=False)))
    assert whole.size == (1600, 2400)
    data = locmap.cut(pdf, 2)            # まわりの白いところを除く
    im = Image.open(BytesIO(data))
    assert abs(im.width / im.height - 204 / 254) < 0.03 and im.format == "PNG"
    turned = Image.open(BytesIO(locmap.cut(pdf, 2, rotate=90)))
    assert turned.width > turned.height
    for args, why in (((9,), "p.9 はありません"), ((2, (10, 10, 10.5, 90)), "小さすぎます"), ((2, (0, 0, 10, 10)), "何もありません")):
        with pytest.raises(locmap.LocmapError, match=why):
            locmap.cut(pdf, *args)
    (p / "input" / "壊れ.pdf").write_bytes(b"x")
    with pytest.raises(locmap.LocmapError, match="開けません"):
        locmap.pages(p / "input" / "壊れ.pdf")

    for f in [*(p / "drafts").glob("報告書_*.md"), *(p / "drafts").glob("*計画書*.md")]:
        f.unlink()
    plan, one, two = (p / "drafts" / n for n in ("業務計画書.md", "報告書_第1章_概要.md", "報告書_第2章_設計.md"))
    plan.write_text("# 業務計画書\n\n## 1. 業務概要\n\n〔業務概要〕\n\n## 2. 実施方針\n\n方針。\n", encoding="utf-8")
    one.write_text("# 第1章 業務概要\n\n## 1.1 業務の目的\n\n目的。\n\n## 1.2 位置図\n\n[要確認：この節の本文を書く]\n\n<!-- pagebreak -->\n\n## 1.3 工程\n", encoding="utf-8")
    two.write_text("# 第2章 設計\n\n〔図番号：位置図〕の位置で設計した。\n", encoding="utf-8")
    led = ledger.load(p)
    assert review_plan.pending(review_plan.expand_all("〔位置図〕", p)) == 1 and locmap.missing(p) == []      # まだ位置図がない
    assert locmap.store(p, "位置図", data, ".png", "設計書.pdf p.2") == "位置図.png" and set(locmap.missing(p)) == {"業務計画書", "報告書"}
    done, notes = locmap.place(p)
    assert done == ["業務計画書.md「1. 業務概要」", "報告書_第1章_概要.md「1.2 位置図」"] and not notes
    assert "〔業務概要〕\n\n〔位置図〕\n\n## 2. 実施方針" in plan.read_text(encoding="utf-8")
    text = one.read_text(encoding="utf-8")
    assert "## 1.2 位置図\n\n〔位置図〕\n\n<!-- pagebreak -->" in text and "[要確認：この節" not in text and "〔位置図〕" not in two.read_text(encoding="utf-8")
    assert locmap.place(p) == ([], []) and locmap.missing(p) == [] and plan.read_text(encoding="utf-8").count("〔位置図〕") == 1     # 2回入れない
    out = markdown_to_docx(review_plan.render(plan.read_text(encoding="utf-8"), p, led), p / "output" / "業務計画書.docx", photos=p)
    rep = report.run(p).path
    for f in (out, rep):
        assert "図1　業務位置図" in docx_text(f) and len(Document(str(f)).element.xpath("//pic:pic")) == 1
    assert "図1の位置で設計した。" in docx_text(rep)
    assert p / "figures" / "位置図.png" in review_plan.table_sources(p, [text]) and "〔位置図〕" in tables.find(p)
    # 差し替え：前の図は残り、下書きはそのままで新しい図になる
    buf = BytesIO()
    Image.new("RGB", (300, 200), "blue").save(buf, "JPEG")
    locmap.store(p, "位置図", buf.getvalue(), ".jpg", "位置図の画像")
    assert locmap.current(p) == "位置図.jpg" and (p / "figures" / "位置図_前.png").is_file() and "(figures/位置図.jpg)" in review_plan.expand_all("〔位置図〕", p)
    assert (p / "figures" / locmap.SOURCES).read_text(encoding="utf-8-sig").count("設計書.pdf p.2") == 1
    for name, data2, why in (("a/b", b"x", "使えません"), ("位置図", b"x", "読めません")):
        with pytest.raises(locmap.LocmapError, match=why):
            locmap.store(p, name, data2, ".png")
    assert locmap.current(p) == "位置図.jpg"
    # 合う見出しがなければ知らせ、選んだ節に入れる。画面を開いた後に下書きが変わっていれば入れない
    plan.write_text("# 業務計画書\n\n## 1. 方針\n\n本文\n## 2. 体制\n", encoding="utf-8")
    assert locmap.place(p)[1][0].startswith("業務計画書：位置図を入れる節")
    assert "書き換えられている" in locmap.place(p, {"業務計画書": "業務計画書.md|9|なし"})[1][0]
    assert locmap.place(p, {"業務計画書": "業務計画書.md|2|1. 方針"})[0] and "本文\n\n〔位置図〕\n\n## 2. 体制" in plan.read_text(encoding="utf-8")


def test_locmap_area(tmp_path):
    """スキャンした設計書（文字なし）から色のついた図のページを先に出し、見出しとページ番号を除いた範囲を案にする。"""
    from PIL import Image, ImageDraw
    from kenkon import locmap
    def sheet(kind):
        im = Image.new("RGB", (800, 1130), "white")
        d = ImageDraw.Draw(im)
        if kind == "表":
            for y in range(80, 1000, 40):
                d.text((80, y), "text text text text text", fill="black")
        if kind == "地図":
            d.rectangle((60, 40, 200, 56), fill="black")           # 見出し
            d.rectangle((100, 200, 700, 900), outline="black", width=3)
            for x in range(120, 700, 30):
                d.line((x, 210, x - 15, 890), fill="green", width=2)
            d.ellipse((300, 400, 380, 480), outline="red", width=4)
            d.rectangle((390, 1080, 410, 1092), fill="black")      # ページ番号
        return im
    pdf = tmp_path / "設計書.pdf"
    first, *rest = [sheet(k) for k in ("表", "表", "地図", "白")]
    first.save(pdf, save_all=True, append_images=rest)
    ps = locmap.pages(pdf)
    assert [(x.no, x.likely) for x in ps] == [(3, True), (1, False), (2, False), (4, False)]
    x1, y1, x2, y2 = locmap.figure_area(pdf, 3)
    assert 11 < x1 <= 12.5 and 16.5 < y1 <= 17.7 and 87.5 <= x2 < 89 and 79.6 <= y2 < 81
    side = locmap.figure_area(pdf, 3, 90)
    assert side[2] - side[0] < 65 and side[3] - side[1] > 70       # 回した向きでの範囲
    assert locmap.figure_area(pdf, 1) is None and locmap.figure_area(pdf, 4) is None       # 文章だけ・白紙は案を出さない


def test_captions(tmp_path, capsys):
    """図・表の番号の形を選び、題のない表に題をつける。番号は章ごとに出てくる順、文の中の印も同じ番号になる。"""
    from PIL import Image
    from docx import Document
    from kenkon import captions, ledger, photofig, report, review_plan, tables, todo
    from kenkon.cli import main
    from kenkon.docx_writer import docx_text
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    d = p / "drafts"
    d.mkdir(exist_ok=True)
    for f in d.glob("*.md"):
        f.unlink()
    (p / "figures").mkdir(exist_ok=True)
    for n in ("a.png", "b.png"):
        Image.new("RGB", (300, 200), "white").save(p / "figures" / n)
    one, two, plan = d / "報告書_第1章_概要.md", d / "報告書_第2章_設計.md", d / "業務計画書.md"
    one.write_text("# 第1章 概要\n\n## 1.1 業務概要\n\n〔業務概要〕\n\n〔図：a.png｜平面図〕\n\n比較は〔表番号：工法の比較〕、断面は〔図番号：b.png〕。\n", encoding="utf-8")
    two.write_text("# 第2章 設計\n\n## 2.1 比較\n\n表2-7　工法の比較\n\n| 案 | 評価 |\n|---|---|\n| A | ○ |\n\n## 2.2 工程\n\n〔業務工程表〕\n\n〔図：b.png｜断面図〕\n\n"
                   "| 項目 | 値 |\n|---|---|\n| 幅 | 5 |\n", encoding="utf-8")
    plan.write_text("# 業務計画書\n\n## 3. 業務概要\n\n〔業務概要〕\n", encoding="utf-8")
    led = ledger.load(p)
    # 題の候補：印の名前・手で書いた題・節の題。画面を開いた後に書き換わっていれば保存しない
    books = {b.name: b for b in captions.books(p)}
    assert [(t.title, bool(t.by_hand)) for t in books["報告書"].tables] == [("業務概要", False), ("工法の比較", True), ("業務工程表", False), ("工程", False)]
    assert [n for n, *_ in books["報告書"].numbers] == ["図1", "図2"]      # 手で書いた「表2-7」は印で引けないので出さない
    seen = captions.digest(p)
    one.write_text(one.read_text(encoding="utf-8") + "\n追記。\n", encoding="utf-8")
    with pytest.raises(captions.CaptionError, match="書き換えて"):
        captions.apply(p, seen=seen)
    same = {t.key: "同じ" for t in books["報告書"].tables}
    with pytest.raises(captions.CaptionError, match="同じ題"):
        captions.apply(p, same)
    assert "〔表題" not in one.read_text(encoding="utf-8")
    main(["captions", str(p), "--style", "図3.1", "--apply"])
    said = capsys.readouterr().out
    assert "番号の形: 図3.1" in said and "題のない表 0件" in said and "表2.2　業務工程表" in said and not captions.apply(p)
    assert "〔表題：工法の比較〕\n\n| 案" in two.read_text(encoding="utf-8") and "表2-7" not in two.read_text(encoding="utf-8")
    res = report.run(p)
    text = docx_text(res.path)
    assert "比較は表2.1、断面は図2.1。" in text and "表1.1　業務概要" in text and "図1.1　平面図" in text and "表2.3　工程" in text and "〔" not in text
    # 題は表のすぐ上（表の前書きは題の上）・中央・表と同じページ
    body = Document(str(res.path)).element.body
    rows = [("".join(t.text or "" for t in x.xpath(".//w:t")), x) for x in body]
    k = next(i for i, (t, _) in enumerate(rows) if t == "表2.2　業務工程表")
    assert rows[k + 1][1].tag.endswith("}tbl") and rows[k - 1][0].startswith("履行期間") and rows[k][1].xpath(".//w:keepNext") and rows[k][1].xpath(".//w:jc[@w:val='center']")
    # 番号の形ごと。計画書は「## 3. 業務概要」が章
    t2 = two.read_text(encoding="utf-8")
    for style, want in (("図1", ("表1　工", "図1　断", "表3　工程")), ("図-1", ("表-1　工", "図-1　断", "表-3　工程")), ("図3-1", ("表2-1　工", "図2-1　断", "表2-3　工程")),
                        ("図-3.1", ("表-2.1　工", "図-2.1　断", "表-2.3　工程")), ("図3.2.1", ("表2.1.1　工", "図2.2.1　断", "表2.2.2　工程")), ("図3-2-1", ("表2-1-1　工", "図2-2-1　断", "表2-2-2　工程"))):
        captions.set_style(p, style)
        got = review_plan.render(t2, p, led)
        assert all(w in got for w in want), (style, got)
    captions.set_style(p, "図3.1")
    assert "表3.1　業務概要" in review_plan.render(plan.read_text(encoding="utf-8"), p, led)
    with pytest.raises(captions.CaptionError):
        captions.set_style(p, "図A")
    # 1章だけの Word：ほかの章の表は番号を入れず、下書き表示を外せない
    single = review_plan.render(one.read_text(encoding="utf-8"), p, led)
    assert captions.ELSEWHERE in single and photofig.ELSEWHERE in single
    with pytest.raises(ValueError, match="ほかの下書き"):
        review_plan.final_guard(single, "")
    # 表のない題・同じ題の表を引いた印は残して知らせる。題のない印・ない表は [要確認]
    assert review_plan.leftover(review_plan.render("# 1 章\n\n〔表題：長い題" + "あ" * 40 + "〕\n\n本文。\n", p, led))
    twice = "〔表番号：同〕\n\n" + "〔表題：同〕\n\n| a |\n|---|\n\n" * 2
    assert review_plan.leftover(review_plan.render(twice, p, led)) == ["〔表番号：同〕"]
    for t in ("〔表番号〕", "〔表番号：ない表〕", "〔表題〕"):
        got = review_plan.expand_all(t, p)
        assert review_plan.pending(got) == 1 and not review_plan.leftover(got), t
    assert not todo.collect(p, two, led) and "〔表題：工法の比較〕" in tables.find(p)
    assert p / "drafts" / "図表番号の付け方.txt" in review_plan.table_sources(p, ["〔表題：a〕"])
    # 本文に直接書いた番号：見出し・印・枚数・題の行は見ない。基準の表は「資料の図表らしい」
    f = d / "報告書_第3章_まとめ.md"
    f.write_text("# 第3章 図1のまとめ\n\n比較は表２－１、断面は図 2.1 のとおり。表9に示す。写真3枚、平面図1、図12枚、〔図番号：a.png〕、[要確認：表5]。\n\n"
                 "道路土工要綱の指針の表2.1 による。写真1を見る。\n", encoding="utf-8")
    m = next(x for x in captions.mentions(p) if x.name == "報告書")
    assert [(r.text, r.outside, r.guess) for r in m.refs] == [("表２－１", False, "〔表番号：工法の比較〕"), ("図 2.1", False, "〔図番号：b.png〕"), ("表9", False, ""),
                                                              ("表2.1", True, ""), ("写真1", False, "")]
    said = [x[2] for x in captions.problems(p)]
    assert len(said) == 3 and "直接書かれて" in said[0] and "直接書かれて" in said[1] and "「表9」に当たる表が報告書にありません" in said[2]
    from kenkon import check
    assert sum(x.kind == "図・表の番号" for x in check.run(p)[2]) == 3
    with pytest.raises(captions.CaptionError, match="ありません"):
        captions.fix(p, {m.refs[0].key: "〔表番号：ない〕"})
    assert len(captions.fix(p, {r.key: r.guess for r in m.refs}, captions.digest(p))) == 2
    assert "比較は〔表番号：工法の比較〕、断面は〔図番号：b.png〕 のとおり。表9に" in f.read_text(encoding="utf-8")
    assert "比較は表2.1、断面は図2.1 のとおり。表9に" in docx_text(report.run(p).path)
    # 続けて書いた番号の2つ目から・長音の「ー」・勾配・出典
    f.write_text("# 第3章 まとめ\n\n表2.1、2と図ー2.1〜2.2、2次選定。すりつけ図 1/185。（設計公式集(ﾏﾆｭｱﾙ)表3-6より）\n", encoding="utf-8")
    m = next(x for x in captions.mentions(p) if x.name == "報告書")
    assert [(r.text, r.shown, r.outside) for r in m.refs] == [("表2.1", "表2.1", False), ("表2", "2", False), ("図ー2.1", "図ー2.1", False), ("図2.2", "2.2", False), ("表3-6", "表3-6", True)]
    assert m.refs[2].guess == "〔図番号：b.png〕"
    captions.fix(p, {m.refs[1].key: "〔表番号：工法の比較〕"})
    assert "表2.1、〔表番号：工法の比較〕と図ー2.1" in f.read_text(encoding="utf-8")
    # 手で書いた題を印にすると、その番号を引いている本文も印になる（同じ番号の題が2つあれば直さない）
    f.write_text("# 第3章 まとめ\n\n条件は表3-1、結果は表3-2による。\n\n表3-1　条件\n\n| a |\n|---|\n\n表3-2 結果1\n\n| a |\n|---|\n\n表3-2 結果2\n\n| a |\n|---|\n", encoding="utf-8")
    assert not captions.problems(p)
    assert len(captions.apply(p)) == 4 and "条件は〔表番号：条件〕、結果は表3-2による。" in f.read_text(encoding="utf-8")
    # 参考報告書の番号の形（文字だけの目安）
    ref = tmp_path / "_参考報告書" / "設計" / "架空_1" / "_text"
    ref.mkdir(parents=True)
    (ref / "a.txt").write_text("図 4.1 平面\n表－3．2　条件\n図4.2 縦断\n表に示す\n", encoding="utf-8")
    assert captions.ref_styles(tmp_path, "設計") == [("図3.1", ["架空_1"])]
    # ひな形に引き継ぐ：参考報告書に十分な数があるときだけ。選んである形は変えない。いま作った下書きだけ
    assert not captions.follow_ref(p, ref.parent, [plan])
    (ref / "a.txt").write_text("".join(f"表ー{i}　条件{i}\n" for i in range(1, 6)), encoding="utf-8")
    plan.write_text("# 業務計画書\n\n## 3. 業務概要\n\n〔業務概要〕\n", encoding="utf-8")
    f.write_text("# 第3章 まとめ\n\n| a |\n|---|\n", encoding="utf-8")
    said = captions.follow_ref(p, ref.parent, [plan])
    assert len(said) == 1 and "1件に題の候補" in said[0] and captions.style(p) == "図3.1" and "〔表題" not in f.read_text(encoding="utf-8")
    (p / captions.STYLE_FILE).unlink()
    assert "「図-1」" in captions.follow_ref(p, ref.parent, [plan])[0] and captions.style(p) == "図-1"


def test_reference_prepare_only(tmp_path):
    """もう読み込んだ直後は、指定した参考報告書だけを読む（ひな形作りを速くする）。"""
    from kenkon import references
    for n in ("架空_1", "架空_2"):
        d = tmp_path / "_参考報告書" / "設計" / n
        d.mkdir(parents=True)
    assert len(references.prepare(tmp_path).refs) == 2
    assert [r.name for r in references.prepare(tmp_path, only="設計/架空_2").refs] == ["架空_2"]


def test_stdyaml_cache(tmp_path):
    """基準の写しは覚えておき、ファイルが変われば読み直す。書式の誤りは覚えない。写しを読んだあとの一覧は毎回新しく作る。"""
    import os
    import yaml
    from kenkon import deliverables, roadwork, stdyaml
    f = tmp_path / "a.yaml"
    f.write_text("a: 1\n", encoding="utf-8")
    assert stdyaml.read(f) is stdyaml.read(f) and stdyaml.read(f) == {"a": 1}
    f.write_text("a: 23\n", encoding="utf-8")
    assert stdyaml.read(f) == {"a": 23}
    st = f.stat()
    f.write_text("a: 45\n", encoding="utf-8")
    os.utime(f, ns=(st.st_atime_ns, st.st_mtime_ns))      # 更新日時と大きさが同じ書き換え（Windows は日時の刻みが粗い）
    assert stdyaml.read(f) == {"a": 45}
    f.write_text("a: [1\n", encoding="utf-8")
    for _ in range(2):
        with pytest.raises(yaml.YAMLError):
            stdyaml.read(f)
    for load in (roadwork.load, deliverables.load):      # 呼んだ側で一覧を変えても、次に読む人に響かない
        first = load()[1]
        name, n = first[0].name, len(first)
        first[0].name = "変えた"
        first[0].aliases.append("変えた")
        again = load()[1]
        assert again[0].name == name and "変えた" not in again[0].aliases and len(again) == n


def test_flow(tmp_path):
    """業務のフローチャート：特記仕様書・条の業務内容から案を作り、照査と打合せを置く。直した一覧がそのまま Word の図になる。"""
    from docx import Document
    from kenkon import captions, flow, ledger, outline, review_plan
    from kenkon.docx_writer import docx_text, markdown_to_docx
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    shutil.rmtree(p / "input", ignore_errors=True)
    steps, source, notes = flow.draft(p)
    names = [s.name for s in steps]
    assert names[:3] == ["設計計画", "現地踏査", "設計条件の確認"] and names[-3:] == ["数量計算", "報告書作成", "納品"] and "第6408条" in source and not notes
    main = next(s for s in steps if s.name == "道路詳細設計")
    assert "横断設計" in main.parts and "照査" not in main.parts and "設計計画" not in main.parts
    assert [s.name for s in steps if any("照査" in x for x in s.left)] == ["設計条件の確認", "擁壁工詳細設計", "報告書作成"]
    assert (steps[0].right, steps[2].right, steps[-1].right) == (["初回打合せ"], ["中間打合せ"], ["最終打合せ"])      # 台帳の打合せ3回
    # 特記仕様書の項目があれば、そちらから
    (p / "input" / "_text").mkdir(parents=True)
    (p / "input" / "_text" / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第３条 業務内容\n（１）仮名詳細設計\n・設計計画\n・現地踏査\n・設計条件の整理検討\n・管路部設計\n・特殊部設計\n・数量計算\n・照査\n第４条 打合せ\n", encoding="utf-8")
    led = ledger.load(p)
    led.data["打合せ"]["回数"] = 5
    steps, source, _ = flow.draft(p, led)
    assert "特記仕様書" in source and [s.name for s in steps] == ["設計計画", "現地踏査", "設計条件の整理検討", "仮名詳細設計", "数量計算", "報告書作成", "納品"]
    assert steps[3].parts == ["管路部設計", "特殊部設計"] and [s.right for s in steps[2:5]] == [["中間打合せ①"], ["中間打合せ②"], ["中間打合せ③"]]
    # 調査：同じ言葉で始まる項目は1つの枠にまとめる
    led.data.update({"業務区分": "環境調査", "業務内容": [{"項目": x} for x in ("計画準備", "鳥類調査 春季調査", "鳥類調査 夏季調査", "結果の整理", "環境整備")]})
    steps, _, _ = flow.draft(p, led)
    assert [s.name for s in steps] == ["計画準備", "鳥類調査", "結果の整理", "環境整備", "報告書作成", "納品"] and steps[1].parts == ["春季調査", "夏季調査"]
    (p / "input" / "_text" / "特記仕様書.txt").unlink()
    led.data["業務内容"] = []
    assert flow.draft(p, led)[0] == [] and "業務台帳を書くか" in flow.draft(p, led)[2][0]

    # ひな形の節 → 一覧（技術者が直す）→ Word
    body = outline.prefill("業務のフローチャート", p, ledger.load(p))
    assert body[0] == flow.TOKEN and "[要確認" in body[-2] and outline.prefill("検討フロー（全体）", p, ledger.load(p)) is None
    res = flow.run(p)
    assert res.made and (p / "drafts" / flow.LIST_NAME).is_file() and "ＳＴＡＲＴ" in docx_text(res.path)
    flow.write_list(p / "drafts" / flow.LIST_NAME, [flow.Step("準備", ["A（甲、乙）", "B"], ["照査①"], ["初回打合せ", "現地確認"]), flow.Step("納品")])
    res = flow.run(p)
    assert not res.made and "道路詳細設計" in res.notes[0]
    text = review_plan.expand_all("# 計画書\n\n## フロー\n\n〔業務フロー〕\n\n本文。\n\n| a | b |\n|---|---|\n| 1 | 2 |\n", p)
    out = markdown_to_docx(text, tmp_path / "x.docx")
    t, plain = Document(str(out)).tables
    assert [c.text for c in t.rows[2].cells] == ["照査①", "→", "準備\n① A（甲、乙）\n② B", "―", "初回打合せ\n現地確認"] and t.rows[1].cells[2].text == "↓"
    assert len(t.rows) == 5 and [c.text for c in plain.rows[0].cells] == ["a", "b"]      # ふつうの表はそのまま
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n## 1. 業務フロー\n\n〔業務フロー〕\n", encoding="utf-8")
    assert not [x for b in captions.books(p) for x in b.tables if "フロー" in x.token]      # 図なので表の題はつけない
    (p / "drafts" / flow.LIST_NAME).write_text("a,b\n1,2\n", encoding="utf-8")
    assert "[要確認：業務のフローチャート" in flow.markdown(p)
    with pytest.raises(flow.FlowError):
        flow.run(p)


def test_notes_not_in_word(tmp_path):
    """ひな形・表の案内文は Word に入らない。読み手に要る注記と本文のかっこ書きは残る。"""
    from kenkon import delivery, hikari, ledger, outline, review_plan, tables, todo
    from kenkon.docx_writer import docx_text, markdown_to_docx
    assert review_plan.is_note("（会社情報（standards/company/company.json）から写した）")
    assert not review_plan.is_note("（重要種の確認位置は取扱注意のため示さない）")
    assert not review_plan.is_note("（1）業務台帳の整理（2回）") and not review_plan.is_note("（業務台帳の[要確認：発注者]）")
    assert not review_plan.is_note("【下書き】技術者の確認前")
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    led = ledger.load(p)
    titles = ["業務概要", "業務項目", "貸与資料", "成果品の内容、部数", "使用する主な機器", "使用する主な図書及び基準", "業務工程", "照査計画", "業務組織計画",
              "業務のフローチャート", "連絡体制", "安全管理", "その他", "設計条件", "打合せ計画", "位置図", "実施方針"]
    body = ["# 業務計画書", "", "【下書き】参考の業務計画書（設計/仮名/報告書.pdf）の章・節の見出しを基にしたひな形。本文は写さない。", ""]
    for n, t in enumerate(titles, 1):
        body += [f"## {n}. {t}", "", *(outline.prefill(t, p, led) or [])]
    f = p / "drafts" / "業務計画書.md"
    f.parent.mkdir(exist_ok=True)
    f.write_text("\n".join(body) + "\n本文（甲）である。\n", encoding="utf-8")
    assert f.read_text(encoding="utf-8").count("Word にするとき") >= 10
    text = review_plan.render(f.read_text(encoding="utf-8"), p, led)
    rest = review_plan.PENDING.sub("", text)
    for word in ("Word にするとき", "参考の業務計画書", "standards/", "drafts/", "schedule/", "写した", "から）"):
        assert word not in rest, word
    assert "本文（甲）である。" in rest and "監督職員の承諾を得る" in rest and "予定日は工程に合わせて" in rest
    # [要確認] の説明に例として書いた印は表にせず、使っている印にも数えない
    assert "「設計条件：樋管」 のように言葉をつける" in text and "〔設計条件：樋管〕" not in tables.find(p)
    assert hikari.lost_tokens("[要確認：〔設計条件：樋管〕 のように書く]\n\n〔成果品〕", "済んだ") == ["〔成果品〕"]
    # 一覧表の件数は Word に出る件数と同じ
    assert len(todo.collect(p, f, led)) == review_plan.pending(text)
    # 前の版で作った Word に残っていれば、成果品の確認で知らせる
    (p / "output").mkdir(exist_ok=True)
    markdown_to_docx("（Word にするとき、業務台帳の表に置き換わる）\n", p / "output" / "old.docx", draft=False)
    markdown_to_docx(review_plan.render("（Word にするとき、業務台帳の表に置き換わる）\n\n本文\n", p, led), p / "output" / "new.docx", draft=False)
    assert "案内文が 1か所" in delivery.check_file(p, "output/old.docx")[0] and delivery.check_file(p, "output/new.docx") == []
    assert "本文" in docx_text(p / "output" / "new.docx")


def test_table_column_widths(tmp_path):
    """表の列幅は書いてある長さに合わせる（No. は細く、資料名は広く）。合計は本文の幅のまま。"""
    from docx import Document
    from kenkon.docx_writer import column_widths, markdown_to_docx
    rows = [["No.", "資料名", "受領日", "備考"], ["1", "令和4年度 仮名線測量業務委託 報告書", "", ""]]
    w = column_widths(rows, 48)
    assert abs(sum(w) - 48) < 0.01 and w[0] < 5 and w[1] > 20 and w[2] >= 6
    long = column_widths([["区分", "内容", "理由"], ["甲", "あ" * 200, "い" * 100]], 48)      # 長い列があっても短い列はつぶれない
    assert abs(sum(long) - 48) < 0.01 and long[0] >= 3.5 and long[1] > long[2] > 10
    assert column_widths([["番号", "所見"], ["1", "[要確認：" + "説明" * 60 + "]"]], 48)[0] < 9
    many = column_widths([["列"] * 30, ["あ" * 9] * 30], 48)
    assert min(many) > 1 and abs(sum(many) - 48) < 0.01
    out = markdown_to_docx("| No. | 資料名 |\n|---|---|\n| 1 | 仮名線測量業務委託 報告書 |\n", tmp_path / "a.docx")
    a, b = Document(str(out)).tables[0].rows[1].cells
    assert a.width * 3 < b.width


def test_emergency_contacts(tmp_path):
    """緊急時の連絡体制：連絡先の表と順番の図。発注者・受注者は業務台帳から、消防署などは技術者が書くまで [要確認]。"""
    from docx import Document
    from kenkon import emergency, ledger, outline, plancheck, review_plan
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    led = ledger.load(p)
    led.data.update({"発注者": "架空県架空土木事務所", "監督職員": {"氏名": "架空 一郎", "電話": "000-111-2222"}})
    led.data["体制"]["主任技術者"] = "仮名 二郎"
    text = emergency.markdown(p, led)
    assert "| 発注者（監督職員） | 架空県架空土木事務所 | 架空 一郎 | 000-111-2222 | [要確認：夜間・休日の連絡先] |" in text
    assert "| 消防・救急 | [要確認：最寄りの消防署] |  | 119 |" in text and "[要確認：最寄りの救急病院]" in text
    chart = text[text.index("<!--"):]
    assert "[要確認" not in chart and "仮名 二郎" in chart and chart.index("主任技術者への連絡") < chart.index("監督職員への報告") < chart.index("事故報告書の提出")
    res = emergency.run(p)
    assert res.made and res.pending and (p / "drafts" / emergency.LIST_NAME).is_file()
    with pytest.raises(emergency.EmergencyError):
        emergency.run(p, draft=False)
    emergency.write_list(p / "drafts" / emergency.LIST_NAME, [
        emergency.Contact(emergency.OWNER, "甲事務所", "乙", "1", "2"), emergency.Contact(emergency.SELF, "丙社", "丁", "3", "4"),
        emergency.Contact(emergency.FIRE, "仮名消防署", "", "119"), emergency.Contact(emergency.POLICE, "仮名警察署", "", "110")])
    res = emergency.run(p, draft=False)
    assert not res.made and res.pending == 0
    table, chart = Document(str(res.path)).tables
    assert table.rows[1].cells[1].text == "甲事務所" and chart.rows[0].cells[2].text == "事故・災害の発生"
    assert "消防・救急 119" in chart.rows[2].cells[4].text and "丁" in chart.rows[4].cells[2].text and len(chart.rows) == 11
    # ひな形・業務計画書
    assert "〔緊急連絡体制〕" in outline.prefill("緊急時連絡体制", p, led) and "〔緊急連絡体制〕" in outline.prefill("連絡体制", p, led)
    out = review_plan.render("〔表題：緊急時の連絡先〕\n\n〔緊急連絡体制〕\n\n〔業務フロー〕\n", p, led)
    assert "表1" in out and "<!-- 業務フロー：事故・災害の発生 -->" in out and "<!-- 業務フロー -->" in out
    (p / "drafts" / emergency.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert emergency.markdown(p, led).startswith("[要確認：緊急時の連絡先")


def test_bridge_targets(tmp_path):
    """点検対象橋梁一覧：橋梁一覧の順。空欄は点検データの諸元、それもなければ [要確認]。業務台帳と橋数が違えば知らせる。"""
    from kenkon import bridgetables, ledger, outline
    p = tmp_path / "bridge"
    shutil.copytree(ROOT / "samples" / "bridge", p)
    assert "| 1 | サンプル橋 |" in bridgetables.targets_markdown(p)      # 一覧がなければ点検データの橋
    (p / "bridge" / "橋梁一覧.csv").write_text("No.,橋梁名,路線名,橋長,架設年度\n1,仮名橋,町道1号線,12.5,\n2,サンプル橋,,,\n", encoding="utf-8-sig")
    text = bridgetables.targets_markdown(p)
    assert "| 1 | 仮名橋 | 町道1号線 | [要確認：所在地] | 12.5m |" in text and "| 2 | サンプル橋 | 町道サンプル線 |" in text
    led = ledger.load(p)
    assert "一覧は 2橋だが、業務台帳の業務内容は 1橋" in text
    assert outline.prefill("点検対象橋梁一覧表", p, led)[0] == "〔点検対象橋梁一覧〕"
    one = bridgetables.expand("〔点検対象橋梁一覧：仮名橋〕", p)
    assert "仮名橋" in one and "サンプル橋" not in one and "一覧は" not in one
    for f in (p / "bridge").iterdir():
        f.unlink()
    assert "別紙一覧表から写す" in bridgetables.targets_markdown(p)
