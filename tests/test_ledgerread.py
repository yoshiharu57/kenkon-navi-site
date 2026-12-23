"""設計書・特記仕様書・契約書から業務台帳の値の候補を読み取る（架空の資料）。"""

import json
import os
import time

from kenkon import ledger, ledgerread, project

SPEC = """===== 特記仕様書.pdf p.1 =====
特 記 仕 様 書
第１条（適用範囲）
本特記仕様書は、橋梁詳細設計業務委託 架空川その ２１（試験道単）（以下「本業務」と
いう。）に適用し、これ以外は栃木県業務委託共通仕様書（令和２（2020）年版）による。
第２条（業務目的）
本業務は、一級河川架空川の改修に伴い、見本市架空町地内において橋梁の詳細設計を行う
ことを目的とする。
第３条（業務期間）
契約の日から起算して１００日間とする。
第４条（業務内容）
業務内容は以下のとおりとする。
１ 橋梁詳細設計   １橋
  （１）設計計画
  １０ 断面程度の検討を行う。
２ 護岸詳細設計 Ｌ＝1,400.0ｍ【片岸延長】
３用地幅の検討
４ 打合せ協議
【209-123456】

===== 特記仕様書.pdf p.2 =====
（打合せ協議）
第５条 打合せ協議は、業務着手時、中間（２回：基本事項の決定完了時、設計３回の
うちの１回）、成果品納入時の計４回とする。
（資料の貸与）
第６条 次の資料を貸与する。
・令和４年度  測量業務委託 架空川その１１（試験道単）成果品とその他の関連する資料のうち監督員が
指示するもの
・地質調査報告書
（赤黄チェックの実施）
第７条 共通仕様書第１１０８条に定めるもののほか、赤黄チェックを行う。
（成果品）
第８条 成果品は次のとおりとする。
（１）報告書（A4版）…………２ 部
（２）電子媒体（CD-R）  ２部（正・副）
電子媒体（CD-R）２部は、 「正」を見本土木事務所、「副」をセンターに提出するものとする。
第９条（疑義）
疑義が生じた場合は協議する。
【209-123456】
"""
DEED = """===== 契約書.pdf p.1 =====
業 務 委 託 契 約 書
業 務 名   橋梁詳細設計業務委託 架空川その２１（試験道単）
契約年月日 令和８年６月１日
履行期間 令和８年６月２日 から 令和９年２月２６日 まで
業務委託料 ￥１２，３４５，０００円
発注者 栃木県 見本土木事務所長
"""


def _project(tmp_path, **files):
    p = project.create("R8-001", "見本", "設計", tmp_path)
    (p / "input" / "_text").mkdir(parents=True, exist_ok=True)
    for name, text in files.items():
        (p / "input" / f"{name}.pdf").write_bytes(b"x")
        (p / "input" / "_text" / f"{name}.txt").write_text(text, encoding="utf-8")
    return p


def _of(res, name):
    return [c for c in res.items if c.field == name]


def test_read_spec(tmp_path):
    p = _project(tmp_path, 特記仕様書=SPEC)
    before = (p / "ledger.json").read_bytes()
    res = ledgerread.run(p)
    one = {k: _of(res, k)[0] for k in ledgerread.FIELDS if _of(res, k)}
    assert one["業務番号"].value == "209-123456" and "欄外" in one["業務番号"].source
    assert one["業務名"].value == "橋梁詳細設計業務委託 架空川その２１（試験道単）" and one["業務名"].source == "特記仕様書 p.1 第1条"
    assert one["業務箇所"].value == "一級河川架空川 見本市架空町地内" and "目安" in one["業務箇所"].note
    # 項目だけ。「１０ 断面程度」・中の（１）・打合せは入れない。数量のない項目は空のまま
    assert [(r["項目"], r["数量"], r["単位"], r["備考"]) for r in one["業務内容"].value] == [
        ("橋梁詳細設計", 1, "橋", ""), ("護岸詳細設計", 1400, "m", "片岸延長"), ("用地幅の検討", None, "", "")]
    assert "1件" in one["業務内容"].note
    assert one["適用基準"].value == ["栃木県業務委託共通仕様書（令和２（2020）年版）"]
    assert one["打合せ回数"].value == 4 and one["打合せ時期"].value == ["業務着手時", "中間（2回）", "成果品納入時"]   # 「設計３回」を「計3回」と読まない
    assert one["打合せ回数"].source == "特記仕様書 p.2 第5条"
    assert one["貸与資料"].value == ["令和４年度 測量業務委託 架空川その１１（試験道単）成果品とその他の関連する資料のうち監督員が指示するもの", "地質調査報告書"]
    assert one["成果品"].value == ["報告書（A4版） ２部", "電子媒体（CD-R） ２部（正・副）"]
    assert one["発注者"].value == "見本土木事務所" and "契約書で確かめる" in one["発注者"].note
    assert one["特記事項"].value == ["赤黄チェックの実施（特記仕様書 第7条）"]
    # 日数だけの期間は、契約日がなければ日付にしない
    assert one["完了"].value == "" and "100日間" in one["完了"].note
    assert (p / "ledger.json").read_bytes() == before          # 台帳は書き換えない


def test_days_and_compare(tmp_path):
    p = _project(tmp_path, 特記仕様書=SPEC)
    d = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    d.update({"契約日": "2026-06-01", "業務名": "橋梁詳細設計業務委託　架空川その21(試験道単)", "打合せ": {"回数": 5, "時期": ["業務着手時", "中間打合せ（2回）", "成果品納入時"]},
              "発注者": "[要確認：発注者]", "業務内容": [{"項目": "橋梁詳細設計", "数量": 1.0, "単位": "橋", "備考": "x"}]})
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    res = ledgerread.run(p)
    state = {c.field: c.state for c in res.items}
    assert _of(res, "完了")[0].value == "2026-09-08"            # 契約の日を1日目として100日目
    assert state["業務名"] == ledgerread.SAME                    # 全角・半角、空白の違いは同じ
    assert state["打合せ時期"] == ledgerread.SAME
    assert state["打合せ回数"] == ledgerread.DIFF and _of(res, "打合せ回数")[0].now == "5"
    assert state["発注者"] == ledgerread.BLANK and state["業務内容"] == ledgerread.DIFF
    d["業務内容"] += [{"項目": "護岸詳細設計", "数量": 1400.0, "単位": "ｍ", "備考": ""}, {"項目": "用地幅の検討", "数量": None, "単位": "", "備考": ""}]
    assert {c.field: c.state for c in ledgerread.run(p, d).items}["業務内容"] == ledgerread.SAME


def test_deed_and_other_papers(tmp_path):
    p = _project(tmp_path, 特記仕様書=SPEC, 契約書=DEED, 過年度報告書=SPEC.replace("架空川", "別の川"), 設計書="===== 設計書.pdf p.1 =====\n\n")
    res = ledgerread.run(p)
    val = {k: [c.value for c in _of(res, k)] for k in ledgerread.FIELDS}
    assert val["契約日"] == ["2026-06-01"] and val["着手"] == ["2026-06-02"] and val["契約金額"] == [12345000]
    assert "2027-02-26" in val["完了"] and "栃木県見本土木事務所" in val["発注者"]
    assert val["業務名"] == ["橋梁詳細設計業務委託 架空川その２１（試験道単）"]      # 2つの資料で同じ値は1つにまとめる
    notes = "\n".join(res.notes)
    assert "読んでいない資料：過年度報告書.pdf" in notes and "別の川" not in str(val)
    assert "スキャン）は読めない：設計書.pdf" in notes and "値が違う欄：発注者" in notes


def test_changed_spec_comes_first(tmp_path):
    res = ledgerread.run(_project(tmp_path, 特記仕様書=SPEC, 特記仕様書_変更=SPEC.replace("特記仕様書.pdf", "特記仕様書_変更.pdf").replace("２回：", "３回：").replace("計４回", "計５回")))
    assert [(c.value, c.source.split(" ")[0]) for c in _of(res, "打合せ回数")] == [(5, "特記仕様書_変更"), (4, "特記仕様書")]
    assert "打合せ回数" in res.notes[-1]


def test_chapter_and_numbered_style(tmp_path):
    chap = """===== 特記仕様書.pdf p.1 =====
第２章 業務内容
第１条（計画準備）
計画書を作成する。
第２条（現地踏査）
踏査を行う。
第３条（打合せ協議）
・業務着手時
・業務の中間時（２回）内１回は本庁協議
・成果品納入時
第３章 成果品等
・業務委託報告書 １部
"""
    res = ledgerread.run(_project(tmp_path / "a", 特記仕様書=chap))
    assert [r["項目"] for r in _of(res, "業務内容")[0].value] == ["計画準備", "現地踏査"] and _of(res, "業務内容")[0].source.endswith("第2章（業務内容）")
    assert _of(res, "打合せ回数")[0].value == 4 and "足した" in _of(res, "打合せ回数")[0].note
    assert _of(res, "成果品")[0].value == ["業務委託報告書 １部"]
    plain = """===== 特記仕様書.pdf p.1 =====
業 務 委 託 特 記 仕 様 書
設計業務委託 架空線その３１（試験道単）
一般国道 ９９９号 見本市架空町
１ 定義
（１）この仕様書は本業務に適用する。
２ 業務内容
○歩道詳細設計
（１）設計計画
○電線共同溝予備設計
（１）設計計画
３ 成果品の提出
（１）共通仕様書に定めるもの
報告書 A4 版（１部）
"""
    res = ledgerread.run(_project(tmp_path / "b", 特記仕様書=plain))
    assert _of(res, "業務名")[0].value == "設計業務委託 架空線その３１（試験道単）"
    assert _of(res, "業務箇所")[0].value == "一般国道 ９９９号 見本市架空町"
    assert [r["項目"] for r in _of(res, "業務内容")[0].value] == ["歩道詳細設計", "電線共同溝予備設計"]
    assert _of(res, "成果品")[0].value == ["報告書 A4版（１部）"]


def test_number_without_space(tmp_path):
    """PDF から取り出した文字で、番号のあとの空白が落ちていても項目を読む。数と単位は番号とみない。"""
    text = SPEC.replace("１ 橋梁詳細設計   １橋", "１橋梁詳細設計 １橋").replace("２ 護岸", "２箇所の現場を見る。\n２護岸").replace("４ 打合せ", "４打合せ")
    res = ledgerread.run(_project(tmp_path, 特記仕様書=text))
    assert [(r["項目"], r["数量"]) for r in _of(res, "業務内容")[0].value] == [("橋梁詳細設計", 1), ("護岸詳細設計", 1400), ("用地幅の検討", None)]


def test_missing_and_old_text(tmp_path):
    p = _project(tmp_path)
    assert "ありません" in ledgerread.run(p).notes[0]
    (p / "input" / "特記仕様書.pdf").write_bytes(b"x")
    assert "まだ取り出していない資料：特記仕様書.pdf" in ledgerread.run(p).notes[0]
    f = p / "input" / "_text" / "特記仕様書.txt"
    f.parent.mkdir(exist_ok=True)
    f.write_text(SPEC, encoding="utf-8")
    os.utime(f, (time.time() - 99, time.time() - 99))
    assert any("後に変わった資料" in n for n in ledgerread.run(p).notes)


def test_long_text_is_fast(tmp_path):
    """長い資料でも、画面を開くのを待たせない。"""
    page = "本仕様書は、一般的な事項について定めるもので、（１）から（９）までの各項目を 含むものとする 業務の 内容 \n" * 40
    text = "".join(f"===== 設計書.pdf p.{i} =====\n第{i}条（業務内容）\n{page}\n" for i in range(1, 200))
    p = _project(tmp_path, 設計書=text)
    t = time.time()
    ledgerread.run(p)
    assert time.time() - t < 5


def test_cli(tmp_path, capsys):
    from kenkon import cli
    p = _project(tmp_path, 特記仕様書=SPEC)
    cli.main(["ledgerread", str(p)])
    out = capsys.readouterr().out
    assert "[空欄] 業務名：橋梁詳細設計業務委託" in out or "[違う] 業務名" in out
    assert "読み取れなかった欄：契約日" in out and "書き換えていません" in out
    assert ledger.load(p).get("契約日") in ("", None)
