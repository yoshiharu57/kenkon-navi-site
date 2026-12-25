"""言葉でさがす（kenkon/search.py）。"""

import json

import pytest

from kenkon import search


@pytest.fixture
def work(tmp_path):
    p = tmp_path / "R8-1_見本"
    for d in ("input/_text", "drafts", "output"):
        (p / d).mkdir(parents=True)
    (p / "input" / "特記仕様書.pdf").write_bytes(b"%PDF-1.4")
    (p / "input" / "設計書.pdf").write_bytes(b"%PDF-1.4")
    (p / "input" / "_text" / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第１条 適用\n===== 特記仕様書.pdf p.2 =====\n着 手 時 に 打 ち 合\nわせ を行う。設計速度は４０km/h\n"
        "===== 特記仕様書.pdf p.3 =====\n\n", encoding="utf-8")
    (p / "ledger.json").write_text(json.dumps({"業務名": "架空川橋設計業務", "業務内容": [{"項目": "打合せ", "数量": 3}]}, ensure_ascii=False), encoding="utf-8")
    (p / "drafts" / "報告書_第1章.md").write_text("# 1 概要\n\n打合せは着手時に行う。\n", encoding="utf-8")
    (p / "drafts" / "質疑応答.csv").write_text("区分,内容\n質問,設計速度は40km/hか\n", encoding="utf-8-sig")
    (p / "output" / "報告書.docx").write_bytes(b"x")
    return p


def _where(res):
    return {(d.group, h.where) for d in res.docs for h in d.hits}


def test_same_word_in_different_writing(work):
    """用語統一表の書き方の違い、文字の間の空白・改行、すべての言葉が同じページにあること。"""
    got = _where(search.run("打合せ 着手時", work, standards=False))
    assert got == {(search.PAPER, "p.2"), (search.DRAFT, "3行目（1 概要）")}
    assert (search.LEDGER, "業務内容") in _where(search.run("打ち合わせ", work, standards=False))


def test_windows_newlines(work):
    """Windows で取り出した文字・記録（改行が CRLF）もさがせる。"""
    want = _where(search.run("打合せ 着手時", work, standards=False))
    for f in [work / "input/_text/特記仕様書.txt", *(work / "drafts").iterdir()]:
        f.write_bytes(f.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n"))
    assert _where(search.run("打合せ 着手時", work, standards=False)) == want and len(want) == 2


def test_numbers_and_width(work):
    """全角と半角は同じ。別の数の途中には当てない。"""
    assert {g for g, _ in _where(search.run("40KM/H", work, standards=False))} == {search.PAPER, search.RECORD}
    assert not search.run("0km", work, standards=False).docs
    assert search.pattern("20").search("2020年") is None and search.pattern("20").search("幅20m")


def test_says_what_it_did_not_search(work):
    res = search.run("適用", work, standards=False)
    assert "input/設計書.pdf" in res.skipped
    assert any("1件" in n and "取り出していない" in n for n in res.notes) and any("スキャン" in n for n in res.notes)


@pytest.mark.parametrize("bad", ["", "　", "あ", "3", "a b", "あ" * 61, "橋 " * 7])
def test_bad_words(bad):
    with pytest.raises(search.SearchError):
        search.split(bad)


def test_marks_are_literal():
    """記号はそのままの文字としてさがす。"""
    assert search.mark("第1条(1)と第11条", "条(1)") == [("第1", False), ("条(1)", True), ("と第11条", False)]
    assert search.mark("文", "") == [("文", False)]


def test_originals_match_the_pdfs():
    """取り出しておいた文字が、いまの原本の PDF のものか（差し替えたら python -m kenkon.search）。"""
    data = search.originals()
    assert set(data) == {rel for rel, _ in search.ORIGINALS}
    assert {rel: search._sha(search.STANDARDS / rel) for rel in data} == {rel: d["sha256"] for rel, d in data.items()}
    pdfs = {f.relative_to(search.STANDARDS).as_posix() for f in search.STANDARDS.rglob("*.pdf")}
    assert pdfs == set(data)
    assert all((search.STANDARDS / rel).is_file() for rel, _ in search.POINT_FILES)


def test_finds_an_article():
    res = search.run("テクリス 100万円")
    hit = next(d for d in res.docs if d.group == search.ORIGINAL and "共通編" in d.label)
    assert hit.hits[0].page > 0 and "紙面" in hit.hits[0].where


def test_references(tmp_path):
    d = tmp_path / "_参考報告書" / "設計" / "参考A"
    (d / "_text").mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4")
    (d / "_text" / "報告書.txt").write_text("===== 報告書.pdf p.1 =====\n護岸の形式\n", encoding="utf-8")
    res = search.run("護岸", standards=False, projects=tmp_path)
    assert [(x.path, x.hits[0].page) for x in res.docs] == [("設計/参考A/報告書.pdf", 1)]
    assert not search.run("護岸", standards=False, projects=tmp_path, kind="環境調査").docs


def test_word_excel_and_pdf(tmp_path):
    """作った Word・Excel・PDF もさがす。壊れたファイルは、さがしていないファイルに出す。"""
    from docx import Document
    from openpyxl import Workbook
    from kenkon import project
    p = project.create("R9-010", "架空川橋設計業務", "設計", base=tmp_path)
    d = Document()
    d.add_paragraph("はじめに")
    d.add_page_break()
    d.add_paragraph("架空堰の計画高水位を示す。")
    for x in ("output", "delivery"):
        (p / x).mkdir(exist_ok=True)
    d.save(p / "output" / "報告書.docx")
    wb = Workbook()
    wb.active.title = "集計"
    wb.active.append(["項目", "数量"])
    wb.active.append(["架空堰の計画高水位", 12.3])
    wb.save(p / "delivery" / "数量.xlsx")
    (p / "output" / "壊れた.xlsx").write_bytes(b"x")
    (p / "output" / "古い.xls").write_bytes(b"x")
    (p / "drafts" / "章.md").write_text("架空堰の計画高水位", encoding="utf-8")
    r = search.run("架空堰 計画高水位", p, standards=False)
    assert [(x.group, x.path, x.hits[0].where) for x in r.docs] == [
        (search.DRAFT, "drafts/章.md", "1行目"), (search.OFFICE, "delivery/数量.xlsx", "シート「集計」"), (search.OFFICE, "output/報告書.docx", "p.2（目安）")]
    assert r.docs[1].hits[0].after.endswith("｜12.3") and sorted(r.skipped) == ["output/古い.xls", "output/壊れた.xlsx"]
