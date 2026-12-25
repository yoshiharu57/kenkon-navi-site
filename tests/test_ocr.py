"""スキャンのページの読み取り（ocr.py）と、数量の表の読み取り（grid.py・qtytable.py）。読み取りソフトがなくても確かめられる。"""

import json
import os

import pytest
from PIL import Image, ImageDraw

from kenkon import calcread, grid, ledgerread, ocr, pdftext, progress, project, qtytable, search

HEAD = "工事区分(項目)・工種・種別・細別\t規 格\t単 位\t数量(前回)\t数量(今回)\t摘 要"
TEXT = f"""===== 設計書.pdf p.1 =====
契約番号 100-000001
===== 設計書.pdf p.2 =====
数量総括表(設計書)
{HEAD}
**測量業務**
地形測量\t\t1式\t\t\tY1A2000
現地測量 A=0.003,B=3\t作業量0.003km2\t業務\t1\t0\tSH421
現地測量 A=0.004,B=3\t作業量0.004km2\t業務\t-\t1\tSH421
路線測量(縦断測量)\t耕地\tkm\t0.02\t０．０３
打合せ\t中間のみ(中間1回)\t業務\t\t1
**直接人件費**\t\t1式
電子複写\tA4判\t枚\t\t200
橋梁詳細設計\t\t簡所\t\t1,200
"""


def make_table(path, rows, lines=True):
    """日本語の文字と罫線のある PDF（1ページ）。フォントは埋め込まない。"""
    xs, top, high = (40, 240, 380, 430, 500, 560), 780, 24
    out = []
    for r, row in enumerate(rows):
        for c, t in enumerate(row):
            out.append(f"BT /F1 9 Tf {xs[c] + 4} {top - r * high - 16} Td <{t.encode('utf-16-be').hex()}> Tj ET")
    if lines:
        bottom = top - len(rows) * high
        out += [f"{x} {bottom} m {x} {top} l S" for x in xs] + [f"{xs[0]} {top - r * high} m {xs[-1]} {top - r * high} l S" for r in range(len(rows) + 1)]
    body = "\n".join(out).encode()
    objs = [b"<</Type/Catalog/Pages 2 0 R>>", b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
            b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>",
            b"<</Length %d>>stream\n%s\nendstream" % (len(body), body),
            b"<</Type/Font/Subtype/Type0/BaseFont/HeiseiKakuGo-W5/Encoding/UniJIS-UTF16-H/DescendantFonts[6 0 R]>>",
            b"<</Type/Font/Subtype/CIDFontType0/BaseFont/HeiseiKakuGo-W5/CIDSystemInfo<</Registry(Adobe)/Ordering(Japan1)/Supplement 2>>/DW 1000/FontDescriptor 7 0 R>>",
            b"<</Type/FontDescriptor/FontName/HeiseiKakuGo-W5/Flags 4/FontBBox[-92 -250 1010 922]/ItalicAngle 0/Ascent 752/Descent -221/CapHeight 737/StemV 80>>"]
    data, at = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        at.append(len(data))
        data += b"%d 0 obj%s\nendobj\n" % (i, o)
    xref = len(data)
    data += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1) + b"".join(b"%010d 00000 n \n" % a for a in at)
    data += b"trailer<</Size %d/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % (len(objs) + 1, xref)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


def make_scan(path, pages=1):
    ims = [Image.new("L", (400, 560), 255 - i) for i in range(pages)]
    path.parent.mkdir(parents=True, exist_ok=True)
    ims[0].save(path, "PDF", save_all=True, append_images=ims[1:])


@pytest.fixture
def job(tmp_path):
    return project.create("R9-001", "架空橋詳細設計業務委託", "設計", base=tmp_path)


@pytest.fixture
def engine(monkeypatch):
    """読み取りソフトの代わり。"""
    read = []

    def page(path, no):
        read.append((path.name, no))
        return (f"契約番号 100-000009\n{no}枚目の架空堤防", 88.0) if no != 2 else ("", 0.0)
    monkeypatch.setattr(ocr, "program", lambda: "tesseract")
    monkeypatch.setattr(ocr, "_run", lambda args, data=None: "jpn\n")
    monkeypatch.setattr(ocr, "read_page", page)
    return read


def test_quantity_rows():
    t = qtytable.from_text(TEXT, {2})
    assert [(r.item, r.spec, r.unit, r.qty) for r in t.rows] == [
        ("現地測量", "作業量0.004km2", "業務", 1), ("路線測量(縦断測量)", "耕地", "km", 0.03), ("橋梁詳細設計", "", "箇所", 1200)]
    assert t.pages == [2] and [r.item for r in t.meetings] == ["打合せ"] and t.dropped == ["現地測量（作業量0.003km2）"]
    assert "今回" in qtytable.note(t) and "0 の行は入れていない" in qtytable.note(t) and "打合せの行" in qtytable.note(t)


def test_unread_units_are_left_blank():
    rows = f"===== a.pdf p.1 =====\n{HEAD}\n道路詳細設計\t\t迷称\t\t1\n橋台詳細設計\t\t基\t\t1l\n護岸詳細設計\t\tkm\t\t\n樋管設計\t\t1式\t\t\n築堤詳細設計\t\t< m\t\t2\n"
    t = qtytable.from_text(rows, {1})
    assert [(r.unit, r.qty) for r in t.rows] == [("", 1), ("基", None), ("km", None), ("", 2)] and "護岸詳細設計（数量が読めない）" in qtytable.note(t) and "単位「迷称」" in qtytable.note(t) and "数量「1l」" in qtytable.note(t)
    assert [r.item for r in qtytable.from_text(rows).rows] == ["道路詳細設計", "築堤詳細設計"]        # Excel の表なら、数量の読めない行は表の行ではないとみる


def test_plain_excel_headings():
    t = qtytable.from_text("===== b.xlsx p.1 =====\n［内訳］\nNo\t名称\t形状寸法\t単位\t数量\n1\t護岸詳細設計\tL=120m\tkm\t0.12\n2\t消費税\t\t式\t1\n\n合計\t\t\t\t3")
    assert [(r.item, r.spec, r.qty) for r in t.rows] == [("護岸詳細設計", "L=120m", 0.12)] and not t.changed


def test_table_in_a_text_pdf(job):
    # 単位を2文字にしているのは、日本語フォントのない機械では pdfium が1文字だけのマスを返さないため（そのときも「単位なし」と知らせる）
    f = job / "input" / "設計書.pdf"
    make_table(f, [["工種", "規格", "単位", "数量", "摘要"], ["橋梁詳細設計", "橋長20m", "箇所", "2", ""], ["地質調査", "", "", "3", ""], ["業務価格", "", "式", "1", ""]])
    pdftext.extract_dir(job / "input", job / "input" / "_text")
    c = next(c for c in ledgerread.run(job).items if c.field == "業務内容")
    assert c.value == [{"項目": "橋梁詳細設計", "数量": 2, "単位": "箇所", "備考": "橋長20m"}, {"項目": "地質調査", "数量": 3, "単位": "", "備考": ""}]
    assert c.source == "設計書 p.1 数量の表" and c.file == "input/設計書.pdf" and "表と見比べる" in c.note and "地質調査（単位なし）" in c.note
    make_table(f, [["工種", "規格", "単位", "数量", "摘要"], ["橋梁詳細設計", "橋長20m", "橋", "2", ""]], lines=False)     # 罫線がなければ拾わない
    assert not qtytable.from_pdf(f, [(1, "工種 規格 単位 数量")]).rows


def test_grid_follows_a_slanted_table():
    im = Image.new("L", (1000, 700), 255)
    d = ImageDraw.Draw(im)
    for y in range(100, 601, 100):
        d.line((100, y, 900, y), fill=0, width=3)
    for x in (100, 400, 700, 900):
        d.line((x, 100, x, 600), fill=0, width=3)
    for y in range(110, 600, 12):                                  # 字下げの目印の点線は列の区切りにしない
        d.line((250, y, 250, y + 4), fill=0, width=2)
    d.rectangle((450, 230, 480, 260), fill=0)
    for angle in (0, 0.8, -1.2):
        g, = grid.tables(grid.straight(im.rotate(angle, Image.BICUBIC, fillcolor=255)))
        assert (g.rows, g.cols) == (5, 3)
    g, = grid.tables(im)
    clean = grid.without_lines(im, g)
    assert clean.getpixel((100, 300)) == 255 and clean.getpixel((465, 245)) == 0 and clean.getpixel((250, 224)) == 255
    assert not grid.tables(Image.new("L", (600, 600), 255))


def test_reading_scans_and_going_on(job, engine):
    scan = job / "input" / "特記仕様書.pdf"
    make_scan(scan, 3)
    out = pdftext.extract_dir(job / "input", job / "input" / "_text")
    assert out[0][1] == [1, 2, 3]
    step = lambda: [s for s in progress.steps(job, __import__("kenkon.ledger", fromlist=["load"]).load(job)) if s.action == "ocr"]
    assert "3ページ" in step()[0].detail and step()[0].status == progress.TODO
    seen = []
    res = ocr.run(job, nos=[1], tell=lambda done, total, name: seen.append((done, total, name)))
    assert res.done == {"特記仕様書.pdf": [1]} and seen[0] == (0, 1, "特記仕様書.pdf") and seen[-1][:2] == (1, 1)
    res = ocr.run(job)                                             # 読んだページは飛ばす
    assert sorted(engine) == [("特記仕様書.pdf", 1), ("特記仕様書.pdf", 2), ("特記仕様書.pdf", 3)] and res.blank == {"特記仕様書.pdf": [2]}
    assert "2ページ" in ocr.message(res) and "見比べて" in ocr.message(res) and not ocr.todo(job) and not step()
    text = (job / "input" / "_text" / "特記仕様書.txt").read_text(encoding="utf-8")
    assert text.startswith("（スキャンの読み取り：p.1、3 は") and "3枚目の架空堤防" in text
    assert "3枚目" in pdftext.extract_dir(job / "input", job / "input" / "_text")[0][0].read_text(encoding="utf-8")     # 取り出し直しても残る
    c = next(c for c in ledgerread.run(job).items if c.page == 1)
    assert c.note.startswith(ocr.NOTE)
    r = search.run("架空堤防", job, standards=False)
    assert [h.where for h in r.docs[0].hits] == ["p.1（機械の読み取り）", "p.3（機械の読み取り）"] and any("機械で読み取った文字でさがした" in n for n in r.notes)
    make_scan(scan, 2)                                             # 差し替えたら、前の読み取りは使わない
    assert ocr.load(job, scan).pages == {} and ocr.todo(job) == {scan: [1, 2]}
    ocr.run(job)
    scan.unlink()
    ocr.forget(job, scan)
    assert not (job / "input" / "_text" / "特記仕様書.txt").exists() and not list((job / ocr.DIR).iterdir())


def test_stop_and_bad_pages(job, engine, monkeypatch):
    make_scan(job / "input" / "設計書.pdf", 4)
    monkeypatch.setattr(ocr, "read_page", lambda path, no: (_ for _ in ()).throw(ocr.OcrError("時間がかかりすぎた")) if no == 1 else ("x", 30.0))
    monkeypatch.setattr(os, "cpu_count", lambda: 1)
    n = iter([False, False, True])
    res = ocr.run(job, stop=lambda: next(n))
    assert res.stopped and res.count == 1 and "p.1：時間がかかりすぎた" in res.notes[0] and res.low == {"設計書.pdf": [2]}
    assert "続きから" in ocr.message(res) and list(ocr.todo(job).values()) == [[1, 3, 4]]


def test_scanned_calculation_sheet(job, engine, monkeypatch):
    f = job / "delivery" / "安定計算書.pdf"
    make_scan(f)
    make_scan(job / "delivery" / "図面.pdf")
    monkeypatch.setattr(ocr, "read_page", lambda path, no: ("滑動 Fs = 1.62 ≧ 1.50", 90.0))
    assert list(ocr.todo(job)) == [f]                              # 成果品の図面は読まない
    ocr.run(job, only="delivery/安定計算書.pdf")
    texts, scans = calcread.read(job, f)
    assert scans == {1} and calcread.pages(f, texts) == [(1, 1)] and calcread.pages(f) == []
    from kenkon import calcs
    ok = calcs.Item("A1", name="滑動", value="1.62", sign=calcs.GE, limit="1.50", page="安定計算書.pdf p.1")
    ng = calcs.Item("A1", name="滑動", value="1.26", sign=calcs.GE, limit="1.50", page="安定計算書.pdf p.1")
    assert calcread.verify(job, [ok]) == [] and "読み違いのこともある" in calcread.verify(job, [ng])[0]


def test_without_the_program(job, monkeypatch, tmp_path):
    monkeypatch.setattr(ocr, "program", lambda: "")
    make_scan(job / "input" / "設計書.pdf")
    pdftext.extract_dir(job / "input", job / "input" / "_text")
    assert "入っていません" in ocr.missing()
    with pytest.raises(ocr.OcrError):
        ocr.run(job)
    from kenkon import ledger
    st, = [s for s in progress.steps(job, ledger.load(job)) if s.action == "ocr"]
    assert st.status == progress.NA
    monkeypatch.undo()
    exe = tmp_path / "tesseract.exe"
    exe.write_bytes(b"")
    monkeypatch.setenv(ocr.ENV, str(tmp_path))
    assert ocr.program() == str(exe)
    monkeypatch.setenv(ocr.ENV, str(tmp_path / "ない.exe"))
    assert ocr.program() == ""


def test_joining_words():
    w = lambda x, t, wide=30: ocr._Word(x, 0, wide, 30, 90, t)
    assert ocr._join([w(0, "第"), w(32, "1", 14), w(48, "条"), w(110, "適"), w(142, "用")]) == "第1条 適用"
    assert ocr._trim("- 打合せ ・ |") == "打合せ" and ocr._NOISE.fullmatch("・ ー") and ocr.ranges([1, 2, 3, 7]) == "1〜3、7"


@pytest.mark.skipif(bool(ocr.missing()), reason="このパソコンに Tesseract（日本語）が入っていない")
def test_real_program(tmp_path):
    im = Image.new("L", (1200, 300), 255)
    ImageDraw.Draw(im).text((80, 100), "ABC 12345", fill=0, font_size=90)
    text, conf = ocr.read_image(im)
    assert "12345" in text.replace(" ", "") and conf > 40


def test_saved_file_is_hidden_from_other_lists(job, engine):
    make_scan(job / "input" / "設計書.pdf")
    ocr.run(job)
    f, = (job / ".ocr").iterdir()
    assert f.name == "input__設計書.pdf.json" and set(json.loads(f.read_text(encoding="utf-8"))) == {"sha", "pages"}
    assert [x.name for x in pdftext.sources(job / "input")] == ["設計書.pdf"]
