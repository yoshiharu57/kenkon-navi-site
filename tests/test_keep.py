"""計算した結果を覚えておくしくみ（keep.py）と、業務一覧・検索で古い内容を出さないこと。"""

import os
from datetime import date

from kenkon import keep, progress, project, search


def test_keep_makes_again_only_when_the_mark_changes():
    k, n = keep.Keep(10_000), []
    make = lambda: n.append(1) or {"a": [len(n)]}
    first = k.get("x", 1, make)
    first["a"].append(9)                                      # 使った側が書き換えても、覚えたものは変わらない
    assert k.get("x", 1, make) == {"a": [1]} and k.get("x", 2, make) == {"a": [2]} and len(n) == 2
    small = keep.Keep(60)
    for i in range(20):
        small.get(str(i), 0, lambda: os.urandom(20))
    assert small._size <= 60 and len(small._items) < 5


def test_overview_follows_every_change(tmp_path):
    p = project.create("R9-020", "架空川橋設計業務", "設計", base=tmp_path)
    today = date(2026, 12, 1)
    a = progress.overview(p, today)
    assert a.data["業務番号"] == "R9-020" and [s.label for s in a.steps]
    made = []
    old = progress.steps
    try:
        progress.steps = lambda *x: made.append(1) or old(*x)
        progress.overview(p, today)
        assert not made
        (p / "drafts" / "業務計画書.md").write_text("# 1 業務概要\n[要確認：x]\n", encoding="utf-8")
        b = progress.overview(p, today)
        assert made and [s.detail for s in b.steps] != [s.detail for s in a.steps]
        (p / "drafts" / "業務計画書.md").unlink()                # 消しても、日が変わっても計算し直す
        assert [s.detail for s in progress.overview(p, today).steps] == [s.detail for s in a.steps]
        progress.overview(p, date(2026, 12, 2))
        assert len(made) == 3
        (p / ".history").mkdir(exist_ok=True)
        (p / ".history" / "x").write_text("a", encoding="utf-8")
        progress.overview(p, date(2026, 12, 2))
        assert len(made) == 3
    finally:
        progress.steps = old


def test_warming_up(tmp_path):
    """サーバーを起動した後に裏で作っておくもの。こわれた業務・ファイルがあっても最後まで進む。"""
    from docx import Document
    from kenkon import cli
    for n in ("R9-021", "R9-022"):
        p = project.create(n, "架空川橋設計業務", "設計", base=tmp_path)
        (p / "output").mkdir(exist_ok=True)
        d = Document()
        d.add_paragraph("架空堰")
        d.save(p / "output" / "a.docx")
        (p / "output" / "b.xlsx").write_bytes(b"x")
    (tmp_path / p.name / "ledger.json").write_text("{", encoding="utf-8")
    cli._warm(tmp_path)
    assert len([k for k in progress._overviews._items if str(tmp_path) in k]) == 1
    assert len([k for k in search._offices._items if str(tmp_path) in k]) == 2


def test_search_sees_a_rewritten_excel(tmp_path):
    from openpyxl import Workbook
    f = tmp_path / "a.xlsx"
    for i, word in enumerate(("架空堰", "架空橋梁")):
        wb = Workbook()
        wb.active.append([word])
        wb.save(f)
        os.utime(f, (1_700_000_000 + i, 1_700_000_000 + i))
        assert word in search.office(f)[0][2]
