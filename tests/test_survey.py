"""現地踏査の記録と 〔現地踏査〕・現地踏査報告書（kenkon/survey.py）。"""

import shutil
from pathlib import Path

import pytest

from kenkon import conditions, ledger, photobook, progress, review_plan, survey

ROOT = Path(__file__).resolve().parent.parent
I = survey.Item


@pytest.fixture
def job(tmp_path):
    from PIL import Image
    p = tmp_path / "design"
    shutil.copytree(ROOT / "samples" / "design", p)
    shutil.rmtree(p / "photos", ignore_errors=True)
    (p / "photos").mkdir()
    (p / "drafts").mkdir(exist_ok=True)
    for n, c in ((1, "gray"), (2, "green")):
        Image.new("RGB", (640, 480), c).save(p / "photos" / f"P00{n}.jpg")
    photobook.write_list(p / "photos" / photobook.LIST_NAME, [
        photobook.Photo("1", "P001.jpg", text="起点側の歩道"), photobook.Photo("2", "P002.jpg", text="水路")])
    return p


def _write(p, *items):
    survey.write_list(p / "drafts" / survey.LIST_NAME, list(items))


def test_table_photos_and_differences(job):
    _write(job, I("2026-07-01", "No.0 付近", "交通", "歩道が狭い", "歩道の幅を確かめる", "なし", "P001.jpg"),
           I("2026/7/2", "No.5", "河川・排水", "水路がある", "", "図面にない水路", "P002.jpg、P001.jpg"))
    text = review_plan.expand_all(survey.TOKEN, job)
    assert "令和8年7月1日、令和8年7月2日に行った" in text
    assert "| 1 | No.0 付近 | 交通 | 歩道が狭い | 歩道の幅を確かめる | 写真1 |" in text
    assert "[要確認：設計への反映（なければ「なし」）] | 写真2、写真1 |" in text
    assert "- No.2　No.5：図面にない水路" in text
    assert text.count("](photos/P001.jpg)") == 1 and "![写真2　水路](photos/P002.jpg)" in text


def test_no_difference_and_blank(job):
    _write(job, I("2026-07-01", "A", "", "x", "なし", "なし"))
    assert "相違する事項は、確認されなかった" in survey.markdown(job)
    _write(job, I("", "A", "", "x", "なし", ""))
    t = survey.markdown(job)
    assert "確認されなかった" not in t and "No.1 の貸与資料との相違の有無" in t and "[要確認：踏査日]" in t


def test_run(job):
    from docx import Document
    res = survey.run(job)
    assert res.path is None and res.created and not (job / "drafts" / survey.REPORT_NAME).exists()
    assert "drafts/" + survey.LIST_NAME not in conditions._surveyed(job)      # 見出しだけ
    _write(job, I("7月1日", "No.5", "水路", "水路がある", "なし", "図面にない水路", "P009.jpg"))
    res = survey.run(job)
    notes = "\n".join(res.notes)
    assert "YYYY-MM-DD" in notes and "写真一覧にない写真：P009.jpg" in notes and "第1209条第3項" in notes and "（水路）" in notes
    assert res.drafted and res.path.name == survey.OUT_NAME and res.pending
    with pytest.raises(survey.SurveyError):
        survey.run(job, draft=False)
    # 書いた下書きは書き換えない。協議の行があれば知らせない
    d = job / "drafts" / survey.REPORT_NAME
    d.write_text("# 現地踏査報告書\n\n〔現地踏査〕\n\n技術者の文\n", encoding="utf-8")
    _write(job, I("2026-07-01", "No.5", "河川・排水", "水路がある", "なし", "図面にない水路", "P002.jpg"))
    conditions.write_list(job / "drafts" / conditions.LIST_NAME, [conditions.Condition(conditions.DIFF, "水路", "図面にない")])
    res = survey.run(job, draft=False)
    assert not res.drafted and not res.notes and not res.pending and "技術者の文" in d.read_text(encoding="utf-8")
    doc = Document(str(res.path))
    assert len(doc.inline_shapes) == 1
    step = next(x for x in progress.steps(job, ledger.load(job)) if x.label == "現地踏査報告書")
    assert step.status == progress.DONE


def test_broken_table(job):
    (job / "drafts" / survey.LIST_NAME).write_text("a\n1\n", encoding="utf-8")
    assert survey.markdown(job).startswith("[要確認：現地踏査の記録（") and not survey.recorded(job)
    with pytest.raises(survey.SurveyError):
        survey.run(job)


def test_titles():
    for t in ("現地踏査", "現地踏査結果", "現地踏査の結果"):
        assert survey.TITLES.fullmatch(t)
    for t in ("現地踏査計画", "現地調査", "現況写真"):
        assert not survey.TITLES.fullmatch(t)
