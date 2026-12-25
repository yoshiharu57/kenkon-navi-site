"""業務の画面のボタンのまとまり（kenkon/web/actions.py）。"""

import re
from pathlib import Path

import pytest

from kenkon import progress
from kenkon.web import actions, formedit, tableedit

BASE = Path(actions.__file__).parent


def _keys(kind, tmp_path):
    return [a["key"] for g in actions.groups("R1_試し", tmp_path, kind) for a in g["acts"]]


@pytest.mark.parametrize("kind", actions.ALL)
def test_each_button_once(kind, tmp_path):
    keys = _keys(kind, tmp_path)
    assert len(keys) == len(set(keys)) and "report" in keys


@pytest.mark.parametrize("kind", actions.ALL)
def test_every_record_has_a_place(kind, tmp_path):
    """どの記録の表も、書いたあとに押すボタンの横に出る。"""
    shown = {x["label"] for g in actions.groups("R1_試し", tmp_path, kind) for x in g["links"]}
    want = {t.label for t in tableedit.TABLES.values() if kind in t.kinds} | {f.title for f in formedit.FORMS.values()}
    assert want <= shown


def test_quantity_files_are_linked(tmp_path):
    (tmp_path / "quantities").mkdir()
    (tmp_path / "quantities" / "土工.yaml").write_text("a: 1\n", encoding="utf-8")
    links = next(a for g in actions.groups("R1_試し", tmp_path, "設計") for a in g["acts"] if a["key"] == "quantity")["links"]
    assert [x["label"] for x in links] == ["土工.yaml"] and "/quantity?path=quantities%2F" in links[0]["url"]


def test_buttons_are_run_by_the_app():
    src = (BASE / "app.py").read_text(encoding="utf-8")
    known = set(re.findall(r'action == "(\w+)"', src)) | {w for m in re.findall(r"action in \(([^)]*)\)", src) for w in re.findall(r'"(\w+)"', m)}
    keys = {a[0] for _, acts in actions.GROUPS for a in acts}
    assert keys <= known, keys - known
    assert actions.FINAL <= keys and set(actions.PAGES) <= keys
    # 進み具合の「次に使うボタン」のリンク先がある（台帳は業務台帳の画面へ移る）
    page = (BASE / "templates" / "project.html").read_text(encoding="utf-8")
    there = keys | set(re.findall(r'id="act-(\w+)"', page))
    assert set(progress.BUTTONS) - {"ledger"} <= there, set(progress.BUTTONS) - there


def test_now():
    S, T, C, D = progress.Step, progress.TODO, progress.CHECK, progress.DONE
    items = [S("業務計画書（Word）", T, action="docx"), S("報告書（Word）", T, action="report"), S("現地作業の管理", T, action="sitework"),
             S("整合チェック", C, action="check"), S("業務工程表", D, action="schedule"), S("設計図書の点検（疑義）", T, action="inquiries"),
             S("修補", progress.NA, action="repairs"), S("設計業務成果概要書", T, action="docx")]
    assert [s.phase for s in items[:3]] == [progress.FIRST, progress.LAST, progress.MIDDLE] and items[-1].phase == progress.LAST
    assert [s.label for s in progress.now(items)] == ["整合チェック", "業務計画書（Word）", "設計図書の点検（疑義）"]
    for s in items[:1] + items[5:6]:
        s.status = D
    assert [s.label for s in progress.now(items)] == ["整合チェック", "現地作業の管理"]
    assert progress.now([S("a", D)]) == [] and len(progress.now([S(str(n), C) for n in range(20)])) == progress.NOW_MAX


def test_rows_in(tmp_path):
    f = tmp_path / "a.csv"
    assert actions.rows_in(f) is None
    f.write_text("区分,項目,内容\n施工方法,,\n,,\n施工方法,掘削,x\n", encoding="utf-8")
    assert actions.rows_in(f) == 1
    f.write_bytes("区分,項目\n施工,掘削\n".encode("cp932"))
    assert actions.rows_in(f) == 1


def test_split():
    assert actions._split("業務工程表を作る（Excel）") == ("業務工程表を作る", "Excel")
    assert actions._split("発注者資料（PDF）から文字を取り出す") == ("発注者資料（PDF）から文字を取り出す", "")
