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
    # 進み具合の「次に使うボタン」のリンク先がある（docx・form は別の欄）
    assert {k for k in progress.BUTTONS if k not in ("docx", "form", "ledger")} <= keys | {"upload"}, set(progress.BUTTONS) - keys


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
