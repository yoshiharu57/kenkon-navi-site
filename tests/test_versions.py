"""変更の履歴（kenkon/versions.py と画面）。"""

import pytest

from kenkon import versions as vs

from test_web import _csrf, _login, web  # noqa: F401


@pytest.fixture()
def job(tmp_path):
    p = tmp_path / "業務"
    (p / "drafts").mkdir(parents=True)
    (p / "input").mkdir()
    (p / "ledger.json").write_text("{}", encoding="utf-8")
    return p


def test_capture_restore(job):
    f = job / "drafts" / "a.md"
    f.write_text("一\n", encoding="utf-8")
    (job / "input" / "名簿.txt").write_text("秘", encoding="utf-8")
    assert {(v.path, v.action) for v in vs.capture(job)} == {("drafts/a.md", vs.FIRST), ("ledger.json", vs.FIRST)}
    assert vs.capture(job) == []
    f.write_text("二\n", encoding="utf-8")
    two, = vs.capture(job, "taro", "文字で編集")
    f.unlink()
    gone, = vs.capture(job, "taro", "削除")
    assert (two.user, two.action, gone.sha) == ("taro", "文字で編集", "")
    first = next(v for v in vs.log(job) if v.path == "drafts/a.md")
    assert vs.previous(job, gone).id == two.id and vs.previous(job, first) is None
    with pytest.raises(vs.VersionError):
        vs.content(job, gone)
    with pytest.raises(vs.VersionError):                  # いまの内容が見比べたときと違う
        vs.restore(job, first.id, "x")
    vs.restore(job, first.id, "")
    assert f.read_text(encoding="utf-8") == "一\n"
    with pytest.raises(vs.VersionError):
        vs.find(job, "nai")


def test_limits(job, monkeypatch):
    monkeypatch.setattr(vs, "KEEP", 3)
    f = job / "drafts" / "a.md"
    for i in range(6):
        f.write_text(f"{i}\n", encoding="utf-8")
        vs.capture(job)
    mine = [v for v in vs.log(job) if v.path == "drafts/a.md"]
    assert [vs.content(job, v) for v in mine] == [b"3\n", b"4\n", b"5\n"]
    assert len([x for x in (job / vs.DIR / "objects").rglob("*") if x.is_file()]) == 4      # 使わない内容は消える（台帳の1つを含む）
    (job / vs.DIR / "log.jsonl").open("a", encoding="utf-8").write("{こわれた行\n")
    assert len(vs.log(job)) == 4
    assert vs.clear(job, "drafts/a.md") == 3 and f.is_file() and [v.path for v in vs.log(job)] == ["ledger.json"]
    vs.clear(job)
    assert not (job / vs.DIR).exists() and f.is_file()
    (job / "drafts" / "big.txt").write_bytes(b"x" * (vs.MAX_SIZE + 1))
    assert "drafts/big.txt" not in [v.path for v in vs.capture(job)]


def test_kept_and_lines():
    assert vs.kept("ledger.json") and vs.kept("quantities/土工.yaml") and vs.kept("photos/写真台帳.csv")
    for rel in ("input/a.txt", "output/a.md", "photos/a.jpg", "drafts/.a.md", "CLAUDE.md", ".members.json", "delivery/a.pdf"):
        assert not vs.kept(rel), rel
    got = vs.lines("\n".join("abcdefgh").encode(), "\n".join("abcdeXgh").encode())
    assert got == [("省略", "（同じ 3行）", ""), ("同じ", "d", "d"), ("同じ", "e", "e"), ("変更", "f", "X"), ("同じ", "g", "g"), ("同じ", "h", "h")]
    assert vs.lines(b"a", b"a\nb") == [("同じ", "a", "a"), ("追加", "", "b")]


def test_history_page(web):  # noqa: F811
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-1", "name": "履歴", "kind": "設計"})
    p, url = store.projects_dir() / "R8-1_履歴", "/p/R8-1_履歴"
    f = p / "drafts" / "報告書_第1章.md"
    f.write_text("# 第1章\n\n大事な文\n", encoding="utf-8")          # 画面の外で書いたもの
    seen = vs.digest(f.read_bytes())
    save = lambda text, s: taro.post(f"{url}/edit", data={"csrf": csrf, "path": "drafts/報告書_第1章.md", "text": text, "seen": s})  # noqa: E731
    assert save("# 第1章\n\n<b>書き直し</b>\n", seen).status_code == 200
    # 古い画面から保存しても、黙って上書きしない（書いた文は画面に残る）
    r = save("# 第1章\n\n古い画面の文\n", seen)
    assert r.status_code == 409 and "ほかの人が先に" in r.text and "古い画面の文" in r.text and "書き直し" in f.read_text(encoding="utf-8")
    log = [v for v in vs.log(p) if v.path.startswith("drafts/")]
    assert [(v.user, v.action) for v in log] == [("", vs.FIRST), ("taro", "文字で編集")]
    page = taro.get(f"{url}/history").text
    assert vs.FIRST not in page and vs.FIRST in taro.get(f"{url}/history", params={"path": "ledger.json"}).text
    assert "建設 太郎" in page and "文字で編集" in page and "変更の履歴" in taro.get(url).text
    one = taro.get(f"{url}/history", params={"id": log[0].id}).text
    assert "大事な文" in one and "&lt;b&gt;書き直し" in one and "<b>書き直し" not in one
    # 消してから、消す前の内容に戻す
    taro.post(f"{url}/delete", data={"csrf": csrf, "path": "drafts/報告書_第1章.md"})
    assert not f.exists() and "消したファイル" in taro.get(f"{url}/history").text
    assert taro.post(f"{url}/history/restore", data={"csrf": "x", "id": log[0].id}).status_code == 403
    assert "書き換えられています" in taro.post(f"{url}/history/restore", data={"csrf": csrf, "id": log[0].id, "base": "x"}).text
    assert "戻しました" in taro.post(f"{url}/history/restore", data={"csrf": csrf, "id": log[0].id, "base": ""}).text
    assert "大事な文" in f.read_text(encoding="utf-8") and vs.log(p)[-1].action == "前の内容に戻した"
    # ほかの人は見られない。ZIP に入らない。消せる
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(f"{url}/history").status_code == 403
    n = len(vs.log(p))
    hanako.post(f"{url}/edit", data={"csrf": _csrf(hanako), "path": "drafts/x.md", "text": "x"})
    assert len(vs.log(p)) == n
    assert b".history" not in taro.get(f"{url}/zip").content
    taro.post(f"{url}/history/clear", data={"csrf": csrf, "path": ""})
    assert {v.action for v in vs.log(p)} == {"履歴を消したときの内容"} and f.is_file()
