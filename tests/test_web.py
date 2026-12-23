"""社内サーバー（ブラウザ画面）のテスト。"""

import json
import re

import pytest

pytest.importorskip("fastapi")
from fastapi.testclient import TestClient  # noqa: E402
from openpyxl import load_workbook  # noqa: E402


@pytest.fixture()
def web(tmp_path, monkeypatch):
    monkeypatch.setenv("KENKON_DATA_DIR", str(tmp_path / "data"))
    from kenkon.web import store
    from kenkon.web.app import app
    store._failures.clear()
    store.add_user("admin", "管理 者", "admin-password-1", admin=True)
    store.add_user("taro", "建設 太郎", "taro-password-1")
    store.add_user("hanako", "照査 花子", "hanako-password-1")
    return store, app


def _login(app, user, pw):
    c = TestClient(app)
    r = c.post("/login", data={"username": user, "password": pw}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/"
    return c


def _wait_references(c, seconds: float = 20):
    """参考報告書の読み込み（裏で動く）が終わるまで待って、参考報告書の画面を返す。"""
    import time
    end = time.time() + seconds
    while True:
        r = c.get("/references")
        if "読み込み中です" not in r.text or time.time() > end:
            return r
        time.sleep(0.2)


def _csrf(c, url="/"):
    return re.search(r'name="csrf" value="([0-9a-f]+)"', c.get(url).text).group(1)


def test_login_required_and_wrong_password(web):
    store, app = web
    c = TestClient(app)
    assert c.get("/", follow_redirects=False).headers["location"] == "/login"
    r = c.post("/login", data={"username": "taro", "password": "wrong-password"}, follow_redirects=False)
    assert "msg=" in r.headers["location"]
    assert store.read_audit(1)[0]["操作"] == "ログイン失敗"


def test_login_lockout(web):
    store, app = web
    c = TestClient(app)
    for _ in range(store.LOCK_FAILURES):
        c.post("/login", data={"username": "taro", "password": "wrong-password"}, follow_redirects=False)
    # 正しいパスワードでも、しばらくはログインできない
    r = c.post("/login", data={"username": "taro", "password": "taro-password-1"}, follow_redirects=False)
    assert r.headers["location"].startswith("/login") and "level=err" in r.headers["location"]
    assert store.read_audit(1)[0]["操作"] == "ログイン拒否（連続失敗）"
    store._failures.clear()
    _login(app, "taro", "taro-password-1")
    # 中継（リバースプロキシ）経由の 127.0.0.1 は端末としては数えない（全員が締め出されないように）
    for _ in range(store.LOCK_FAILURES):
        store.login_failed("someone", "127.0.0.1")
    assert store.login_locked("someone", "127.0.0.1") and not store.login_locked("taro", "127.0.0.1")


def test_password_change_ends_other_sessions(web):
    store, app = web
    pc1 = _login(app, "taro", "taro-password-1")
    pc2 = _login(app, "taro", "taro-password-1")
    r = pc1.post("/account", data={"csrf": _csrf(pc1), "current": "taro-password-1", "new": "taro-password-2",
                                   "new2": "taro-password-2"}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"].startswith("/?")
    assert pc1.get("/", follow_redirects=False).status_code == 200      # 変えた端末はそのまま使える
    assert pc2.get("/", follow_redirects=False).headers["location"] == "/login"  # 他の端末は無効
    # 管理者がパスワードを再設定したときも、本人のログインは無効になる
    admin = _login(app, "admin", "admin-password-1")
    admin.post("/admin/users/taro", data={"csrf": _csrf(admin, "/admin/users"), "password": "taro-password-3"})
    assert pc1.get("/", follow_redirects=False).headers["location"] == "/login"


def test_project_flow_and_member_access(web, tmp_path, monkeypatch):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    # CSRFトークンなしは拒否
    r = taro.post("/projects", data={"number": "R8-001", "name": "町道テスト線設計", "kind": "設計"})
    assert r.status_code == 403
    r = taro.post("/projects", data={"csrf": csrf, "number": "R8-001", "name": "町道テスト線設計", "kind": "設計"},
                  follow_redirects=False)
    assert r.status_code == 303
    folder = "R8-001_町道テスト線設計"
    page = taro.get(f"/p/{folder}")
    assert page.status_code == 200 and "数量計算書を作る" in page.text

    # 担当者でない人は開けない・一覧にも出ない
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(f"/p/{folder}").status_code == 403
    assert "町道テスト線設計" not in hanako.get("/").text
    # 管理者は開ける
    admin = _login(app, "admin", "admin-password-1")
    assert admin.get(f"/p/{folder}").status_code == 200

    # 数量計算：記入前のひな形（sample.yaml）は計算しない → 寸法を書くと計算する → 成果のダウンロード
    r = taro.post(f"/p/{folder}/run/quantity", data={"csrf": csrf}, follow_redirects=True)
    assert "記入前のひな形" in r.text and not list((store.projects_dir() / folder / "output").glob("*.xlsx"))
    y = store.projects_dir() / folder / "quantities" / "sample.yaml"
    y.write_text(y.read_text(encoding="utf-8").replace("A1: 0.0, A2: 0.0", "A1: 12.5, A2: 14.3"), encoding="utf-8")
    r = taro.post(f"/p/{folder}/run/quantity", data={"csrf": csrf}, follow_redirects=False)
    assert "%E6%95%B0%E9%87%8F" in r.headers["location"]  # 「数量」
    outs = list((store.projects_dir() / folder / "output").glob("*.xlsx"))
    assert outs
    r = taro.get(f"/p/{folder}/file", params={"path": f"output/{outs[0].name}"})
    assert r.status_code == 200 and r.content[:2] == b"PK"

    # 台帳の保存と検証
    r = taro.post(f"/p/{folder}/ledger", data={
        "csrf": csrf, "業務番号": "R8-001", "業務名": "町道テスト線設計", "発注者": "架空土木事務所", "業務区分": "設計",
        "着手": "2026-06-01", "完了": "2027-02-26", "業務内容": "道路詳細設計, 0.8, km, 2車線",
        "主任技術者": "建設 太郎", "照査技術者": "照査 花子", "担当技術者": "照査 花子、担当 一郎",
        "個人情報管理責任者": "建設 太郎"}, follow_redirects=False)
    assert "level=err" in r.headers["location"]  # 照査技術者が担当技術者を兼ねている
    import json
    d = json.loads((store.projects_dir() / folder / "ledger.json").read_text(encoding="utf-8"))
    assert d["業務内容"][0] == {"項目": "道路詳細設計", "数量": 0.8, "単位": "km", "備考": "2車線"}
    assert d["体制"]["個人情報管理責任者"] == "建設 太郎"

    # 下書きをアップロードしてWordへ
    r = taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
                  files={"files": ("業務計画書.md", "# 業務計画書\n\n## 1 業務概要\n本文である。\n".encode())},
                  follow_redirects=False)
    assert r.status_code == 303
    taro.post(f"/p/{folder}/run/docx", data={"csrf": csrf, "path": "drafts/業務計画書.md", "title": "業務計画書"})
    assert (store.projects_dir() / folder / "output" / "業務計画書.docx").exists()

    # 大きすぎるファイルで上書きしようとしても、元のファイルは残る
    import kenkon.web.app as webapp
    monkeypatch.setattr(webapp, "MAX_UPLOAD", 10)
    r = taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
                  files={"files": ("業務計画書.md", b"x" * 100)}, follow_redirects=False)
    assert r.status_code == 403
    plan = store.projects_dir() / folder / "drafts" / "業務計画書.md"
    assert plan.read_text(encoding="utf-8").startswith("# 業務計画書")
    assert not [f for f in plan.parent.iterdir() if f.name.startswith(".upload-")]
    monkeypatch.setattr(webapp, "MAX_REQUEST", 50)
    r = taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
                  files={"files": ("a.md", b"x" * 100)}, follow_redirects=False)
    assert r.status_code == 413
    monkeypatch.setattr(webapp, "MAX_UPLOAD", 200 * 1024 * 1024)
    monkeypatch.setattr(webapp, "MAX_REQUEST", 1024 * 1024 * 1024)

    # ZIP一括ダウンロード（.members.json は含めない）
    import io
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(taro.get(f"/p/{folder}/zip").content))
    names = z.namelist()
    assert f"{folder}/ledger.json" in names and not any(".members" in n for n in names)

    acts = [r["操作"] for r in store.read_audit(100, folder)]
    assert "一括ダウンロード" in acts and "閲覧拒否" in acts


def test_path_traversal_and_edit_limits(web):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-002", "name": "点検", "kind": "橋梁点検"})
    folder = "R8-002_点検"
    for bad in ("../users.json", "../../secret.key", ".members.json"):
        assert taro.get(f"/p/{folder}/file", params={"path": bad}).status_code == 403
    # 発注者資料（input）は画面で書き換えない
    r = taro.post(f"/p/{folder}/edit", data={"csrf": csrf, "path": "input/a.md", "text": "x"})
    assert r.status_code == 403
    r = taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "input"},
                  files={"files": ("../evil.txt", b"x")}, follow_redirects=False)
    assert r.status_code == 303
    assert (store.projects_dir() / folder / "input" / "evil.txt").exists()
    assert not (store.projects_dir() / "evil.txt").exists()
    assert taro.get("/p/..%2F..%2Fx").status_code in (403, 404)
    # 点検調書と国交省様式（ひな形のまま：区分は未確定なので --final 相当は断る）
    assert "%E5%9B%BD%E4%BA%A4%E7%9C%81" in taro.post(f"/p/{folder}/run/bridge", data={"csrf": csrf},
                                                      follow_redirects=False).headers["location"]  # 「国交省」
    out = store.projects_dir() / folder / "output"
    assert (out / "点検記録様式_[橋梁名].xlsx").exists() or list(out.glob("点検記録様式_*.xlsx"))
    r = taro.post(f"/p/{folder}/run/bridge", data={"csrf": csrf, "final": "1"}, follow_redirects=False)
    assert "%E7%A2%BA%E5%AE%9A" in r.headers["location"]  # 「確定」していないエラー


def test_photobook_from_browser(web):
    from io import BytesIO

    from PIL import Image
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-003", "name": "写真", "kind": "設計"})
    folder = "R8-003_写真"
    buf = BytesIO()
    Image.new("RGB", (400, 300), "white").save(buf, "JPEG")
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "photos"}, files={"files": ("S001.jpg", buf.getvalue())})
    r = taro.post(f"/p/{folder}/run/photos", data={"csrf": csrf}, follow_redirects=False)
    assert r.status_code == 303 and "error" not in r.headers["location"]
    p = store.projects_dir() / folder
    assert (p / "output" / "写真台帳.xlsx").exists()
    # 写真一覧は画面で編集できる
    r = taro.post(f"/p/{folder}/edit", data={"csrf": csrf, "path": "photos/写真台帳.csv",
                                             "text": "写真番号,ファイル,撮影日,撮影場所,説明,備考\n1,S001.jpg,2026-11-02,No.10付近,起点部の現況,\n"},
                  follow_redirects=False)
    assert r.status_code == 303
    taro.post(f"/p/{folder}/run/photos", data={"csrf": csrf})
    ws = load_workbook(p / "output" / "写真台帳.xlsx")["写真台帳"]
    assert ws["D5"].value == "起点部の現況" and ws["D2"].value == "令和8年11月2日"
    # 業務の画面に進み具合が出る
    page = taro.get(f"/p/{folder}").text
    assert "進み具合" in page and "写真台帳.xlsx" in page and "→ <a href=\"#act-schedule\">「業務工程表を作る」</a>" in page and page.count("<h3>はじめに（資料・業務計画書・工程）</h3>") == 1 and 'id="act-submittals"' in page
    assert "<h3>起きたときに記録する（変更・協議・再委託・事故）</h3>" in page and 'id="act-incidents"' in page
    assert "今は対象外の手順" in page and page.index("今は対象外の手順") < page.index("修補（検査職員の指示）")
    # 契約日を入れると業務一覧に業務計画書の提出期限が出る
    r = taro.post(f"/p/{folder}/ledger", data={"csrf": csrf, "業務番号": "R8-003", "業務名": "写真", "業務区分": "設計",
                                               "契約日": "2026-06-01", "着手": "2026-06-02", "完了": "2027-03-15"},
                  follow_redirects=False)
    assert r.status_code == 303
    assert json.loads((p / "ledger.json").read_text(encoding="utf-8"))["契約日"] == "2026-06-01"
    home = taro.get("/").text
    assert "業務計画書の提出" in home and "2026-06-15" in home and "済 1／" in home


def test_admin_only_pages_and_disable_user(web):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    assert taro.get("/admin/users").status_code == 403
    admin = _login(app, "admin", "admin-password-1")
    csrf = _csrf(admin, "/admin/users")
    admin.post("/admin/users/taro", data={"csrf": csrf, "active": "0"})
    assert taro.get("/", follow_redirects=False).status_code == 303  # 無効化でログイン切れ
    assert store.authenticate("taro", "taro-password-1") is None


def test_session_tamper(web):
    store, app = web
    token = store.make_session("taro")
    assert store.read_session(token) == "taro"
    import base64
    raw = base64.urlsafe_b64decode(token).decode().replace("taro", "admin", 1)
    assert store.read_session(base64.urlsafe_b64encode(raw.encode()).decode()) is None


def test_hikari_prompt_mask_and_paste_back(web):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-003", "name": "町道ひかり線設計", "kind": "設計"})
    folder = "R8-003_町道ひかり線設計"
    taro.post(f"/p/{folder}/ledger", data={
        "csrf": csrf, "業務番号": "R8-003", "業務名": "町道ひかり線設計", "発注者": "栃木県架空土木事務所", "業務区分": "設計",
        "業務箇所": "架空市本町地内", "着手": "2026-06-01", "完了": "2027-02-26", "業務内容": "道路詳細設計, 0.8, km",
        "主任技術者": "建設 太郎", "照査技術者": "照査 花子", "担当技術者": "担当 一郎"})
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
              files={"files": ("踏査メモ.md", "町道ひかり線の起点付近は架空市本町地内で、建設 太郎が確認した。".encode())})

    r = taro.get(f"/p/{folder}/hikari", params={"doc": "plan", "attach": "drafts/踏査メモ.md", "mask": "1"})
    assert r.status_code == 200
    import html
    prompt = html.unescape(re.search(r'<textarea id="prompt"[^>]*>(.*?)</textarea>', r.text, re.S).group(1))
    for secret in ("町道ひかり線設計", "栃木県架空土木事務所", "架空市本町地内", "建設 太郎", "照査 花子"):
        assert secret not in prompt
    assert "〔業務名〕" in prompt and "〔発注者〕" in prompt and "第1112条" in prompt
    assert "栃木県業務委託共通仕様書" in prompt  # 規則の文は伏せ字にしない
    assert "| 道路詳細設計 | 0.8 | km |" in prompt

    # 伏せ字なし
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "plan", "mask": "0"})
    assert "栃木県架空土木事務所" in html.unescape(r.text)
    # 他業種の書類・業務外のファイルは添付できない
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "summary"})
    assert r.status_code == 200 and "コントロールポイント" in r.text and "設計業務成果概要書.md" in r.text
    assert taro.get(f"/p/{folder}/hikari", params={"doc": "nope"}).status_code == 403
    assert taro.get(f"/p/{folder}/hikari", params={"attach": "../users.json"}).status_code == 403

    # 回答を貼り戻す（コードブロックの囲みを外し、伏せ字を戻す）
    answer = "```markdown\n# 業務計画書\n\n| 項目 | 内容 |\n|---|---|\n| 業務名 | 〔業務名〕 |\n| 発注者 | 〔発注者〕 |\n\n主任技術者は〔主任技術者〕とする。\n```"
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "業務計画書", "text": answer}, follow_redirects=False)
    assert r.status_code == 303
    saved = (store.projects_dir() / folder / "drafts" / "業務計画書.md").read_text(encoding="utf-8")
    assert saved.startswith("# 業務計画書") and "```" not in saved
    assert "| 業務名 | 町道ひかり線設計 |" in saved and "建設 太郎とする" in saved
    # 上書きは確認つき
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "業務計画書", "text": "x"}, follow_redirects=False)
    assert "level=err" in r.headers["location"]

    # 業務固有の照査項目（YAML）を貼り戻すと、照査チェックリストに入る
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "checklist", "mask": "1"})
    assert 'value="照査項目_追加.yaml"' in r.text and "YAML だけを出力する" in r.text
    answer = "```yaml\n- 段階: 2 基本条件\n  項目: 〔発注者〕指定の排水計算\n  確認内容: 降雨強度式が特記どおりか\n  根拠: 特記仕様書 p.3\n```"
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "照査項目_追加.yaml", "text": answer},
                  follow_redirects=False)
    assert r.status_code == 303
    assert taro.post(f"/p/{folder}/run/check", data={"csrf": csrf}, follow_redirects=False).status_code == 303
    from openpyxl import load_workbook
    ws = load_workbook(store.projects_dir() / folder / "output" / "照査チェックリスト.xlsx")["照査チェックリスト"]
    items = [row[2] for row in ws.iter_rows(min_row=9, values_only=True) if row[0]]
    assert any(i and i.endswith("指定の排水計算（業務固有）") and "〔" not in i for i in items)

    # 発注者の様式（栃木県 打合せ簿）に差し込む
    page = taro.get(f"/p/{folder}").text
    assert "標準:standards/tochigi/様式/打合せ簿.yaml" in page
    meeting = "# 打合せ記録簿\n\n打合年月日：令和8年6月12日\n打合場所：〔発注者〕会議室\n\n## 内容\n協議した。\n"
    taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "打合せ記録簿_第1回", "text": meeting}, follow_redirects=False)
    form_key = "標準:standards/tochigi/様式/打合せ簿.yaml"
    r = taro.post(f"/p/{folder}/run/form", data={"csrf": csrf, "form": form_key, "path": "drafts/打合せ記録簿_第1回.md"},
                  follow_redirects=False)
    assert "level=ok" in r.headers["location"]
    ws = load_workbook(store.projects_dir() / folder / "output" / "打合せ簿_打合せ記録簿_第1回.xlsx")["工事打合簿"]
    assert ws["D14"].value == "令和8年6月12日" and ws["F16"].value == "町道ひかり線設計" and ws["C21"].value == "協議した。"
    for bad in ({"form": form_key, "path": "ledger.json"}, {"form": "標準:../../etc/x.yaml", "path": ""}):
        r = taro.post(f"/p/{folder}/run/form", data={"csrf": csrf, **bad}, follow_redirects=False)
        assert "level=err" in r.headers["location"]

    # 基準の要点は配布できるが、それ以外は不可
    assert taro.get("/standards/file", params={"path": "standards/tochigi/common-spec.md"}).status_code == 200
    assert taro.get("/standards/file", params={"path": "CLAUDE.md"}).status_code == 403

    # 数量計算の部品の一覧
    r = taro.get("/parts")
    assert r.status_code == 200 and "平均断面法" in r.text and "(A1 + A2) / 2 * L" in r.text


def test_hikari_tokens_in_docx_and_check(tmp_path):
    from kenkon import check, hikari, ledger, project
    p = project.create("R8-9", "テスト業務", "設計", base=tmp_path)
    d = ledger.load(p).data
    d.update({"業務名": "テスト業務委託", "発注者": "架空土木事務所", "業務番号": "R8-9"})
    import json
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    (p / "drafts" / "a.md").write_text("業務名：〔業務名〕\n発注者：〔発注者〕\n", encoding="utf-8")
    _, _, findings = check.run(p)
    assert not [f for f in findings if f.kind == "台帳との不一致"]
    assert hikari.fill_tokens("〔業務名〕", d) == "テスト業務委託"
    # 1文字の値は伏せ字にしない（誤置換を防ぐ）
    assert hikari.mask("県の業務", {"発注者": "県"}) == "県の業務"


def test_deadlines_page(web):
    from datetime import date, timedelta
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-009", "name": "期限テスト線設計", "kind": "設計"})
    folder = "R8-009_期限テスト線設計"
    end = date.today() + timedelta(days=10)
    p = store.projects_dir() / folder / "ledger.json"
    d = json.loads(p.read_text(encoding="utf-8"))
    d["履行期間"] = {"着手": (date.today() - timedelta(days=100)).isoformat(), "完了": end.isoformat()}
    p.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    page = taro.get("/deadlines")
    assert page.status_code == 200 and "期限テスト線設計" in page.text and "履行期限（成果品の納入）" in page.text
    assert "あと10日" in page.text
    assert "履行期限（成果品の納入）" not in taro.get("/deadlines", params={"days": 7}).text
    # 担当者でない人には出ない
    hanako = _login(app, "hanako", "hanako-password-1")
    assert "期限テスト線設計" not in hanako.get("/deadlines").text
    # Excel と予定表（.ics）
    r = taro.get("/deadlines.xlsx")
    assert r.status_code == 200 and r.content[:2] == b"PK"
    import io
    ws = load_workbook(io.BytesIO(r.content))["期限一覧"]
    assert any(c.value == "履行期限（成果品の納入）" for c in ws["F"])
    r = taro.get("/deadlines.ics")
    assert r.status_code == 200 and r.headers["content-type"].startswith("text/calendar")
    text = r.content.decode("utf-8")
    assert text.startswith("BEGIN:VCALENDAR\r\n") and f"DTSTART;VALUE=DATE:{end.strftime('%Y%m%d')}" in text
    assert TestClient(app).get("/deadlines", follow_redirects=False).headers["location"] == "/login"


def test_staff_page(web):
    from datetime import date, timedelta
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    taro.post("/projects", data={"csrf": _csrf(taro), "number": "R8-010", "name": "配置テスト線設計", "kind": "設計"})
    p = store.projects_dir() / "R8-010_配置テスト線設計" / "ledger.json"
    d = json.loads(p.read_text(encoding="utf-8"))
    d["履行期間"] = {"着手": (date.today() - timedelta(days=10)).isoformat(), "完了": (date.today() + timedelta(days=100)).isoformat()}
    d["体制"] = {"主任技術者": "建設 太郎", "照査技術者": "照査 花子", "担当技術者": ["担当 一郎"]}
    p.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    page = taro.get("/staff")
    assert page.status_code == 200 and "配置テスト線設計" in page.text and "建設 太郎" in page.text
    assert "技術者名簿を編集する" not in page.text and taro.get("/staff/roster").status_code == 403
    # 管理者が名簿を書く
    admin = _login(app, "admin", "admin-password-1")
    assert "技術者名簿を編集する" in admin.get("/staff").text
    form = admin.get("/staff/roster")
    assert form.status_code == 200 and "氏名,資格,部門・区分" in form.text
    csrf = _csrf(admin, "/staff/roster")
    soon = (date.today() + timedelta(days=30)).isoformat()
    r = admin.post("/staff/roster", data={"csrf": csrf, "text": "氏名,資格\r\n"}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"].startswith("/staff")   # 見出しだけでも保存できる
    r = admin.post("/staff/roster", data={"csrf": csrf, "text": "建設 太郎,技術士\n"}, follow_redirects=True)
    assert "1行目は見出し" in r.text
    text = f"氏名,資格,部門・区分,登録番号,有効期限,備考\r\n建設 太郎,技術士,建設部門（道路）,,,\r\n照査 花子,RCCM,道路,,{soon},\r\n"
    r = admin.post("/staff/roster", data={"csrf": csrf, "text": text}, follow_redirects=True)
    assert "技術者名簿を保存しました" in r.text
    assert (store.projects_dir() / "技術者名簿.csv").read_bytes().startswith(b"\xef\xbb\xbf")
    page = taro.get("/staff")
    assert "有効期限" in page.text and "あと30日" in page.text and "名簿にありません" not in page.text
    assert "あと30日" not in taro.get("/staff", params={"days": 7}).text
    # 橋梁点検：点検データの定期点検者（道路橋定期点検要領 3.）
    taro.post("/projects", data={"csrf": _csrf(taro), "number": "R8-011", "name": "配置テスト橋点検", "kind": "橋梁点検"})
    bp = store.projects_dir() / "R8-011_配置テスト橋点検"
    d = json.loads((bp / "ledger.json").read_text(encoding="utf-8"))
    d["履行期間"] = {"着手": (date.today() - timedelta(days=10)).isoformat(), "完了": (date.today() + timedelta(days=100)).isoformat()}
    (bp / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    (bp / "bridge").mkdir(exist_ok=True)
    (bp / "bridge" / "01_テスト橋.yaml").write_text("橋梁:\n  橋梁名: テスト橋\n  定期点検者: 照査 花子\n", encoding="utf-8")
    page = taro.get("/staff").text
    assert "定期点検の体制" in page and "テスト橋" in page and "実務経験等を確かめる" in page
    # 担当者でない人には業務が出ない
    hanako = _login(app, "hanako", "hanako-password-1")
    assert "配置テスト線設計" not in hanako.get("/staff").text
    r = taro.get("/staff.xlsx")
    assert r.status_code == 200 and r.content[:2] == b"PK"
    assert TestClient(app).get("/staff", follow_redirects=False).headers["location"] == "/login"


def test_references_page(web):
    import io
    from pypdf import PdfWriter
    from kenkon import references
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    page = taro.get("/references")
    assert page.status_code == 200 and "参考報告書" in page.text and "/references/new" not in page.text
    csrf = _csrf(taro, "/references")
    assert taro.post("/references/new", data={"csrf": csrf, "kind": "設計", "name": "参考A"}).status_code == 403
    admin = _login(app, "admin", "admin-password-1")
    csrf = _csrf(admin, "/references")
    r = admin.post("/references/new", data={"csrf": csrf, "kind": "設計", "name": "令和5年度 道路詳細設計（参考A）"}, follow_redirects=True)
    assert "を作りました" in r.text
    assert admin.post("/references/new", data={"csrf": csrf, "kind": "測量", "name": "x"}).status_code == 403
    assert admin.post("/references/new", data={"csrf": csrf, "kind": "設計", "name": "../x"}).status_code == 403
    assert admin.post("/references/new", data={"csrf": csrf, "kind": "設計", "name": "_text"}).status_code == 403
    d = references.root(store.projects_dir()) / "設計" / "令和5年度 道路詳細設計（参考A）"
    assert d.is_dir()
    buf = io.BytesIO()
    w = PdfWriter()
    w.add_blank_page(width=595, height=842)
    w.write(buf)
    name = "令和5年度 道路詳細設計（参考A）"
    r = admin.post("/references/upload", data={"csrf": csrf, "kind": "設計", "name": name},
                   files=[("files", ("報告書.pdf", buf.getvalue(), "application/pdf"))], follow_redirects=True)
    assert "1件をアップロードしました" in r.text and "まだ読み込んでいません" in r.text
    r = admin.post("/references/upload", data={"csrf": csrf, "kind": "設計", "name": name},
                   files=[("files", ("報告書.doc", b"x", "application/octet-stream"))])
    assert r.status_code == 403  # PDF・Word（.docx）・Excel（.xlsx）だけ。古い形式は保存し直す
    from kenkon.web import app as appmod
    big = appmod.MAX_REF_UPLOAD
    appmod.MAX_REF_UPLOAD = 10
    try:
        r = admin.post("/references/upload", data={"csrf": csrf, "kind": "設計", "name": name},
                       files=[("files", ("報告書_2.pdf", b"%PDF-1.4 0123456789", "application/pdf"))])
        assert r.status_code == 403 and "分けて入れると" in r.text
    finally:
        appmod.MAX_REF_UPLOAD = big
    assert big >= 600 * 1024 * 1024 and not (d / "報告書_2.pdf").exists()
    r = admin.post("/references/run", data={"csrf": csrf}, follow_redirects=True)
    assert "読み込みを始めました" in r.text            # 読み込みは裏で行う
    r = _wait_references(admin)
    assert "参考報告書 1業務を読み込みました（確認事項 1件）" in r.text and "まだ読み込んでいません" not in r.text
    assert (d / references.INDEX_NAME).exists() and "_text/報告書.txt" in r.text
    # 写さない言葉の編集（スキャンした PDF なので候補はない。管理者が書く）
    assert "写さない言葉を見直す" not in r.text
    (d / references.WORDS_NAME).write_text("# 説明\n", encoding="utf-8-sig")
    assert taro.get("/references/words", params={"kind": "設計", "name": name}).status_code == 403
    form = admin.get("/references/words", params={"kind": "設計", "name": name})
    assert form.status_code == 200 and "# 説明" in form.text
    r = admin.post("/references/words", data={"csrf": csrf, "kind": "設計", "name": name, "text": "# 説明\r\n架空川大橋\r\n"},
                   follow_redirects=True)
    assert "写さない言葉を保存しました" in r.text and "写さない言葉 1" in r.text
    assert references.read_words(d / references.WORDS_NAME) == ["架空川大橋"]
    assert "写さない言葉は未見直し" in r.text
    r = admin.post("/references/words", data={"csrf": csrf, "kind": "設計", "name": name, "text": "架空川大橋\n", "reviewed": "1"},
                   follow_redirects=True)
    assert "見直し済みにしました" in r.text and "見直し済み（" in r.text
    assert "写さない言葉の見直し：1業務のうち 1業務が見直し済み" in r.text
    assert references.review_status(d)["reviewed"]
    (d / references.WORDS_NAME).write_text("架空川大橋\n架空町\n", encoding="utf-8-sig")
    assert "見直した後に言葉が変わった" in admin.get("/references").text
    page = admin.get("/references/words", params={"kind": "設計", "name": name}).text
    assert "言葉ごとの出てくるところ" in page and "架空町" in page
    # 氏名らしい言葉（候補）を写さない言葉・写してよい言葉に足す
    (d / references.TEXT_DIR / "報告書.txt").write_text("===== 報告書.pdf p.1 =====\n地図 佐藤 試郎 宅\n設計 鈴木 試子\n", encoding="utf-8")
    page = admin.get("/references/words", params={"kind": "設計", "name": name}).text
    assert "氏名らしい言葉（候補）" in page and "佐藤 試郎" in page and "鈴木 試子" in page
    r = admin.post("/references/words/people", data={"csrf": csrf, "kind": "設計", "name": name, "to": "words", "words": ["佐藤 試郎"]},
                   follow_redirects=True)
    assert "写さない言葉に 1語を足しました" in r.text and "佐藤 試郎" in references.read_words(d / references.WORDS_NAME)
    r = admin.post("/references/words/people", data={"csrf": csrf, "kind": "設計", "name": name, "to": "allowed", "words": ["鈴木 試子"]},
                   follow_redirects=True)
    assert "写してよい言葉に 1語を足しました" in r.text and "氏名らしい言葉（候補）" not in r.text
    assert taro.post("/references/words/people", data={"csrf": csrf, "kind": "設計", "name": name, "to": "words",
                                                       "words": ["x"]}).status_code == 403
    # 写してよい言葉（社内の技術者の氏名など）
    assert taro.get("/references/allowed").status_code == 403
    assert "写してよい言葉" in admin.get("/references/allowed").text
    r = admin.post("/references/allowed", data={"csrf": csrf, "text": "# 説明\r\n架空町\r\n", "drop": "1"}, follow_redirects=True)
    assert "写してよい言葉を保存しました" in r.text and "架空町" in r.text
    assert references.read_words(d / references.WORDS_NAME) == ["架空川大橋", "佐藤 試郎"]
    # 削除（PDF・参考報告書）
    r = admin.post("/references/delete", data={"csrf": csrf, "kind": "設計", "name": name, "file": "報告書.pdf"}, follow_redirects=True)
    assert "報告書.pdf を削除しました" in r.text and not (d / "報告書.pdf").exists()
    assert admin.post("/references/delete", data={"csrf": csrf, "kind": "設計", "name": name, "file": "目次.md"}).status_code == 403
    r = admin.post("/references/delete", data={"csrf": csrf, "kind": "設計", "name": name}, follow_redirects=True)
    assert "を削除しました" in r.text and not d.exists()
    # 業務一覧には出ない
    assert "_参考報告書" not in taro.get("/").text
    acts = [a["操作"] for a in store.read_audit(20)]
    assert "参考報告書の読み込み" in acts and "写さない言葉の編集" in acts and "参考報告書の削除" in acts and "写さない言葉の見直し" in acts and "写してよい言葉の編集" in acts


def test_articles_page(web):
    import io
    from openpyxl import load_workbook
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    assert "/standards/articles" in taro.get("/standards").text
    page = taro.get("/standards/articles")
    assert page.status_code == 200 and "第1105条" in page.text and "第1212条" in page.text
    page = taro.get("/standards/articles", params={"kind": "橋梁点検"})
    assert "第1207条" in page.text and "第1212条" not in page.text
    assert "第1212条" in taro.get("/standards/articles", params={"kind": "測量"}).text  # 知らない区分はすべて
    r = taro.get("/standards/articles.xlsx", params={"kind": "設計"})
    assert r.status_code == 200 and "attachment" in r.headers["content-disposition"]
    ws = load_workbook(io.BytesIO(r.content))["条文の対応表"]
    assert ws["A1"].value.endswith("（設計）")


def test_kinds_page(web):
    import io
    from openpyxl import load_workbook
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    assert "/standards/kinds" in taro.get("/standards").text
    page = taro.get("/standards/kinds")
    assert page.status_code == 200 and "道路詳細設計" in page.text and "魚類調査" in page.text and "表6.4.1" in page.text
    page = taro.get("/standards/kinds", params={"kind": "環境調査"})
    assert "方法書（案）の作成" in page.text and "道路詳細設計" not in page.text
    r = taro.get("/standards/kinds.xlsx", params={"kind": "設計"})
    assert r.status_code == 200 and "attachment" in r.headers["content-disposition"]
    assert load_workbook(io.BytesIO(r.content)).sheetnames == ["設計種別"]


def test_run_does_not_shadow_modules():
    """_run の中で、読み込んだモジュールと同じ名前の変数を作らない（その関数のすべてのボタンが UnboundLocalError になる）。"""
    import ast
    from pathlib import Path
    src = (Path(__file__).resolve().parents[1] / "kenkon" / "web" / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    mods = {a.asname or a.name for n in tree.body if isinstance(n, ast.ImportFrom) for a in n.names}
    for fn in ast.walk(tree):
        if isinstance(fn, (ast.FunctionDef, ast.AsyncFunctionDef)):
            stored = {n.id for n in ast.walk(fn) if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Store)}
            assert not stored & mods, (fn.name, stored & mods)


def test_hikari_fill_template(web):
    """参考報告書のひな形（drafts/）を選び、[要確認] を埋める光AI用の指示文を作り、同じ名前で上書き保存する。"""
    import html
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-004", "name": "町道ひな形線設計", "kind": "設計"})
    folder = "R8-004_町道ひな形線設計"
    taro.post(f"/p/{folder}/ledger", data={
        "csrf": csrf, "業務番号": "R8-004", "業務名": "町道ひな形線設計", "発注者": "栃木県架空土木事務所", "業務区分": "設計",
        "業務箇所": "架空市本町地内", "着手": "2026-06-01", "完了": "2027-02-26", "業務内容": "道路詳細設計, 0.8, km",
        "主任技術者": "建設 太郎", "照査技術者": "照査 花子", "担当技術者": "担当 一郎"})
    tpl = ("# 第1章 業務概要\n\n## 1.1 業務の目的\n\n"
           "[要確認：この節の本文を今回の業務台帳と資料から書く。書き方・表の形は参考報告書 参考A「報告書.pdf」p.3 を参考にし、数値・名称・結論は写さない]\n\n"
           "## 1.2 業務数量\n\n参考の表の形（p.4。見出しの行だけ。列は今回の業務に合わせて足し引きする）：\n\n"
           "| 工種 | 数量 | 単位 |\n|---|---|---|\n| [要確認：今回の値] |  |  |\n")
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
              files={"files": ("報告書_第1章_業務概要.md", tpl.encode())})
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
              files={"files": ("踏査メモ.md", "町道ひな形線設計の起点は架空市本町地内。".encode())})
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "fill", "attach": "drafts/踏査メモ.md"})
    assert r.status_code == 200
    prompt = html.unescape(re.search(r'<textarea id="prompt"[^>]*>(.*?)</textarea>', r.text, re.S).group(1))
    assert "## ひな形：drafts/報告書_第1章_業務概要.md" in prompt and "| 工種 | 数量 | 単位 |" in prompt
    assert "見出しの行（# で始まる行）の文字と順番を変えない" in prompt and "## 要確認事項」の一覧は付けない" in prompt
    assert "町道ひな形線設計" not in prompt and "架空市本町地内" not in prompt   # 伏せ字
    assert 'value="報告書_第1章_業務概要.md"' in r.text                      # 保存名はひな形と同じ
    assert 'option selected>drafts/報告書_第1章_業務概要.md' in r.text
    # ひな形でない下書きは選べない
    assert taro.get(f"/p/{folder}/hikari", params={"doc": "fill", "tpl": "drafts/踏査メモ.md"}).status_code == 403
    # 回答を上書き保存（伏せ字を戻す）
    answer = "# 第1章 業務概要\n\n## 1.1 業務の目的\n\n本業務は〔業務名〕である。\n"
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "報告書_第1章_業務概要.md", "text": answer,
                                                    "overwrite": "1"}, follow_redirects=False)
    assert r.status_code == 303
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "fill"})
    assert "ひな形を選んでいません" in html.unescape(r.text)            # 埋めたものはひな形の一覧から外れる


def test_project_page_reference_choice(web):
    """業務の画面で、参考報告書を今回の業務に近い順の選択肢から選んでひな形を作る（空なら自動で選ぶ）。"""
    import json as _json
    from kenkon import references
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-009", "name": "仮名線道路詳細設計", "kind": "設計"})
    folder = "R8-009_仮名線道路詳細設計"
    taro.post(f"/p/{folder}/ledger", data={"csrf": csrf, "業務番号": "R8-009", "業務名": "道路詳細設計業務委託 仮名線その9",
                                           "発注者": "架空土木事務所", "業務区分": "設計", "着手": "2026-06-01", "完了": "2027-02-26"})
    root = references.ensure_root(store.projects_dir())
    for name, title in (("参考_道路", "道路詳細設計業務委託 仮名線その1"), ("参考_樋管", "樋管詳細設計業務委託 仮名川その2")):
        d = root / "設計" / name
        (d / references.TEXT_DIR).mkdir(parents=True)
        (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
        (d / references.TEXT_DIR / "報告書.txt").write_text(
            f"===== 報告書.pdf p.1 =====\n{title}\n報告書\n===== 報告書.pdf p.2 =====\n第1章 業務概要\n本文\n"
            f"===== 報告書.pdf p.3 =====\n第2章 {name}の設計\n本文\n", encoding="utf-8")
        (d / references.TEXT_DIR / "報告書.json").write_text(_json.dumps({"empty": []}), encoding="utf-8")
    page = taro.get(f"/p/{folder}").text
    assert "（今回の業務に近いものを自動で選ぶ）" in page
    assert page.index('value="設計/参考_道路"') < page.index('value="設計/参考_樋管"')     # 近い順
    r = taro.post(f"/p/{folder}/run/outline", data={"csrf": csrf, "path": "設計/参考_樋管"}, follow_redirects=True)
    assert "参考報告書 設計/参考_樋管/報告書.pdf の章・節の見出しから" in r.text
    r = taro.post(f"/p/{folder}/run/outline", data={"csrf": csrf, "path": ""}, follow_redirects=True)
    assert "参考報告書 設計/参考_道路/報告書.pdf" in r.text


def test_hikari_fill_auto_attach_hint_pages(web):
    """ひな形を埋める指示文で資料を選ばなければ、ひな形の「今回の資料の手がかり」のページを資料として入れる。"""
    import html
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-010", "name": "仮名沢砂防計画", "kind": "設計"})
    folder = "R8-010_仮名沢砂防計画"
    p = store.projects_dir() / folder
    (p / "input" / "_text").mkdir(parents=True, exist_ok=True)
    (p / "input" / "_text" / "特記仕様書.txt").write_text(
        "===== 特記仕様書.pdf p.1 =====\n第１条 適用\n===== 特記仕様書.pdf p.2 =====\n１ 崩壊地調査\n崩壊の状況と土砂生産に関する諸元を調査する。\n",
        encoding="utf-8")
    tpl = ("# 第4章 渓流調査\n\n## 4.1 崩壊地調査\n\n[要確認：この節の本文を今回の業務台帳と資料から書く。書き方・表の形は参考報告書 参考A「報告書.pdf」p.9 を参考にし、数値・名称・結論は写さない]\n\n"
           "[要確認：今回の資料の手がかり：特記仕様書 p.2「１崩壊地調査崩壊の状況と…」（書いたらこの行を消す）]\n")
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "報告書_第4章_渓流調査.md").write_text(tpl, encoding="utf-8")
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "fill"})
    prompt = html.unescape(re.search(r'<textarea id="prompt"[^>]*>(.*?)</textarea>', r.text, re.S).group(1))
    assert "## 資料：手がかりのページ（特記仕様書 p.2）" in prompt and "崩壊の状況と土砂生産に関する諸元を調査する。" in prompt
    assert "第１条 適用" not in prompt          # 手がかりのページだけ


def test_tables_button(web):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-009", "name": "表", "kind": "設計"})
    folder = "R8-009_表"
    assert "表の差し込みを確かめる" in taro.get(f"/p/{folder}").text
    p = store.projects_dir() / folder
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n〔業務工程表〕\n", encoding="utf-8")
    r = taro.post(f"/p/{folder}/run/tables", data={"csrf": csrf}, follow_redirects=False)
    assert r.status_code == 303 and "error" not in r.headers["location"]
    assert "〔業務工程表〕" in (p / "output" / "表の差し込みの確認.md").read_text(encoding="utf-8")


def test_hikari_keeps_table_tokens(web):
    """光AIの指示文に表の差し込みの印を残すルールがあり、回答で印が消えたら保存時に知らせる。"""
    import html
    from urllib.parse import unquote
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-010", "name": "印", "kind": "設計"})
    folder = "R8-010_印"
    tpl = ("# 第2章 設計条件\n\n## 2.1 設計条件\n\n〔設計条件〕\n\n## 2.2 考え方\n\n"
           "[要確認：この節の本文を今回の業務台帳と資料から書く。書き方・表の形は参考報告書 参考A「報告書.pdf」p.3 を参考にし、数値・名称・結論は写さない]\n")
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"}, files={"files": ("報告書_第2章_設計条件.md", tpl.encode())})
    r = taro.get(f"/p/{folder}/hikari", params={"doc": "fill"})
    prompt = html.unescape(re.search(r'<textarea id="prompt"[^>]*>(.*?)</textarea>', r.text, re.S).group(1))
    assert "ひな形・下書きにある印は1行のまま残し" in prompt and "〔確認種一覧〕" in prompt
    # ひな形にある印の表（Word にするときの表）を参考として入れる
    assert "## 表の差し込みの中身" in prompt and "### 〔設計条件〕" in prompt and "drafts/設計条件.csv）がない" in prompt
    answer = "# 第2章 設計条件\n\n## 2.1 設計条件\n\n設計速度は 40km/h とする。\n"
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "報告書_第2章_設計条件.md", "text": answer, "overwrite": "1"},
                  follow_redirects=False)
    loc = unquote(r.headers["location"])
    assert "印 〔設計条件〕 が回答にありません" in loc and "level=err" in loc
    r = taro.post(f"/p/{folder}/hikari/save", data={"csrf": csrf, "name": "報告書_第2章_設計条件.md",
                                                    "text": "# 第2章 設計条件\n\n〔設計条件〕\n", "overwrite": "1"}, follow_redirects=False)
    assert "回答にありません" not in unquote(r.headers["location"])


def test_ledger_form_keeps_team_and_supervisor(web):
    import json
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-011", "name": "台帳", "kind": "設計"})
    folder = "R8-011_台帳"
    p = store.projects_dir() / folder
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    data["体制"] = {"主任技術者": "建設 太郎", "情報管理責任者": "情報 一郎", "その他の役": "残す"}
    (p / "ledger.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert 'value="情報 一郎"' in taro.get(f"/p/{folder}/ledger").text
    form = {"csrf": csrf, "業務番号": "R8-011", "業務名": "台帳", "発注者": "架空土木事務所", "業務区分": "設計", "業務箇所": "架空市",
            "着手": "2026-06-01", "完了": "2027-02-26", "主任技術者": "建設 太郎", "照査技術者": "照査 花子",
            "情報管理責任者": "情報 一郎", "監督職員": "監督 次郎", "監督職員の電話": "000-000-0000"}
    taro.post(f"/p/{folder}/ledger", data=form)
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    assert data["体制"]["情報管理責任者"] == "情報 一郎" and data["体制"]["その他の役"] == "残す"   # 画面の保存で消さない
    assert data["監督職員"] == {"氏名": "監督 次郎", "電話": "000-000-0000"}
    from kenkon import ledger, outline
    assert outline.prefill("連絡体制", p, ledger.load(p))[0] == "〔連絡体制〕"
    from kenkon import review_plan
    assert "| 監督職員 監督 次郎 | 000-000-0000 |" in review_plan.expand_all("〔連絡体制〕", p)


def test_standards_page_lists_table_tokens(web):
    from urllib.parse import quote
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    assert "表の差し込みの印" in taro.get("/standards").text
    r = taro.get("/standards/file?path=" + quote("standards/company/表の差し込みの印.md"))
    assert r.status_code == 200 and "〔設計条件〕" in r.content.decode("utf-8")


def test_markdown_view(web):
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-012", "name": "見る", "kind": "設計"})
    folder = "R8-012_見る"
    p = store.projects_dir() / folder
    (p / "drafts").mkdir(exist_ok=True)
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n〔業務工程表〕\n", encoding="utf-8")
    taro.post(f"/p/{folder}/run/tables", data={"csrf": csrf})
    page = taro.get(f"/p/{folder}").text
    assert "view?path=output/%E8%A1%A8" in page or "画面で見る" in page
    r = taro.get(f"/p/{folder}/view", params={"path": "output/表の差し込みの確認.md"})
    assert r.status_code == 200 and "<table>" in r.text and "<h2>表の差し込みの確認</h2>" in r.text
    (p / "drafts" / "メモ.md").write_text("# メモ\n\n<script>alert(1)</script> [要確認：値]\n\n| a | b |\n|---|---|\n| <b>x</b> | 1 |\n",
                                         encoding="utf-8")
    r = taro.get(f"/p/{folder}/view", params={"path": "drafts/メモ.md"})
    assert "<script>alert" not in r.text and "&lt;script&gt;" in r.text and "<mark>[要確認：値]</mark>" in r.text
    assert "&lt;b&gt;x&lt;/b&gt;" in r.text and "編集</a>" in r.text
    assert taro.get(f"/p/{folder}/view", params={"path": "ledger.json"}).status_code == 403
    assert taro.get(f"/p/{folder}/view", params={"path": "../../etc/passwd.md"}).status_code in (403, 404)


def test_reference_page_link_from_template(web):
    """ひな形の「参考報告書 参考A「報告書.pdf」p.2」を、参考報告書のそのページの文字を読む画面へのリンクにする。"""
    store, app = web
    from kenkon import references
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-005", "name": "町道参照線設計", "kind": "設計"})
    folder = "R8-005_町道参照線設計"
    d = references.ensure_root(store.projects_dir()) / "設計" / "参考A"
    (d / references.TEXT_DIR).mkdir(parents=True)
    (d / "報告書.pdf").write_bytes(b"%PDF-1.4 dummy")
    (d / references.TEXT_DIR / "報告書.txt").write_text(
        "===== 報告書.pdf p.1 =====\n表紙\n===== 報告書.pdf p.2 =====\n1.1 業務の目的\n本業務は架空川の設計である。\n"
        "===== 報告書.pdf p.3 =====\n\n", encoding="utf-8")
    tpl = "# 第1章\n\n[要確認：書き方は参考報告書 参考A「報告書.pdf」p.2 を参考にし、数値・名称・結論は写さない]\n"
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"}, files={"files": ("報告書_第1章_業務概要.md", tpl.encode())})
    page = taro.get(f"/p/{folder}/view", params={"path": "drafts/報告書_第1章_業務概要.md"}).text
    assert '<a href="/references/page?kind=' in page and "参考A「報告書.pdf」p.2</a>" in page
    r = taro.get("/references/page", params={"kind": "設計", "name": "参考A", "file": "報告書.pdf", "page": 2})
    assert r.status_code == 200 and "本業務は架空川の設計である。" in r.text and "p.3 →" in r.text and "← p.1" in r.text
    assert "文字が取れません" in taro.get("/references/page", params={"kind": "設計", "name": "参考A", "file": "報告書.pdf", "page": 3}).text
    assert taro.get("/references/page", params={"kind": "設計", "name": "../x", "file": "報告書.pdf", "page": 1}).status_code == 403
    assert "参考報告書の閲覧" in [a["操作"] for a in store.read_audit(20)]
    # 参考報告書の画面の目次の「p.2」もリンクにする
    (d / references.INDEX_NAME).write_text("# 参考報告書\n\n## 報告書.pdf\n| 第1章 | 業務概要 | p.2〜3 | _text/報告書_第1章.txt |\n", encoding="utf-8")
    page = taro.get("/references").text
    assert 'file=%E5%A0%B1%E5%91%8A%E6%9B%B8.pdf&amp;page=2" target="_blank">p.2</a>〜3' in page or \
        'file=%E5%A0%B1%E5%91%8A%E6%9B%B8.pdf&page=2" target="_blank">p.2</a>〜3' in page


def test_todo_button(web):
    """[要確認] の一覧を画面で作り、記入した一覧を「下書き」にアップロードすると引き継ぐ。"""
    import io
    from openpyxl import load_workbook
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-006", "name": "町道一覧線設計", "kind": "設計"})
    folder = "R8-006_町道一覧線設計"
    assert "[要確認] の一覧表を作る" in taro.get(f"/p/{folder}").text
    r = taro.post(f"/p/{folder}/run/todo", data={"csrf": csrf}, follow_redirects=True)
    assert "下書き（drafts/*.md）がありません" in r.text
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
              files={"files": ("報告書_第1章.md", "# 第1章\n\n[要確認：幅員]\n".encode())})
    r = taro.post(f"/p/{folder}/run/todo", data={"csrf": csrf}, follow_redirects=True)
    assert "[要確認] 1件" in r.text
    wb = load_workbook(store.projects_dir() / folder / "output" / "要確認の一覧.xlsx")
    wb["一覧"].cell(5, 8, "試験 太郎")
    buf = io.BytesIO()
    wb.save(buf)
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"}, files={"files": ("要確認の一覧.xlsx", buf.getvalue())})
    taro.post(f"/p/{folder}/run/todo", data={"csrf": csrf})
    wb = load_workbook(store.projects_dir() / folder / "output" / "要確認の一覧.xlsx")
    assert wb["一覧"].cell(5, 8).value == "試験 太郎"


def test_todo_page(web):
    """[要確認] を画面で1件ずつ埋める。ほかの人が先に書き換えていたら書かない。担当でない人は開けない。"""
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-007", "name": "町道記入線設計", "kind": "設計"})
    folder = "R8-007_町道記入線設計"
    url = f"/p/{folder}/todo"
    assert "まだありません" in taro.get(url).text and "[要確認] を1件ずつ埋める" in taro.get(f"/p/{folder}").text
    name = "報告書_第1章_概要.md"
    taro.post(f"/p/{folder}/upload", data={"csrf": csrf, "area": "drafts"},
              files={"files": (name, "# 第1章\n\n幅員は[要確認：<b>幅員</b>]、延長は[要確認：延長]である。\n\n〔業務概要〕\n".encode())})
    page = taro.get(url).text
    assert "&lt;b&gt;幅員" in page and "<b>幅員" not in page and "もとの記録を書くと消えるもの" in page and f"/p/{folder}/ledger" in __import__("urllib.parse", fromlist=["unquote"]).unquote(page)
    seen = re.search(r'name="seen" value="(\w+)"', page).group(1)
    data = {"csrf": csrf, "doc": name, "seen": seen, "n": ["0", "1"], "v": ["7.0 m", ""]}
    r = taro.post(url, data=data, follow_redirects=True)
    assert "1件を書き" in r.text
    f = store.projects_dir() / folder / "drafts" / name
    assert "幅員は7.0 m、延長は[要確認：延長]である。" in f.read_text(encoding="utf-8")
    r = taro.post(url, data={**data, "v": ["8.0 m", ""]}, follow_redirects=True)     # 古い画面からの保存
    assert "書き換えられています" in r.text and "7.0 m" in f.read_text(encoding="utf-8")
    assert taro.post(url, data={**data, "doc": "../ledger.json"}).status_code == 403
    assert taro.post(url, data={**data, "csrf": "x"}).status_code == 403
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(url).status_code == 403
    assert "[要確認] の記入" in [a["操作"] for a in store.read_audit(10)]


def test_templates_have_no_inline_style_or_script(web):
    """CSP（style-src 'self'・script は default-src 'self'）で止められる書き方を、テンプレートに書かない（削除の確認が出なくなる）。"""
    from pathlib import Path
    import kenkon.web as w
    store, app = web
    base = Path(w.__file__).parent
    for f in (base / "templates").glob("*.html"):
        s = f.read_text(encoding="utf-8")
        assert not re.search(r"<style|<script(?![^>]*\bsrc=)|\sstyle=|\son(?:click|change|submit|input|load)=", s), f.name
    refs = (base / "templates" / "references.html").read_text(encoding="utf-8")
    assert refs.count("data-confirm=") == refs.count('action="/references/delete"') == 2
    assert 'data-confirm=' in (base / "templates" / "project.html").read_text(encoding="utf-8")
    c = _login(app, "taro", "taro-password-1")
    assert c.get("/static/app.js").status_code == 200 and '/static/app.js' in c.get("/").text
    assert "unsafe-inline" not in c.get("/").headers["Content-Security-Policy"]


def test_table_edit_page(web):
    """記録の表（CSV）を画面の表で書く。日付はそろえ、読めない日付は知らせる。見出しより列の多い行・先に書き換わったものは書かない。"""
    import json
    from kenkon import sitework
    from kenkon.web import tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-008", "name": "町道記録線設計", "kind": "設計"})
    folder = "R8-008_町道記録線設計"
    p = store.projects_dir() / folder
    url, path = f"/p/{folder}/table", f"drafts/{sitework.WORK_NAME}"
    top = taro.get(f"/p/{folder}").text
    assert "記録の表に書く" in top and "設計条件と承諾" in top and "調査計画と実施日" not in top   # 業務区分に当たる表だけ
    page = taro.get(url, params={"path": path}).text
    assert "第三者の土地への立入" in page and '<option value="無">' in page and not (p / path).exists()   # 開いただけでは作らない
    n = len(sitework.WORK_COLUMNS)
    row = ["令和8年10月5日", "9:00", "12:00", "架空町", "踏査,写真\n撮影", "試験 一郎", "無", "", ""]
    data = {"csrf": csrf, "path": path, "seen": "", "data": json.dumps([row, [""] * n, ["10月6日"] + [""] * (n - 1)]), "then": ""}
    r = taro.post(url, data=data, follow_redirects=True)
    assert "保存しました（2行）" in r.text and "2行目の作業日「10月6日」" in r.text
    w = sitework.load_works(p / path, [])[0]
    assert (w.day.isoformat(), w.content, w.place) == ("2026-10-05", "踏査,写真 撮影", "架空町")
    assert "書き換えられています" in taro.post(url, data=data, follow_redirects=True).text       # 古い画面からの保存
    seen = tableedit.digest(p / path)
    r = taro.post(url, data={**data, "seen": seen, "data": json.dumps([row]), "then": "run"}, follow_redirects=True)
    assert "現地作業管理表.xlsx" in r.text and (p / "output" / "現地作業管理表.xlsx").exists()
    seen = tableedit.digest(p / path)
    for bad in ("[[1,2]]", "{}", "x", json.dumps([row[:-1]])):
        assert "保存していません" in taro.post(url, data={**data, "seen": seen, "data": bad}, follow_redirects=True).text
    assert tableedit.digest(p / path) == seen
    (p / path).write_text((p / path).read_text(encoding="utf-8-sig") + "2026-10-07,,,,,,,,,はみ出した値\n", encoding="utf-8")
    assert "見出しより列が多く" in taro.get(url, params={"path": path}).text
    for ng in ("ledger.json", "input/a.csv", "../x.csv", "drafts/a.md"):
        assert taro.get(url, params={"path": ng}).status_code == 403
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(url, params={"path": path}).status_code == 403


def test_table_edit_covers_records(tmp_path):
    """画面の表の列は各記録の列と同じ。日付の書き方をそろえる。Shift_JIS の CSV も読む。"""
    from kenkon.progress import BUTTONS
    from kenkon.web import tableedit as t
    assert len(t.TABLES) >= 20 and all(x.action in BUTTONS and set(x.choices) <= set(x.columns) for x in t.TABLES.values())
    for a, b in (("2026/10/5", "2026-10-05"), ("令和元年5月1日", "2019-05-01"), ("Ｒ８．１０．５", "2026-10-05"), ("2026-13-01", "2026-13-01"),
                 ("8/10/5", "8/10/5"), ("着手時", "着手時"), ("[要確認]", "[要確認]")):
        assert t.to_day(a) == b
    assert t.is_day("提出日") and t.is_day("回答期限") and not t.is_day("実施日") and t.is_day("開始", "調査計画.csv") and not t.is_day("開始", "現地作業.csv")
    f = tmp_path / "drafts" / "再委託.csv"
    f.parent.mkdir()
    f.write_bytes("協力者,再委託の内容\r\n架空社,測量\r\n".encode("cp932"))
    assert t.read(f) == (["協力者", "再委託の内容"], [["架空社", "測量"]])
    t.save(f, [["架空社", "印刷"]], t.digest(f))
    assert f.read_bytes().startswith(b"\xef\xbb\xbf") and t.read(f)[1] == [["架空社", "印刷"]]


def test_schedule_edit_page(web):
    """業務工程を画面の表で書く。誤りがあれば保存せず、書いた内容を残して知らせる。「,」や「[ 」を含む名前も読める形で書く。"""
    import json
    from kenkon import ledger, schedule
    from kenkon.web import tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-009", "name": "町道工程線設計", "kind": "設計"})
    folder = "R8-009_町道工程線設計"
    p = store.projects_dir() / folder
    url = f"/p/{folder}/schedule"
    assert "履行期間（着手・完了）" in taro.get(url).text            # 台帳に履行期間がなければ台帳へ
    d = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    d.update({"履行期間": {"着手": "2026-10-01", "完了": "2027-03-19"}, "業務内容": [{"項目": "橋梁設計, 下部工: A1", "数量": 1, "単位": "橋"}]})
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    f = p / schedule.FILE
    page = taro.get(url).text
    assert "橋梁設計, 下部工: A1" in page and "[要確認：打合せの時期]" in page and not f.exists()
    good = {"作業": [["計画準備", "令和8年10月1日", "2026/10/15", ""], ["橋梁設計, 下部工: A1", "2026-10-16", "2027-02-10", "節目 [2回]: 照査"], ["", "", "", ""]],
            "打合せ": [["着手時", "2026-10-05"]], "照査": []}

    def post(data, seen="", then=""):
        return taro.post(url, data={"csrf": csrf, "seen": seen, "data": json.dumps(data, ensure_ascii=False), "then": then}, follow_redirects=True)

    for bad, why in (({**good, "作業": [["計画準備", "10月ごろ", "", ""]]}, "日付として読めません"),
                     ({**good, "作業": [["計画準備", "2026-10-20", "2026-10-01", ""]]}, "終了が開始より前"),
                     ({**good, "打合せ": [["", "2026-10-05"]]}, "名称を書いてください")):
        r = post(bad)
        assert why in r.text and "保存していません" in r.text and not f.exists()
    assert 'value="10月ごろ"' in post({**good, "作業": [["計画準備", "10月ごろ", "", ""]]}).text   # 書いた内容は残す
    r = post(good, then="run")
    assert "保存しました" in r.text and (p / "output" / "業務工程表.xlsx").exists() and 'class="on"' in r.text
    sch = schedule.load(p, ledger.load(p))
    assert [(t.name, str(t.start), t.note) for t in sch.tasks] == [("計画準備", "2026-10-01", ""), ("橋梁設計, 下部工: A1", "2026-10-16", "節目 [2回]: 照査")]
    assert "書き換えられています" in post(good).text                  # 古い画面からの保存
    assert "表を受け取れませんでした" in post({"作業": []}).text
    f.write_text("# 担当が書いた注記\n" + f.read_text(encoding="utf-8"), encoding="utf-8")
    post(good, tableedit.digest(f))
    assert "# 担当が書いた注記" in f.read_text(encoding="utf-8")
    f.write_text("作業:\n  - {名称: a, 開始: , 終了: , 色: 赤}\n", encoding="utf-8")   # 表にない項目は黙って落とさない
    assert "画面の表にない項目" in taro.get(url).text
    f.write_text("作業: [", encoding="utf-8")
    assert "書き方に誤りがあり" in taro.get(url).text
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(url).status_code == 403


def test_bridge_edit_page(web):
    """橋梁点検の点検データを画面で書く。変えていないところ・画面にない項目は変えない。誤りは保存せず、書いた内容を残す。"""
    import html
    import json
    import shutil
    from pathlib import Path
    import yaml
    from kenkon import bridge
    from kenkon.web import bridgeedit, tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-010", "name": "架空橋梁点検", "kind": "橋梁点検"})
    folder = "R8-010_架空橋梁点検"
    p = store.projects_dir() / folder
    f = p / "bridge" / "inspection.yaml"
    shutil.copy(Path(__file__).parent.parent / "samples" / "bridge" / "bridge" / "inspection.yaml", f)
    text = f.read_text(encoding="utf-8").replace("特記事項: 応急措置なし。", "特記事項: 応急措置なし。\n社内メモ: {担当: 二班}")
    f.write_text(text.replace("定期点検者: 担当 一郎", "定期点検者: [架空設計, 担当 一郎]"), encoding="utf-8")
    url, path = f"/p/{folder}/bridge", "bridge/inspection.yaml"
    assert "サンプル橋</a>" in taro.get(f"/p/{folder}").text
    page = taro.get(url, params={"path": path}).text
    assert "Mg0101" in page and "診断（技術者記入）" in page and "架空の橋梁" not in page
    before, now = bridge.load(f), bridgeedit.read(f)
    assert now["locked"] == ["橋梁/定期点検者"]

    def post(change=None, rows=None, seen=None, then=""):
        fields = {k: v for k, v in now["fields"].items() if k not in now["locked"]} | (change or {})
        data = {"@": fields, **now["sheets"], **(rows or {})}
        return taro.post(url, data={"csrf": csrf, "path": path, "seen": seen or tableedit.digest(f), "then": then,
                                    "data": json.dumps(data, ensure_ascii=False)}, follow_redirects=True)

    assert "保存しました" in post().text and bridge.load(f) == before                # 何も変えなければ中身は同じ
    doc = yaml.safe_load(f.read_text(encoding="utf-8"))
    assert doc["社内メモ"] == {"担当": "二班"} and doc["橋梁"]["架設年度"] == 1978 and doc["橋梁"]["定期点検者"] == ["架空設計", "担当 一郎"]
    assert f.read_text(encoding="utf-8").startswith("# 架空の橋梁による記入例")
    seen = tableedit.digest(f)
    for change, why in (({"橋梁/定期点検実施年月日": "10月ごろ"}, "日付として読めません"), ({"橋梁/橋梁名": ""}, "橋梁名"),
                        ({"上部構造/技術的な評価（案）/地震": "D"}, "A / B / C"), ({"健全性の診断の区分（案）": "V"}, "I / II / III / IV")):
        r = post({**change, "特記事項": "書きかけの文"})
        assert why in r.text and "保存していません" in r.text and "書きかけの文" in r.text and tableedit.digest(f) == seen
    rec = ["1", "Mg0201", "主桁", "亀裂", "新規", "活荷重、豪雨・出水", "P100.jpg、P101.jpg", ""]
    r = post({"橋梁/定期点検実施年月日": "令和8年10月20日", "下部構造/技術的な評価（案）/地震": "", "その他（フェールセーフ）/技術的な評価（案）/地震": "B",
              "上部構造/特定事象（案）/疲労": "有", "診断（技術者記入）/健全性の診断の区分": "III", "措置の方針（案）": "一行目\n二行目"},
             {"上部構造": now["sheets"]["上部構造"][:1] + [rec]}, then="run")
    assert "photos/ にない写真" in html.unescape(r.text) or "確認" in r.text
    x = bridge.load(f)
    up = x.components[0]
    assert [c.name for c in x.components] == [c for c in bridge.COMPONENTS if c != "その他"]     # 足した構成要素は決まった順に
    assert (up.records[1].photos, up.records[1].situations, up.events["疲労"]) == (["P100.jpg", "P101.jpg"], ["活荷重", "豪雨・出水"], "有")
    assert x.components[1].evaluation["地震"] is None and x.measures == "一行目\n二行目" and str(x.bridge["定期点検実施年月日"]) == "2026-10-20"
    assert x.final["健全性の診断の区分"] == "III" and not x.final.get("確定者") and list((p / "output").glob("点検記録様式_*.xlsx"))
    assert "書き換えられています" in post(seen=seen).text
    f.write_text("橋梁: {橋梁名: 架空橋}\n構成要素:\n  - {構成要素: 上部構造, 状態の記録: [{径間: 1, 色: 赤}]}\n", encoding="utf-8")
    assert "画面の表にない項目" in taro.get(url, params={"path": path}).text              # 黙って落とさない
    for ng in ("bridge/橋梁一覧.csv", "ledger.json", "bridge/ない.yaml", "../x.yaml"):
        assert taro.get(url, params={"path": ng}).status_code == 403


def test_quantity_edit_page(web):
    """数量計算データを画面で書く。計算はプログラム。変えない行は値も計算結果も同じ。計算できない内容は保存しない。"""
    import json
    import shutil
    from decimal import Decimal
    from pathlib import Path
    from kenkon import quantity
    from kenkon.web import quantityedit as qe, tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-011", "name": "町道数量線設計", "kind": "設計"})
    folder = "R8-011_町道数量線設計"
    p = store.projects_dir() / folder
    url = f"/p/{folder}/quantity"
    page = taro.get(url, params={"path": "quantities/sample.yaml"}).text
    assert "記入例のままです" in page and "quantities/sample.yaml" in page and "sample.yaml</a>" in taro.get(f"/p/{folder}").text
    src = Path(__file__).parent.parent / "samples" / "design" / "quantities"
    for s in src.glob("*.yaml"):                      # 開いてそのまま保存しても、計算の結果は同じ
        shutil.copy(s, p / "quantities" / s.name)
    show = lambda f: [(i.category, i.kind, i.spec, i.unit, i.basis, i.section, i.total, [(r.name, r.expr, r.value, r.note) for r in i.rows])  # noqa: E731
                      for i in quantity.load(f)[1]]
    f = next(x for x in sorted((p / "quantities").glob("*.yaml")) if "擁壁工" in x.read_text(encoding="utf-8"))
    path = f"quantities/{f.name}"

    def post(change=None, rows=None, seen=None, then="", at=None):
        at = at or f
        now = qe.read(at)
        data = {"@": {**now["fields"], **(change or {})}, **now["sheets"], **(rows or {})}
        return taro.post(url, data={"csrf": csrf, "path": f"quantities/{at.name}", "seen": seen or tableedit.digest(at), "then": then,
                                    "data": json.dumps(data, ensure_ascii=False)}, follow_redirects=True)

    for s in src.glob("*.yaml"):
        g = p / "quantities" / s.name
        before = show(g)
        assert "保存して計算しました" in post(at=g).text and show(g) == before
    seen, n = tableedit.digest(f), qe.read(f)["count"]
    calc = qe.read(f)["sheets"]["計算:0"]
    for change, rows, why in (({"0/根拠": ""}, None, "根拠"), (None, {"計算:0": calc + [["x", "B * H", "", "B=1", "", ""]]}, "「H」の値がありません"),
                              (None, {"計算:0": calc + [["x", "B * 2", "", "B は 1", "", ""]]}, "「A1=12.5」のように"),
                              (None, {"計算:0": calc + [["x", "", "ない部品", "", "", ""]]}, "ありません"),
                              (None, {"計算:0": calc + [["x", "1/0", "", "", "", ""]]}, "0で割って"), ({"0/丸め": "二桁"}, None, "計算できない"),
                              (None, {"断面:0": [["No.0", "0", "1"], ["No.1", "20", "2"]]}, "断面積の名前")):
        r = post({**(change or {}), "0/規格": "書きかけの規格"}, rows)
        assert why in r.text and "保存していません" in r.text and "書きかけの規格" in r.text and tableedit.digest(f) == seen, why
    # 行を足す（全角・×・^ も可）、控除、種別を足す（断面表）、種別を消す
    r = post({f"{n}/工種": "土工", f"{n}/種別": "床掘り", f"{n}/単位": "m3", f"{n}/根拠": "図面No.30", f"{n}/断面積列": "床掘り", f"{n - 1}/消す": "消す"},
             {"計算:0": calc + [["足した行", "Ｂ × Ｈ^2", "", "Ｂ＝１０，Ｈ＝2.5", "", "確認"], ["引く行", "", "長方形面積", "B=2 L=0.1", "控除", ""]],
              f"断面:{n}": [["No.0", "0", "1.25"], ["No.1", "20", "3.75"]]}, then="run")
    assert "数量計算書を" in r.text and "床掘り" in r.text
    items = quantity.load(f)[1]
    assert items[0].subtotal == quantity.load(src / f.name)[1][0].subtotal + Decimal("62.3")       # 10×2.5^2 − 2×0.1
    assert len(items) == n and (items[-1].kind, items[-1].total) == ("床掘り", quantity.round_half_up(Decimal("50"), items[-1].digits))
    r = post({"0/規格": "別の人より後の規格"}, seen=seen)                 # 先に書き換えられていても、書いた内容は画面に残す
    assert "書き換えられています" in r.text and "別の人より後の規格" in r.text and "別の人より後の規格" not in f.read_text(encoding="utf-8")
    assert "受け取れませんでした" in taro.post(url, data={"csrf": csrf, "path": path, "seen": tableedit.digest(f), "data": "{}"}, follow_redirects=True).text
    assert qe._num("0.10") == 0.1 and qe._num("12345678901234567890.5") == "12345678901234567890.5" and qe.parse_values("t:0.30", "") == {"t": 0.3}
    f.write_text("工種一覧:\n  - {工種: 土工, 種別: 掘削, 断面積列: 掘削, 断面表: [{測点: No.0, 追加距離: 0, 掘削: 1, 盛土: 2}]}\n", encoding="utf-8")
    assert "画面の表にない項目" in taro.get(url, params={"path": path}).text
    r = taro.post(f"/p/{folder}/newfile", data={"csrf": csrf, "area": "quantities", "name": "舗装"}, follow_redirects=True)
    assert "数量計算（quantities/舗装.yaml）" in r.text
    for ng in ("quantities/ない.yaml", "ledger.json", "schedule/工程表.yaml"):
        assert taro.get(url, params={"path": ng}).status_code == 403


def test_table_edit_other_areas(web):
    """確認記録・橋梁一覧・写真台帳・履行状況も画面の表で書ける。くり返す言葉は表から選べる。"""
    import json
    from kenkon import bridge, env
    from kenkon.web import tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)

    def start(number, kind):
        taro.post("/projects", data={"csrf": csrf, "number": number, "name": "架空業務", "kind": kind})
        return f"{number}_架空業務", store.projects_dir() / f"{number}_架空業務"

    def post(folder, p, path, rows, then=""):
        return taro.post(f"/p/{folder}/table", data={"csrf": csrf, "path": path, "seen": tableedit.digest(p / path), "data": json.dumps(rows), "then": then},
                         follow_redirects=True)

    folder, p = start("R8-020", "環境調査")
    top, path = taro.get(f"/p/{folder}").text, "env/observations.csv"
    assert "確認記録（確認した種）" in top and "橋梁一覧（諸元" not in top and "履行状況（" in top
    r = post(folder, p, path, [["春季", "St.1", "魚類", "おいかわ", "", "12", ""], ["春季", "St.2", "魚類", "ギンブナ", "", "3", "網"]], "run")
    assert "保存しました（2行）" in r.text and '<option value="St.2">' in r.text and (p / "output" / "確認種リスト.xlsx").exists()
    assert [x.name for x in env.load_observations(p / path)[0]] == ["オイカワ", "ギンブナ"]
    folder, p = start("R8-021", "橋梁点検")
    path = f"bridge/{bridge.LIST_NAME}"
    row = {"No.": "1", "橋梁名": "架空一号橋", "前回点検年月日": "令和3年10月5日", "前回の区分": "II", "点検予定日": "2026/10/5"}
    r = post(folder, p, path, [[row.get(c, "") for c in bridge.LIST_COLUMNS]], "run")
    assert (p / "bridge" / "01_架空一号橋.yaml").exists() and bridge.read_list(p / path)[0]["点検予定日"] == "2026-10-05"
    assert "写真の一覧（写真台帳）" in taro.get(f"/p/{folder}/table", params={"path": "photos/写真台帳.csv"}).text
    assert tableedit.known("env/橋梁一覧.csv") is None and tableedit.known("drafts/observations.csv") is None


def test_delivery_edit_page(web):
    """成果品の構成を画面の表で書く。名称が空欄の行は上の成果品のファイル。書き忘れ・入れ忘れを知らせる。"""
    import json
    from kenkon import delivery
    from kenkon.web import tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-022", "name": "成果品", "kind": "設計"})
    folder = "R8-022_成果品"
    p, url = store.projects_dir() / folder, f"/p/{folder}/delivery"
    d = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    d["成果品"] = ["報告書", "設計図"]
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    (p / "delivery").mkdir(exist_ok=True)
    for n in ("平面図, その1.pdf", "縦断図.pdf", "予備.pdf"):
        (p / "delivery" / n).write_bytes(b"%PDF-1.4")
    f = p / delivery.FILE
    page = taro.get(url).text
    assert ">設計図</textarea>" in page and '<option value="delivery/縦断図.pdf">' in page and not f.exists()

    def post(rows, seen=None, then=""):
        return taro.post(url, data={"csrf": csrf, "seen": tableedit.digest(f) if seen is None else seen, "data": json.dumps(rows), "then": then}, follow_redirects=True)

    for bad, why in (([["", "", "delivery/縦断図.pdf", ""]], "名称を書いて"), ([["設計図", "1", "", ""], ["", "2", "delivery/縦断図.pdf", ""]], "名称を書いた行に")):
        r = post(bad)
        assert why in r.text and "保存していません" in r.text and "delivery/縦断図.pdf" in r.text and not f.exists()
    good = [["設計図", "2", "delivery/平面図, その1.pdf", "A1: 二つ折り"], ["", "", "delivery/縦断図.pdf", ""], ["", "", "", ""]]
    r = post(good)
    assert "保存しました（成果品 1件）" in r.text and "指摘なし" in r.text and "<li>delivery/予備.pdf</li>" in r.text
    it = delivery.load(p)[0]
    assert (it.name, it.copies, it.files, it.note) == ("設計図", "2", ["delivery/平面図, その1.pdf", "delivery/縦断図.pdf"], "A1: 二つ折り")
    assert f.read_text(encoding="utf-8").startswith("# 成果品の構成")
    before = delivery.load(p)
    from kenkon.web import deliveryedit
    post(deliveryedit.read(p, {}))
    assert delivery.load(p) == before                                   # そのまま保存しても同じ
    post(good, then="run")
    assert list((p / "output").glob("成果品_*.zip"))
    assert "書き換えられています" in post(good, seen="x").text
    assert "ファイルがありません" in post([["報告書", "", "output/ない.docx", ""]]).text
    assert "表を受け取れませんでした" in post({"a": 1}).text
    f.write_text("成果品:\n  - {名称: 報告書, 担当: 二班}\n", encoding="utf-8")
    assert "画面の表にない項目" in taro.get(url).text


def test_form_edit_pages(web):
    """電子納品の準備・履行期間の変更を画面で書く。誤りは保存せず書いた内容を残す。ひな形は名前に記号があっても読める。"""
    import json
    import yaml
    from kenkon import edelivery, extension, ledger, schedule
    from kenkon.web import formedit, tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-023", "name": "延長", "kind": "設計"})
    folder = "R8-023_延長"
    p = store.projects_dir() / folder
    d = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    d.update({"業務名": '町道"架空"線\\設計', "発注者": "架空土木事務所", "履行期間": {"着手": "2026-06-01", "完了": "2027-02-26"}})
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    (p / "schedule").mkdir(exist_ok=True)
    (p / schedule.FILE).write_text('作業:\n  - {名称: "設計, 本線: A", 開始: 2026-07-01, 終了: 2027-01-31}\n打合せ: []\n', encoding="utf-8")
    led = ledger.load(p)
    assert "電子納品の準備" in taro.get(f"/p/{folder}").text and taro.get(f"/p/{folder}/form/nothing").status_code == 404

    def post(name, fields=None, sheets=None, seen=None, then=""):
        form = formedit.FORMS[name]
        now = formedit.read(form, p, led)
        data = {"@": {**now["fields"], **(fields or {})}, **now["sheets"], **(sheets or {})}
        return taro.post(f"/p/{folder}/form/{name}", data={"csrf": csrf, "seen": tableedit.digest(p / form.file) if seen is None else seen,
                                                           "data": json.dumps(data, ensure_ascii=False), "then": then}, follow_redirects=True)

    # 履行期間の変更
    f = p / extension.FILE
    page = taro.get(f"/p/{folder}/form/extension").text
    assert "設計, 本線: A" in page and "2026-07-01 〜 2027-01-31" in page and not f.exists()
    r = post("extension", {"変更後の完了": "3月ごろ"}, {"延長の理由": [["書きかけの理由", "", "", "", ""]]})
    assert "日付として読めません" in r.text and "書きかけの理由" in r.text and not f.exists()
    r = post("extension", {"変更後の完了": "令和9年3月19日"}, {"延長の理由": [["協議の遅れ: 管理者", "打合せ簿 No.3", "2026/10/1", "", "21"], ["", "", "", "", ""]],
                                                     "作業の変更": [["設計, 本線: A", "", "2027-03-01"]]}, then="run")
    assert "延長 21日" in r.text and "延長理由書の内容" in r.text and "21日間（暦日）" in r.text
    raw = yaml.safe_load(f.read_text(encoding="utf-8"))
    assert raw["延長の理由"] == [{"理由": "協議の遅れ: 管理者", "根拠": "打合せ簿 No.3", "期間": {"開始": "2026-10-01", "終了": ""}, "影響日数": 21}]
    assert extension.run(p).tasks[0].after[1].isoformat() == "2027-03-01"
    (p / schedule.FILE).write_text((p / schedule.FILE).read_text(encoding="utf-8").replace("打合せ:", "  - {名称: 後から足した作業, 開始: , 終了: }\n打合せ:"), encoding="utf-8")
    assert "後から足した作業" in taro.get(f"/p/{folder}/form/extension").text
    f.write_text("当初の着手: [要確認：契約書の着手日]\n当初の完了:\n", encoding="utf-8")
    assert 'value="[要確認：契約書の着手日]"' in taro.get(f"/p/{folder}/form/extension").text
    # 電子納品の準備
    f = p / edelivery.FILE
    (p / "delivery").mkdir(exist_ok=True)
    (p / "delivery" / "報告書.pdf").write_bytes(b"%PDF-1.4")
    assert formedit.read(formedit.FORMS["edelivery"], p, led)["fields"]["業務管理項目/業務名称"] == '町道"架空"線\\設計'
    assert '<option value="delivery/報告書.pdf">' in taro.get(f"/p/{folder}/form/edelivery").text
    r = post("edelivery", {"業務管理項目/設計書コード": "012345678", "写真の提出": "写真帳"}, {"報告書": [["delivery/報告書.pdf"], ["delivery/報告書.pdf"]]}, then="run")
    raw = yaml.safe_load(f.read_text(encoding="utf-8"))
    assert raw["業務管理項目"]["設計書コード"] == "012345678" and raw["報告書"] == ["delivery/報告書.pdf"] and raw["写真の提出"] == "写真帳"
    assert "事前確認の結果" in r.text and "オリジナル" in r.text and "半角数字9桁" not in r.text
    assert "書き換えられています" in post("edelivery", seen="x").text
    assert "受け取れませんでした" in taro.post(f"/p/{folder}/form/edelivery", data={"csrf": csrf, "seen": "", "data": "{}"}, follow_redirects=True).text
    f.write_text("業務管理項目: {業務名称: a, 独自の項目: b}\n", encoding="utf-8")
    assert "画面にない項目" in taro.get(f"/p/{folder}/form/edelivery").text


def test_photos_page(web):
    """写真を見ながら説明を書く。新しい写真は末尾に並び、並べ替え・台帳に入れない・番号の振り直しができる。"""
    import json
    from io import BytesIO
    from openpyxl import load_workbook
    from PIL import Image
    from kenkon import photobook
    from kenkon.web import photoedit, tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-024", "name": "写真", "kind": "設計"})
    folder = "R8-024_写真"
    p, url = store.projects_dir() / folder, f"/p/{folder}/photos"
    assert "写真がありません" in taro.get(url).text
    d, f = p / "photos", p / "photos" / photobook.LIST_NAME
    (d / "橋 A").mkdir(parents=True, exist_ok=True)
    for n in ("1.jpg", "2.png", "橋 A/3.jpg"):
        Image.new("RGB", (2000, 1000), "gray").save(d / n)
    (d / "壊れた.jpg").write_bytes(b"x")
    page = taro.get(url).text
    assert page.count('<span class="tag todo">新</span>') == 4 and not f.exists()
    r = taro.get(f"/p/{folder}/photo", params={"file": "橋 A/3.jpg"})
    assert r.headers["content-type"] == "image/jpeg" and Image.open(BytesIO(r.content)).size == (400, 200)
    assert taro.get(f"/p/{folder}/photo", params={"file": "橋 A/3.jpg"}, headers={"If-None-Match": r.headers["etag"]}).status_code == 304
    assert Image.open(BytesIO(taro.get(f"/p/{folder}/photo", params={"file": "1.jpg", "size": 99999}).content)).size == (1600, 800)
    for ng in ("壊れた.jpg", "ない.jpg", "../ledger.json", "写真台帳.csv"):
        assert taro.get(f"/p/{folder}/photo", params={"file": ng}).status_code == 403

    def post(rows, seen=None, **kw):
        return taro.post(url, data={"csrf": csrf, "seen": tableedit.digest(f) if seen is None else seen, "data": json.dumps(rows), **kw}, follow_redirects=True)

    row = lambda file, day="", text="", book="", num="": [file, num, day, "起点側", text, "", book]  # noqa: E731
    r = post([row("1.jpg", "10月ごろ", "書きかけの説明")])
    assert "日付として読めません" in r.text and "書きかけの説明" in r.text and not f.exists()
    rows = [row("橋 A/3.jpg", "令和8年10月5日", "全景"), row("壊れた.jpg", book=photobook.SKIP, num="9"), row("1.jpg", "2026/10/6"), row("2.png", "2026-10-06", "近景")]
    r = post(rows, renumber="1", then="run")
    assert "台帳に入れない 1枚" in r.text and "説明が空 1枚" in r.text and "（3枚、確認事項 1件）" in r.text
    got = photobook.read_list(f)
    assert [(x.file, x.number, x.date, x.skip) for x in got] == [("橋 A/3.jpg", "1", "2026-10-05", False), ("壊れた.jpg", "", "", True),
                                                                 ("1.jpg", "2", "2026-10-06", False), ("2.png", "3", "2026-10-06", False)]
    text = [str(c.value) for r in load_workbook(p / "output" / photobook.OUT_NAME).active.iter_rows() for c in r if c.value]
    assert "全景" in text and "壊れた.jpg" not in text
    assert photobook.sync_list(p)[1] == [] and [r[0] for r in photoedit.read(p)] == [r[0] for r in rows]     # 入れない写真も一覧に残る
    (p / "figures").mkdir(exist_ok=True)
    Image.new("RGB", (900, 300), "white").save(p / "figures" / "位置図.png")
    page = taro.get(f"/p/{folder}").text
    assert "報告書に入れる図" in page and "〔図：位置図.png｜位置図〕" in page
    assert Image.open(BytesIO(taro.get(f"/p/{folder}/photo", params={"file": "位置図.png", "area": "figures"}).content)).size == (400, 133)
    assert taro.get(f"/p/{folder}/photo", params={"file": "a.png", "area": "input"}).status_code == 403
    from kenkon.web.mdview import render
    assert '<img src="photo?area=photos&amp;file=%E6%A9%8B%20A/3.jpg"' in render("![写真1　全景<b>](photos/橋 A/3.jpg)") and "<b>" not in render("![<b>](photos/a.jpg)")
    (p / "drafts" / "報告書_第1章_概要.md").write_text("写真1 に示す。\n", encoding="utf-8")
    assert "番号を直接書いた" not in post(rows, renumber="1").text and "番号を直接書いた" in post(rows[::-1], renumber="1").text
    post(rows, renumber="1")
    from kenkon import checklist, ledger
    hits = checklist._photobook(checklist._Context(p, ledger.load(p), [], [])).details
    assert hits == ["写真2（1.jpg）: 説明が空です"]
    assert "書き換えられています" in post(rows, seen="x").text
    for bad in ([rows[0], rows[0]], [["", "", "", "", "", "", ""]], {"a": 1}):
        assert "受け取れませんでした" in post(bad).text
    f.write_text("写真番号,ファイル,撮影日,撮影場所,説明,備考\n1,消えた.jpg,,,,\n", encoding="utf-8")       # 前の形の一覧も読める
    page = taro.get(url).text
    assert "写真が見つかりません" in page and "一覧から消す" in page
    f.write_text("ファイル,撮影者\n1.jpg,二班\n", encoding="utf-8")
    assert "写真の画面にない列" in taro.get(url).text


def test_mapping_page(web):
    """発注者の様式の見取り図を見ながら、差し込み定義を書く。候補は保存するまで書かず、変えていない行はもとのまま残す。"""
    import json
    import yaml
    from openpyxl import Workbook, load_workbook
    from kenkon.web import mappingedit, tableedit
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-025", "name": "様式の業務", "kind": "設計"})
    folder = "R8-025_様式の業務"
    p = store.projects_dir() / folder
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    led["履行期間"] = {"着手": "2026-06-01", "完了": "2027-02-26"}
    (p / "ledger.json").write_text(json.dumps(led, ensure_ascii=False), encoding="utf-8")
    d = p / "forms"
    d.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "届"
    ws.merge_cells("A2:B2")
    ws.merge_cells("C2:E2")
    ws["A2"], ws["A3"], ws["A4"], ws["A5"], ws["B5"] = "業 務 名：", "着手日", "□ 協議　□ 提出", "業務番号", "主任技術者"
    ws["A8"], ws["B8"] = "発注者", "<b>記入済み"
    wb.create_sheet("別")
    wb.save(d / "着手届.xlsx")
    y, url = d / "着手届.yaml", f"/p/{folder}/mapping?path=forms/着手届.yaml"
    assert "差し込むセルを決める" in taro.get(f"/p/{folder}").text
    page = taro.get(url).text
    assert not y.exists() and "見出しから見つけた候補" in page and 'colspan="3" class="on" title="C2"' in page and "令和8年6月1日" in page
    assert "&lt;b&gt;記入済み" in page and '<option value="台帳：履行期間.着手">2026-06-01</option>' in page
    got = mappingedit.suggest(ws, [])
    assert [(r[0], r[1]) for r in got] == [("C2", "台帳：業務名"), ("B3", "台帳：履行期間.着手"), ("A6", "台帳：業務番号"), ("C5", "台帳：体制.主任技術者")]

    def post(rows, seen=None, then="", **kw):
        f = {"名称": "着手届", "様式": "着手届.xlsx", "シート": "届", "出力名": "着手届", "区分": "", **kw}
        return taro.post(url, data={"csrf": csrf, "seen": tableedit.digest(y) if seen is None else seen, "then": then,
                                    "data": json.dumps({"@": f, "差し込み": rows})}, follow_redirects=True)

    ok = [["ｄ２", "台帳:業務名", "", "", ""], ["B3", "台帳：履行期間.着手", "　自　{}", "", "西暦"], ["A4", "チェック：協議、提出", "", "", ""],
          ["A7", "下書き本文：内容", "", "A7:A9", ""], ["", "", "", "", ""]]
    for rows, why, kw in (
            ([["9", "値：x", "", "", ""]], "セル番地を", {}), ([["A1", "業務名", "", "", ""]], "のどれかで始めて", {}), ([["A1", "台帳：", "", "", ""]], "後ろに", {}),
            ([["A1", "値：x", "自", "", ""]], "{} を書いて", {}), ([["A1", "値：x", "", "A1:A2", ""]], "だけ書いて", {}), ([["A1", "下書き本文：", "", "A9:A", ""]], "正しくありません", {}),
            ([["A1", "値：x", "", "", "大きく"]], "表示は", {}), ([["C2", "値：x", "", "", ""], ["E2", "値：y", "", "", ""]], "同じセル", {}), ([], "1つ以上", {}),
            (ok, "様式（forms/", {"様式": "ない.xlsx"}), (ok, "シート「なし」", {"シート": "なし"}), (ok, "ファイル名に使えない", {"出力名": "../x"}),
            (ok, "区分「土木」", {"区分": "土木"}), (ok, "名称を", {"名称": ""})):
        text = post(rows, **kw).text
        assert why in text and "（保存していません）" in text and not y.exists(), why
    r = post(ok, then="run")
    assert ">■ 協議　■ 提出</td>" in r.text
    assert "保存しました（4箇所）" in r.text and "着手届.xlsx を作成しました" in r.text
    doc = yaml.safe_load(y.read_text(encoding="utf-8"))
    assert doc["差し込み"] == {"D2": {"台帳": "業務名"}, "B3": {"台帳": "履行期間.着手", "書式": "　自　{}", "和暦": False},
                             "A4": {"チェック": ["協議", "提出"]}, "A7": {"下書き本文": "内容", "範囲": "A7:A9"}}
    out = load_workbook(p / "output" / "着手届.xlsx")["届"]
    assert out["C2"].value == "様式の業務" and out["B3"].value == "　自　2026-06-01" and out["A4"].value == "■ 協議　■ 提出"
    assert load_workbook(d / "着手届.xlsx")["届"]["C2"].value is None
    assert mappingedit.links(p) == {"forms/着手届.yaml": "forms/着手届.yaml", "forms/着手届.xlsx": "forms/着手届.yaml"}
    # 開いて保存しても変わらない（数の値・区分・説明の行も残る）
    y.write_text("# 覚え書き\n名称: 着手届\n様式: 着手届.xlsx\n区分: [設計]\n差し込み:\n  A1: {値: 3}\n  A4: {チェック: {下書き項目: 事項}}\n  B3: {数量: ない, 単位: true, 書式: '計 {} '}\n", encoding="utf-8")
    old = yaml.safe_load(y.read_text(encoding="utf-8"))
    got = mappingedit.read(p, y)
    assert "値がない" in taro.get(url).text and "業務名" in taro.get(url + "&suggest=1").text
    post(got["rows"], **got["fields"])
    new = yaml.safe_load(y.read_text(encoding="utf-8"))
    assert new["差し込み"] == old["差し込み"] and new["区分"] == ["設計"] and y.read_text(encoding="utf-8").startswith("# 覚え書き")
    assert "書き換えられています" in post(ok, seen="x").text and "受け取れませんでした" in post([["A1"]]).text
    # ひな形から作ったもの・壊れた様式・画面にない項目・ほかの場所
    r = taro.post(f"/p/{folder}/newfile", data={"csrf": csrf, "area": "forms", "name": "別の届"}, follow_redirects=True)
    assert "発注者の様式への差し込み：別の届.yaml" in r.text and "[様式の名前]" not in r.text
    (d / "壊れ.xlsx").write_bytes(b"x")
    assert "を読めません" in taro.get(f"/p/{folder}/mapping?path=forms/壊れ.yaml").text
    y.write_text("名称: x\n様式: 着手届.xlsx\n差し込み:\n  A1: {値: 1, 色: 赤}\n", encoding="utf-8")
    assert "画面にない項目" in taro.get(url).text
    for ng in ("drafts/a.yaml", "forms/a/b.yaml", "forms/../ledger.yaml", "forms/着手届.xlsx"):
        assert taro.get(f"/p/{folder}/mapping?path={ng}").status_code == 403


def test_locmap_page(web):
    """位置図の画面：設計書の PDF を入れてページと範囲を選ぶと、業務計画書・報告書の下書きに入る。"""
    from io import BytesIO
    from PIL import Image
    from test_kenkon import _map_pdf
    from kenkon import locmap
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-026", "name": "位置図の業務", "kind": "設計"})
    folder = "R8-026_位置図の業務"
    p, url = store.projects_dir() / folder, f"/p/{folder}/locmap"
    (p / "drafts" / "業務計画書.md").write_text("# 業務計画書\n\n## 1. 業務概要\n\n概要。\n", encoding="utf-8")
    (p / "drafts" / "報告書_第1章_概要.md").write_text("# 第1章 総則\n\n## 1.1 方針\n\n本文。\n", encoding="utf-8")
    assert "位置図を入れる" in taro.get(url).text and "まだ入っていない下書き" not in taro.get(f"/p/{folder}").text
    _map_pdf(p / "x.pdf")
    pdf = (p / "x.pdf").read_bytes()
    (p / "x.pdf").unlink()
    up = lambda name, data: taro.post(url, data={"csrf": csrf, "place": "1"}, files={"file": (name, data)}, follow_redirects=True)  # noqa: E731
    r = up("設計書.pdf", pdf)
    assert "ページを選んでください" in r.text and r.text.count("/locmap/image?") == 3 and (p / "input" / "設計書.pdf").read_bytes() == pdf
    assert "同じ名前で中身の違う" in up("設計書.pdf", pdf + b"\n").text and "PDF として保存" in up("設計書.xlsx", b"x").text and "読めません" in up("図.png", b"x").text
    q = {"file": "input/設計書.pdf", "page": 2}
    r = taro.get(f"{url}/image", params=q)
    assert Image.open(BytesIO(r.content)).size == (200, 300)
    assert taro.get(f"{url}/image", params=q, headers={"If-None-Match": r.headers["etag"]}).status_code == 304
    assert "data-crop" in taro.get(f"{url}/pdf", params=q).text and "p.8 はありません" in taro.get(f"{url}/pdf", params={**q, "page": 8}).text
    for ng in ("../ledger.json", "ledger.json", "input/ない.pdf", "drafts/業務計画書.md"):
        assert taro.get(f"{url}/pdf", params={"file": ng}).status_code == 403
    cut = lambda **kw: taro.post(f"{url}/cut", data={"csrf": csrf, **q, "trim": "1", "place": "1", **kw}, follow_redirects=True).text  # noqa: E731
    assert "小さすぎます" in cut(x1=50, x2=50.2) and not locmap.current(p)
    text = cut(x1=10, y1=10, x2=90, y2=80)
    assert "位置図を入れました（設計書.pdf p.2 から）" in text and "業務計画書.md「1. 業務概要」" in text and "報告書：位置図を入れる節" in text
    assert "まだ入っていない下書き" in taro.get(f"/p/{folder}").text
    key = "報告書_第1章_概要.md|2|1.1 方針"
    r = taro.post(f"{url}/place", data={"csrf": csrf, "t:報告書": key}, follow_redirects=True)
    assert "下書きに入れました：報告書_第1章_概要.md" in r.text and "〔位置図〕" in (p / "drafts" / "報告書_第1章_概要.md").read_text(encoding="utf-8")
    assert "まだ入っていない下書き" not in taro.get(f"/p/{folder}").text
    assert "figures/平面図.png を作りました" in cut(name="平面図") and "もうあります" in cut(name="平面図")


def test_calcread_page(web, tmp_path):
    """計算書の PDF のページから、選んだ照査だけを計算結果の一覧に入れる。"""
    from urllib.parse import quote
    from test_calcs import make_pdf
    from kenkon import calcs
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-029", "name": "計算の業務", "kind": "設計"})
    folder = "R8-029_計算の業務"
    p, url = store.projects_dir() / folder, f"/p/{folder}/calcread"
    assert "計算書を入れる" in taro.get(url).text and f"/p/{quote(folder)}/calcread" in taro.get(f"/p/{folder}").text
    data = make_pdf(tmp_path / "a.pdf", ["cover"], ["Fs = 1.62 >= 1.50", "s = 5.2 <= 12.0"], ["none"], ["q = 412 <= 450"]).read_bytes()
    up = lambda name, d: taro.post(f"{url}/file", data={"csrf": csrf}, files={"file": (name, d)}, follow_redirects=True).text  # noqa: E731
    text = up("計算書.pdf", data)
    assert "p.2 / 4" in text and 'value="1.62"' in text and "次のページ（p.4）" in text and (p / "delivery" / "計算書.pdf").is_file()
    assert "PDF にしてください" in up("a.xlsx", b"x") and "中身の違う" in up("計算書.pdf", data + b"\n")
    form = {"csrf": csrf, "file": "delivery/計算書.pdf", "page": "2", "body": "擁壁", "state": "常時", "name:0": "滑動の安全率", "value:0": "1.62", "sign:0": "≧", "limit:0": "1.50",
            "name:1": "s", "value:1": "5.2", "sign:1": "≦", "limit:1": "12.0"}
    add = lambda **k: taro.post(url, data={**form, **k}, follow_redirects=True).text  # noqa: E731
    assert "選ばれていません" in add() and "1件を入れました" in add(**{"pick:0": "1"})
    x, = calcs.load(p)
    assert (x.body, x.name, x.value, x.page, x.result) == ("擁壁", "滑動の安全率", "1.62", "計算書.pdf p.2", calcs.OK)
    text = add(**{"pick:0": "1"})
    assert "同じ行が 1件" in text and text.count("入れてある") == 1 and len(calcs.load(p)) == 1
    assert "見つかりません" in taro.get(url, params={"file": "delivery/計算書.pdf", "page": 3}).text
    assert taro.get(url, params={"file": "ledger.json"}).status_code == 403 and taro.post(url, data={**form, "csrf": "x"}).status_code == 403


def test_practice(web):
    """使い方のページから練習用の業務を作り、手順を最後まで試して、消す。"""
    from pathlib import Path
    from kenkon import agenda, calcs, ledger, practice, progress
    store, app = web
    assert TestClient(app).get("/guide", follow_redirects=False).status_code == 303
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    guide = taro.get("/guide").text
    for word in ("進み具合", "いま行うこと", "業務一覧"):
        assert word in guide + taro.get("/").text
    for t in {"③ 成果", "④ 資料・データ", "下書きの [要確認] を1件ずつ埋める", "やりたいことの言葉でさがす", "記録の表に書く"}:
        assert t in guide and t in (Path(__file__).parent.parent / "kenkon" / "web" / "templates" / "project.html").read_text(encoding="utf-8")
    root = store.projects_dir()
    for kind, steps in practice.LESSONS.items():
        r = taro.post("/practice", data={"csrf": csrf, "kind": kind}, follow_redirects=True)
        folder = practice.folder(kind, "taro")
        p = root / folder
        assert r.status_code == 200 and "練習の手順（0／" in r.text and store.members(p) == ["taro"]
        assert not [i for i in ledger.load(p).issues if i.level == "エラー"]
        for x in steps:
            if x.action:
                assert x.action in progress.BUTTONS and f'id="act-{x.action}"' in r.text, x.title
                assert taro.post(f"/p/{folder}/run/{x.action}", data={"csrf": csrf}, follow_redirects=True).status_code == 200
            if x.page:
                assert taro.get(f"/p/{folder}/{x.page}", follow_redirects=False).status_code == 200, x.title
        left = [x.title for x, done in practice.lessons(p) if done is False]
        assert left == (["写し間違いを見つける", "[要確認] を埋める"] if kind == "設計" else []), kind
        assert "もう作ってあります" in taro.post("/practice", data={"csrf": csrf, "kind": kind}, follow_redirects=True).text
    p = root / practice.folder("設計", "taro")
    items = calcs.load(p)
    items[1].value = "1.822"
    calcs.write_list(p / "drafts" / calcs.LIST_NAME, items)
    f = p / "drafts" / "報告書_第1章_業務概要.md"
    f.write_text(f.read_text(encoding="utf-8").replace("[要確認：業務台帳の業務内容を見て、擁壁の基数を書く]", "2基"), encoding="utf-8")
    assert all(done is not False for _, done in practice.lessons(p))
    # 業務一覧・期限には出ない。ほかの人は開けない
    assert "【練習】" not in taro.get("/").text and agenda.project_dirs(root) == [] and "練習の続きを開く" in taro.get("/guide").text
    hanako = _login(app, "hanako", "hanako-password-1")
    assert hanako.get(f"/p/{p.name}").status_code == 403
    assert hanako.post(f"/p/{p.name}/practice/delete", data={"csrf": _csrf(hanako)}).status_code == 403 and p.is_dir()
    # 消せるのは練習用の業務だけ
    taro.post("/projects", data={"csrf": csrf, "number": "R8-1", "name": "本物", "kind": "設計"})
    assert "消せるのは練習用の業務だけ" in taro.post("/p/R8-1_本物/practice/delete", data={"csrf": csrf}, follow_redirects=True).text
    assert (root / "R8-1_本物").is_dir() and "練習の手順" not in taro.get("/p/R8-1_本物").text
    assert taro.post(f"/p/{p.name}/practice/delete", data={"csrf": "x"}).status_code == 403 and p.is_dir()
    assert "消しました" in taro.post(f"/p/{p.name}/practice/delete", data={"csrf": csrf}, follow_redirects=True).text and not p.exists()


def test_captions_page(web):
    """図・表の番号と題の画面：番号の形を選び、チェックした表にだけ題を入れる。"""
    from kenkon import captions
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-027", "name": "図表の業務", "kind": "設計"})
    folder = "R8-027_図表の業務"
    p, url = store.projects_dir() / folder, f"/p/{folder}/captions"
    f = p / "drafts" / "報告書_第1章_概要.md"
    f.write_text("# 第1章 総則\n\n## 1.1 条件\n\n| a |\n|---|\n| 1 |\n\n## 1.2 結果\n\n| b |\n|---|\n| 2 |\n", encoding="utf-8")
    assert "/captions\">図・表の番号と題" in taro.get(f"/p/{folder}").text
    page = taro.get(url).text
    seen = page.split('name="seen" value="')[1].split('"')[0]
    a, b = f"{f.name}|4", f"{f.name}|10"
    assert f'name="on:{a}"' in page and f'name="t:{b}" value="結果"' in page
    post = lambda **kw: taro.post(url, data={"csrf": csrf, "seen": seen, "style": "図3-1", f"on:{a}": "1", f"t:{a}": "設計の条件", f"t:{b}": "結果", **kw}, follow_redirects=True).text  # noqa: E731
    assert "番号の形を選んで" in post(style="x") and "〔表題" not in f.read_text(encoding="utf-8")
    text = post()
    assert "1件の表に題を入れました" in text and "表1-1" in text and "〔表番号：設計の条件〕" in text and captions.style(p) == "図3-1"
    assert f.read_text(encoding="utf-8").count("〔表題：") == 1 and "書き換えています" in post()
    # 本文に直接書いた番号を、選んだ表の印に直す
    f.write_text(f.read_text(encoding="utf-8") + "\n条件は表1-1による。\n", encoding="utf-8")
    page = taro.get(url).text
    seen, n = page.split('name="seen" value="')[1].split('"')[0], len(f.read_text(encoding="utf-8").splitlines()) - 1
    assert "本文に直接書いた番号" in page and '<option value="〔表番号：設計の条件〕" selected>' in page
    fix = lambda token: taro.post(f"{url}/fix", data={"csrf": csrf, "seen": seen, f"r:{f.name}|{n}|3": token}, follow_redirects=True).text  # noqa: E731
    assert "選ばれていません" in fix("") and "1か所を印に直しました" in fix("〔表番号：設計の条件〕") and "書き換えています" in fix("〔表番号：設計の条件〕")
    assert "条件は〔表番号：設計の条件〕による。" in f.read_text(encoding="utf-8")


def test_ledger_candidates(web, monkeypatch):
    """業務台帳：資料から読み取った候補を並べる。開いただけでは台帳は変わらない。資料の文字はそのまま文字として出す。"""
    import html
    import json
    import re
    from test_ledgerread import SPEC
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    taro.post("/projects", data={"csrf": _csrf(taro), "number": "R8-032", "name": "候補の業務", "kind": "設計"})
    p, url = store.projects_dir() / "R8-032_候補の業務", "/p/R8-032_候補の業務/ledger"
    assert "data-found" not in taro.get(url).text
    (p / "input" / "特記仕様書.pdf").write_bytes(b"x")
    assert "まだ取り出していない資料" in taro.get(url).text
    (p / "input" / "_text").mkdir(exist_ok=True)
    (p / "input" / "_text" / "特記仕様書.txt").write_text(SPEC.replace("・地質調査報告書", "・地質調査<b>報告書"), encoding="utf-8")
    before = (p / "ledger.json").read_bytes()
    page = taro.get(url).text
    assert "資料から読み取った候補" in page and "台帳と違う" in page and "<b>報告書" not in page
    picks = {d["field"]: d for d in (json.loads(html.unescape(x)) for x in re.findall(r'data-pick="([^"]*)"', page))}
    assert picks["業務内容"]["value"][0] == ["橋梁詳細設計", "1", "橋", ""] and picks["業務内容"]["source"] == "特記仕様書 p.1 第4条"
    assert picks["打合せ時期"] == {"field": "打合せ時期", "value": "業務着手時、中間（2回）、成果品納入時", "key": "打合せ", "source": "特記仕様書 p.2 第5条"}
    assert "完了" not in picks                       # 日付が決まらないものに「欄に入れる」は出さない
    assert 'data-look="input/特記仕様書.pdf" data-look-page="2"' in page
    assert (p / "ledger.json").read_bytes() == before
    monkeypatch.setattr("kenkon.ledgerread._read", lambda *a: 1 / 0)       # 読み取れなくても台帳は開く
    r = taro.get(url)
    assert r.status_code == 200 and "候補を読み取れませんでした" in r.text


def test_ledger_beside_paper(web):
    """業務台帳：資料のページを横に見る。項目に「、」があっても切れず、ほかの人の保存を黙って上書きしない。"""
    import json
    from test_kenkon import _map_pdf
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-031", "name": "台帳の業務", "kind": "設計"})
    folder = "R8-031_台帳の業務"
    p, url = store.projects_dir() / folder, f"/p/{folder}/ledger"
    assert "data-paper=" not in taro.get(url).text and "この画面の横で" in taro.get(url).text      # 資料がまだない
    _map_pdf(p / "input" / "設計書.pdf")
    (p / "input" / "_text").mkdir(exist_ok=True)
    (p / "input" / "_text" / "別.txt").write_text("x", encoding="utf-8")
    page = taro.get(url).text
    assert '<option value="input/設計書.pdf">設計書.pdf</option>' in page and "_text" not in page
    see = lambda no, f="input/設計書.pdf": taro.get(f"{url}/page", params={"file": f, "page": no})  # noqa: E731
    d = see(1).json()
    assert (d["no"], d["total"], d["image"], d["text"]) == (1, 3, True, "") and "まだ取り出していません" in d["note"]
    (p / "input" / "_text" / "設計書.txt").write_text(
        "===== 設計書.pdf p.1 =====\n業務名 <b>架空</b>\n\n===== 設計書.pdf p.2 =====\n\n\n===== 設計書.pdf p.3 =====\n数量\n", encoding="utf-8")
    assert see(1).json()["text"] == "業務名 <b>架空</b>" and "スキャン" in see(2).json()["note"] and see(99).json()["no"] == 3
    for ng in ("ledger.json", "../ledger.json", "input/_text/設計書.txt", "input/ない.pdf"):
        assert see(1, ng).status_code == 403
    (p / "input" / "壊れ.pdf").write_bytes(b"x")
    assert "開けません" in see(1, "input/壊れ.pdf").json()["note"]

    seen = re.search(r'name="seen" value="(\w+)"', page).group(1)
    form = {"csrf": csrf, "seen": seen, "業務番号": "R8-031", "業務名": "台帳の業務", "業務区分": "設計", "打合せ回数": "3",
            "打合せ時期": "着手時、中間（2回、うち1回は現地）、納入時",
            "data": json.dumps([["平面、縦断設計", "1,200", "m", "幅員 6.0m, 片側"], ["", "", "", ""], ["照査", "", "", ""]], ensure_ascii=False)}
    r = taro.post(url, data=form, follow_redirects=False)
    assert r.status_code == 303
    data = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    assert data["業務内容"] == [{"項目": "平面、縦断設計", "数量": 1200, "単位": "m", "備考": "幅員 6.0m, 片側"},
                            {"項目": "照査", "数量": None, "単位": "", "備考": ""}]
    assert data["打合せ"] == {"回数": 3, "時期": ["着手時", "中間（2回、うち1回は現地）", "納入時"]}
    # 開いた後にほかの人が保存していた：保存せず、書いた内容を画面に残す。確かめてもう一度押せば保存する
    r = taro.post(url, data={**form, "業務名": "あとの人の業務名"}, follow_redirects=False)
    assert r.status_code == 200 and "まだ保存していません" in r.text and 'value="あとの人の業務名"' in r.text
    assert json.loads((p / "ledger.json").read_text(encoding="utf-8"))["業務名"] == "台帳の業務"
    again = re.search(r'name="seen" value="(\w+)"', r.text).group(1)
    assert taro.post(url, data={**form, "seen": again, "業務名": "あとの人の業務名"}, follow_redirects=False).status_code == 303
    assert json.loads((p / "ledger.json").read_text(encoding="utf-8"))["業務名"] == "あとの人の業務名"
    before = (p / "ledger.json").read_bytes()
    assert "受け取れません" in taro.post(url, data={"csrf": csrf, "data": "{壊れ"}, follow_redirects=True).text and (p / "ledger.json").read_bytes() == before


def test_flow_table(web):
    """業務のフローチャートの一覧：まだなければ案を出し、保存すると一覧になる。行を上下に動かせる。"""
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    csrf = _csrf(taro)
    taro.post("/projects", data={"csrf": csrf, "number": "R8-032", "name": "フロー", "kind": "設計"})
    folder = "R8-032_フロー"
    p, q = store.projects_dir() / folder, {"path": "drafts/業務フロー.csv"}
    assert "まだ保存していない案" not in taro.get(f"/p/{folder}/table", params=q).text      # 業務内容が空なら案は出ない
    assert "業務内容が空" in taro.post(f"/p/{folder}/run/flow", data={"csrf": csrf}, follow_redirects=True).text
    taro.post(f"/p/{folder}/ledger", data={"csrf": csrf, "業務番号": "R8-032", "業務名": "フロー", "業務区分": "設計", "業務内容": "道路詳細設計, 1, 式", "打合せ回数": "3"})
    page = taro.get(f"/p/{folder}/table", params=q).text
    assert "まだ保存していない案" in page and "data-row-up" in page and "道路詳細設計" in page and not (p / "drafts" / "業務フロー.csv").exists()
    assert "data-row-up" not in taro.get(f"/p/{folder}/table", params={"path": "drafts/使用する技術基準.csv"}).text
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/緊急連絡先.csv"}).text
    assert "標準の区分から作った" in page and "救急病院" in page and not (p / "drafts" / "緊急連絡先.csv").exists()
    r = taro.post(f"/p/{folder}/run/emergency", data={"csrf": csrf}, follow_redirects=True)
    assert "緊急連絡体制.docx を作成しました" in r.text and (p / "drafts" / "緊急連絡先.csv").is_file()
    assert "協議した単価を書いてから" in taro.post(f"/p/{folder}/run/estimate", data={"csrf": csrf}, follow_redirects=True).text
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/概算工事費.csv"}).text
    assert "単価の協議日" in page and "用地補償費" in page
    (p / "drafts" / "概算工事費.csv").write_text("工種,種別,単位,数量,単価（円）\n土工,掘削,m3,10,500\n", encoding="utf-8")
    assert "概算工事費.docx を作成しました" in taro.post(f"/p/{folder}/run/estimate", data={"csrf": csrf}, follow_redirects=True).text
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/施工計画_工程.csv"}).text
    assert "日当り施工量" in page and "掘削" not in page and "後片付け" in page
    assert "仮設備計画" in taro.get(f"/p/{folder}/table", params={"path": "drafts/施工計画.csv"}).text
    assert "日当り施工量などを書いてから" in taro.post(f"/p/{folder}/run/construction", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "施工計画_工程.csv").write_text("作業,日当り施工量,施工日数\n準備工,,10\n", encoding="utf-8")
    assert "全体の工程 10日" in taro.post(f"/p/{folder}/run/construction", data={"csrf": csrf}, follow_redirects=True).text
    assert "上位計画" in taro.get(f"/p/{folder}/table", params={"path": "drafts/現況の整理.csv"}).text
    assert "1項目1行で書いてから" in taro.post(f"/p/{folder}/run/siteinfo", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "現況の整理.csv").write_text("区分,項目,該当,出典\n法規制,保安林,該当する,架空の図\n", encoding="utf-8")
    assert "必要な手続きが空欄です" in taro.post(f"/p/{folder}/run/siteinfo", data={"csrf": csrf}, follow_redirects=True).text
    assert "最小曲線半径" in taro.get(f"/p/{folder}/table", params={"path": "drafts/設計諸元.csv"}).text
    assert "1つ1行で書いてから" in taro.post(f"/p/{folder}/run/specs", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "設計諸元.csv").write_text("節,項目,採用値,比較,規定値\n平面計画,最小曲線半径,100,≧,150\n", encoding="utf-8")
    assert "満たさないもの 1行" in taro.post(f"/p/{folder}/run/specs", data={"csrf": csrf}, follow_redirects=True).text
    assert "耐震性能" in taro.get(f"/p/{folder}/table", params={"path": "drafts/計算結果.csv"}).text
    assert "1つ1行で書いてから" in taro.post(f"/p/{folder}/run/calcs", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "計算結果.csv").write_text("構造物,項目,計算値,比較,許容値\n擁壁,滑動,1.4,≧,1.5\n", encoding="utf-8")
    assert "満たさないもの 1件" in taro.post(f"/p/{folder}/run/calcs", data={"csrf": csrf}, follow_redirects=True).text
    assert "マンホール等の調査" in taro.get(f"/p/{folder}/table", params={"path": "drafts/支障物件一覧.csv"}).text
    assert "1件1行で書いてから" in taro.post(f"/p/{folder}/run/obstacles", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "支障物件一覧.csv").write_text("区分,種類,管理者,支障\n地下埋設物,水道管,○○市,支障あり\n", encoding="utf-8")
    assert "支障あり 1件" in taro.post(f"/p/{folder}/run/obstacles", data={"csrf": csrf}, follow_redirects=True).text
    assert "アスファルト塊" in taro.get(f"/p/{folder}/table", params={"path": "drafts/リサイクル計画_副産物.csv"}).text
    assert "量を書いてから" in taro.post(f"/p/{folder}/run/recycling", data={"csrf": csrf}, follow_redirects=True).text
    f = p / "drafts" / "リサイクル計画_資材.csv"
    f.write_text(f.read_text(encoding="utf-8-sig").replace("砕石,m3,,,,", "砕石,m3,,10,,"), encoding="utf-8")
    assert "リサイクル計画書.docx を作成しました" in taro.post(f"/p/{folder}/run/recycling", data={"csrf": csrf}, follow_redirects=True).text
    assert "後の設計で検討" in taro.get(f"/p/{folder}/table", params={"path": "drafts/改善の検討.csv"}).text
    assert "1件1行で書いてから" in taro.post(f"/p/{folder}/run/improve", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "改善の検討.csv").write_text("区分,項目,検討の内容\nコスト縮減,再生材,使う\n", encoding="utf-8")
    assert "コスト縮減・新技術の検討.docx を作成しました" in taro.post(f"/p/{folder}/run/improve", data={"csrf": csrf}, follow_redirects=True).text
    r = taro.post(f"/p/{folder}/run/handover", data={"csrf": csrf}, follow_redirects=True)
    assert "もう一度押してください（ないときは" in r.text
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/申し送り事項.csv"}).text
    assert "維持管理" in page and "載せない" in page
    (p / "drafts" / "申し送り事項.csv").write_text("申し送り先,申し送る内容\n施工,試掘をする\n", encoding="utf-8")
    assert "申し送り事項.docx を作成しました" in taro.post(f"/p/{folder}/run/handover", data={"csrf": csrf}, follow_redirects=True).text
    (p / "drafts" / "報告書_第2章_比較.md").write_text("# 第2章 比較\n\n〔比較検討：擁壁構造〕\n", encoding="utf-8")
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/比較検討.csv"}).text
    assert "報告書の下書きの印" in page and "擁壁構造" in page and "維持管理性" in page
    r = taro.post(f"/p/{folder}/run/compare", data={"csrf": csrf}, follow_redirects=True)
    assert "1案1行で書いてから" in r.text and (p / "drafts" / "比較検討.csv").is_file()
    r = taro.post(f"/p/{folder}/run/survey", data={"csrf": csrf}, follow_redirects=True)
    assert "1件1行で書いてから" in r.text
    page = taro.get(f"/p/{folder}/table", params={"path": "drafts/現地踏査の記録.csv"}).text
    assert "貸与資料との相違" in page and "支障物件・埋設物" in page
    (p / "drafts" / "現地踏査の記録.csv").write_text("踏査日,地点,項目,確認したこと\n2026-07-01,No.1,交通,歩道が狭い\n", encoding="utf-8")
    r = taro.post(f"/p/{folder}/run/survey", data={"csrf": csrf}, follow_redirects=True)
    assert "現地踏査報告書.docx を作成しました" in r.text
    r = taro.post(f"/p/{folder}/run/flow", data={"csrf": csrf}, follow_redirects=True)
    assert "業務フロー.docx を作成しました" in r.text and (p / "output" / "業務フロー.docx").is_file()
    assert "まだ保存していない案" not in taro.get(f"/p/{folder}/table", params=q).text


def test_search_pages(web):
    """言葉でさがす：担当でない業務の中身は出さない。リンク先がすべて開ける。書いた言葉はそのまま文字として出す。"""
    import html
    import re
    from kenkon import search
    store, app = web
    taro, hanako = _login(app, "taro", "taro-password-1"), _login(app, "hanako", "hanako-password-1")
    token = re.search(r'name="csrf" value="([^"]+)"', taro.get("/").text)[1]
    taro.post("/projects", data={"csrf": token, "number": "R8-S1", "name": "架空川橋設計業務", "kind": "設計"})
    p = next(x for x in store.projects_dir().iterdir() if x.name.startswith("R8-S1"))
    (p / "drafts" / "メモ.md").write_text("# 章\n\n特殊な合言葉ヤマモモを <b>書く</b>\n", encoding="utf-8")
    (p / "drafts" / "質疑応答.csv").write_text("区分,内容\n質問,ヤマモモの確認\n", encoding="utf-8-sig")
    (p / "input" / "_text").mkdir(parents=True, exist_ok=True)
    from pypdf import PdfWriter
    w = PdfWriter()
    w.add_blank_page(200, 200)
    w.write(p / "input" / "特記仕様書.pdf")
    (p / "input" / "_text" / "特記仕様書.txt").write_text("===== 特記仕様書.pdf p.1 =====\nヤ マ モ モ の条\n", encoding="utf-8")

    for url in ("/search?q=ヤマモモ&go=1&mine=1", f"/p/{p.name}/search?q=ヤマモモ"):
        r = taro.get(url)
        assert r.status_code == 200 and "3か所" in r.text and "<b>書く" not in r.text
        links = [html.unescape(x) for x in re.findall(r'<li><a href="([^"]+)"', r.text)]
        assert len(links) == 3 and all(taro.get(x.split("#")[0]).status_code == 200 for x in links)
    assert "<mark>ヤ マ モ モ</mark>" in taro.get(next(x for x in links if "/paper" in x)).text
    r = hanako.get("/search?q=ヤマモモ&go=1&mine=1")
    assert "見つかりませんでした" in r.text and p.name not in r.text
    assert hanako.get(f"/p/{p.name}/search?q=ヤマモモ").status_code == 403
    assert hanako.get(f"/p/{p.name}/paper?file=input/特記仕様書.pdf").status_code == 403

    r = taro.get(f"/p/{p.name}/search?q=テクリス")
    link = next(html.unescape(x) for x in re.findall(r'<li><a href="([^"]+)"', r.text) if "/standards/read" in x)
    back = html.unescape(re.search(r'<a href="([^"]+)">← さがした結果', taro.get(link.split("#")[0]).text)[1])
    assert back.startswith("/p/R8-S1") and taro.get(back).status_code == 200
    r = taro.get("/search?q=テクリス")
    link = next(html.unescape(x) for x in re.findall(r'<li><a href="([^"]+)"', r.text) if "sekkeikyoutuuhen" in html.unescape(x) or "sekkeikyoutuuhen" in x)
    r = taro.get(link)
    assert "<mark>" in r.text
    img = taro.get(html.unescape(re.search(r'<img src="([^"]+)"', r.text)[1]))
    assert img.headers["content-type"] == "image/jpeg" and img.content[:2] == b"\xff\xd8"
    for bad in ("../CLAUDE.md", "company/company.json"):
        for page in ("read", "page.jpg", "original"):
            assert taro.get(f"/standards/{page}", params={"path": bad}).status_code == 403
    assert "&lt;script&gt;" in taro.get("/search?q=<script>x</script>").text
    assert "さがすところを選んでください" in taro.get("/search?q=橋梁&go=1").text
    assert app and search.MAX_DOCS


def test_carry_page(web):
    """前の業務から写す：担当でない業務はもとにできない。選んだものだけが入り、履歴が残る。"""
    import json
    import re
    from kenkon import versions
    store, app = web
    taro, admin = _login(app, "taro", "taro-password-1"), _login(app, "admin", "admin-password-1")

    def make(c, number):
        token = re.search(r'name="csrf" value="([^"]+)"', c.get("/").text)[1]
        c.post("/projects", data={"csrf": token, "number": number, "name": f"架空{number}業務", "kind": "設計"})
        p = next(x for x in store.projects_dir().iterdir() if x.name.startswith(number))
        d = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
        d["体制"] = {"主任技術者": f"主任 {number}", "照査技術者": f"照査 {number}", "担当技術者": []}
        (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
        return p, token
    old, _ = make(taro, "R7-C1")
    secret, _ = make(admin, "R7-C2")
    new, token = make(taro, "R8-C3")
    d = json.loads((new / "ledger.json").read_text(encoding="utf-8"))
    d["体制"] = {}
    (new / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    url = f"/p/{new.name}/carry"
    page = taro.get(url).text
    assert old.name in page and secret.name not in page
    assert taro.get(url, params={"src": secret.name}).status_code == 403
    assert taro.post(url, data={"csrf": token, "src": secret.name, "pick": "x"}).status_code == 403
    page = taro.get(url, params={"src": old.name}).text
    keys = re.findall(r'name="pick" value="(\w+)"', page)
    assert len(keys) == 2 and "checked" not in page
    assert taro.post(url, data={"csrf": "x", "src": old.name, "pick": keys[0]}).status_code == 403
    assert taro.post(url, data={"csrf": token, "src": old.name, "pick": [keys[0], "0" * 16]}).status_code == 409
    assert "1件を写しました" in taro.post(url, data={"csrf": token, "src": old.name, "pick": keys[0]}).text
    assert json.loads((new / "ledger.json").read_text(encoding="utf-8"))["体制"] == {"主任技術者": "主任 R7-C1"}
    assert "前の業務から写した" in taro.get(f"/p/{new.name}/history").text and (new / versions.DIR).is_dir()


def _new_job(store, client, number="R8-Q1"):
    import re
    token = re.search(r'name="csrf" value="([^"]+)"', client.get("/").text)[1]
    client.post("/projects", data={"csrf": token, "number": number, "name": "架空川橋設計業務", "kind": "設計"})
    return next(x for x in store.projects_dir().iterdir() if x.name.startswith(number)), token


def test_asks(web):
    """確認の依頼：頼まれた人の業務一覧に出て、返事をすると頼んだ人の番になる。担当でない人には見せない・頼めない。"""
    import re
    from kenkon import asks
    store, app = web
    taro, hanako, admin = _login(app, "taro", "taro-password-1"), _login(app, "hanako", "hanako-password-1"), _login(app, "admin", "admin-password-1")
    p, token = _new_job(store, taro)
    url = f"/p/{p.name}/asks"
    key = lambda c: re.search(r'name="csrf" value="([^"]+)"', c.get("/").text)[1]
    send = lambda c, to_url, /, **d: c.post(to_url, data={"csrf": key(c), **d}).text
    assert "照査 花子" not in taro.get(url).text and "管理 者" in taro.get(url).text
    assert "担当者だけに頼めます" in send(taro, url, to="hanako", text="見てください") and hanako.get(url).status_code == 403
    store.set_members(p, ["taro", "hanako"])
    (p / "drafts" / "第3章.md").write_text("# 第3章\n", encoding="utf-8")
    assert "頼む相手を選んで" in send(taro, url, text="見てください") and "書いてください" in send(taro, url, to="hanako", text=" ")
    assert "見つかりません" in send(taro, url, to="hanako", text="x", path="drafts/ない.md") and not asks.load(p)
    page = send(taro, url, to="hanako", text="<b>3.2</b> の式を見てください", path="drafts/第3章.md", place="3.2", due="2020-01-01")
    assert "照査 花子 に頼みました" in page and "&lt;b&gt;3.2" in page
    a, = asks.load(p)
    home = hanako.get("/").text
    assert "あなたの返事・確認を待っている依頼" in home and "建設 太郎さんから" in home and "2020-01-01 を過ぎている" in home and f"#ask-{a.id}" in home
    assert "待っている依頼" not in taro.get("/").text and "あなたの番 1件" in hanako.get(f"/p/{p.name}").text
    assert "頼んだ人だけ" in send(hanako, url + "/answer", id=a.id, kind="終わり") and "返事の内容を書いて" in send(hanako, url + "/answer", id=a.id, kind="返事")
    assert "返事をしました" in send(hanako, url + "/answer", id=a.id, kind="返事", text="直しました")
    assert "待っている依頼" not in hanako.get("/").text and "返事が来ています：直しました" in taro.get("/").text
    send(taro, url + "/answer", id=a.id, kind="もう一度頼む", text="単位も")
    assert asks.waiting(p, "hanako") and not asks.waiting(p, "taro")
    assert "終わりにしました" in send(admin, url + "/answer", id=a.id, kind="終わり") and "見つかりません" in send(taro, url + "/answer", id="x", kind="終わり")
    assert "状態が変わっています" in send(hanako, url + "/answer", id=a.id, kind="返事", text="遅れた返事") and "続いているもの" not in taro.get(f"/p/{p.name}").text
    a, = asks.load(p)
    assert [n.kind for n in a.notes] == ["依頼", "返事", "もう一度頼む", "終わり"] and not a.waiting
    assert "もう一度始めました" in send(taro, url + "/answer", id=a.id, kind="もう一度始める") and asks.waiting(p, "hanako")
    assert "この書類の確認を頼む" in taro.get(f"/p/{p.name}/view?path=drafts/第3章.md").text
    assert '<option selected>drafts/第3章.md' in taro.get(f"{url}?path=drafts/第3章.md").text and token
    assert taro.post(url, data={"csrf": "x", "to": "hanako", "text": "a"}).status_code == 403
    (p / asks.NAME).write_text("{", encoding="utf-8")                 # 記録が壊れていても、業務と一覧は開ける
    assert "記録が読めません" in taro.get(url).text and taro.get(f"/p/{p.name}").status_code == taro.get("/").status_code == 200


def test_ocr_from_the_screen(web, monkeypatch):
    """スキャンの読み取り：裏で動かし、進み具合と結果を出す。計算書は1つだけ読める。消すと文字も消える。"""
    import time
    from kenkon import ocr
    from kenkon.web import app as web_app
    from test_ocr import make_scan
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    p, token = _new_job(store, taro, "R8-Q2")
    run = lambda: taro.post(f"/p/{p.name}/run/ocr", data={"csrf": token}).text
    monkeypatch.setattr(ocr, "program", lambda: "")
    assert "入っていません" in run()
    monkeypatch.setattr(ocr, "program", lambda: "tesseract")
    monkeypatch.setattr(ocr, "_run", lambda args, data=None: "jpn")
    assert "読み取っていないスキャンのページはありません" in run()
    make_scan(p / "input" / "設計書.pdf", 2)
    make_scan(p / "delivery" / "安定計算書.pdf")
    gate = [False]

    def page(path, no):
        while not gate[0]:
            time.sleep(0.01)
        return "滑動 Fs = 1.62 ≧ 1.50", 55.0
    monkeypatch.setattr(ocr, "read_page", page)

    def wait():
        gate[0], end = True, time.time() + 20
        while web_app._ocr_state(p.name).get("running") and time.time() < end:
            time.sleep(0.02)
    calc = f"/p/{p.name}/calcread?file=delivery/安定計算書.pdf"
    assert "スキャンのページの文字を読み取る" in taro.get(calc).text
    r = taro.post(f"/p/{p.name}/ocr", data={"csrf": token, "file": "delivery/安定計算書.pdf"}).text
    assert "読み取りを始めました" in r and "開き直します" in r and "続けています" in run()
    wait()
    r = taro.get(calc).text
    assert "機械で読み取った文字です" in r and 'value="1.62"' in r
    gate[0] = False
    assert "2ページの読み取りを始めました" in run() and "／2ページ" in taro.get(f"/p/{p.name}").text
    assert "止めます" in taro.post(f"/p/{p.name}/ocr", data={"csrf": token, "stop": "1"}).text
    wait()
    r = taro.get(f"/p/{p.name}").text
    assert "前回の読み取り：" in r and "読み違いが多そうなページ" in r
    r = taro.get(f"/p/{p.name}/paper?file=input/設計書.pdf&q=滑動").text
    assert "<mark>滑動</mark>" in r and "見比べて" in r
    taro.post(f"/p/{p.name}/delete", data={"csrf": token, "path": "input/設計書.pdf"})
    assert not (p / "input" / "_text" / "設計書.txt").exists() and [f.name for f in (p / ".ocr").iterdir()] == ["delivery__安定計算書.pdf.json"]
    assert taro.post(f"/p/{p.name}/ocr", data={"csrf": token, "file": "ledger.json"}).status_code == 403


def test_reading_made_files(web):
    """さがして見つかった Word・Excel は、文字だけの画面で読める。"""
    import html
    import re
    from docx import Document
    from openpyxl import Workbook
    store, app = web
    taro = _login(app, "taro", "taro-password-1")
    p, _ = _new_job(store, taro, "R8-Q3")
    d = Document()
    d.add_paragraph("架空堰の計画")
    (p / "output").mkdir(exist_ok=True)
    d.save(p / "output" / "報告書.docx")
    wb = Workbook()
    wb.active.append(["架空堰の計画", 1])
    wb.save(p / "output" / "一覧.xlsx")
    r = taro.get(f"/p/{p.name}/search?q=架空堰").text
    links = [html.unescape(x) for x in re.findall(r'<li><a href="([^"]+)"', r)]
    assert len(links) == 2 and all("<mark>架空堰</mark>" in taro.get(x).text for x in links)
    (p / "output" / "壊れた.docx").write_bytes(b"x")
    r = taro.get(f"/p/{p.name}/paper?file=output/壊れた.docx")
    assert r.status_code == 200 and "読めません" in r.text
    for bad in ("output/../ledger.json", ".asks.json", "output/ない.docx", "output/../../x.docx"):
        assert taro.get(f"/p/{p.name}/paper", params={"file": bad}).status_code == 403


def test_broken_files_do_not_stop_other_jobs(web):
    """1つの業務の台帳・記録がこわれても、業務一覧・期限の一覧は開ける。その業務では直し方を出し、履歴から戻せる。"""
    store, app = web
    c = _login(app, "admin", "admin-password-1")
    p, token = _new_job(store, c, "R8-K1")
    q, _ = _new_job(store, c, "R8-K2")
    good = (p / "ledger.json").read_bytes()
    c.post(f"/p/{p.name}/newfile", data={"csrf": token, "area": "drafts", "name": "メモ.md"})      # 履歴に、いまの台帳が残る
    for bad in (b"", good[:len(good) // 2], b'[1, "a"]', b"\x00\xff\xfe\x80", '{"業務内容": "x"}'.encode()):
        (p / "ledger.json").write_bytes(bad)
        for url in ("/", "/deadlines", "/staff"):
            r = c.get(url)
            assert r.status_code == 200, url
        assert q.name in c.get("/").text or "R8-K2" in c.get("/").text
        r = c.get(f"/p/{p.name}")
        assert r.status_code == 500 and "業務台帳が読めません" in r.text and "/p/" in r.text and "/history" in r.text and "Traceback" not in r.text
        assert "Content-Security-Policy" in r.headers and c.get(f"/p/{p.name}/history").status_code == 200
    (p / "ledger.json").write_bytes(b"\xef\xbb\xbf" + good)               # メモ帳で保存したもの（BOM つき）は読める
    assert c.get(f"/p/{p.name}").status_code == 200
    (p / ".members.json").write_text("{", encoding="utf-8")
    assert c.get("/").status_code == 200 and store.members(p) == []
    with (store.data_dir() / "audit.log").open("a", encoding="utf-8") as f:
        f.write('{"日時": "2026-\n')
    assert c.get("/admin/audit").status_code == 200


def test_broken_records_and_odd_requests(web):
    import json
    store, app = web
    from fastapi.testclient import TestClient
    c = _login(app, "admin", "admin-password-1")
    p, token = _new_job(store, c, "R8-K3")
    (p / "drafts" / "質疑応答.csv").write_bytes("区分,内容\n質問,確認".encode()[:-1] + b"\xff")
    r = c.get(f"/p/{p.name}/table?path=drafts/質疑応答.csv")
    assert r.status_code == 403 and "文字のファイルとして読めません" in r.text and "/history" in r.text
    led = json.loads((p / "ledger.json").read_text(encoding="utf-8"))
    (p / "ledger.json").write_text(json.dumps({**led, "業務区分": "環境調査"}, ensure_ascii=False), encoding="utf-8")
    (p / "env").mkdir(exist_ok=True)
    (p / "drafts" / "調査計画.csv").write_bytes(b"\x81")
    r = c.get(f"/p/{p.name}")
    assert r.status_code == 200 and "期限を計算できません" in r.text and "記録のファイルを読めません" in r.text
    assert p.name in c.get("/deadlines").text                # 期限の一覧では、読めない業務として出す
    up = lambda name, data: c.post(f"/p/{p.name}/upload", data={"csrf": token, "area": "drafts"}, files={"files": (name, data)})
    assert "1件をアップロード" in up("章.md", "第1章\r\n橋梁".encode("cp932")).text
    assert (p / "drafts" / "章.md").read_text(encoding="utf-8") == "第1章\n橋梁"
    up("表.csv", "項目,値\n橋長,20".encode("cp932"))
    assert (p / "drafts" / "表.csv").read_text(encoding="utf-8-sig").startswith("項目,値")
    same = "# 章\r\n".encode()
    up("そのまま.md", same)
    assert (p / "drafts" / "そのまま.md").read_bytes() == same
    assert up("絵.md", b"\x89PNG\x00\xff").status_code == 403 and not (p / "drafts" / "絵.md").exists()
    for path in ("", "drafts", "drafts/", "drafts/\0.md", "x" * 2000):
        for page in ("edit", "table", "view", "file", "bridge", "quantity", "mapping"):
            assert c.get(f"/p/{p.name}/{page}", params={"path": path}).status_code < 500, (page, path[:20])
    assert c.post(f"/p/{p.name}/edit", data={"csrf": "あ", "path": "drafts/a.md"}).status_code == 403
    r = c.get(f"/p/{p.name}/paper?file=input/a.pdf&page=x")
    assert r.status_code == 400 and "形が違います" in r.text
    assert c.get("/ないページ").status_code == 404 and "ページがありません" in c.get("/ないページ").text
    import base64
    x = TestClient(app)
    x.cookies.set("kenkon_session", base64.urlsafe_b64encode("admin|99999999999|a|あ".encode()).decode())
    assert x.get("/", follow_redirects=False).status_code == 303


def test_unexpected_error_page(web, monkeypatch):
    """思わぬ誤りでも、日本語の案内を出し、中の場所などは出さない。"""
    from fastapi.testclient import TestClient
    from kenkon.web import app as web_app
    store, app = web
    c = TestClient(app, raise_server_exceptions=False)
    c.post("/login", data={"username": "taro", "password": "taro-password-1"})
    monkeypatch.setattr(web_app.kinds, "build", lambda *a, **k: 1 / 0, raising=False)
    monkeypatch.setattr(web_app, "_names", lambda: 1 / 0)
    r = c.get("/")
    assert r.status_code == 500 and "ZeroDivisionError" in r.text and "管理者に知らせて" in r.text and "/home/" not in r.text and "app.py" not in r.text
    assert r.headers["X-Frame-Options"] == "DENY"
