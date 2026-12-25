"""社内サーバー用のブラウザ画面（FastAPI）。

起動：python -m kenkon serve --host 0.0.0.0 --port 8080
AIは使わない。業務フォルダの管理、資料のアップロード、数量計算書・点検調書・確認種リストの作成、
整合チェック、Word変換、成果のダウンロードを行う。文章の下書きは各自の Claude Code で作成し、
drafts/ にアップロードする。
"""

from __future__ import annotations

import csv
import io
import json
import logging
import os
import re
import secrets
import threading
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

from markupsafe import Markup, escape
import yaml

from fastapi import HTTPException, FastAPI, File, Form, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse, Response, StreamingResponse
from fastapi.concurrency import run_in_threadpool
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from .. import __version__, asks, ocr, calcread, carry, calcs, captions, siteinfo, specs, outline, tables, todo, agenda, articles, kinds, deliverables, compare, construction, emergency, estimate, handover, improve, obstacles, recycling, survey, flow, roadwork, references, basis, conditions, ecodesign, studyresults, infosec, envplan, inquiries, thirdparty, sensitive, bridgestatus, planchange, staff, bridge, changes, check, completion, incidents, liaison, plancheck, privacy, repairs, subcontract, extension, sitework, submittals, delivery, edelivery, env, forms, hikari, ledger, ledgerread, loans, locmap, meeting_items, monthly, pdftext, photobook, photofig, practice, progress, project, report, quantity, quantity_parts, review_plan, review_report, schedule, search, versions
from ..docx_writer import markdown_to_docx
from . import actions, bridgeedit, deliveryedit, formedit, mappingedit, paper, photoedit, quantityedit, scheduleedit, store, tableedit

HERE = Path(__file__).resolve().parent
COOKIE = "kenkon_session"
UPLOAD_AREAS = {
    "input": "発注者資料（特記仕様書・設計書・図面など）",
    "photos": "写真",
    "figures": "報告書に入れる図（位置図・平面図・グラフなどの画像。PNG・JPEG）",
    "drafts": "下書き（Markdown・メモ）",
    "schedule": "工程データ（YAML）",
    "quantities": "数量計算データ（YAML）",
    "bridge": "橋梁点検データ（1橋1つの YAML）と橋梁一覧（CSV）",
    "env": "環境調査データ（CSV）",
    "forms": "発注者の様式（Excel .xlsx）と差し込み定義（YAML）",
    "review": "照査（照査技術者が記入した照査チェックリスト .xlsx）",
    "delivery": "成果品の構成（YAML）と、建コンナビで作らない成果品（図面のPDF・CADなど）",
}
EDITABLE_AREAS = ("drafts", "delivery", "schedule", "quantities", "bridge", "env", "forms", "photos")
EDITABLE_SUFFIX = (".md", ".yaml", ".yml", ".csv", ".txt")
MAX_UPLOAD = 200 * 1024 * 1024
MAX_REF_UPLOAD = 600 * 1024 * 1024   # 参考報告書（過去の報告書は数百ページ・数百MBになる）
_BAD_NAME = re.compile(r"[\\/:*?\"<>|\x00-\x1f]")

app = FastAPI(title="建コンナビ", docs_url=None, redoc_url=None, openapi_url=None)
app.mount("/static", StaticFiles(directory=HERE / "static"), name="static")
templates = Jinja2Templates(directory=HERE / "templates")


def _ref_page_links(text: str, kind: str, name: str) -> Markup:
    """参考報告書の目次・出てくるところの「報告書.pdf p.31」「p.4〜16」を、そのページを読む画面へのリンクにする（文字はエスケープする）。
    ファイル名のない「p.4」は、前の「## 報告書.pdf」の見出しのファイルとみなす。"""
    out, current = [], ""
    for line in str(text).split("\n"):
        m = re.match(r"^##\s+(\S+\.(?:pdf|docx|xlsx))\s*$", line, re.I)
        if m:
            current = m.group(1)
        pos, parts = 0, []
        for mm in re.finditer(r"(?:(?P<file>[^\s：「」|]+\.(?:pdf|docx|xlsx))\s+)?p\.(?P<page>\d+)", line, re.I):
            file = mm.group("file") or current
            parts.append(str(escape(line[pos:mm.start()])))
            if file:
                url = f"/references/page?kind={quote(kind)}&name={quote(name)}&file={quote(file)}&page={mm.group('page')}"
                parts.append(f'<a href="{url}" target="_blank">{escape(mm.group(0))}</a>')
            else:
                parts.append(str(escape(mm.group(0))))
            pos = mm.end()
        parts.append(str(escape(line[pos:])))
        out.append("".join(parts))
    return Markup("\n".join(out))


templates.env.filters["refpages"] = _ref_page_links


class NotAllowed(Exception):
    def __init__(self, text: str, folder: str = ""):
        super().__init__(text)
        self.folder = folder            # 「変更の履歴」へのリンクを出す業務


# ---- 共通 ----

def _secure_cookie() -> bool:
    return os.environ.get("KENKON_HTTPS") == "1"


def _ip(request: Request) -> str:
    return request.client.host if request.client else ""


def _user(request: Request) -> str | None:
    return store.read_session(request.cookies.get(COOKIE))


def _ctx(request: Request, **kw) -> dict:
    username = _user(request)
    users = store.load_users()
    me = users.get(username or "", {})
    token = request.cookies.get(COOKIE) or ""
    return {"request": request, "username": username, "me": me, "is_admin": bool(me.get("管理者")),
            "csrf": store.csrf_token(token) if token else "", "version": __version__,
            "msg": request.query_params.get("msg", ""), "level": request.query_params.get("level", "ok"), **kw}


def _redirect(url: str, msg: str = "", level: str = "ok") -> RedirectResponse:
    if msg:
        url += ("&" if "?" in url else "?") + f"msg={quote(msg)}&level={level}"
    return RedirectResponse(url, status_code=303)


def _check_csrf(request: Request, token: str) -> None:
    import hmac
    if not hmac.compare_digest((token or "").encode("utf-8", "replace"), store.csrf_token(request.cookies.get(COOKIE) or "").encode()):
        raise NotAllowed("画面の有効期限が切れました。もう一度操作してください")


def _project(request: Request, folder: str) -> Path:
    username = _user(request)
    if not username:
        raise NotAllowed("ログインしてください")
    if not folder or len(folder.encode()) > 250 or "\0" in folder or "/" in folder or "\\" in folder or folder.startswith(".") or ".." in folder:
        raise NotAllowed("業務フォルダの指定が正しくありません")
    p = store.projects_dir() / folder
    if not (p / ledger.LEDGER_FILE).exists():
        raise NotAllowed("業務フォルダが見つかりません")
    if not store.can_access(username, p):
        store.audit(username, "閲覧拒否", folder, ip=_ip(request))
        raise NotAllowed("この業務を開く権限がありません（業務の担当者に登録されていません）")
    return p


def _safe_path(project_dir: Path, rel: str) -> Path:
    if "\0" in rel or len(rel) > 1000:
        raise NotAllowed("このファイルは扱えません")
    target = (project_dir / rel).resolve()
    base = project_dir.resolve()
    if not target.is_relative_to(base) or any(part.startswith(".") for part in target.relative_to(base).parts):
        raise NotAllowed("このファイルは扱えません")
    return target


def _safe_name(name: str) -> str:
    name = os.path.basename((name or "").replace("\\", "/")).strip()
    if not name or name.startswith(".") or _BAD_NAME.search(name):
        raise NotAllowed(f"ファイル名が使えません: {name or '(空)'}")
    return name


def _files(project_dir: Path, area: str) -> list[dict]:
    d = project_dir / area
    if not d.exists():
        return []
    out = []
    for f in sorted(d.rglob("*")):
        rel = f.relative_to(project_dir)
        if f.is_file() and not any(part.startswith(".") for part in rel.parts):
            out.append({"rel": rel.as_posix(), "name": f.relative_to(d).as_posix(), "size": f.stat().st_size,
                        "editable": area in EDITABLE_AREAS and f.suffix.lower() in EDITABLE_SUFFIX})
    return out


@app.exception_handler(NotAllowed)
async def _not_allowed(request: Request, exc: NotAllowed):
    if not _user(request):
        return _redirect("/login", str(exc), "err")
    return templates.TemplateResponse(request, "error.html", _ctx(request, error=str(exc), folder=exc.folder), status_code=403)


@app.exception_handler(ledger.LedgerError)
async def _broken_ledger(request: Request, exc: ledger.LedgerError):
    if not _user(request):
        return _redirect("/login")
    parts = [x for x in request.url.path.split("/") if x]
    return templates.TemplateResponse(request, "error.html", _ctx(
        request, title="業務台帳が読めません", folder=parts[1] if len(parts) > 1 and parts[0] == "p" else "",
        error=f"{exc}。「変更の履歴」で ledger.json を前の内容に戻すか、管理者に知らせてください。ほかの業務には影響しません"), status_code=500)


@app.exception_handler(RequestValidationError)
async def _bad_request(request: Request, exc: RequestValidationError):
    if not _user(request):
        return _redirect("/login")
    return templates.TemplateResponse(request, "error.html", _ctx(
        request, error="アドレスか送った内容が足りないか、形が違います。前の画面に戻って、もう一度操作してください"), status_code=400)


@app.exception_handler(404)
async def _not_found(request: Request, exc):
    if not _user(request):
        return _redirect("/login")
    return templates.TemplateResponse(request, "error.html", _ctx(request, title="ページがありません", error="アドレスが違うか、なくなった画面です"), status_code=404)


@app.exception_handler(Exception)
async def _unexpected(request: Request, exc: Exception):
    """思わぬ誤り。くわしい内容はサーバーの記録（標準エラー出力）に残る。画面にはファイルの場所などを出さない。"""
    if not _user(request):
        return _redirect("/login")
    parts = [x for x in request.url.path.split("/") if x]
    broken = isinstance(exc, (UnicodeError, yaml.YAMLError, json.JSONDecodeError))
    return templates.TemplateResponse(request, "error.html", _ctx(
        request, title="うまく動きませんでした", folder=parts[1] if len(parts) > 1 and parts[0] == "p" else "",
        error=("ファイルの文字コードか書き方がこわれていて、読めないものがあります。最近変えた・入れたファイルを確かめてください。" if broken else
               f"プログラムの誤りです（{type(exc).__name__}、{datetime.now():%Y-%m-%d %H:%M}）。どの画面で何をしたかを、管理者に知らせてください。")
        + "書いたものは「変更の履歴」から前の内容に戻せます"), status_code=500, headers=_HEADERS)


_HEADERS = {"X-Frame-Options": "DENY", "X-Content-Type-Options": "nosniff", "Referrer-Policy": "same-origin",
            "Content-Security-Policy": "default-src 'self'; style-src 'self'; img-src 'self' data:; form-action 'self'"}
MAX_REQUEST = 1024 * 1024 * 1024  # 1回の送信は1GBまで（一時フォルダがいっぱいになるのを防ぐ）


# 送った画面 → 変更の履歴に書く言葉
_HISTORY_WORDS = {"edit": "文字で編集", "table": "表で編集", "delete": "削除", "upload": "アップロード", "newfile": "新規作成", "ledger": "業務台帳を保存", "todo": "[要確認] を埋めた",
                  "hikari": "光AIの回答を保存", "history": "前の内容に戻した", "bridge": "点検データを保存", "quantity": "数量計算データを保存", "schedule": "業務工程を保存",
                  "delivery": "成果品の構成を保存", "photos": "写真の説明を保存", "captions": "図・表の番号と題", "locmap": "位置図", "calcread": "計算書から写した", "asks": "確認の依頼", "ocr": "スキャンの読み取り", "carry": "前の業務から写した", "form": "画面で保存", "mapping": "差し込み定義を保存"}


def _keep_history(p: Path, user: str, action: str) -> None:
    try:
        versions.capture(p, user, action)
    except OSError:       # 履歴を残せなくても、書いたものの保存は止めない
        logging.getLogger("uvicorn.error").exception("変更の履歴を残せませんでした: %s", p.name)


def _history_of(request: Request) -> tuple[Path, str, str] | None:
    """業務に書き込む送信なら、書き込む前の内容を残し、（業務, 利用者, 言葉）を返す。"""
    parts = [x for x in request.url.path.split("/") if x]
    if request.method != "POST" or len(parts) < 3 or parts[0] != "p":
        return None
    user, folder = _user(request), parts[1]
    if not user or folder.startswith(".") or "\\" in folder:
        return None
    p = store.projects_dir() / folder
    if not (p / ledger.LEDGER_FILE).is_file() or not store.can_access(user, p):
        return None
    _keep_history(p, "", versions.OUTSIDE)
    word = _HISTORY_WORDS.get(parts[2], "変更")
    if parts[2] == "run" and len(parts) > 3:
        word = f"「{progress.BUTTONS.get(parts[3], parts[3])}」"
    if parts[2:] == ["history", "clear"]:
        word = "履歴を消したときの内容"
    return p, user, word


@app.middleware("http")
async def _security_headers(request: Request, call_next):
    length = request.headers.get("content-length", "")
    if request.method == "POST" and (not length.isdigit() and "multipart" in request.headers.get("content-type", "")
                                     or length.isdigit() and int(length) > MAX_REQUEST):
        resp = Response("1回に送れるのは合計1GBまでです。ファイルを分けて送ってください。", status_code=413,
                        media_type="text/plain; charset=utf-8")
    else:
        what = await run_in_threadpool(_history_of, request)
        resp = await call_next(request)
        if what:
            await run_in_threadpool(_keep_history, *what)
    resp.headers.update(_HEADERS)
    return resp


# ---- ログイン ----

@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse(request, "login.html", _ctx(request, no_users=not store.load_users()))


@app.post("/login")
def login(request: Request, username: str = Form(...), password: str = Form(...)):
    name, ip = username.strip(), _ip(request)
    if store.login_locked(name, ip):
        store.audit(name, "ログイン拒否（連続失敗）", ip=ip)
        return _redirect("/login", f"続けて間違えたため、{store.LOCK_MINUTES}分間ログインできません。"
                                   "パスワードを忘れた場合は管理者に再設定を依頼してください", "err")
    user = store.authenticate(name, password)
    if not user:
        store.login_failed(name, ip)
        store.audit(name, "ログイン失敗", ip=ip)
        return _redirect("/login", "ログイン名またはパスワードが違います", "err")
    store.login_succeeded(name, ip)
    store.audit(name, "ログイン", ip=ip)
    resp = _redirect("/")
    resp.set_cookie(COOKIE, store.make_session(username.strip()), httponly=True, samesite="strict",
                    secure=_secure_cookie(), max_age=store.SESSION_HOURS * 3600)
    return resp


@app.post("/logout")
def logout(request: Request, csrf: str = Form("")):
    _check_csrf(request, csrf)
    store.audit(_user(request) or "", "ログアウト", ip=_ip(request))
    resp = _redirect("/login", "ログアウトしました")
    resp.delete_cookie(COOKIE)
    return resp


@app.get("/account", response_class=HTMLResponse)
def account(request: Request):
    if not _user(request):
        return _redirect("/login")
    return templates.TemplateResponse(request, "account.html", _ctx(request))


@app.post("/account")
def account_save(request: Request, csrf: str = Form(""), current: str = Form(...), new: str = Form(...), new2: str = Form(...)):
    _check_csrf(request, csrf)
    username = _user(request)
    if not username:
        return _redirect("/login")
    if not store.authenticate(username, current):
        return _redirect("/account", "現在のパスワードが違います", "err")
    if new != new2:
        return _redirect("/account", "新しいパスワードが一致しません", "err")
    try:
        store.set_password(username, new)
    except ValueError as e:
        return _redirect("/account", str(e), "err")
    store.audit(username, "パスワード変更", ip=_ip(request))
    # 他の端末のログインは無効になる。この端末は新しいログインに切り替える
    resp = _redirect("/", "パスワードを変更しました（他の端末ではもう一度ログインが必要です）")
    resp.set_cookie(COOKIE, store.make_session(username), httponly=True, samesite="strict",
                    secure=_secure_cookie(), max_age=store.SESSION_HOURS * 3600)
    return resp


# ---- 業務一覧 ----

@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    username = _user(request)
    if not username:
        return _redirect("/login")
    rows, mine = [], []
    for p in sorted(store.projects_dir().iterdir()):
        if not p.name.startswith(".") and (p / ledger.LEDGER_FILE).exists() and store.can_access(username, p) and not practice.is_practice(p):
            mine += [(p.name, a) for a in asks.waiting(p, username)]
            try:
                o = progress.overview(p)
                data, errors, steps, nxt = o.data, o.errors, o.steps, progress.next_deadline(o.deadlines)
            except Exception:  # noqa: BLE001 - 1つの業務のファイルがこわれていても、一覧は開ける
                logging.getLogger("uvicorn.error").exception("業務一覧で読めない業務: %s", p.name)
                data, errors, steps, nxt = {}, 1, [], None
            rows.append({"folder": p.name, "number": data.get("業務番号", ""), "name": data.get("業務名", p.name),
                         "kind": data.get("業務区分", ""), "end": (data.get("履行期間") or {}).get("完了", ""),
                         "errors": errors, "members": store.members(p), "summary": progress.summary(steps),
                         "total": sum(1 for s in steps if s.status != progress.NA), "next": nxt})
    users = store.load_users()
    return templates.TemplateResponse(request, "index.html", _ctx(
        request, projects=rows, asks=sorted(mine, key=lambda x: (x[1].due or "9", x[1].at)), names=_names(), kinds=ledger.BUSINESS_TYPES, soon=progress.SOON_DAYS,
        all_users=[(u, v.get("表示名", u)) for u, v in users.items() if v.get("有効", True)]))


# ---- 言葉でさがす ----

SCOPES = {"mine": "この業務の資料・下書き・記録", "std": "基準の要点と原本（共通仕様書など）", "ref": "参考報告書"}


def _search_link(d: search.Doc, h: search.Hit, q: str) -> str:
    """見つかったところを読む・直す画面。"""
    f, path, page = quote(d.folder), quote(d.path), f"&page={h.page or 1}&q={quote(q)}"
    if d.group in (search.POINTS, search.ORIGINAL):
        return f"/standards/read?path={path}{page}" + (f"&work={f}" if f else "") + (f"#:~:text={quote(h.word, safe='')}" if d.group == search.POINTS else "")
    if d.group == search.REFERENCE:
        kind, name, file = d.path.split("/", 2)
        return f"/references/page?kind={quote(kind)}&name={quote(name)}&file={quote(file)}{page}"
    if d.path == "ledger.json":
        return f"/p/{f}/ledger"
    if d.path.startswith("input/"):
        return f"/p/{f}/paper?file={path}{page}"
    if d.path.lower().endswith((".docx", ".xlsx", ".pdf")):
        return f"/p/{f}/paper?file={path}{page}"
    if d.path.endswith(".md"):
        return f"/p/{f}/view?path={path}#:~:text={quote(h.word, safe='')}"
    return f"/p/{f}/{'table' if d.path.endswith('.csv') else 'edit'}?path={path}"


def _search_view(request: Request, q: str, on: set[str], folder: str = "", name: str = "", scopes: dict | None = None, make=None):
    res, error = None, ""
    if q.strip():
        try:
            if not on:
                raise search.SearchError("さがすところを選んでください")
            res = make()
        except search.SearchError as e:
            error = str(e)
        store.audit(_user(request), "言葉でさがす", folder, q.strip()[:200], _ip(request))
    return templates.TemplateResponse(request, "search.html", _ctx(
        request, folder=folder, name=name, q=q, on=on, scopes=list(scopes.items()), res=res, error=error, max_docs=search.MAX_DOCS,
        link=lambda d, h: _search_link(d, h, q)))


def _picked(first: set[str], go: str, **marks: str) -> set[str]:
    return {k for k, v in marks.items() if v} if go else first


@app.get("/search", response_class=HTMLResponse)
def search_page(request: Request, q: str = "", go: str = "", mine: str = "", std: str = "", ref: str = ""):
    """基準・参考報告書と、自分が見られるすべての業務からさがす。"""
    me = _user(request)
    if not me:
        return _redirect("/login")
    on = _picked({"std"}, go, mine=mine, std=std, ref=ref)

    def make() -> search.Result:
        res = search.run(q, standards="std" in on, projects=store.projects_dir() if "ref" in on else None)
        if "mine" in on:
            found = []
            for p in sorted(store.projects_dir().iterdir()):
                if p.name.startswith((".", "_")) or not (p / ledger.LEDGER_FILE).exists() or not store.can_access(me, p) or practice.is_practice(p):
                    continue
                one = search.run(q, p, standards=False)
                for d in one.docs:
                    d.folder, d.label, d.group = p.name, f"{d.group}：{d.label}" if d.label != d.group else d.label, f"業務 {p.name}"
                found += one.docs
                res.notes += [f"{p.name}：{n}" for n in one.notes]
                res.skipped += [f"{p.name}/{n}" for n in one.skipped]
            res.docs = found + res.docs
        return res
    return _search_view(request, q, on, scopes={**SCOPES, "mine": "自分が担当の業務すべて"}, make=make)


@app.get("/p/{folder}/search", response_class=HTMLResponse)
def project_search(request: Request, folder: str, q: str = "", go: str = "", mine: str = "", std: str = "", ref: str = ""):
    """この業務の資料・下書き・記録と、基準・同じ業務区分の参考報告書からさがす。"""
    p = _project(request, folder)
    try:
        led = json.loads((p / ledger.LEDGER_FILE).read_text(encoding="utf-8-sig"))
        kind, name = str(led.get("業務区分") or ""), str(led.get("業務名") or folder)
    except (ValueError, AttributeError, OSError):
        kind, name = "", folder
    on = _picked({"mine", "std"}, go, mine=mine, std=std, ref=ref)

    def make() -> search.Result:
        res = search.run(q, p if "mine" in on else None, standards="std" in on, projects=store.projects_dir() if "ref" in on else None, kind=kind)
        for d in res.docs:
            d.folder = folder
        return res
    return _search_view(request, q, on, folder, name, {**SCOPES, "ref": f"参考報告書（{kind}）" if kind else SCOPES["ref"]}, make)


@app.get("/p/{folder}/paper", response_class=HTMLResponse)
def paper_page(request: Request, folder: str, file: str, page: int = 1, q: str = ""):
    """発注者資料の1ページ（絵と文字。さがした言葉に色をつける）。"""
    p = _project(request, folder)
    if file not in paper.files(p) and not (paper.made(file) and _safe_path(p, file).is_file()):
        raise NotAllowed("資料が見つかりません")
    try:
        d = paper.page(p, _safe_path(p, file), page)
    except locmap.LocmapError as e:
        d = {"no": 1, "total": 1, "text": "", "note": str(e), "image": False}
    base = f"/p/{quote(folder)}"
    return templates.TemplateResponse(request, "paper.html", _ctx(
        request, label=file.removeprefix("input/"), page=d["no"], total=d["total"], note=d["note"], parts=search.mark(d["text"], q),
        image=f"{base}/locmap/image?file={quote(file)}&page={d['no']}&size=1400" if d["image"] else "",
        here=f"{base}/paper?file={quote(file)}&q={quote(q)}", back=f"{base}/search?q={quote(q)}", file_url=f"{base}/file?path={quote(file)}"))


@app.get("/standards/read", response_class=HTMLResponse)
def standards_read(request: Request, path: str, page: int = 1, q: str = "", work: str = ""):
    """基準の要点、または原本の1ページ（絵と文字）を読む。"""
    if not _user(request):
        return _redirect("/login")
    back = (f"/p/{quote(work, safe='')}/search" if work else "/search") + f"?q={quote(q)}"
    if label := dict(search.POINT_FILES).get(path):
        from .mdview import render
        return templates.TemplateResponse(request, "view.html", _ctx(
            request, folder="", back=back, path=label, editable=False, body=render((search.STANDARDS / path).read_text(encoding="utf-8-sig"))))
    label = dict(search.ORIGINALS).get(path)
    pages = search.originals().get(path, {}).get("ページ", [])
    if not label or not pages:
        raise NotAllowed("この基準は画面で読めません")
    page = min(max(page, 1), len(pages))
    text, seen = pages[page - 1], search.printed(pages[page - 1])
    return templates.TemplateResponse(request, "paper.html", _ctx(
        request, label=label, page=page, total=len(pages), parts=search.mark(text, q),
        note=(f"紙面のページは {seen}。" if seen else "") + "原本の絵を正とする。取り出した文字は、空白や並びが紙面と違うことがある。",
        image=f"/standards/page.jpg?path={quote(path)}&page={page}", back=back,
        here=f"/standards/read?path={quote(path)}&q={quote(q)}" + (f"&work={quote(work, safe='')}" if work else ""), file_url=f"/standards/original?path={quote(path)}"))


@app.get("/standards/original")
def standards_original(request: Request, path: str):
    if not _user(request):
        return _redirect("/login")
    if path not in dict(search.ORIGINALS):
        raise NotAllowed("このファイルは配布していません")
    return FileResponse(search.STANDARDS / path, filename=Path(path).name)


@app.get("/standards/page.jpg")
def standards_image(request: Request, path: str, page: int = 1):
    if not _user(request):
        return _redirect("/login")
    if path not in dict(search.ORIGINALS):
        raise NotAllowed("このファイルは配布していません")
    try:
        im = locmap.render(search.STANDARDS / path, page, 1400)
    except locmap.LocmapError as e:
        raise NotAllowed(str(e)) from None
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=82)
    return Response(buf.getvalue(), media_type="image/jpeg", headers={"Cache-Control": "private, max-age=3600"})


# ---- 前の業務から写す ----

def _carry_works(me: str, folder: str, kind: str) -> list[tuple[str, str, str, str]]:
    """写すもとにできる業務（フォルダ, 業務名, 区分, 完了）。同じ業務区分・新しいものから。"""
    out = []
    for p in store.projects_dir().iterdir():
        if p.name == folder or p.name.startswith((".", "_")) or not (p / ledger.LEDGER_FILE).is_file() or not store.can_access(me, p) or practice.is_practice(p):
            continue
        try:
            d = json.loads((p / ledger.LEDGER_FILE).read_text(encoding="utf-8-sig"))
            out.append((p.name, str(d.get("業務名") or p.name), str(d.get("業務区分") or ""), str((d.get("履行期間") or {}).get("完了") or "")))
        except (ValueError, AttributeError, OSError):
            continue
    out.sort(key=lambda x: (x[3], x[0]), reverse=True)
    return sorted(out, key=lambda x: x[2] != kind)


def _carry_view(request: Request, folder: str, src: str, picks: list[str], error: str = ""):
    p = _project(request, folder)
    led = ledger.load(p)
    works = _carry_works(_user(request), folder, str(led.get("業務区分") or ""))
    res = None
    if src:
        try:
            res = carry.run(p, _project(request, src))
        except (carry.CarryError, ValueError, OSError) as e:
            error = error or f"写すもとの業務を読めません：{e}"
        store.audit(_user(request), "前の業務から写す（候補の表示）", folder, src, _ip(request))
    more = {"msg": error, "level": "err"} if error else {}
    return templates.TemplateResponse(request, "carry.html", _ctx(
        request, folder=folder, name=led.get("業務名") or folder, works=works, src=src, res=res, picks=set(picks), **more), status_code=409 if picks and error else 200)


@app.get("/p/{folder}/carry", response_class=HTMLResponse)
def carry_page(request: Request, folder: str, src: str = ""):
    return _carry_view(request, folder, src, [])


@app.post("/p/{folder}/carry", response_class=HTMLResponse)
def carry_save(request: Request, folder: str, csrf: str = Form(""), src: str = Form(...), pick: list[str] = Form([])):
    _check_csrf(request, csrf)
    p, q = _project(request, folder), _project(request, src)
    back = f"/p/{quote(folder)}/carry?src={quote(src)}"
    if not pick:
        return _redirect(back, "写すものを選んでください", "err")
    try:
        done = carry.apply(p, q, pick)
    except (carry.CarryError, ValueError, OSError) as e:
        return _carry_view(request, folder, src, pick, str(e))
    store.audit(_user(request), "前の業務から写した", folder, f"{src}：{'、'.join(x.title for x in done)}"[:500], _ip(request))
    marked = sum(bool(x.note) for x in done)
    return _redirect(back, f"{len(done)}件を写しました。今回の業務に合うかを確かめてください" + (f"（前の業務の言葉が残っているものが{marked}件あります）" if marked else ""))


# ---- 使い方・練習用の業務 ----

@app.get("/guide", response_class=HTMLResponse)
def guide_page(request: Request):
    username = _user(request)
    if not username:
        return _redirect("/login")
    root = store.projects_dir()
    mine = [(k, f if practice.is_practice(root / (f := practice.folder(k, username))) else "", len(v)) for k, v in practice.LESSONS.items()]
    return templates.TemplateResponse(request, "guide.html", _ctx(request, practices=mine))


@app.post("/practice")
def practice_create(request: Request, csrf: str = Form(""), kind: str = Form(...)):
    _check_csrf(request, csrf)
    username = _user(request)
    if not username:
        return _redirect("/login")
    try:
        p = practice.create(store.projects_dir(), kind, username)
    except FileExistsError:
        return _redirect("/guide", "練習用の業務はもう作ってあります。はじめからやり直すときは、消してから作ってください", "err")
    except (ValueError, OSError) as e:
        return _redirect("/guide", str(e), "err")
    store.set_members(p, [username])
    store.audit(username, "練習用の業務を作成", p.name, ip=_ip(request))
    return _redirect(f"/p/{quote(p.name)}", "練習用の業務を作りました。架空の業務なので、何を書いても、消しても構いません")


@app.post("/p/{folder}/practice/delete")
def practice_delete(request: Request, folder: str, csrf: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    try:
        practice.delete(p)
    except ValueError as e:
        return _redirect(f"/p/{quote(folder)}", str(e), "err")
    store.audit(_user(request), "練習用の業務を削除", folder, ip=_ip(request))
    return _redirect("/guide", "練習用の業務を消しました")


# ---- 期限の一覧（業務をまたいで） ----

def _agenda(request: Request, days: int) -> agenda.Result | None:
    username = _user(request)
    if not username:
        return None
    dirs = [p for p in agenda.project_dirs(store.projects_dir()) if store.can_access(username, p)]
    return agenda.collect(dirs, days=max(0, min(days, 366)))


@app.get("/deadlines", response_class=HTMLResponse)
def deadlines_page(request: Request, days: int = agenda.DAYS):
    res = _agenda(request, days)
    if res is None:
        return _redirect("/login")
    return templates.TemplateResponse(request, "deadlines.html", _ctx(request, res=res, choices=(7, 14, 30, 60, 90)))


@app.get("/deadlines.xlsx")
def deadlines_xlsx(request: Request, days: int = agenda.DAYS):
    res = _agenda(request, days)
    if res is None:
        return _redirect("/login")
    with tempfile.TemporaryDirectory() as tmp:
        data = agenda.write_excel(res, Path(tmp) / agenda.XLSX_NAME).read_bytes()
    return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(agenda.XLSX_NAME)}"})


@app.get("/deadlines.ics")
def deadlines_ics(request: Request, days: int = agenda.DAYS):
    res = _agenda(request, days)
    if res is None:
        return _redirect("/login")
    return Response(agenda.ics_text(res).encode("utf-8"), media_type="text/calendar; charset=utf-8",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(agenda.ICS_NAME)}"})


def _staff(request: Request, days: int) -> staff.Result | None:
    username = _user(request)
    if not username:
        return None
    dirs = [p for p in agenda.project_dirs(store.projects_dir()) if store.can_access(username, p)]
    return staff.collect(dirs, staff.roster_path(store.projects_dir()), days=max(0, min(days, 366)))


@app.get("/staff", response_class=HTMLResponse)
def staff_page(request: Request, days: int = staff.DAYS):
    res = _staff(request, days)
    if res is None:
        return _redirect("/login")
    return templates.TemplateResponse(request, "staff.html", _ctx(request, res=res, choices=(30, 60, 90, 180, 365)))


@app.get("/staff.xlsx")
def staff_xlsx(request: Request, days: int = staff.DAYS):
    res = _staff(request, days)
    if res is None:
        return _redirect("/login")
    with tempfile.TemporaryDirectory() as tmp:
        data = staff.write_excel(res, Path(tmp) / staff.OUT_NAME).read_bytes()
    return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(staff.OUT_NAME)}"})


@app.get("/staff/roster", response_class=HTMLResponse)
def roster_page(request: Request):
    _admin(request)
    path = staff.roster_path(store.projects_dir())
    staff.ensure_roster(store.projects_dir())
    return templates.TemplateResponse(request, "roster.html", _ctx(request, text=path.read_text(encoding="utf-8-sig"),
                                                                   columns=staff.COLUMNS))


@app.post("/staff/roster")
def roster_save(request: Request, csrf: str = Form(""), text: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    path = staff.roster_path(store.projects_dir())
    body = text.replace("\r\n", "\n").strip("\n") + "\n"
    if not body.lstrip("\ufeff").startswith(staff.COLUMNS[0]):
        return _redirect("/staff/roster", "1行目は見出し（" + ",".join(staff.COLUMNS) + "）にしてください", "err")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(body, encoding="utf-8-sig")
    store.audit(me, "技術者名簿の編集", detail=staff.ROSTER_NAME, ip=_ip(request))
    return _redirect("/staff", "技術者名簿を保存しました")


@app.post("/projects")
def create_project(request: Request, csrf: str = Form(""), number: str = Form(...), name: str = Form(...),
                   kind: str = Form(...), members: list[str] = Form([])):
    _check_csrf(request, csrf)
    username = _user(request)
    if not username:
        return _redirect("/login")
    try:
        p = project.create(number.strip(), name.strip(), kind, base=store.projects_dir())
        store.set_members(p, [username, *members])
    except (ValueError, FileExistsError) as e:
        return _redirect("/", str(e), "err")
    store.audit(username, "業務登録", p.name, f"担当者: {', '.join(store.members(p))}", _ip(request))
    return _redirect(f"/p/{quote(p.name)}", "業務フォルダを作成しました。発注者資料をアップロードし、業務台帳を入力してください。体制・機器・様式などは「前の業務から写す」で入れられます")


# ---- 業務フォルダ ----

@app.get("/p/{folder}", response_class=HTMLResponse)
def project_page(request: Request, folder: str):
    p = _project(request, folder)
    led = ledger.load(p)
    areas = [{"key": k, "label": v, "files": _files(p, k)} for k, v in UPLOAD_AREAS.items()]
    users = store.load_users()
    try:
        due, due_ng = progress.deadlines(p, led), False
    except (ValueError, csv.Error, OSError):
        due, due_ng = [], True
    return templates.TemplateResponse(request, "project.html", _ctx(
        request, folder=folder, led=led.data, issues=led.issues, areas=areas, outputs=_files(p, "output"),
        drafts=[f for f in _files(p, "drafts") if f["rel"].endswith(".md")],
        hikari_docs=hikari.docs_for(led.data.get("業務区分", "")), attachments=_attachments(p),
        ocr_job=_ocr_state(folder), my_asks=asks.waiting(p, _user(request)), open_asks=_open_asks(p), names=_names(),
        members=store.members(p), all_users=[(u, v.get("表示名", u)) for u, v in users.items() if v.get("有効", True)],
        form_defs=forms.available(p, str(led.data.get("業務区分", ""))),
        locmap_now=locmap.current(p), locmap_missing=locmap.missing(p), figures={f"{photofig.FIG_DIR}/{n}": n for n in photofig.figures(p)}, mappings=mappingedit.links(p), actions=actions.groups(folder, p, str(led.data.get("業務区分") or "")),
        bridges=[(f.relative_to(p).as_posix(), bridge._bridge_name_of(f) or f.name) for f in bridge.data_files(p)]
        if led.data.get("業務区分") == "橋梁点検" else [],
        quantity_files=[f.name for f in sorted((p / "quantities").glob("*.yaml"))] if led.data.get("業務区分") == "設計" else [],
        progress=(steps := progress.steps(p, led)), now=progress.now(steps), phases=progress.PHASES, deadlines=due, due_ng=due_ng, history=store.read_audit(30, folder),
        refs=_ranking(p), practice=practice.is_practice(p), lessons=[(x, done, progress.BUTTONS.get(x.action, "")) for x, done in practice.lessons(p)]))


def _open_asks(p: Path) -> int:
    try:
        return sum(a.state == asks.OPEN for a in asks.load(p))
    except asks.AskError:
        return 0


def _ranking(p: Path) -> list:
    """参考報告書の選択肢（今回の業務に近い順）。読めないときは空（自動で選ぶ）。"""
    try:
        return outline.ranking(p)
    except Exception:  # noqa: BLE001
        return []


@app.post("/p/{folder}/upload")
async def upload(request: Request, folder: str, csrf: str = Form(""), area: str = Form(...),
                 files: list[UploadFile] = File(...)):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    if area not in UPLOAD_AREAS:
        raise NotAllowed("アップロード先が正しくありません")
    saved = []
    for up in files:
        if not up.filename:
            continue
        name = _safe_name(up.filename)
        dest = _safe_path(p, f"{area}/{name}")
        dest.parent.mkdir(parents=True, exist_ok=True)
        tmp = dest.with_name(f".upload-{secrets.token_hex(6)}")  # 失敗しても元のファイルを残す
        size = 0
        try:
            with tmp.open("wb") as f:
                while chunk := await up.read(1024 * 1024):
                    size += len(chunk)
                    if size > MAX_UPLOAD:
                        raise NotAllowed(f"{name}: 1ファイル200MBまでです")
                    f.write(chunk)
            if dest.suffix.lower() in EDITABLE_SUFFIX:             # 下書き・記録・データは UTF-8 で読むので、Shift_JIS のものは直して入れる
                raw = tmp.read_bytes()
                text = _utf8(raw)
                if text is None:
                    raise NotAllowed(f"{name}: 文字のファイルとして読めません（こわれているか、別の種類のファイル）。入れていません", folder)
                try:
                    raw.decode("utf-8")
                except UnicodeDecodeError:
                    tmp.write_bytes((b"\xef\xbb\xbf" if dest.suffix.lower() == ".csv" else b"") + text)
            os.replace(tmp, dest)
        finally:
            tmp.unlink(missing_ok=True)
        saved.append(name)
    store.audit(_user(request), "アップロード", folder, f"{area}: {', '.join(saved)}", _ip(request))
    return _redirect(f"/p/{quote(folder)}", f"{len(saved)}件をアップロードしました")


@app.get("/p/{folder}/file")
def download(request: Request, folder: str, path: str):
    p = _project(request, folder)
    target = _safe_path(p, path)
    if not target.is_file():
        raise NotAllowed("ファイルが見つかりません")
    store.audit(_user(request), "ダウンロード", folder, path, _ip(request))
    return FileResponse(target, filename=target.name)


@app.get("/p/{folder}/view", response_class=HTMLResponse)
def view_page(request: Request, folder: str, path: str):
    """Markdown のファイルを読むための表示（表の差し込みの確認・照査チェック結果・下書きなど）。"""
    from .mdview import render
    p = _project(request, folder)
    target = _safe_path(p, path)
    if not target.is_file() or target.suffix.lower() != ".md":
        raise NotAllowed("Markdown（.md）のファイルだけを表示できます")
    rel = target.relative_to(p.resolve()).as_posix()
    try:
        _editable(p, rel)
        editable = True
    except NotAllowed:
        editable = False
    body = _link_reference_pages(render(target.read_text(encoding="utf-8-sig", errors="replace")))
    return templates.TemplateResponse(request, "view.html", _ctx(request, folder=folder, path=rel, body=body, editable=editable))


_REF_PAGE = re.compile(r"(参考(?:報告書|の業務計画書)\s*)(?P<name>[^\s「」<>]+)「(?P<file>[^」<>]+)」p\.(?P<page>\d+)")


def _link_reference_pages(html: str) -> str:
    """ひな形の「参考報告書 ○○「報告書.pdf」p.9」を、その参考報告書のページを読む画面へのリンクにする。"""
    def link(m):
        kind = references.kind_of_ref(store.projects_dir(), m.group("name"))
        if not kind:
            return m.group(0)
        url = (f"/references/page?kind={quote(kind)}&name={quote(m.group('name'))}&file={quote(m.group('file'))}"
               f"&page={m.group('page')}")
        return f'{m.group(1)}<a href="{url}" target="_blank">{m.group("name")}「{m.group("file")}」p.{m.group("page")}</a>'
    return _REF_PAGE.sub(link, html)


@app.get("/references/page", response_class=HTMLResponse)
def references_page_text(request: Request, kind: str, name: str, file: str, page: int = 1, q: str = ""):
    """参考報告書の1ページの文字を読む（ひな形の参考にするページ）。発注者の成果品なので社内の画面でだけ読む。"""
    me = _user(request)
    if not me:
        return _redirect("/login")
    lines, nums = references.page_text(store.projects_dir(), kind, name, file, page)
    if not nums:
        raise NotAllowed("参考報告書のページが見つかりません（先に「読み込む」）")
    i = nums.index(page) if page in nums else -1
    store.audit(me, "参考報告書の閲覧", detail=f"{kind}/{name}/{file} p.{page}", ip=_ip(request))
    return templates.TemplateResponse(request, "reference_page.html", _ctx(
        request, kind=kind, name=name, file=file, page=page, lines=lines, found=i >= 0, q=q, parts=search.mark("\n".join(lines), q),
        prev=nums[i - 1] if i > 0 else None, next=nums[i + 1] if 0 <= i < len(nums) - 1 else None, last=nums[-1]))


@app.post("/p/{folder}/delete")
def delete(request: Request, folder: str, csrf: str = Form(""), path: str = Form(...)):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target = _safe_path(p, path)
    if target.parent == p.resolve() or not target.is_file():
        raise NotAllowed("このファイルは削除できません")
    target.unlink()
    ocr.forget(p, target)               # 取り出した文字も消す（返却・消去した資料の写しを残さない）
    store.audit(_user(request), "削除", folder, path, _ip(request))
    return _redirect(f"/p/{quote(folder)}", f"{path} を削除しました")


# ---- 変更の履歴 ----

@app.get("/p/{folder}/history", response_class=HTMLResponse)
def history_page(request: Request, folder: str, path: str = "", id: str = ""):
    """だれがいつ何を変えたか。id があれば、その内容といまの内容・1つ前の内容を見比べる。"""
    p = _project(request, folder)
    _keep_history(p, "", versions.OUTSIDE)
    if id:
        try:
            v = versions.find(p, id)
        except versions.VersionError as e:
            return _redirect(f"/p/{quote(folder)}/history", str(e), "err")
        now, before = versions.current(p, v.path), versions.previous(p, v)
        try:
            data = versions.content(p, v) if v.sha else None
            old = versions.content(p, before) if before and before.sha else b""
        except versions.VersionError as e:
            return _redirect(f"/p/{quote(folder)}/history", str(e), "err")
        return templates.TemplateResponse(request, "history_one.html", _ctx(
            request, folder=folder, v=v, before=before, change=versions.lines(old, data or b""), to_now=versions.lines(now or b"", data) if data is not None else [],
            same=data is not None and now == data, gone=now is None, base_sha=versions.digest(now) if now is not None else ""))
    rows = [v for v in reversed(versions.log(p)) if (v.path == path if path else v.action != versions.FIRST)]
    names = {u: x.get("表示名", u) for u, x in store.load_users().items()}
    files = sorted({v.path for v in versions.log(p) if v.sha})
    deleted = [] if path else list({v.path: v for v in versions.log(p)}.values())
    return templates.TemplateResponse(request, "history.html", _ctx(
        request, folder=folder, path=path, rows=rows[:200], total=len(rows), names=names, deleted=[v for v in deleted if not v.sha], files=files, keep=versions.KEEP))


@app.post("/p/{folder}/history/restore")
def history_restore(request: Request, folder: str, csrf: str = Form(""), id: str = Form(...), base: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    try:
        v = versions.restore(p, id, base)
    except versions.VersionError as e:
        return _redirect(f"/p/{quote(folder)}/history", str(e), "err")
    store.audit(_user(request), "前の内容に戻す", folder, f"{v.path}（{v.time}）", _ip(request))
    return _redirect(f"/p/{quote(folder)}/history?path={quote(v.path)}", f"{v.path} を {v.time.replace('T', ' ')} の内容に戻しました。戻す前の内容も履歴に残っています")


@app.post("/p/{folder}/history/clear")
def history_clear(request: Request, folder: str, csrf: str = Form(""), path: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    n = versions.clear(p, path)
    store.audit(_user(request), "変更の履歴を消す", folder, f"{path or 'すべて'}（{n}件）", _ip(request))
    return _redirect(f"/p/{quote(folder)}/history", f"{path or 'すべてのファイル'}の変更の履歴を消しました（いまのファイルはそのまま）")


@app.get("/p/{folder}/zip")
def download_zip(request: Request, folder: str):
    p = _project(request, folder)
    buf = tempfile.SpooledTemporaryFile(max_size=50 * 1024 * 1024)  # 大きい業務はメモリではなく一時ファイルに作る
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(p.rglob("*")):
            rel = f.relative_to(p)
            if f.is_file() and not any(part.startswith(".") for part in rel.parts):
                z.write(f, Path(folder) / rel)
    buf.seek(0)
    store.audit(_user(request), "一括ダウンロード", folder, ip=_ip(request))

    def chunks():
        try:
            while data := buf.read(1024 * 1024):
                yield data
        finally:
            buf.close()

    return StreamingResponse(chunks(), media_type="application/zip",
                             headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(folder)}.zip"})


@app.get("/p/{folder}/edit", response_class=HTMLResponse)
def edit_page(request: Request, folder: str, path: str):
    p = _project(request, folder)
    target = _editable(p, path)
    text = _utf8(target.read_bytes()) if target.exists() else b""
    if text is None:
        raise NotAllowed(f"{path} は文字のファイルとして読めません（こわれているか、別の種類のファイル）。"
                         "「変更の履歴」で前の内容に戻すか、消して作り直してください", folder)
    text = text.decode("utf-8")
    return templates.TemplateResponse(request, "edit.html", _ctx(request, folder=folder, path=path, text=text, seen=tableedit.digest(target)))


def _utf8(raw: bytes) -> bytes | None:
    """文字のファイルを UTF-8・改行 LF にそろえる。Windows の Shift_JIS も読む。文字でなければ None。"""
    if b"\0" in raw:
        return None
    for code in ("utf-8-sig", "cp932"):
        try:
            return raw.decode(code).replace("\r\n", "\n").encode("utf-8")
        except UnicodeDecodeError:
            continue
    return None


def _editable(p: Path, path: str) -> Path:
    target = _safe_path(p, path)
    rel = target.relative_to(p.resolve())
    if len(rel.parts) < 2 or target.is_dir() or rel.parts[0] not in EDITABLE_AREAS or target.suffix.lower() not in EDITABLE_SUFFIX:
        raise NotAllowed("このファイルは画面で編集できません（発注者資料は書き換えません）")
    return target


@app.post("/p/{folder}/edit")
def edit_save(request: Request, folder: str, csrf: str = Form(""), path: str = Form(...), text: str = Form(""), seen: str | None = Form(None)):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target = _editable(p, path)
    now = tableedit.digest(target)
    if seen is not None and seen != now and target.is_file() and (_utf8(target.read_bytes()) or b"").decode("utf-8") != text.replace("\r\n", "\n"):
        # 書いた文は画面に残したまま知らせる（ほかの人の書いたものを黙って消さない）
        return templates.TemplateResponse(request, "edit.html", _ctx(
            request, folder=folder, path=path, text=text, seen=now, msg="ほかの人が先に書き換えています（保存していません）。下の文は書いたまま残してあります。"
            "「変更の履歴」で相手の変更を見てから、直して保存してください。もう一度「保存」を押すと、この文で上書きします", level="err"), status_code=409)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(text.replace("\r\n", "\n"), encoding="utf-8")
    store.audit(_user(request), "編集", folder, path, _ip(request))
    return _redirect(f"/p/{quote(folder)}/edit?path={quote(path)}", "保存しました")


@app.get("/p/{folder}/table", response_class=HTMLResponse)
def table_page(request: Request, folder: str, path: str):
    """記録の表（CSV）を画面の表で書く。"""
    p = _project(request, folder)
    target = _editable(p, path)
    if target.suffix.lower() != ".csv":
        raise NotAllowed("表で編集できるのは CSV だけです")
    rel = target.relative_to(p.resolve()).as_posix()
    known = tableedit.known(rel)
    try:
        head, rows = tableedit.read(target)
    except tableedit.TableError as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(rel)}" if target.is_file() else f"/p/{quote(folder)}", str(e), "err")
    suggested = ""
    if rel == f"drafts/{flow.LIST_NAME}" and not any(any(r) for r in rows):
        steps, suggested, _ = flow.draft(p)
        rows, suggested = [s.row() for s in steps], suggested if steps else ""
    if rel == f"drafts/{compare.LIST_NAME}" and not any(any(r) for r in rows):
        names = compare.missing(p, [])
        rows, suggested = [[r.get(c, "") for c in head] for r in compare.blank_rows(names)], "報告書の下書きの印" if names else ""
    if rel == f"drafts/{siteinfo.LIST_NAME}" and not any(any(r) for r in rows):
        names: list[siteinfo.Item] = []
        siteinfo.add_rows(p, names)
        rows, suggested = [x.row() for x in names], "報告書の下書きの印" if names else ""
    if rel == f"drafts/{specs.LIST_NAME}" and not any(any(r) for r in rows):
        items: list[specs.Item] = []
        specs.add_rows(p, items, ledger.load(p))
        rows, suggested = [x.row() for x in items], "報告書の下書きの印" if items else ""
    if rel == f"drafts/{improve.LIST_NAME}" and not any(any(r) for r in rows):
        rows, suggested = [x.row() for x in improve.first_rows(ledger.load(p))], "決まった区分"
    if rel == f"drafts/{recycling.MATERIAL_NAME}" and not any(any(r) for r in rows):
        rows, suggested = [x.row() for x in recycling.first_materials()], "主な建設資材"
    if rel == f"drafts/{recycling.WASTE_NAME}" and not any(any(r) for r in rows):
        rows, suggested = [x.row() for x in recycling.first_wastes()], "主な建設副産物"
    if rel == f"drafts/{construction.LIST_NAME}" and not any(any(r) for r in rows):
        rows, suggested = [construction.Item(k).row() for k in construction.KINDS], "決まった区分"
    if rel == f"drafts/{construction.STEP_NAME}" and not any(any(r) for r in rows):
        try:
            rows, suggested = [x.row() for x in construction.first_steps(p)], "数量計算データの項目"
        except construction.ConstructionError:      # 数量計算データの誤りは「施工計画書を作る」で知らせる
            pass
    if rel == f"drafts/{emergency.LIST_NAME}" and not any(any(r) for r in rows):
        rows, suggested = [c.row() for c in emergency.default()], "標準の区分"
    words = tableedit.choices(known, head, rows)
    cols = [{"name": c, "day": tableedit.is_day(c, target.name), "choices": words.get(c, ())} for c in head]
    return templates.TemplateResponse(request, "table.html", _ctx(
        request, folder=folder, path=rel, label=known.label if known else target.name, cols=cols, rows=rows, seen=tableedit.digest(target),
        exists=target.is_file(), hint=known.note if known else "", move=bool(known and known.move), suggested=suggested, action=known.action if known else "", button=progress.BUTTONS.get(known.action, "") if known else ""))


@app.post("/p/{folder}/table")
def table_save(request: Request, folder: str, csrf: str = Form(""), path: str = Form(...), seen: str = Form(""), data: str = Form(""),
               then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target = _editable(p, path)
    if target.suffix.lower() != ".csv":
        raise NotAllowed("表で編集できるのは CSV だけです")
    rel = target.relative_to(p.resolve()).as_posix()
    back = f"/p/{quote(folder)}/table?path={quote(rel)}"
    try:
        rows = tableedit.save(target, json.loads(data), seen)
        head, _ = tableedit.read(target)
    except (tableedit.TableError, json.JSONDecodeError) as e:
        return _redirect(back, str(e) if isinstance(e, tableedit.TableError) else "表を受け取れませんでした（保存していません）。画面を開き直してください", "err")
    store.audit(_user(request), "編集", folder, f"{rel}（{len(rows)}行）", _ip(request))
    msg, bad = f"保存しました（{len(rows)}行）", tableedit.bad_days(target.name, head, rows)
    level = "ok"
    if bad:
        msg, level = msg + f"。日付として読めない欄があります：{'、'.join(bad[:3])}{' ほか' if len(bad) > 3 else ''}（2026-10-05 のように書く）", "warn"
    known = tableedit.known(rel)
    if then == "run" and known:       # 書いた記録から、つづけて管理表（Excel）を作り直す
        try:
            made = _run(p, known.action, "", "", False)
        except (ValueError, FileNotFoundError, KeyError, OSError) as e:
            made, level = f"「{progress.BUTTONS.get(known.action, known.action)}」はできませんでした：{e}", "err"
        store.audit(_user(request), f"実行:{known.action}", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(back, msg, level)


def _bridge_file(p: Path, path: str) -> tuple[Path, str]:
    target = _editable(p, path)
    rel = target.relative_to(p.resolve()).as_posix()
    if target.parent != (p / "bridge").resolve() or target.suffix.lower() not in (".yaml", ".yml") or not target.is_file():
        raise NotAllowed("点検データ（bridge/ の .yaml）ではありません")
    return target, rel


def _photo_names(p: Path) -> list[str]:
    d = p / "photos"
    return sorted(f.name for f in d.iterdir() if f.is_file() and f.suffix.lower() in (".jpg", ".jpeg", ".png")) if d.is_dir() else []


def _bridge_view(request: Request, folder: str, p: Path, rel: str, got: dict, now: dict, seen: str, error: str = ""):
    others = [f.relative_to(p).as_posix() for f in bridge.data_files(p)]
    return templates.TemplateResponse(request, "bridge.html", _ctx(
        request, folder=folder, path=rel, v=got["fields"], sheets=got["sheets"], locked=now["locked"], used=now["used"], seen=seen, error=error,
        B=bridgeedit, components=bridge.COMPONENTS, situations=bridge.SITUATIONS, events=bridge.SPECIFIC_EVENTS, evals=bridge.EVAL,
        soundness=bridge.SOUNDNESS, photos=_photo_names(p), others=[(o, bridge._bridge_name_of(p / o) or o) for o in others]))


@app.get("/p/{folder}/bridge", response_class=HTMLResponse)
def bridge_page(request: Request, folder: str, path: str):
    """橋梁点検の点検データ（1橋）を画面で書く。"""
    p = _project(request, folder)
    target, rel = _bridge_file(p, path)
    try:
        now = bridgeedit.read(target)
    except bridgeedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(rel)}", str(e), "err")
    return _bridge_view(request, folder, p, rel, now, now, tableedit.digest(target))


@app.post("/p/{folder}/bridge")
def bridge_save(request: Request, folder: str, csrf: str = Form(""), path: str = Form(...), seen: str = Form(""), data: str = Form(""),
                then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target, rel = _bridge_file(p, path)
    back = f"/p/{quote(folder)}/bridge?path={quote(rel)}"
    try:
        got = bridgeedit.clean(json.loads(data))
        now = bridgeedit.read(target)
    except ValueError:
        return _redirect(back, "画面の内容を受け取れませんでした（保存していません）。開き直してください", "err")
    try:
        notes = bridgeedit.save(target, got, seen, set(_photo_names(p)))
    except bridge.BridgeError as e:       # 書いた内容を消さずに、直すところを知らせる
        got["fields"] = {**now["fields"], **got["fields"]}
        return _bridge_view(request, folder, p, rel, got, now, seen, str(e))
    store.audit(_user(request), "編集", folder, rel, _ip(request))
    msg = "保存しました" + (f"（確認 {len(notes)}件：{'／'.join(notes[:3])}{' ほか' if len(notes) > 3 else ''}）" if notes else "")
    level = "warn" if notes else "ok"
    if then == "run":
        try:
            made = _run(p, "bridge", "", "", False)
        except (ValueError, FileNotFoundError, KeyError, OSError) as e:
            made, level = f"点検調書はできませんでした：{e}", "err"
        store.audit(_user(request), "実行:bridge", folder, made[:300], _ip(request))
        msg += "。" + made[:400]
    return _redirect(back, msg, level)


def _quantity_file(p: Path, path: str) -> tuple[Path, str]:
    target = _editable(p, path)
    if target.parent != (p / "quantities").resolve() or target.suffix.lower() != ".yaml" or not target.is_file():
        raise NotAllowed("数量計算データ（quantities/ の .yaml）ではありません")
    return target, target.relative_to(p.resolve()).as_posix()


def _quantity_view(request: Request, folder: str, p: Path, target: Path, rel: str, got: dict, seen: str, error: str = ""):
    return templates.TemplateResponse(request, "quantity.html", _ctx(
        request, folder=folder, path=rel, v=got["fields"], sheets=got["sheets"], count=got["count"], seen=seen, error=error, Q=quantityedit,
        default_round=quantity.DEFAULT_ROUND, default_row_round=quantity.DEFAULT_ROW_ROUND,
        parts=quantityedit.parts(), results=quantityedit.results(target), blank=quantity.is_blank(target),
        others=[f.relative_to(p).as_posix() for f in sorted((p / "quantities").glob("*.yaml"))]))


@app.get("/p/{folder}/quantity", response_class=HTMLResponse)
def quantity_page(request: Request, folder: str, path: str):
    """数量計算データを画面で書く。計算は保存のときにプログラムが行う。"""
    p = _project(request, folder)
    target, rel = _quantity_file(p, path)
    try:
        now = quantityedit.read(target)
    except bridgeedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(rel)}", str(e), "err")
    return _quantity_view(request, folder, p, target, rel, now, tableedit.digest(target))


@app.post("/p/{folder}/quantity")
def quantity_save(request: Request, folder: str, csrf: str = Form(""), path: str = Form(...), seen: str = Form(""), data: str = Form(""),
                  then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target, rel = _quantity_file(p, path)
    back = f"/p/{quote(folder)}/quantity?path={quote(rel)}"
    try:
        got = quantityedit.clean(json.loads(data))
    except ValueError:
        return _redirect(back, "画面の内容を受け取れませんでした（保存していません）。開き直してください", "err")
    try:
        items = quantityedit.save(target, got, seen)
    except quantity.QuantityError as e:       # 書いた内容を消さずに、直すところを知らせる
        return _quantity_view(request, folder, p, target, rel, got, seen, str(e))
    store.audit(_user(request), "編集", folder, rel, _ip(request))
    msg, level = f"保存して計算しました（種別 {len(items)}件）", "ok"
    if then == "run":
        made = _run(p, "quantity", "", "", False)
        store.audit(_user(request), "実行:quantity", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(back, msg, level)


def _delivery_view(request: Request, folder: str, p: Path, rows: list[list[str]], seen: str, error: str = ""):
    checks, unused = deliveryedit.checks(p)
    return templates.TemplateResponse(request, "delivery.html", _ctx(
        request, folder=folder, rows=rows, cols=deliveryedit.COLUMNS, seen=seen, error=error, checks=checks, unused=unused,
        files=deliveryedit.files(p), path=delivery.FILE.as_posix(), exists=(p / delivery.FILE).is_file()))


@app.get("/p/{folder}/delivery", response_class=HTMLResponse)
def delivery_page(request: Request, folder: str):
    """成果品の構成（名称・部数・ファイル）を画面の表で書く。"""
    p = _project(request, folder)
    try:
        rows = deliveryedit.read(p, ledger.load(p).data)
    except bridgeedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(delivery.FILE.as_posix())}", str(e), "err")
    return _delivery_view(request, folder, p, rows, tableedit.digest(p / delivery.FILE))


@app.post("/p/{folder}/delivery")
def delivery_save(request: Request, folder: str, csrf: str = Form(""), seen: str = Form(""), data: str = Form(""), then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/delivery"
    try:
        rows = deliveryedit.clean(json.loads(data))
    except ValueError:
        return _redirect(back, "表を受け取れませんでした（保存していません）。画面を開き直してください", "err")
    try:
        n = deliveryedit.save(p, rows, seen)
    except delivery.DeliveryError as e:       # 書いた内容を消さずに、直すところを知らせる
        return _delivery_view(request, folder, p, rows, seen, str(e))
    store.audit(_user(request), "編集", folder, delivery.FILE.as_posix(), _ip(request))
    msg = f"保存しました（成果品 {n}件）"
    if then == "run":
        made = _run(p, "delivery", "", "", False)
        store.audit(_user(request), "実行:delivery", folder, made[:300], _ip(request))
        msg += "。" + made[:500]
    return _redirect(back, msg)


def _schedule_view(request: Request, folder: str, p: Path, data: dict, seen: str, error: str = ""):
    led = ledger.load(p)
    return templates.TemplateResponse(request, "schedule.html", _ctx(
        request, folder=folder, sheets=scheduleedit.SHEETS, data=data, seen=seen, error=error, period=led.period,
        chart=scheduleedit.chart(p, led), exists=(p / schedule.FILE).is_file()))


@app.get("/p/{folder}/schedule", response_class=HTMLResponse)
def schedule_page(request: Request, folder: str):
    """業務工程表の工程データ（作業・打合せ・照査の日）を画面の表で書く。"""
    p = _project(request, folder)
    target = p / schedule.FILE
    try:
        data = scheduleedit.read(p, ledger.load(p))
    except scheduleedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(schedule.FILE.as_posix())}", str(e), "err")
    except schedule.ScheduleError as e:
        return _redirect(f"/p/{quote(folder)}/ledger", str(e), "err")
    return _schedule_view(request, folder, p, data, tableedit.digest(target))


@app.post("/p/{folder}/schedule")
def schedule_save(request: Request, folder: str, csrf: str = Form(""), seen: str = Form(""), data: str = Form(""), then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    try:
        got = scheduleedit.clean(json.loads(data))
    except (ValueError, TypeError):
        return _redirect(f"/p/{quote(folder)}/schedule", "表を受け取れませんでした（保存していません）。画面を開き直してください", "err")
    try:
        notes = scheduleedit.save(p, ledger.load(p), got, seen)
    except schedule.ScheduleError as e:      # 書いた内容を消さずに、直すところを知らせる
        return _schedule_view(request, folder, p, got, seen, str(e))
    store.audit(_user(request), "編集", folder, schedule.FILE.as_posix(), _ip(request))
    msg = "保存しました" + (f"（確認 {len(notes)}件：{'、'.join(notes[:3])}{' ほか' if len(notes) > 3 else ''}）" if notes else "")
    if then == "run":
        made = _run(p, "schedule", "", "", False)
        store.audit(_user(request), "実行:schedule", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(f"/p/{quote(folder)}/schedule", msg, "warn" if notes else "ok")


def _form_view(request: Request, folder: str, p: Path, form: formedit.FormDef, got: dict, seen: str, error: str = ""):
    target, made = p / form.file, p / "output" / (edelivery.OUT_NAME if form.name == "edelivery" else extension.OUT_NAME)
    result = form.result(p)
    return templates.TemplateResponse(request, "form.html", _ctx(
        request, folder=folder, form=form, path=form.file.as_posix(), v=got["fields"], sheets=got["sheets"], seen=seen, error=error,
        exists=target.is_file(), button=progress.BUTTONS[form.action], files=formedit.file_words(p) if any(s.files for s in form.sheets) else [],
        current=formedit.current(p, ledger.load(p)) if any(s.beside for s in form.sheets) else {}, result=result,
        stale=bool(result) and target.is_file() and target.stat().st_mtime > made.stat().st_mtime))


def _form(name: str) -> formedit.FormDef:
    if name not in formedit.FORMS:
        raise HTTPException(404)
    return formedit.FORMS[name]


@app.get("/p/{folder}/form/{name}", response_class=HTMLResponse)
def form_page(request: Request, folder: str, name: str):
    """電子納品の準備・履行期間の変更の元データを画面で書く。"""
    p, form = _project(request, folder), _form(name)
    try:
        got = formedit.read(form, p, ledger.load(p))
    except formedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(form.file.as_posix())}", str(e), "err")
    return _form_view(request, folder, p, form, got, tableedit.digest(p / form.file))


@app.post("/p/{folder}/form/{name}")
def form_save(request: Request, folder: str, name: str, csrf: str = Form(""), seen: str = Form(""), data: str = Form(""), then: str = Form("")):
    _check_csrf(request, csrf)
    p, form = _project(request, folder), _form(name)
    back = f"/p/{quote(folder)}/form/{name}"
    try:
        got = formedit.clean(form, json.loads(data))
    except ValueError:
        return _redirect(back, "画面の内容を受け取れませんでした（保存していません）。開き直してください", "err")
    try:
        formedit.save(form, p, ledger.load(p), got, seen)
    except (formedit.FormError, formedit.NeedText) as e:       # 書いた内容を消さずに、直すところを知らせる
        return _form_view(request, folder, p, form, got, seen, str(e))
    store.audit(_user(request), "編集", folder, form.file.as_posix(), _ip(request))
    msg, level = "保存しました", "ok"
    if then == "run":
        try:
            made = _run(p, form.action, "", "", False)
        except (ValueError, FileNotFoundError, KeyError, OSError) as e:
            made, level = f"「{progress.BUTTONS[form.action]}」はできませんでした：{e}", "err"
        store.audit(_user(request), f"実行:{form.action}", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(back, msg, level)


def _mapping_file(p: Path, path: str) -> Path:
    target = _editable(p, path)
    if target.parent != (p / forms.PROJECT_DIR).resolve() or target.suffix != ".yaml":
        raise NotAllowed("差し込み定義（forms/*.yaml）ではありません")
    return target


def _mapping_view(request: Request, folder: str, p: Path, target: Path, got: dict, seen: str, error: str = "", add: bool = False):
    rows, v, wb = got["rows"], got["fields"], None
    try:
        wb = mappingedit.book(p, v["様式"])
    except mappingedit.MappingError as e:
        error = error or str(e)
    ws = mappingedit._sheet(wb, v["シート"]) if wb is not None and wb.worksheets else None
    found = mappingedit.suggest(ws, rows) if add and ws is not None else []
    rows = rows + found
    now = mappingedit.previews(p, ws, rows)
    return templates.TemplateResponse(request, "mapping.html", _ctx(
        request, folder=folder, path=f"{forms.PROJECT_DIR}/{target.name}", exists=target.is_file(), v=v, rows=rows, now=now, new={r[0] for r in found},
        names=mappingedit.templates(p), sheet_names=[w.title for w in wb.worksheets] if wb is not None else [], choices=mappingedit.choices(p),
        grid=mappingedit.grid(ws, rows, now) if ws is not None else None, seen=seen, error=error))


@app.get("/p/{folder}/mapping", response_class=HTMLResponse)
def mapping_page(request: Request, folder: str, path: str, suggest: str = ""):
    """発注者の様式の見取り図を見ながら、どのセルに何を入れるかを決める。"""
    p = _project(request, folder)
    target = _mapping_file(p, path)
    try:
        got = mappingedit.read(p, target)
    except mappingedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/edit?path={quote(path)}", str(e), "err")
    return _mapping_view(request, folder, p, target, got, tableedit.digest(target), add=bool(suggest) or not target.is_file())


@app.post("/p/{folder}/mapping")
def mapping_save(request: Request, folder: str, path: str, csrf: str = Form(""), seen: str = Form(""), data: str = Form(""), then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target = _mapping_file(p, path)
    rel = f"{forms.PROJECT_DIR}/{target.name}"
    back = f"/p/{quote(folder)}/mapping?path={quote(rel)}"
    try:
        got = mappingedit.clean(json.loads(data))
    except ValueError:
        return _redirect(back, "画面の内容を受け取れませんでした（保存していません）。開き直してください", "err")
    try:
        n = mappingedit.save(p, target, got, seen)
    except (mappingedit.MappingError, mappingedit.NeedText) as e:       # 書いた内容を消さずに、直すところを知らせる
        return _mapping_view(request, folder, p, target, got, seen, f"{e}（保存していません）")
    store.audit(_user(request), "編集", folder, f"{rel}（{n}箇所）", _ip(request))
    msg, level = f"保存しました（{n}箇所）", "ok"
    if then == "run":
        try:
            made = _run(p, "form", "", "", False, form=f"業務:{rel}")
        except (ValueError, KeyError, OSError) as e:
            made, level = f"差し込みはできませんでした：{e}", "err"
        store.audit(_user(request), "実行:form", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(back, msg, level)


def _keep_pdf(request: Request, folder: str, p: Path, area: str, name: str, data: bytes) -> bool:
    """アップロードした PDF を置く。同じ名前で中身の違うものがあれば置かずに False。"""
    dest = _safe_path(p, f"{area}/{name}")
    if dest.exists():
        return dest.read_bytes() == data
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(f".upload-{secrets.token_hex(6)}")
    tmp.write_bytes(data)
    os.replace(tmp, dest)
    store.audit(_user(request), "アップロード", folder, f"{area}: {name}", _ip(request))
    return True


# ---- 計算書から照査を写す ----

@app.get("/p/{folder}/calcread", response_class=HTMLResponse)
def calcread_page(request: Request, folder: str, file: str = "", page: int = 0):
    """計算書のページを見ながら、読み取った「計算値 ≦ 許容値」を選んで計算結果の一覧に入れる。"""
    p = _project(request, folder)
    base = f"/p/{quote(folder)}/calcread"
    found, got, total, empty, done, scans, scan = [], [], 0, False, [], [], False
    if file:
        target = _pdf(p, file)
        try:
            texts, read = calcread.read(p, target)
        except locmap.LocmapError as e:
            return _redirect(base, str(e), "err")
        total, found = len(texts), calcread.pages(target, texts)
        page = min(max(page or (found[0][0] if found else 1), 1), max(total, 1))
        got = calcread.candidates(texts[page - 1]) if total else []
        empty = not any(t.strip() for t in texts)
        scans, scan = [i for i, t in enumerate(texts, 1) if not t.strip()], page in read
    try:
        items = calcs.load(p)
    except calcs.CalcError as e:
        return _redirect(f"/p/{quote(folder)}", str(e), "err")
    if file:
        done = [(calcs._number(x.value), calcs._number(x.limit)) for x in items if calcread.source(x.page, [file]) == (file, page)]
    last = items[-1] if items else calcs.Item()
    words = {k: list(dict.fromkeys(getattr(x, a) for x in reversed(items) if getattr(x, a))) for k, a in
             (("構造物", "body"), ("部位", "part"), ("状態", "state"), ("項目", "name"), ("適用基準", "basis"))}
    near = [n for n, _ in found]
    return templates.TemplateResponse(request, "calcread.html", _ctx(
        request, folder=folder, files=calcread.pdfs(p), file=file, page=page, total=total, found=found, got=got, empty=empty, scans=len(scans), scan=scan, ocr_job=_ocr_state(folder), ocr_off=ocr.missing() if scans else "", last=last, words=words, kinds=calcs.KINDS,
        signs=calcs.SIGNS, entered=[(calcs._number(c.value), calcs._number(c.limit)) in done for c in got], count=len(items), list_path=f"drafts/{calcs.LIST_NAME}",
        prev=max((n for n in near if n < page), default=0), next=min((n for n in near if n > page), default=0)))


@app.post("/p/{folder}/calcread/file")
def calcread_upload(request: Request, folder: str, csrf: str = Form(""), file: UploadFile = File(...)):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    back, name = f"/p/{quote(folder)}/calcread", _safe_name(file.filename or "")
    if Path(name).suffix.lower() != ".pdf":
        return _redirect(back, f"{name}：PDF にしてください。Excel の計算書は「PDF として保存」してから入れます", "err")
    data = file.file.read(MAX_UPLOAD + 1)
    if len(data) > MAX_UPLOAD:
        raise NotAllowed(f"{name}: 1ファイル200MBまでです")
    if not _keep_pdf(request, folder, p, "delivery", name, data):
        return _redirect(back, f"成果品に同じ名前で中身の違う {name} があります。名前を変えてから入れてください", "err")
    return _redirect(f"{back}?file={quote('delivery/' + name)}", f"{name} を成果品（delivery/）に入れました")


@app.post("/p/{folder}/calcread")
async def calcread_add(request: Request, folder: str):
    form = await request.form()
    _check_csrf(request, str(form.get("csrf") or ""))
    p = _project(request, folder)
    file, get = str(form.get("file") or ""), lambda k: str(form.get(k) or "").strip()      # noqa: E731
    target = _pdf(p, file)
    page = int(get("page")) if get("page").isdigit() else 1
    back = f"/p/{quote(folder)}/calcread?file={quote(file)}&page={page}"
    picks = [k[5:] for k in form if k.startswith("pick:")]
    if not picks:
        return _redirect(back, "一覧に入れる照査が選ばれていません", "err")
    f = p / "drafts" / calcs.LIST_NAME
    try:
        items = calcs.load(p)
    except calcs.CalcError as e:
        return _redirect(back, str(e), "err")
    added, same = 0, 0
    for i in picks:
        x = calcs.Item(get("body"), get("part"), get("kind"), get("state"), get(f"name:{i}"), get(f"value:{i}"), get(f"sign:{i}"), get(f"limit:{i}"),
                       get(f"unit:{i}"), calcread.ref(target, page), get("basis"))
        if any(x.row()[:10] == y.row()[:10] for y in items):
            same += 1
            continue
        items.append(x)
        added += 1
    if added:
        calcs.write_list(f, items)
        store.audit(_user(request), "編集", folder, f"drafts/{calcs.LIST_NAME}（{target.name} p.{page} から {added}件）", _ip(request))
    return _redirect(back, f"計算結果の一覧に {added}件を入れました" + (f"（同じ行が {same}件あったので入れていません）" if same else "") , "ok" if added else "err")


# ---- 位置図 ----

def _pdf(p: Path, file: str) -> Path:
    target = _safe_path(p, file)
    if target.relative_to(p.resolve()).parts[:1] not in [(a,) for a in locmap.PDF_AREAS] or target.suffix.lower() != ".pdf" or not target.is_file():
        raise NotAllowed("PDF が見つかりません")
    return target


def _placed(done: list[str], notes: list[str]) -> str:
    return (f"。下書きに入れました：{'、'.join(done)}。Word を作り直すと図が入ります" if done else "") + (f"。{'／'.join(notes)}" if notes else "")


@app.get("/p/{folder}/locmap", response_class=HTMLResponse)
def locmap_page(request: Request, folder: str):
    """位置図を入れて、業務計画書・報告書などの下書きに反映する。"""
    p = _project(request, folder)
    now = locmap.current(p)
    return templates.TemplateResponse(request, "locmap.html", _ctx(
        request, folder=folder, now=now, stamp=(p / "figures" / now).stat().st_mtime_ns if now else 0, pdfs=locmap.pdfs(p), targets=locmap.targets(p), token=locmap.TOKEN))


@app.post("/p/{folder}/locmap")
def locmap_upload(request: Request, folder: str, csrf: str = Form(""), file: UploadFile = File(...), place: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/locmap"
    name = _safe_name(file.filename or "")
    suffix = Path(name).suffix.lower()
    if suffix not in (".pdf", *photobook.IMAGE_SUFFIX):
        return _redirect(back, f"{name}：PDF か画像（PNG・JPEG）にしてください。Excel・Word の設計書は「PDF として保存」してから入れます", "err")
    data = file.file.read(MAX_UPLOAD + 1)
    if len(data) > MAX_UPLOAD:
        raise NotAllowed(f"{name}: 1ファイル200MBまでです")
    if suffix == ".pdf":
        if not _keep_pdf(request, folder, p, "input", name, data):
            return _redirect(back, f"発注者資料に同じ名前で中身の違う {name} があります。名前を変えてから入れてください", "err")
        return _redirect(f"{back}/pdf?file={quote('input/' + name)}", f"{name} を発注者資料に入れました。位置図のページを選んでください")
    try:
        made = locmap.store(p, locmap.NAME, data, suffix, name)
    except locmap.LocmapError as e:
        return _redirect(back, str(e), "err")
    done, notes = locmap.place(p) if place else ([], [])
    store.audit(_user(request), "位置図", folder, f"figures/{made}（{name}）{'、'.join(done)}", _ip(request))
    return _redirect(back, f"位置図を入れました{_placed(done, notes)}")


@app.post("/p/{folder}/locmap/place")
async def locmap_place(request: Request, folder: str):
    form = await request.form()
    _check_csrf(request, str(form.get("csrf", "")))
    p = _project(request, folder)
    picks = {str(k)[2:]: str(v) for k, v in form.items() if str(k).startswith("t:")}
    done, notes = locmap.place(p, picks)
    if done:
        store.audit(_user(request), "位置図", folder, "下書きに入れた：" + "、".join(done), _ip(request))
    return _redirect(f"/p/{quote(folder)}/locmap", (_placed(done, notes) or "。入れる節が選ばれていません").removeprefix("。"), "ok" if done else "err")


@app.get("/p/{folder}/captions", response_class=HTMLResponse)
def captions_page(request: Request, folder: str):
    """図・表の番号の形を選び、題のない表に題をつける。"""
    p = _project(request, folder)
    books = captions.books(p)
    return templates.TemplateResponse(request, "captions.html", _ctx(
        request, folder=folder, style=captions.style(p), styles=captions.STYLES, books=books, mentions=captions.mentions(p, books), seen=captions.digest(p),
        refs=captions.ref_styles(store.projects_dir(), str(ledger.load(p).get("業務区分") or ""))))


@app.post("/p/{folder}/captions")
async def captions_save(request: Request, folder: str):
    form = await request.form()
    _check_csrf(request, str(form.get("csrf", "")))
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/captions"
    picks = {str(k)[2:]: str(v) for k, v in form.items() if str(k).startswith("t:") and form.get(f"on:{str(k)[2:]}")}
    old, new = captions.style(p), str(form.get("style", ""))
    try:
        if new not in captions.STYLES:
            raise captions.CaptionError("番号の形を選んでください")
        done = captions.apply(p, picks, str(form.get("seen", "")))
        if new != old:
            captions.set_style(p, new)
    except ValueError as e:
        return _redirect(back, str(e), "err")
    said = ([f"番号の形を「{new}」にしました"] if new != old else []) + ([f"{sum('〔' not in x for x in done)}件の表に題を入れました" + (f"。本文の番号 {n}か所も印に直しました" if (n := sum('〔' in x for x in done)) else "")] if done else [])
    if said:
        store.audit(_user(request), "図・表の番号と題", folder, "。".join(said), _ip(request))
    return _redirect(back, "。".join(said) + "。Word を作り直すと変わります" if said else "変わったところはありません")


@app.post("/p/{folder}/captions/fix")
async def captions_fix(request: Request, folder: str):
    """本文に直接書いた番号を、選んだ図・表・写真の印に直す。"""
    form = await request.form()
    _check_csrf(request, str(form.get("csrf", "")))
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/captions"
    try:
        done = captions.fix(p, {str(k)[2:]: str(v) for k, v in form.items() if str(k).startswith("r:")}, str(form.get("seen", "")))
    except ValueError as e:
        return _redirect(back, str(e), "err")
    if done:
        store.audit(_user(request), "図・表の番号と題", folder, "本文の番号を印に直した：" + "、".join(done), _ip(request))
    return _redirect(back, f"本文の番号 {len(done)}か所を印に直しました。Word を作り直すと変わります" if done else "図・表が選ばれていません", "ok" if done else "err")


@app.get("/p/{folder}/locmap/pdf", response_class=HTMLResponse)
def locmap_pdf(request: Request, folder: str, file: str, page: int = 0, rotate: int = 0, start: int = 0):
    """PDF のページの一覧（page なし）か、1ページから範囲を選ぶ画面。"""
    p = _project(request, folder)
    target = _pdf(p, file)
    try:
        found = [] if page else locmap.pages(target)
        area = locmap.figure_area(target, page, rotate) if page else None
    except locmap.LocmapError as e:
        return _redirect(f"/p/{quote(folder)}/locmap", str(e), "err")
    start = max(0, start)
    return templates.TemplateResponse(request, "locmap_pdf.html", _ctx(
        request, folder=folder, file=file, page=page, rotate=rotate % 360 // 90 * 90, pages=found[start:start + 24], start=start, total=len(found), name=locmap.NAME,
        area=area or (0, 0, 100, 100), found_area=area is not None))


@app.get("/p/{folder}/locmap/image")
def locmap_image(request: Request, folder: str, file: str, page: int, rotate: int = 0, size: int = 300):
    p = _project(request, folder)
    target = _pdf(p, file)
    st, size = target.stat(), 2400 if size > 1400 else 1400 if size > 300 else 300
    head = {"Cache-Control": "private, no-cache", "ETag": f'"{st.st_mtime_ns:x}-{st.st_size:x}-{page}-{rotate}-{size}"'}
    if request.headers.get("if-none-match") == head["ETag"]:
        return Response(status_code=304, headers=head)
    try:
        im = locmap.render(target, page, size, rotate)
    except locmap.LocmapError as e:
        raise NotAllowed(str(e)) from None
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=82)
    return Response(buf.getvalue(), media_type="image/jpeg", headers=head)


@app.post("/p/{folder}/locmap/cut")
def locmap_cut(request: Request, folder: str, csrf: str = Form(""), file: str = Form(...), page: int = Form(...), rotate: int = Form(0),
               x1: float = Form(0), y1: float = Form(0), x2: float = Form(100), y2: float = Form(100), trim: str = Form(""), name: str = Form(""),
               place: str = Form("")):
    """PDF の範囲を図にする。名前が「位置図」なら、業務計画書・報告書などの下書きにも入れる。"""
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target, name = _pdf(p, file), name.strip() or locmap.NAME
    try:
        made = locmap.store(p, name, locmap.cut(target, page, (x1, y1, x2, y2), rotate, bool(trim)), ".png", f"{target.name} p.{page}")
    except locmap.LocmapError as e:
        return _redirect(f"/p/{quote(folder)}/locmap/pdf?file={quote(file)}&page={page}&rotate={rotate}", str(e), "err")
    is_map = name == locmap.NAME
    done, notes = locmap.place(p) if place and is_map else ([], [])
    store.audit(_user(request), "位置図" if is_map else "図の切り出し", folder, f"figures/{made}（{file} p.{page}）{'、'.join(done)}", _ip(request))
    if not is_map:
        return _redirect(f"/p/{quote(folder)}", f"figures/{made} を作りました。下書きに 〔図：{made}｜{name}〕 と書くと Word に入ります")
    return _redirect(f"/p/{quote(folder)}/locmap", f"位置図を入れました（{target.name} p.{page} から）{_placed(done, notes)}")


@app.get("/p/{folder}/photo")
def photo_image(request: Request, folder: str, file: str, size: int = 400, area: str = "photos"):
    """photos/ の写真・figures/ の図を小さくして見せる。"""
    p = _project(request, folder)
    if area not in ("photos", photofig.FIG_DIR):
        raise NotAllowed("写真が見つかりません")
    target = _safe_path(p / area, file)
    if not target.is_file() or target.suffix.lower() not in photobook.IMAGE_SUFFIX:
        raise NotAllowed("写真が見つかりません")
    st, size = target.stat(), 1600 if size > 400 else 400
    head = {"Cache-Control": "private, no-cache", "ETag": f'"{st.st_mtime_ns:x}-{st.st_size:x}-{size}"'}   # 変わっていなければ送り直さない
    if request.headers.get("if-none-match") == head["ETag"]:
        return Response(status_code=304, headers=head)
    try:
        return Response(photobook.thumbnail(target, size), media_type="image/jpeg", headers=head)
    except Exception as e:  # noqa: BLE001 - 壊れた写真など
        raise NotAllowed(f"写真を読み込めません（{type(e).__name__}）") from None


def _photos_view(request: Request, folder: str, p: Path, rows: list[list[str]], seen: str, error: str = ""):
    have = set(photobook.image_files(p / "photos"))
    return templates.TemplateResponse(request, "photos.html", _ctx(
        request, folder=folder, rows=rows, have=have, seen=seen, error=error, skip=photobook.SKIP, new=photoedit.unlisted(p),
        places=list(dict.fromkeys(r[3] for r in rows if r[3])), path=f"photos/{photobook.LIST_NAME}", exists=(p / "photos" / photobook.LIST_NAME).is_file()))


@app.get("/p/{folder}/photos", response_class=HTMLResponse)
def photos_page(request: Request, folder: str):
    """写真を見ながら、写真台帳の撮影場所・説明を書く。"""
    p = _project(request, folder)
    try:
        rows = photoedit.read(p)
    except bridgeedit.NeedText as e:
        return _redirect(f"/p/{quote(folder)}/table?path={quote('photos/' + photobook.LIST_NAME)}", str(e), "err")
    return _photos_view(request, folder, p, rows, tableedit.digest(p / "photos" / photobook.LIST_NAME))


@app.post("/p/{folder}/photos")
def photos_save(request: Request, folder: str, csrf: str = Form(""), seen: str = Form(""), data: str = Form(""), renumber: str = Form(""),
                then: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/photos"
    try:
        rows = photoedit.clean(json.loads(data))
    except ValueError:
        return _redirect(back, "画面の内容を受け取れませんでした（保存していません）。開き直してください", "err")
    try:
        notes = photoedit.save(p, rows, seen, bool(renumber))
    except photoedit.PhotoError as e:       # 書いた内容を消さずに、直すところを知らせる
        return _photos_view(request, folder, p, rows, seen, str(e))
    store.audit(_user(request), "編集", folder, f"photos/{photobook.LIST_NAME}（{len(rows)}枚）", _ip(request))
    msg, level = f"保存しました（{len(rows)}枚{'。' + '、'.join(notes) if notes else ''}）", "ok"
    if then == "run":
        try:
            made = _run(p, "photos", "", "", False)
        except (ValueError, OSError) as e:
            made, level = f"写真台帳はできませんでした：{e}", "err"
        store.audit(_user(request), "実行:photos", folder, made[:300], _ip(request))
        msg += "。" + made
    return _redirect(back, msg, level)


def _source_link(folder: str, p: Path, source: str) -> str:
    """もとの記録を直す画面。業務台帳は台帳の画面、記録のファイルがあれば編集の画面。まだなければ業務の画面（作るボタン）。"""
    m = re.search(r"((?:drafts|schedule|delivery|quantities|env|bridge|photos)/[^\s（）、*]+\.(?:csv|yaml))", source)
    if "点検データ" in source:
        first = next(iter(bridge.data_files(p)), None)
        return f"/p/{quote(folder)}/bridge?path={quote(first.relative_to(p).as_posix())}" if first else f"/p/{quote(folder)}"
    for form in formedit.FORMS.values():
        if m and m.group(1) == form.file.as_posix():
            return f"/p/{quote(folder)}/form/{form.name}"
    if m and m.group(1) == delivery.FILE.as_posix():
        return f"/p/{quote(folder)}/delivery"
    if "工程" in source and (m is None or m.group(1) == schedule.FILE.as_posix()):
        return f"/p/{quote(folder)}/schedule"
    if m and (p / m.group(1)).is_file():
        return f"/p/{quote(folder)}/{'table' if m.group(1).endswith('.csv') else 'edit'}?path={quote(m.group(1))}"
    if m and tableedit.known(m.group(1)):      # まだない記録は、空の表から書き始める
        return f"/p/{quote(folder)}/table?path={quote(m.group(1))}"
    return f"/p/{quote(folder)}/ledger" if "業務台帳" in source else f"/p/{quote(folder)}"


@app.get("/p/{folder}/todo", response_class=HTMLResponse)
def todo_page(request: Request, folder: str, doc: str = ""):
    """下書きに残っている [要確認] を、下書きごとに並べてその場で書く画面。"""
    p = _project(request, folder)
    led = ledger.load(p)
    files = todo.drafts(p)
    items = {f.name: todo.collect(p, f, led) for f in files}
    counts = [(f.name, sum(1 for i in items[f.name] if i.pos >= 0), sum(1 for i in items[f.name] if i.pos < 0)) for f in files]
    if doc and doc not in items:
        raise NotAllowed("下書きが見つかりません")
    doc = doc or next((n for n, a, _ in counts if a), files[0].name if files else "")
    here = items.get(doc, [])
    rows = [{"i": i, "text": _link_reference_pages(str(escape(i.text)))} for i in here if i.pos >= 0]
    made = [{"i": i, "url": _source_link(folder, p, i.source)} for i in here if i.pos < 0]
    return templates.TemplateResponse(request, "todo.html", _ctx(
        request, folder=folder, doc=doc, counts=counts, rows=rows, made=made, W=todo,
        seen=todo.digest(p / "drafts" / doc) if doc else ""))


@app.post("/p/{folder}/todo")
def todo_save(request: Request, folder: str, csrf: str = Form(""), doc: str = Form(...), seen: str = Form(...),
              n: list[int] = Form([]), v: list[str] = Form([]), drop: list[int] = Form([])):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    target = next((f for f in todo.drafts(p) if f.name == doc), None)
    if target is None or len(n) != len(v):
        raise NotAllowed("下書きが見つかりません")
    back = f"/p/{quote(folder)}/todo?doc={quote(doc)}"
    try:
        wrote, gone = todo.fill(target, dict(zip(n, v)), set(drop), seen)
    except todo.TodoError as e:
        return _redirect(back, str(e), "err")
    if not wrote and not gone:
        return _redirect(back, "書いた欄がありません", "err")
    store.audit(_user(request), "[要確認] の記入", folder, f"drafts/{doc}: 書いた {wrote}件、消した {gone}件", _ip(request))
    return _redirect(back, f"{doc} に {wrote}件を書き" + (f"、{gone}件を消し" if gone else "") + "ました")


@app.post("/p/{folder}/newfile")
def new_file(request: Request, folder: str, csrf: str = Form(""), area: str = Form(...), name: str = Form(...)):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    name = _safe_name(name)
    if area not in EDITABLE_AREAS:
        raise NotAllowed("作成先が正しくありません")
    if not name.lower().endswith(EDITABLE_SUFFIX):
        name += ".md" if area == "drafts" else ".yaml"
    target = _editable(p, f"{area}/{name}")
    if target.exists():
        raise NotAllowed("同じ名前のファイルがあります")
    target.parent.mkdir(parents=True, exist_ok=True)
    template = {"quantities": "quantity_sample.yaml", "forms": "form_sample.yaml"}.get(area)
    target.write_text((project.TEMPLATE_DIR / template).read_text(encoding="utf-8") if template else "", encoding="utf-8")
    store.audit(_user(request), "新規作成", folder, f"{area}/{name}", _ip(request))
    return _redirect(f"/p/{quote(folder)}/{ {'quantities': 'quantity', 'forms': 'mapping'}.get(area, 'edit') if name.endswith('.yaml') else 'edit'}?path={quote(area + '/' + name)}")


# ---- 業務台帳 ----

def _lines(text: str) -> list[str]:
    return [s.strip() for s in (text or "").splitlines() if s.strip()]


def _num(v: str):
    v = v.strip().replace(",", "")
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except ValueError:
        return v or None


@app.get("/p/{folder}/ledger", response_class=HTMLResponse)
def ledger_page(request: Request, folder: str):
    p = _project(request, folder)
    led = ledger.load(p)
    return _ledger_view(request, folder, p, led.data, led.issues, tableedit.digest(p / ledger.LEDGER_FILE))


_WORK = ("項目", "数量", "単位", "備考")


def _ledger_view(request: Request, folder: str, p: Path, d: dict, issues: list, seen: str, error: str = ""):
    work = [[str(r.get(k) if r.get(k) is not None else "") for k in _WORK] for r in d.get("業務内容") or [] if any(r.values())]
    sources = "\n".join(f"{k}: {v}" for k, v in (d.get("出典") or {}).items())
    return templates.TemplateResponse(request, "ledger.html", _ctx(
        request, folder=folder, d=d, issues=issues, kinds=ledger.BUSINESS_TYPES, work=work, sources=sources, seen=seen, error=error,
        cols=_WORK, papers=paper.files(p), found=_found(p, d)))


def _found(p: Path, d: dict) -> dict:
    """資料から読み取った候補（画面で「欄に入れる」を押すと欄に入る。保存するまで台帳は変わらない）。"""
    try:
        res = ledgerread.run(p, d)
    except Exception as e:      # 思わぬ形の資料で読み取れなくても、台帳は開けるようにする
        res = ledgerread.Result(notes=[f"資料から候補を読み取れませんでした（{type(e).__name__}）。資料を見て書いてください"])
    items = []
    for c in res.items:
        if c.field == "業務内容":
            value: object = [["" if r[k] is None else str(r[k]) for k in _WORK] for r in c.value]
        else:
            value = ("、" if c.field == "打合せ時期" else "\n").join(c.lines).replace(",", "" if c.field == "契約金額" else ",")
        items.append({"c": c, "pick": json.dumps({"field": c.field, "value": value, "key": c.key, "source": c.source}, ensure_ascii=False)})
    return {"entries": items, "notes": res.notes, "n": {s: sum(c.state == s for c in res.items) for s in (ledgerread.BLANK, ledgerread.DIFF, ledgerread.SAME)},
            "none": [k for k in ledgerread.FIELDS if res.files and not any(c.field == k for c in res.items)]}


@app.get("/p/{folder}/ledger/page")
def ledger_paper(request: Request, folder: str, file: str, page: int = 1):
    """業務台帳の横に出す、発注者資料の1ページ（文字と全ページ数。絵は locmap/image）。"""
    p = _project(request, folder)
    if file not in paper.files(p):
        raise NotAllowed("資料が見つかりません")
    try:
        return paper.page(p, _safe_path(p, file), page)
    except locmap.LocmapError as e:
        return {"no": 1, "total": 0, "text": "", "note": str(e), "image": False}


def _items(text: str) -> list[str]:
    """「、」で区切った言葉。かっこの中の「、」では分けない。"""
    out, depth = [""], 0
    for c in text:
        depth = max(0, depth + (c in "（(") - (c in "）)"))
        if c in "、，," and not depth:
            out.append("")
        else:
            out[-1] += c
    return [x.strip() for x in out if x.strip()]


@app.post("/p/{folder}/ledger")
async def ledger_save(request: Request, folder: str):
    form = await request.form()
    _check_csrf(request, str(form.get("csrf", "")))
    p = _project(request, folder)
    led = ledger.load(p)
    d = dict(led.data)
    f = {k: str(v) for k, v in form.items()}
    for k in ("業務番号", "業務名", "発注者", "業務区分", "業務箇所"):
        d[k] = f.get(k, "").strip()
    d["履行期間"] = {"着手": f.get("着手", "").strip(), "完了": f.get("完了", "").strip()}
    if "契約日" in f:
        d["契約日"] = f["契約日"].strip()
    if "契約金額" in f:
        raw = f["契約金額"].replace(",", "").replace("円", "").strip()
        d["契約金額"] = _num(raw) if raw else None
    if f.get("data"):        # 画面の表（項目に「、」があっても、そのまま残る）
        try:
            rows = [[str(c or "").strip() for c in r] + [""] * 4 for r in json.loads(f["data"])]
        except (ValueError, TypeError):
            return _redirect(f"/p/{quote(folder)}/ledger", "業務内容の表を受け取れませんでした（保存していません）。画面を開き直してください", "err")
        d["業務内容"] = [{"項目": r[0], "数量": _num(r[1]), "単位": r[2], "備考": r[3]} for r in rows if any(r)]
    elif "業務内容" in f:
        rows = [[c.strip() for c in re.split(r"[,，、\t]", line, maxsplit=3)] + ["", "", ""] for line in _lines(f["業務内容"])]
        d["業務内容"] = [{"項目": r[0], "数量": _num(r[1]), "単位": r[2], "備考": r[3]} for r in rows]
    d["適用基準"] = _lines(f.get("適用基準", ""))
    d["打合せ"] = {"回数": _num(f.get("打合せ回数", "")), "時期": _items(f.get("打合せ時期", ""))}
    team = dict(d.get("体制") or {})   # 画面にない体制の項目は残す
    team.update({"主任技術者": f.get("主任技術者", "").strip(), "照査技術者": f.get("照査技術者", "").strip(),
                 "担当技術者": [s.strip() for s in re.split(r"[,，、]", f.get("担当技術者", "")) if s.strip()],
                 "個人情報管理責任者": f.get("個人情報管理責任者", "").strip()})
    if "情報管理責任者" in f:
        team["情報管理責任者"] = f["情報管理責任者"].strip()
    d["体制"] = team
    if "監督職員" in f or "監督職員の電話" in f:
        sup = dict(d.get("監督職員") or {})
        sup.update({"氏名": f.get("監督職員", "").strip(), "電話": f.get("監督職員の電話", "").strip()})
        d["監督職員"] = {k: v for k, v in sup.items() if v}
    for k in ("貸与資料", "成果品", "特記事項"):
        d[k] = _lines(f.get(k, ""))
    sources = {}
    for line in _lines(f.get("出典", "")):
        if ":" in line or "：" in line:
            k, v = re.split(r"[:：]", line, maxsplit=1)
            sources[k.strip()] = v.strip()
    d["出典"] = sources
    issues, now = ledger.validate(d), tableedit.digest(p / ledger.LEDGER_FILE)
    if "seen" in f and f["seen"] != now:      # 書いた内容は消さずに画面に残す
        return _ledger_view(request, folder, p, d, issues, now, "まだ保存していません。この画面を開いた後に、ほかの人（またはAI担当）が業務台帳を書き換えています。"
                            "別の画面で今の業務台帳を開いて見比べ、下の内容でよければもう一度「保存して検証」を押してください（今の業務台帳は下の内容に置き換わります）")
    target = p / ledger.LEDGER_FILE
    tmp = target.with_name(f".{target.name}.tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(target)
    store.audit(_user(request), "業務台帳の保存", folder, ip=_ip(request))
    errors = sum(1 for i in issues if i.level == "エラー")
    return _redirect(f"/p/{quote(folder)}/ledger", f"保存しました（エラー {errors}件、警告 {len(issues) - errors}件）",
                     "ok" if not errors else "err")


# ---- ツールの実行 ----

@app.post("/p/{folder}/run/{action}")
def run_action(request: Request, folder: str, action: str, csrf: str = Form(""), path: str = Form(""), stage: str = Form(""),
               title: str = Form(""), final: str = Form(""), form: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    if action == "ocr":
        return _redirect(f"/p/{quote(folder)}", *_start_ocr(request, p))
    try:
        msg = _run(p, action, path, title, final == "1", form, stage.strip())
        level = "ok"
    except (ValueError, FileNotFoundError, KeyError, OSError) as e:
        msg, level = f"エラー：{e}", "err"
    except Exception as e:  # YAMLの書式誤りなど
        msg, level = f"エラー：{type(e).__name__}: {e}", "err"
    store.audit(_user(request), f"実行:{action}", folder, msg[:300], _ip(request))
    return _redirect(f"/p/{quote(folder)}", msg, level)


# ---- スキャンのページの文字の読み取り（1ページ数秒かかるので裏で動かす。サーバーの負担を増やさないよう、一度に1つの業務だけ） ----
_OCR: dict[str, dict] = {}
_OCR_LOCK = threading.Lock()


def _ocr_state(folder: str) -> dict:
    with _OCR_LOCK:
        return dict(_OCR.get(folder) or {})


def _start_ocr(request: Request, p: Path, only: str = "") -> tuple[str, str]:
    """（知らせる文, 色）。"""
    if why := ocr.missing():
        return why, "err"
    left = sum(map(len, ocr.todo(p, only).values()))
    if not left:
        return "読み取っていないスキャンのページはありません", "ok"
    me, ip = _user(request), _ip(request)
    with _OCR_LOCK:
        if busy := next((k for k, v in _OCR.items() if v.get("running")), ""):
            return ("この業務の読み取りを続けています。終わるまでお待ちください" if busy == p.name
                    else "いま別の業務のスキャンを読み取っています。終わってからもう一度押してください"), "warn"
        _OCR[p.name] = {"running": True, "done": 0, "total": left, "name": "", "stop": False}
    threading.Thread(target=_ocr_job, args=(p, only, me, ip), daemon=True).start()
    return f"スキャンの{left}ページの読み取りを始めました（1ページ3〜15秒ほど）。終わるまで、ほかの作業を続けられます", "ok"


def _ocr_job(p: Path, only: str, me: str, ip: str) -> None:
    def tell(done: int, total: int, name: str) -> None:
        with _OCR_LOCK:
            _OCR[p.name].update(done=done, total=total, name=name)

    def stop() -> bool:
        with _OCR_LOCK:
            return bool(_OCR[p.name].get("stop"))
    try:
        res = ocr.run(p, only, tell=tell, stop=stop)
        msg, level = ocr.message(res), "warn" if res.low or res.notes or res.stopped else "ok"
    except (ValueError, OSError) as e:
        msg, level = f"エラー：{e}", "err"
    except Exception as e:  # noqa: BLE001
        msg, level = f"エラー：{type(e).__name__}: {e}", "err"
    store.audit(me, "スキャンの読み取り", p.name, msg[:300], ip)
    with _OCR_LOCK:
        _OCR[p.name] = {"running": False, "msg": msg, "level": level}


@app.post("/p/{folder}/ocr")
def ocr_start(request: Request, folder: str, csrf: str = Form(""), file: str = Form(""), stop: str = Form("")):
    """計算書の画面から1つの PDF だけを読み取る。stop なら、いまの読み取りを止める。"""
    _check_csrf(request, csrf)
    p = _project(request, folder)
    if stop:
        with _OCR_LOCK:
            if _OCR.get(folder, {}).get("running"):
                _OCR[folder]["stop"] = True
        return _redirect(f"/p/{quote(folder)}", "読み取りを止めます。いま読んでいるページが終わると止まります", "warn")
    _pdf(p, file)
    return _redirect(f"/p/{quote(folder)}/calcread?file={quote(file)}", *_start_ocr(request, p, file))


# ---- 確認の依頼と返事 ----

def _names() -> dict[str, str]:
    return {u: str(v.get("表示名") or u) for u, v in store.load_users().items()}


def _ask_link(folder: str, path: str) -> str:
    kind = "view" if path.endswith(".md") else "table" if path.endswith(".csv") else "file"
    return f"/p/{quote(folder)}/{kind}?path={quote(path)}"


@app.get("/p/{folder}/asks", response_class=HTMLResponse)
def asks_page(request: Request, folder: str, path: str = ""):
    p = _project(request, folder)
    me, users = _user(request), store.load_users()
    try:
        items, error = asks.load(p), ""
    except asks.AskError as e:
        items, error = [], str(e)
    # 担当者と、すべての業務を見られる管理者（無効にした人は除く）
    others = [u for u in dict.fromkeys([*store.members(p), *(u for u, v in users.items() if v.get("管理者"))])
              if u != me and users.get(u, {}).get("有効", True) and u in users]
    files = [f["rel"] for a in ("drafts", "output", "quantities", "bridge", "env", "schedule", "delivery", "input") for f in _files(p, a)]
    return templates.TemplateResponse(request, "asks.html", _ctx(
        request, folder=folder, asks=items, error=error, others=others, names=_names(), files=files, path=path, link=lambda x: _ask_link(folder, x)))


@app.post("/p/{folder}/asks")
def asks_add(request: Request, folder: str, csrf: str = Form(""), to: list[str] = Form([]), text: str = Form(""), path: str = Form(""),
             place: str = Form(""), due: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    back = f"/p/{quote(folder)}/asks"
    if path and not _safe_path(p, path).is_file():
        return _redirect(back, "ファイルが見つかりません", "err")
    if any(not store.can_access(u, p) for u in to):
        return _redirect(back, "この業務の担当者だけに頼めます", "err")
    try:
        a = asks.add(p, _user(request), to, text, path, place, due)
    except asks.AskError as e:
        return _redirect(back, str(e), "err")
    store.audit(_user(request), "確認の依頼", folder, f"{path or '業務全体'} → {', '.join(a.to)}", _ip(request))
    names = _names()
    return _redirect(back, f"{'、'.join(names.get(u, u) for u in a.to)} に頼みました。相手の業務一覧に出ます（メールなどは送りません）")


@app.post("/p/{folder}/asks/answer")
def asks_answer(request: Request, folder: str, csrf: str = Form(""), id: str = Form(...), kind: str = Form(""), text: str = Form("")):
    _check_csrf(request, csrf)
    p, me = _project(request, folder), _user(request)
    back = f"/p/{quote(folder)}/asks"
    try:
        a = asks.answer(p, id, me, kind, text, bool(store.load_users().get(me, {}).get("管理者")))
    except asks.AskError as e:
        return _redirect(back, str(e), "err")
    store.audit(me, "確認の依頼への返事", folder, f"{kind}：{a.path or '業務全体'}", _ip(request))
    return _redirect(back, {asks.REPLY: "返事をしました", asks.AGAIN: "もう一度頼みました", asks.CLOSE: "終わりにしました", asks.REOPEN: "もう一度始めました"}[kind])


def _run(p: Path, action: str, path: str, title: str, final: bool, form: str = "", stage: str = "") -> str:
    if action == "form":
        draft = None
        if path:
            draft = _safe_path(p, path)
            if draft.suffix != ".md" or draft.parent.name != "drafts" or not draft.is_file():
                raise ValueError("差し込む下書き（drafts/*.md）を選んでください")
        res = forms.fill(p, forms.resolve(p, form), draft, final=final)
        warn = f"。確認事項 {len(res.warnings)}件：" + "／".join(res.warnings[:3]) + ("…（「差し込みの記録」シート）" if len(res.warnings) > 3 else "") if res.warnings else ""
        return f"{res.out.name} を作成しました（{len(res.records)}箇所に差し込み）{warn}"
    if action == "extract":
        res = pdftext.extract_dir(p / "input", p / "input" / "_text")
        olds = [o.name for o in pdftext.old_formats(p / "input")]
        old = f"。読めない古い形式：{'、'.join(olds)}（.docx・.xlsx か PDF で保存し直す）" if olds else ""
        if not res:
            return "発注者資料に PDF・Word（.docx）・Excel（.xlsx）がありません" + old
        empty = [f"{d.stem}（p.{','.join(map(str, e))}）" for d, e in res if e and d.stem == d.stem.removesuffix("_docx").removesuffix("_xlsx")]
        return f"{len(res)}件のファイル（PDF・Word・Excel）から文字を取り出しました。「台帳を開く」に、読み取った業務名・履行期間・業務内容などの候補が出ます" + (f"。文字が取れないページ：{'、'.join(empty)}（スキャン画像の可能性。「スキャンのページの文字を読み取る」で読み取るか、「台帳を開く」の画面で、ページの絵を見ながら書けます）" if empty else "") + old
    if action == "quantity":
        outs = quantity.run(p, draft=not final)
        return (f"数量計算書を{len(outs) - 1}件と{quantity.SUMMARY_NAME}を作成しました" if outs
                else "数量計算データ（quantities/*.yaml）がありません（記入前のひな形 sample.yaml は計算しません。寸法と根拠の図面番号を書いてください）")
    if action == "bridge":
        res = bridge.run_all(p, final=final)
        warn = sum(len(i.warnings) for _, i in res.results)
        mwarn = sum(len(i.mlit.warnings) for _, i in res.results)
        if len(res.results) == 1:
            out, insp = res.results[0]
            head = f"{out.name} と {insp.mlit.path.name}（国交省様式1〜3{'' if insp.mlit.final else '・下書き'}）"
        else:
            head = f"{len(res.results)}橋の点検調書と国交省様式1〜3{'' if final else '（下書き）'}"
        made = f"橋梁一覧から点検データを {len(res.created)}件 作りました（bridge/）。" if res.created else ""
        return (f"{made}{head}、{res.summary.name} を作成しました（確認事項 {warn}件、様式の確認 {mwarn}件"
                + (f"、{'／'.join(res.notes)}" if res.notes else "") + "。"
                "点検調書の「確認事項」「国交省様式への差し込み」シートを確認してください）")
    if action == "env":
        out, n, imp, has_rl = env.run(p)
        return f"{out.name} を作成しました（{n}種、重要種 {imp}種）" + ("" if has_rl else "。重要種リストが未登録のため照合していません")
    if action == "edelivery":
        res = edelivery.run(p)
        made = f"電子納品の準備のひな形（{edelivery.FILE.as_posix()}）を作りました。契約書を見て業務管理項目とファイルを書いてから、もう一度押してください。" if res.created else ""
        return f"{made}{res.path.name} を作成しました（要修正 {len(res.errors)}件）"
    if action == "delivery":
        res = delivery.run(p)
        made = f"成果品の構成のひな形（{delivery.FILE.as_posix()}）を業務台帳から作りました。ファイルを確かめてから、もう一度押してください。" if res.created else ""
        if res.zip_path:
            return f"{made}{res.zip_path.name} と {res.list_path.name} を作成しました"
        return (f"{made}{res.list_path.name} を作成しました。指摘が {len(res.problems)}件あるため ZIP は作っていません"
                f"（{'／'.join(res.problems[:3])}{' ほか' if len(res.problems) > 3 else ''}）")
    if action == "review":
        res = review_report.run(p, stage=stage or None, final=final)
        c = res.counts
        return (f"{res.path.name} を作成しました（{res.source.name} から。○{c['○']} ×{c['×']} －{c['－']} 未記入{c['未記入']}、"
                f"対応が未記入の指摘 {len(res.open_items)}件）" + ("" if final else "（下書き表示つき）"))
    if action == "schedule":
        res = schedule.run(p, draft=not final)
        made = f"工程データのひな形（{schedule.FILE.as_posix()}）を業務台帳から作りました。日付を入れてから、もう一度作ってください。" if res.created else ""
        return (f"{made}{res.xlsx.name} と {res.md.name} を作成しました（確認事項 {len(res.notes)}件）。"
                f"下書きに {schedule.TOKEN} と書くと、Wordにするときこの表が入ります")
    if action in ("outline", "outline_plan"):
        # path：選んだ参考報告書（「種類/参考業務」。空なら今回の業務に近いものを自動で選ぶ）
        res = outline.run(p, ref=path.strip(), doc_kind="業務計画書" if action == "outline_plan" else "報告書")
        if action == "outline_plan":
            notes = "。確認事項：" + "／".join(res.notes[:4]) if res.notes else ""
            return (f"参考の業務計画書 {res.ref} の章・節の見出しから、業務計画書の下書きのひな形を"
                    f"{'作りました（drafts/業務計画書.md。見出しと [要確認] だけ）' if res.written else '作りませんでした'}{notes}")
        notes = "。確認事項：" + "／".join(res.notes[:4]) if res.notes else ""
        return (f"参考報告書 {res.ref} の章・節の見出しから、報告書の章立てと章の下書きのひな形を {len(res.written)}ファイル作りました"
                f"（見出しと [要確認] だけ。本文は今回の業務台帳と資料から書く）{notes}")
    if action == "report":
        res = report.run(p, title=_safe_name(title.strip()) if title.strip() else None, final=final)
        notes = f"。確認事項 {len(res.notes)}件：" + "／".join(res.notes[:3]) + ("…" if len(res.notes) > 3 else "") if res.notes else ""
        return (f"{res.path.name} を作成しました（{len(res.chapters)}章、目次・ページ番号つき）"
                + ("（下書き表示なし：技術者確認済み）" if final else "（下書き表示つき）") + notes)
    if action == "changes":
        res = changes.run(p, draft=not final)
        added = f"一覧（drafts/{changes.LIST_NAME}）に業務台帳の業務内容 {res.added}件を追加しました。" if res.added else ""
        return (f"{res.path.name} を作成しました（{len(res.lines)}項目、変更 {len(res.changed)}項目、確認事項 {len(res.notes)}件）"
                + ("" if final else "（下書き表示つき）") + f"。{added}"
                "変更数量・変更理由・根拠（打合せ簿）は一覧を開いて技術者が書いてから、もう一度作ってください")
    if action == "extension":
        res = extension.run(p, draft=not final)
        made = f"元データ（{extension.FILE.as_posix()}）を業務台帳・工程データから作りました。" if res.created else ""
        days = f"{res.days}日" if res.days is not None else "[要確認]"
        return (f"{made}{res.path.name}{' と ' + res.plan.name if res.plan else ''} を作成しました（延長 {days}、"
                f"確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）")
                + ("。延長理由・影響日数・変更後の日付は元データを開いて技術者が書いてから、もう一度作ってください" if res.notes else ""))
    if action == "sitework":
        res = sitework.run(p, draft=not final)
        made = f"記録の表（{'、'.join('drafts/' + n for n in res.created)}）を作りました。" if res.created else ""
        dues = [f"{c.name} {c.due.isoformat()}" for c in res.cards if c.due and not c.returned]
        return (f"{made}{res.path.name} を作成しました（{len(res.works)}日、休日等・夜間 {len(res.off_hours)}日、"
                f"確認事項 {len(res.notes)}件" + (f"、身分証明書の返却期限 {'／'.join(dues)}" if dues else "") + "）"
                + ("" if final else "（下書き表示つき）") + "。記録は表を開いて技術者が書いてから、もう一度作ってください")
    if action == "completion":
        res = completion.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（{len(res.rows)}項目、要対応 {res.count(completion.ACTION)}件、"
                f"技術者が確認 {res.count(completion.ENGINEER)}件）" + ("" if final else "（下書き表示つき）")
                + "。検査を受けられるかどうかは主任技術者が判断してください")
    if action == "repairs":
        res = repairs.run(p, draft=not final)
        made = f"記録の表（drafts/{repairs.LIST_NAME}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（{len(res.repairs)}件、未完了・確認待ち {len(res.open)}件、"
                f"確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）")
                + "。修補の指示と完了の記録は表を開いて技術者が書いてください")
    if action == "subcontract":
        res = subcontract.run(p, draft=not final)
        made = f"記録の表（drafts/{subcontract.LIST_NAME}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（{len(res.subs)}件、承諾・書面の契約の記録が足りないもの {len(res.open)}件、"
                f"確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）")
                + "。区分（軽微／承諾）と承諾日・契約日は表を開いて技術者が書いてください")
    if action == "liaison":
        res = liaison.run(p, draft=not final)
        made = f"記録の表（drafts/{liaison.LIST_NAME}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（{len(res.talks)}件、報告・承諾の記録が足りないもの {len(res.open)}件、"
                f"確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）")
                + "。協議・交渉の記録は表を開いて技術者が書いてください")
    if action == "incidents":
        res = incidents.run(p, draft=not final)
        made = f"記録の表（drafts/{incidents.LIST_NAME}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（{len(res.events)}件、記録が足りないもの・中止中 {len(res.open)}件、"
                f"確認事項 {len(res.notes)}件。安全確認表のシートつき）" + ("" if final else "（下書き表示つき）")
                + "。記録は表を開いて技術者が書いてください")
    if action == "infosec":
        res = infosec.run(p, draft=not final)
        made = f"記録の表（{'、'.join('drafts/' + n for n in res.created)}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（機器・媒体 {len(res.devices)}件、移送 {len(res.moves)}件、周知の対象 {len(res.staff)}人、"
                f"確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）") + "。記録は表を開いて技術者が書いてください")
    if action == "privacy":
        res = privacy.run(p, draft=not final)
        made = f"記録の表（{'、'.join('drafts/' + n for n in res.created)}）を作りました。" if res.created else ""
        return (f"{made}{res.path.name} を作成しました（資料 {len(res.records)}件、返却等・承諾の記録が足りないもの {len(res.open)}件、"
                f"周知していない従事者 {len(res.untold)}人、確認事項 {len(res.notes)}件）" + ("" if final else "（下書き表示つき）")
                + "。記録は表を開いて技術者が書いてください")
    if action == "plancheck":
        res = plancheck.run(p)
        return (f"{res.path.name} を作成しました（対象 drafts/{res.plan.name}、見当たらない {res.count(plancheck.MISSING)}件、"
                f"[要確認] {res.pending}件）。見出しと言葉の有無だけを見ています。内容は主任技術者が確かめてください")
    if action == "submittals":
        res = submittals.run(p, draft=not final)
        added = f"管理簿（drafts/{submittals.LIST_NAME}）に書類 {res.added}件を追加しました。" if res.added else ""
        left = sum(1 for x in res.items if not x.submitted)
        return (f"{res.path.name} を作成しました（{len(res.items)}件、未提出 {left}件、確認事項 {len(res.notes)}件）"
                + ("" if final else "（下書き表示つき）") + f"。{added}提出日は管理簿を開いて技術者が書いてください")
    if action == "monthly":
        res = monthly.run(p, month=stage or None, draft=not final)
        added = f"一覧（drafts/{monthly.LIST_NAME}）に {res.month} の作業 {res.added}件を追加しました。" if res.added else ""
        pct = lambda v: "[要確認]" if v is None else f"{v}%"
        return (f"{res.path.name} を作成しました（予定 {pct(res.plan_total)}、実績 {pct(res.actual_total)}、確認事項 {len(res.notes)}件）"
                + ("" if final else "（下書き表示つき）") + f"。{added}"
                "実績進捗率・実施内容は一覧を開いて技術者が書いてから、もう一度作ってください")
    if action == "conditions":
        res = conditions.run(p, draft=not final)
        made = f"一覧（drafts/{res.mode.list_name}）を作りました。" if res.created else ""
        return (f"{res.path.name} を作成しました（{len(res.items)}件、承諾・協議の記録がない {len(res.open_items)}件、確認事項 {len(res.notes)}件）。"
                f"{made}{res.mode.cond}は一覧を開いて書いてから、もう一度作ってください")
    if action == "deliverables":
        res = deliverables.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（設計種別 {len(res.matches)}件、成果品 {len(res.rows)}件、名前が見当たらない {len(res.missing)}件、"
                f"確認事項 {len(res.notes)}件）。名前だけを見る目安です。縮尺・記載内容は照査で確かめてください")
    if action == "roadwork":
        res = roadwork.run(p, draft=not final)
        got = f"受領の記録がない標準の貸与資料 {len(res.not_received)}件、" if res.mode.kind == roadwork.DESIGN else ""
        return (f"{res.path.name} を作成しました（{res.mode.what} {len(res.kinds)}件、見当たらない項目 {len(res.missing)}件、条件つき {len(res.optional)}件、"
                f"{got}確認事項 {len(res.notes)}件）。"
                "言葉の有無だけを見る目安です。業務内容は特記仕様書によります")
    if action == "eco":
        res = ecodesign.run(p, draft=not final)
        made = f"一覧（drafts/{ecodesign.LIST_NAME}）を作りました。" if res.created else ""
        return (f"{res.path.name} を作成しました（{len(res.items)}件、未検討・協議待ち {len(res.open_items)}件、確認事項 {len(res.notes)}件）。"
                f"{made}検討の内容・設計への反映・対象外の理由・協議日は一覧を開いて技術者が書いてから、もう一度作ってください")
    if action == "results":
        res = studyresults.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（報告書の章 {res.chapters}件、見当たらない {len(res.missing)}件）。"
                "言葉とファイルの有無だけを見る目安です。内容は照査で確かめてください")
    if action == "bridgestatus":
        res = bridgestatus.run(p, draft=not final)
        counts = "、".join(f"{s} {res.count(s)}橋" for s in bridgestatus.ORDER if res.count(s))
        return (f"{res.path.name} を作成しました（全{len(res.rows)}橋：{counts}。点検予定日を過ぎた橋 {len(res.late)}橋、"
                f"確認事項 {len(res.notes)}件）。点検予定日は橋梁一覧（bridge/橋梁一覧.csv）の「点検予定日」に書く")
    if action == "thirdparty":
        res = thirdparty.run(p, draft=not final)
        made = f"記録の表（drafts/{thirdparty.LIST_NAME}）を作りました。" if res.created else ""
        unrep = sum(1 for x in res.records if not x.done and not x.reported)
        return (f"{res.path.name} を作成しました（{len(res.records)}件、措置なし・未報告 {unrep}件、報告の要否を確かめる橋 "
                f"{len(res.watch)}橋、確認事項 {len(res.notes)}件）。{made}第三者被害のおそれのある箇所は記録の表を開いて書いてから、もう一度作ってください")
    if action == "inquiries":
        res = inquiries.run(p, draft=not final)
        made = f"記録の表（drafts/{inquiries.LIST_NAME}）を作りました。" if res.created else ""
        asked = sum(1 for x in res.open_items if x.kind == inquiries.ASKED)
        return (f"{res.path.name} を作成しました（{len(res.items)}件、発注者からの問合せで未回答 {asked}件、受注者からの質問で回答待ち "
                f"{sum(1 for x in res.open_items if x.kind == inquiries.ASK)}件、設計図書の疑義で指示待ち "
                f"{sum(1 for x in res.open_items if x.kind == inquiries.DOUBT)}件、確認事項 {len(res.notes)}件）。{made}"
                "質問・問合せ・設計図書の点検（疑義）は記録の表を開いて書いてから、もう一度作ってください")
    if action == "sensitive":
        res = sensitive.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（重要種 {len(res.species)}種、文書 {len(res.files)}件のうち公開版 {len(res.public_files)}件、"
                f"公開版で要修正 {len(res.public_hits)}箇所、参考 {len(res.hits) - len(res.public_hits)}箇所、確認事項 {len(res.notes)}件）。"
                "この一覧は重要種の確認位置を含むため社外に出さない。公開版はファイル名に「公開」を入れる")
    if action == "envplan":
        res = envplan.run(p, draft=not final)
        made = f"調査計画のひな形（drafts/{envplan.LIST_NAME}）を作りました。" if res.created else ""
        done = sum(1 for x in res.plans if x.state == envplan.DONE)
        return (f"{res.path.name} を作成しました（計画 {len(res.plans)}件、実施済み {done}件、予定期間を過ぎた（記録なし） "
                f"{len(res.late)}件、確認事項 {len(res.notes)}件）。{made}予定期間・地点・手法は調査計画を開いて書いてから、もう一度作ってください")
    if action == "planchange":
        res = planchange.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（{res.base['区分']}（{res.base['日付']}）から変わった項目 {len(res.diffs)}、"
                f"確認事項 {len(res.notes)}件）。変更業務計画書を提出したとき・不要と判断したときは "
                f"drafts/{planchange.LIST_NAME} に書いてから、もう一度押してください")
    if action == "todo":
        res = todo.run(p)
        top = res.by_source()[:1]
        return (f"{res.path.name} を作成しました（下書き {len(res.docs)}ファイル、[要確認] {len(res.items)}件"
                + (f"、前の一覧は {res.before}件" if res.before is not None else "") + "）。"
                + (f"もとの記録を書くと早く減ります：{top[0][0]}（{top[0][1]}件）。" if top else "")
                + "担当・予定日・メモを書いた一覧を「下書き」にアップロードしてから作り直すと、記入を引き継ぎます")
    if action == "tables":
        res = tables.run(p)
        if not res.uses:
            return f"{res.path.name} を作成しました。下書きに表の差し込みの印はありません（使える印の一覧を書きました）"
        bad = f"置き換わらない印 {len(res.unknown)}種類（{'、'.join(list(res.unknown)[:3])}）。" if res.unknown else ""
        return (f"{res.path.name} を作成しました（印 {len(res.uses)}種類、表から出る [要確認] {res.pending}件）。{bad}"
                "表の値を直すときは、もとの記録（業務台帳・工程データ・設計条件の一覧など）を直してください")
    if action == "flow":
        res = flow.run(p, draft_mark=not final)
        return (f"{res.path.name} を作成しました（作業 {len(res.steps)}件。" + (f"{res.source}から案を作り、drafts/{flow.LIST_NAME} に書きました" if res.made else f"drafts/{flow.LIST_NAME} から")
                + "）。作業の順番、照査と打合せの時期は、「記録の表に書く」の「業務のフローチャート」で技術者が直してください。業務計画書・報告書には 〔業務フロー〕 の印で入ります"
                + (f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""))
    if action == "emergency":
        res = emergency.run(p, draft=not final)
        return (f"{res.path.name} を作成しました（連絡先 {len(res.contacts)}件、[要確認] {res.pending}件）。現地に持って行く1枚です。連絡先は「記録の表に書く」の「緊急時の連絡先」で技術者が書いてください。"
                "業務計画書には 〔緊急連絡体制〕 の印で入ります" + (f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""))
    if action == "compare":
        res = compare.run(p, draft=not final)
        added = f"下書きの印にある検討（{'、'.join(res.added)}）の行を足しました。" if res.added else ""
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"{added}「記録の表に書く」の「比較検討」に、比べる案を1案1行で書いてから、もう一度押してください"
        return f"{res.path.name} を作成しました（検討 {len(res.studies)}件、[要確認] {res.pending}件）。{added}報告書には 〔比較検討：検討の名前〕 の印で入ります{tail}"
    if action == "handover":
        res = handover.run(p, draft=not final)
        added = f"終わっていない協議事項・質疑などから候補 {res.added}件を足しました。" if res.added else ""
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"{added}「記録の表に書く」の「申し送り事項」に書くか、候補の「載せる」の列を決めてから、もう一度押してください（ないときは、申し送る内容に「なし」）"
        return f"{res.path.name} を作成しました（[要確認] {res.pending}件）。{added}報告書には 〔申し送り事項〕 の印で同じ表が入ります{tail}"
    if action == "estimate":
        res = estimate.run(p, draft=not final)
        added = f"数量計算データの項目 {res.added}件を一覧に足しました。" if res.added else ""
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"{added}「記録の表に書く」の「概算工事費」に、監督職員と協議した単価を書いてから、もう一度押してください"
        return f"{res.path.name} を作成しました（[要確認] {res.pending}件）。{added}報告書には 〔概算工事費〕 の印で同じ表が入ります{tail}"
    if action == "construction":
        res = construction.run(p, draft=not final)
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return "「記録の表に書く」の「施工計画」に施工方法・使用機械などを、「施工計画の工程」に日当り施工量などを書いてから、もう一度押してください"
        end = construction.total_days(res.bars)
        return (f"{res.path.name} を作成しました（{f'全体の工程 {end}日、' if end else ''}[要確認] {res.pending}件）。"
                f"報告書には 〔施工計画〕 〔計画工程表〕 の印で同じ表が入ります{tail}")
    if action == "obstacles":
        res = obstacles.run(p, draft=not final)
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"「記録の表に書く」の「支障物件・埋設物」に、地下埋設物と地上物件を1件1行で書いてから、もう一度押してください（ないときは、種類に「なし」）{tail}"
        return (f"{res.path.name} を作成しました（{sum(not x.none for x in res.items)}件、支障あり {sum(x.state == obstacles.HIT for x in res.items)}件）。"
                f"報告書には 〔支障物件〕 の印で表が入ります{tail}")
    if action == "recycling":
        res = recycling.run(p, draft=not final)
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"「記録の表に書く」の「リサイクル計画（資材）」「リサイクル計画（副産物）」に量を書いてから、もう一度押してください（使わない・発生しない種類は行を消すか、総量に 0）{tail}"
        return f"{res.path.name} を作成しました（[要確認] {res.pending}件）。報告書には 〔リサイクル計画〕 の印で同じ表が入ります{tail}"
    if action == "siteinfo":
        res = siteinfo.run(p, draft=not final)
        tail = (f"。報告書の下書きで使う項目の行を足しました：{'、'.join(res.added)}" if res.added else "") + (f"。確認事項：{'／'.join(res.notes)}" if res.notes else "")
        if res.path is None:
            return f"「記録の表に書く」の「現況・法規制の整理」に、資料で確かめたことを1項目1行で書いてから、もう一度押してください{tail}"
        return f"{res.path.name} を作成しました（{len(res.items)}項目）。報告書には 〔現況：土地利用〕 〔現況：法規制〕 のような印で文と表が入ります{tail}"
    if action == "specs":
        res = specs.run(p, draft=not final)
        tail = (f"。報告書の下書きで使う節の行を足しました：{'、'.join(res.added)}（要らない項目は行を消す）" if res.added else "") + (f"。確認事項：{'／'.join(res.notes)}" if res.notes else "")
        if res.path is None:
            return f"「記録の表に書く」の「設計諸元」に、設計で決めた寸法・規格を1つ1行で書いてから、もう一度押してください{tail}"
        return (f"{res.path.name} を作成しました（{len(res.items)}行、規定値を満たさないもの {sum(x.result == calcs.NG for x in res.items)}行）。"
                f"報告書には 〔設計諸元：平面計画〕 のような印で表が入ります{tail}")
    if action == "calcs":
        res = calcs.run(p, draft=not final)
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"「記録の表に書く」の「計算結果」に、設計計算の照査を1つ1行で書いてから、もう一度押してください{tail}"
        return (f"{res.path.name} を作成しました（照査 {len(res.items)}件、許容値を満たさないもの {sum(x.result == calcs.NG for x in res.items)}件）。"
                f"報告書には 〔計算結果：竪壁〕 のような印で表が入ります{tail}")
    if action == "improve":
        res = improve.run(p, draft=not final)
        tail = f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""
        if res.path is None:
            return f"「記録の表に書く」の「コスト縮減・新技術・生産性向上」に、検討したことを1件1行で書いてから、もう一度押してください（当たるものがなかったときは、項目に「なし」）{tail}"
        return f"{res.path.name} を作成しました（[要確認] {res.pending}件）。報告書には 〔コスト縮減〕 〔新技術〕 〔生産性向上〕 の印で同じ表が入ります{tail}"
    if action == "survey":
        res = survey.run(p, draft=not final)
        if res.path is None:
            return "「記録の表に書く」の「現地踏査の記録」に、現地で確かめたことを1件1行で書いてから、もう一度押してください"
        return (f"{res.path.name} を作成しました（記録 {len(res.items)}件、[要確認] {res.pending}件）。報告書の章には 〔現地踏査〕 の印で同じ表と写真が入ります"
                + (f"。確認事項：{'／'.join(res.notes)}" if res.notes else ""))
    if action == "basis":
        res = basis.run(p, draft=not final)
        added = f"一覧（drafts/{basis.LIST_NAME}）に業務台帳の適用基準 {res.added}件を追加しました。" if res.added else ""
        return (f"{res.path.name} を作成しました（{len(res.items)}件、承諾の記録なし {len(res.open_items)}件、"
                f"確認事項 {len(res.notes)}件）。{added}承諾の申請日・承諾日・承諾の記録は一覧を開いて書いてから、もう一度作ってください")
    if action == "loans":
        res = loans.run(p, draft=not final)
        added = f"管理簿（drafts/{loans.LIST_NAME}）に業務台帳の貸与資料 {res.added}件を追加しました。" if res.added else ""
        return (f"{res.path.name} を作成しました（{len(res.loans)}件、返却・消去の記録なし {len(res.open_loans)}件、"
                f"確認事項 {len(res.notes)}件）。{added}受領・返却の記録は管理簿を開いて書いてから、もう一度作ってください")
    if action == "meetings":
        res = meeting_items.run(p, draft=not final)
        added = f"一覧（drafts/{meeting_items.LIST_NAME}）に{res.added}件を追加しました。" if res.added else ""
        return (f"{res.path.name} を作成しました（{len(res.items)}件、未処理 {len(res.open_items)}件、確認事項 {len(res.notes)}件）。{added}"
                "対応状況・対応内容は一覧を開いて技術者が書いてから、もう一度作ってください")
    if action == "photos":
        res = photobook.run(p, draft=not final)
        added = f"写真一覧（photos/{photobook.LIST_NAME}）に{len(res.added)}枚を追加しました。" if res.added else ""
        return (f"{res.path.name} を作成しました（{res.photos}枚、確認事項 {len(res.notes)}件）。{added}"
                + ("説明・撮影場所・撮影日は「写真の説明」の画面で書いてから、もう一度作ってください" if res.notes else ""))
    if action == "check":
        out, issues, findings = check.run(p)
        clash = [f for f in findings if f.kind == "値の食い違い"]
        tail = "記録と本文の値の食い違い " + f"{len(clash)}件（{clash[0].file} {clash[0].line}行目：{clash[0].message}" + ("）。" if len(clash) == 1 else "、ほか）。") if clash else ""
        return (f"{out.name} と 照査チェックリスト.xlsx を作成しました（台帳 {len(issues)}件、書類 {len(findings)}件）。{tail}"
                "チェックリストの照査結果の欄は照査技術者が記入します")
    if action == "docx":
        src = _safe_path(p, path)
        if src.suffix != ".md" or not src.is_file():
            raise ValueError("Wordにする下書き（drafts/*.md）を選んでください")
        name = _safe_name(title.strip() or src.stem)
        led = ledger.load(p)
        from .. import wordstyle
        style = wordstyle.find(p, wordstyle.kind_of(name))
        raw = src.read_text(encoding="utf-8")
        body = review_plan.render(raw, p, led)
        if final:
            review_plan.final_guard(body, raw)
        out = markdown_to_docx(body, p / "output" / f"{name}.docx",
                               ledger=led, title=name, draft=not final, style=style, photos=p)
        return (f"{out.name} を作成しました" + ("（下書き表示なし：技術者確認済み）" if final else "（下書き表示つき）")
                + (f"。書式の見本（{wordstyle.DIR}/{style.name}）の書式で作りました" if style else ""))
    raise ValueError(f"不明な操作です: {action}")


# ---- 光AI用の指示文 ----

def _attachments(p: Path) -> list[str]:
    """指示文に添付できる資料（文字データ）。"""
    out = []
    for pattern in ("drafts/*.md", "drafts/*.txt", "bridge/*.yaml", "bridge/*.yml", "env/*.csv",
                    "input/_text/*.txt", "output/*.md"):
        out += [f.relative_to(p).as_posix() for f in sorted(p.glob(pattern)) if f.is_file()]
    return out


@app.get("/p/{folder}/hikari", response_class=HTMLResponse)
def hikari_page(request: Request, folder: str, doc: str = "plan", attach: str = "", mask: str = "",
                ask: str = "", tpl: str = ""):
    p = _project(request, folder)
    led = ledger.load(p)
    tpls = hikari.templates(p)
    if doc == "fill" and not tpl and tpls:
        tpl = tpls[0]
    tpl_text = ""
    if tpl and doc == "fill":
        if tpl not in tpls:
            raise NotAllowed("選べないひな形です（kenkon outline で作った drafts/ のひな形を選んでください）")
        tpl_text = _safe_path(p, tpl).read_text(encoding="utf-8-sig", errors="replace")
    attach_text, auto_name = "", ""
    if attach:
        if attach not in _attachments(p):
            raise NotAllowed("添付できない資料です")
        attach_text = _safe_path(p, attach).read_text(encoding="utf-8-sig", errors="replace")
    elif tpl_text:
        # 資料を選ばなければ、ひな形の「今回の資料の手がかり」のページ（特記仕様書 p.1 など）を入れる
        auto_name, attach_text = hikari.hint_pages(p, tpl_text)
    masked = mask != "0"
    try:
        prompt, notes = hikari.build_prompt(led.data, doc, masked=masked, request=ask,
                                            attach_name=Path(attach).name if attach else auto_name, attach_text=attach_text,
                                            template_name=tpl if tpl_text else "", template_text=tpl_text,
                                            tables_text=hikari.table_previews(p, tpl_text) if tpl_text else "")
    except ValueError as e:
        raise NotAllowed(str(e))
    title = hikari.DOCS[doc]["title"]
    store.audit(_user(request), "光AI指示文の作成", folder,
                f"{title}／添付: {attach or 'なし'}" + (f"／ひな形: {tpl}" if tpl_text else "")
                + f"／伏せ字: {'あり' if masked else 'なし'}", _ip(request))
    return templates.TemplateResponse(request, "hikari.html", _ctx(
        request, folder=folder, led=led.data, doc=doc, title=title, prompt=prompt, notes=notes, masked=masked,
        attach=attach, ask=ask, docs=hikari.docs_for(led.data.get("業務区分", "")), attachments=_attachments(p),
        templates=tpls, tpl=tpl if doc == "fill" else "",
        save_name=Path(tpl).name if doc == "fill" and tpl_text else
        (hikari.DOCS[doc].get("save_name") or title.split("（")[0] + ".md")))


@app.post("/p/{folder}/hikari/save")
def hikari_save(request: Request, folder: str, csrf: str = Form(""), name: str = Form(...), text: str = Form(...),
                overwrite: str = Form("")):
    _check_csrf(request, csrf)
    p = _project(request, folder)
    name = _safe_name(name.strip())
    if name == "照査項目_追加.yaml":
        pass  # 業務固有の照査項目（照査チェックリストに追加される）
    elif not name.lower().endswith(".md"):
        name += ".md"
    target = _editable(p, f"drafts/{name}")
    if target.exists() and overwrite != "1":
        return _redirect(f"/p/{quote(folder)}", f"drafts/{name} はすでにあります。別の名前にするか「上書きする」にチェックしてください", "err")
    led = ledger.load(p)
    body = hikari.fill_tokens(hikari.strip_fence(text), led)
    lost = hikari.lost_tokens(target.read_text(encoding="utf-8"), body) if target.exists() else []
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(body, encoding="utf-8")
    store.audit(_user(request), "光AIの回答を保存", folder, f"drafts/{name}", _ip(request))
    msg = ("保存しました。「整合チェック・照査チェックリストを作る」を押すと、照査チェックリストに業務固有の項目として入ります"
           if name.endswith(".yaml") else "保存しました（伏せ字は台帳の値に戻しています）。内容を確認し、Wordにしてください")
    if lost:
        msg += (f"。前の下書きにあった表の差し込みの印 {'、'.join(lost)} が回答にありません"
                "（光AIが消した可能性があります。表が要る節に印を書き戻してください）")
    return _redirect(f"/p/{quote(folder)}/edit?path={quote('drafts/' + name)}", msg, "err" if lost else "ok")


@app.get("/standards", response_class=HTMLResponse)
def standards_page(request: Request):
    if not _user(request):
        return _redirect("/login")
    files = [(rel, label) for rel, label in hikari.STANDARD_FILES if (hikari.ROOT / rel).exists()]
    return templates.TemplateResponse(request, "standards.html", _ctx(request, files=files))


@app.get("/standards/articles", response_class=HTMLResponse)
def articles_page(request: Request, kind: str = ""):
    if not _user(request):
        return _redirect("/login")
    kind = kind if kind in ledger.BUSINESS_TYPES else ""
    items = articles.for_kind(articles.load(), kind or None)
    return templates.TemplateResponse(request, "articles.html", _ctx(request, items=items, kind=kind, kinds=ledger.BUSINESS_TYPES,
                                                                       spec=articles.SPEC))


@app.get("/standards/articles.xlsx")
def articles_excel(request: Request, kind: str = ""):
    if not _user(request):
        return _redirect("/login")
    kind = kind if kind in ledger.BUSINESS_TYPES else ""
    buf = io.BytesIO()
    articles.write_excel(articles.for_kind(articles.load(), kind or None), buf, kind or None)
    return Response(buf.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(articles.OUT_NAME)}"})


@app.get("/standards/kinds", response_class=HTMLResponse)
def kinds_page(request: Request, kind: str = ""):
    if not _user(request):
        return _redirect("/login")
    kind = kind if kind in kinds.KINDS else ""
    items = kinds.load(kind or None)
    return templates.TemplateResponse(request, "kinds.html", _ctx(request, items=items, kind=kind, kinds=kinds.KINDS))


@app.get("/standards/kinds.xlsx")
def kinds_excel(request: Request, kind: str = ""):
    if not _user(request):
        return _redirect("/login")
    kind = kind if kind in kinds.KINDS else ""
    buf = io.BytesIO()
    kinds.write_excel(kinds.load(kind or None), buf, kind or None)
    return Response(buf.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(kinds.OUT_NAME)}"})


@app.get("/parts", response_class=HTMLResponse)
def parts_page(request: Request):
    if not _user(request):
        return _redirect("/login")
    return templates.TemplateResponse(request, "parts.html", _ctx(request, parts=list(quantity_parts.PARTS.values())))


@app.get("/standards/file")
def standards_file(request: Request, path: str):
    if not _user(request):
        return _redirect("/login")
    allowed = dict(hikari.STANDARD_FILES)
    if path not in allowed:
        raise NotAllowed("このファイルは配布していません")
    return FileResponse(hikari.ROOT / path, filename=Path(path).name)


# ---- 参考報告書（過去の業務の報告書 PDF・Word・Excel。業務の種類ごとに 1〜2 業務） ----

def _ref_dir(kind: str, name: str) -> Path:
    if kind not in references.KINDS:
        raise NotAllowed("業務の種類が正しくありません")
    if "/" in name or "\\" in name:
        raise NotAllowed(f"名前に / や \\ は使えません: {name}")
    name = _safe_name(name)
    if name.startswith("_"):
        raise NotAllowed(f"名前が使えません: {name}")
    return references.root(store.projects_dir()) / kind / name


@app.get("/references", response_class=HTMLResponse)
def references_page(request: Request):
    if not _user(request):
        return _redirect("/login")
    references.ensure_root(store.projects_dir())
    with _REF_LOCK:
        job = dict(_REF_JOB)
    return templates.TemplateResponse(request, "references.html", _ctx(
        request, refs=references.summary(store.projects_dir()), kinds=references.KINDS, job=job))


@app.post("/references/new")
def references_new(request: Request, csrf: str = Form(""), kind: str = Form(...), name: str = Form(...)):
    _check_csrf(request, csrf)
    me = _admin(request)
    d = _ref_dir(kind, name.strip())
    if d.exists():
        return _redirect("/references", f"{kind}／{d.name} はもうあります", "err")
    d.mkdir(parents=True)
    store.audit(me, "参考報告書の追加", detail=f"{kind}/{d.name}", ip=_ip(request))
    return _redirect("/references", f"{kind}／{d.name} を作りました。報告書・業務計画書（PDF・Word・Excel）をアップロードしてください")


@app.post("/references/upload")
async def references_upload(request: Request, csrf: str = Form(""), kind: str = Form(...), name: str = Form(...),
                            files: list[UploadFile] = File(...)):
    _check_csrf(request, csrf)
    me = _admin(request)
    d = _ref_dir(kind, name)
    if not d.is_dir():
        raise NotAllowed("参考報告書が見つかりません")
    saved = []
    for up in files:
        if not up.filename:
            continue
        fname = _safe_name(up.filename)
        if not fname.lower().endswith(pdftext.SUFFIXES):
            raise NotAllowed(f"{fname}: PDF・Word（.docx）・Excel（.xlsx）だけをアップロードできます（.doc・.xls は保存し直す）")
        dest = d / fname
        tmp = d / f".upload-{secrets.token_hex(6)}"
        size = 0
        try:
            with tmp.open("wb") as f:
                while chunk := await up.read(1024 * 1024):
                    size += len(chunk)
                    if size > MAX_REF_UPLOAD:
                        raise NotAllowed(f"{fname}: 1ファイル{MAX_REF_UPLOAD // 1024 // 1024}MBまでです。"
                                         "「報告書_1.pdf」「報告書_2.pdf」…と分けて入れると、読み込むときに順につなぎます")
                    f.write(chunk)
            os.replace(tmp, dest)
        finally:
            tmp.unlink(missing_ok=True)
        saved.append(fname)
    store.audit(me, "参考報告書のアップロード", detail=f"{kind}/{d.name}: {', '.join(saved)}", ip=_ip(request))
    return _redirect("/references", f"{len(saved)}件をアップロードしました。「読み込む」を押してください")


@app.post("/references/delete")
def references_delete(request: Request, csrf: str = Form(""), kind: str = Form(...), name: str = Form(...),
                      file: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    d = _ref_dir(kind, name)
    if not d.is_dir():
        raise NotAllowed("参考報告書が見つかりません")
    if file:
        target = d / _safe_name(file)
        if not target.is_file() or not target.name.lower().endswith(pdftext.SUFFIXES):
            raise NotAllowed("ファイルが見つかりません")
        target.unlink()
        done = f"{kind}／{d.name} の {target.name} を削除しました"
    else:
        shutil.rmtree(d)
        done = f"参考報告書 {kind}／{d.name} を削除しました"
    store.audit(me, "参考報告書の削除", detail=f"{kind}/{d.name}" + (f": {file}" if file else ""), ip=_ip(request))
    return _redirect("/references", done)


# 参考報告書の読み込み（数百ページの PDF は数分かかるので裏で動かし、画面には進み具合と結果を出す）
_REF_JOB: dict = {"running": False}
_REF_LOCK = threading.Lock()


def _ref_job(me: str, ip: str, force: bool) -> None:
    from datetime import datetime
    try:
        res = references.prepare(store.projects_dir(), force=force)
        made = [f"{r.kind}／{r.name}" for r in res.refs if r.words_created]
        msg = f"参考報告書 {len(res.refs)}業務を読み込みました（確認事項 {len(res.notes)}件）" + (
            f"。写さない言葉の候補を作りました（{'、'.join(made)}）。見直してください" if made else "")
        level, notes = ("warn" if res.notes else "ok"), res.notes
        store.audit(me, "参考報告書の読み込み", detail=f"{len(res.refs)}業務", ip=ip)
    except Exception as e:  # noqa: BLE001
        msg, level, notes = f"読み込みでエラーが起きました：{type(e).__name__}: {e}", "err", []
    with _REF_LOCK:
        _REF_JOB.update(running=False, done=datetime.now().strftime("%m/%d %H:%M"), msg=msg, level=level, notes=notes)


@app.post("/references/run")
def references_run(request: Request, csrf: str = Form(""), force: str = Form("")):
    from datetime import datetime
    _check_csrf(request, csrf)
    me = _admin(request)
    with _REF_LOCK:
        if _REF_JOB.get("running"):
            return _redirect("/references", f"読み込み中です（{_REF_JOB.get('started')} に開始）。終わるまでお待ちください", "warn")
        _REF_JOB.clear()
        _REF_JOB.update(running=True, started=datetime.now().strftime("%m/%d %H:%M"))
    threading.Thread(target=_ref_job, args=(me, _ip(request), bool(force)), daemon=True).start()
    return _redirect("/references", "読み込みを始めました。数百ページの報告書は数分かかります。このページは終わると結果を表示します", "ok")


@app.get("/references/words", response_class=HTMLResponse)
def references_words(request: Request, kind: str, name: str):
    _admin(request)
    d = _ref_dir(kind, name)
    path = d / references.WORDS_NAME
    if not d.is_dir():
        raise NotAllowed("参考報告書が見つかりません")
    text = path.read_text(encoding="utf-8-sig") if path.exists() else ""
    words = references.read_words(path)
    ctx = references.word_contexts(d, words)
    roster = {re.sub(r"\s+", "", a) for a in references.allowed_words(store.projects_dir())}
    rows = [{"word": w, "count": ctx.get(w, {}).get("count", 0), "contexts": ctx.get(w, {}).get("contexts", []),
             "allowed": re.sub(r"\s+", "", w) in roster} for w in words]
    people = references.person_like(d, words, references.allowed_words(store.projects_dir()))
    return templates.TemplateResponse(request, "reference_words.html", _ctx(request, kind=kind, name=d.name, text=text,
                                                                            review=references.review_status(d), rows=rows,
                                                                            people=people))


@app.post("/references/words/people")
def references_words_people(request: Request, csrf: str = Form(""), kind: str = Form(...), name: str = Form(...),
                            to: str = Form(""), words: list[str] = Form([])):
    """見直しの画面の「氏名らしい言葉」を、写さない言葉か写してよい言葉に足す。"""
    _check_csrf(request, csrf)
    me = _admin(request)
    d = _ref_dir(kind, name)
    if not d.is_dir():
        raise NotAllowed("参考報告書が見つかりません")
    words = [w.strip() for w in words if w.strip()]
    back = f"/references/words?kind={quote(kind)}&name={quote(d.name)}"
    if not words:
        return _redirect(back, "足す言葉を選んでください", "err")
    if to == "allowed":
        added, _ = references.add_allowed(store.projects_dir(), words)
        store.audit(me, "写してよい言葉の編集", detail="、".join(added), ip=_ip(request))
        return _redirect(back, f"写してよい言葉に {len(added)}語を足しました（{'、'.join(added)}）")
    path = d / references.WORDS_NAME
    have = {re.sub(r"\s+", "", w) for w in references.read_words(path)}
    new = [w for w in words if re.sub(r"\s+", "", w) not in have]
    text = path.read_text(encoding="utf-8-sig") if path.exists() else ""
    path.write_text(text.rstrip("\n") + ("\n" if text.strip() else "") + "\n".join(new) + "\n", encoding="utf-8-sig")
    store.audit(me, "写さない言葉の編集", detail=f"{kind}/{d.name}: {'、'.join(new)}", ip=_ip(request))
    return _redirect(back, f"写さない言葉に {len(new)}語を足しました（{'、'.join(new)}）")


@app.post("/references/words")
def references_words_save(request: Request, csrf: str = Form(""), kind: str = Form(...), name: str = Form(...),
                          text: str = Form(""), reviewed: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    d = _ref_dir(kind, name)
    if not d.is_dir():
        raise NotAllowed("参考報告書が見つかりません")
    (d / references.WORDS_NAME).write_text(text.replace("\r\n", "\n").strip("\n") + "\n", encoding="utf-8-sig")
    store.audit(me, "写さない言葉の編集", detail=f"{kind}/{d.name}", ip=_ip(request))
    if reviewed:
        who = str(store.load_users().get(me, {}).get("表示名") or me)
        references.mark_reviewed(d, who)
        store.audit(me, "写さない言葉の見直し", detail=f"{kind}/{d.name}", ip=_ip(request))
        return _redirect("/references", f"{kind}／{d.name} の写さない言葉を保存し、見直し済みにしました")
    return _redirect("/references", f"{kind}／{d.name} の写さない言葉を保存しました")


@app.get("/references/allowed", response_class=HTMLResponse)
def references_allowed(request: Request):
    _admin(request)
    path = references.ensure_root(store.projects_dir()) / references.ALLOWED_NAME
    text = path.read_text(encoding="utf-8-sig") if path.exists() else references._ALLOWED_HEAD
    return templates.TemplateResponse(request, "reference_allowed.html", _ctx(request, text=text))


@app.post("/references/allowed")
def references_allowed_save(request: Request, csrf: str = Form(""), text: str = Form(""), drop: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    path = references.ensure_root(store.projects_dir()) / references.ALLOWED_NAME
    path.write_text(text.replace("\r\n", "\n").strip("\n") + "\n", encoding="utf-8-sig")
    store.audit(me, "写してよい言葉の編集", ip=_ip(request))
    msg = "写してよい言葉を保存しました"
    if drop:
        gone = references.drop_allowed(store.projects_dir(), references.read_words(path))
        if gone:
            msg += "。写さない言葉から消した言葉：" + "／".join(f"{k}：{'、'.join(ws)}" for k, ws in gone.items())
    return _redirect("/references", msg)


# ---- 管理者 ----

def _admin(request: Request) -> str:
    username = _user(request)
    if not username:
        raise NotAllowed("ログインしてください")
    if not store.load_users().get(username, {}).get("管理者"):
        raise NotAllowed("管理者のみの操作です")
    return username


@app.post("/p/{folder}/members")
def set_members(request: Request, folder: str, csrf: str = Form(""), members: list[str] = Form([])):
    _check_csrf(request, csrf)
    admin = _admin(request)
    p = _project(request, folder)
    try:
        store.set_members(p, members)
    except ValueError as e:
        return _redirect(f"/p/{quote(folder)}", str(e), "err")
    store.audit(admin, "担当者の変更", folder, ", ".join(members), _ip(request))
    return _redirect(f"/p/{quote(folder)}", "担当者を変更しました")


@app.get("/admin/users", response_class=HTMLResponse)
def users_page(request: Request):
    _admin(request)
    users = store.load_users()
    return templates.TemplateResponse(request, "users.html", _ctx(request, users=users))


@app.post("/admin/users")
def users_add(request: Request, csrf: str = Form(""), username: str = Form(...), display: str = Form(""),
              password: str = Form(...), admin: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    try:
        store.add_user(username.strip(), display.strip(), password, admin == "1")
    except ValueError as e:
        return _redirect("/admin/users", str(e), "err")
    store.audit(me, "利用者の追加", detail=username, ip=_ip(request))
    return _redirect("/admin/users", f"{username} を追加しました")


@app.post("/admin/users/{username}")
def users_update(request: Request, username: str, csrf: str = Form(""), password: str = Form(""), active: str = Form("")):
    _check_csrf(request, csrf)
    me = _admin(request)
    try:
        if password:
            store.set_password(username, password)
            store.audit(me, "パスワード再設定", detail=username, ip=_ip(request))
        if active in ("0", "1"):
            if username == me and active == "0":
                raise ValueError("自分自身は無効にできません")
            store.set_active(username, active == "1")
            store.audit(me, "利用者の有効・無効", detail=f"{username}: {active}", ip=_ip(request))
    except ValueError as e:
        return _redirect("/admin/users", str(e), "err")
    return _redirect("/admin/users", "変更しました")


@app.get("/admin/audit", response_class=HTMLResponse)
def audit_page(request: Request):
    _admin(request)
    return templates.TemplateResponse(request, "audit.html", _ctx(request, rows=store.read_audit(1000)))


@app.get("/healthz")
def healthz():
    return Response("ok", media_type="text/plain")
