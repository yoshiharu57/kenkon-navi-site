"""サーバーのデータ保存場所、利用者、業務ごとの閲覧権限、操作記録。

保存場所は環境変数 KENKON_DATA_DIR（例：D:\\kenkon-data）。既定はリポジトリ直下の server-data/。
- projects/            業務フォルダ（kenkon new と同じ構成）
- users.json           利用者（パスワードはPBKDF2でハッシュ化して保存）
- secret.key           ログインの署名鍵（自動生成。外に出さない）
- audit.log            操作記録（1行1件のJSON）

栃木県業務委託共通仕様書 第1130条第3項（貸与情報等は業務計画書の業務組織計画に記載される者以外には
秘密とする）に合わせ、業務フォルダは登録された担当者（members）と管理者だけが開ける。
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import threading
import time
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent
MEMBERS_FILE = ".members.json"
_USERNAME = re.compile(r"^[A-Za-z0-9._-]{2,32}$")
_lock = threading.Lock()


def data_dir() -> Path:
    d = Path(os.environ.get("KENKON_DATA_DIR") or ROOT / "server-data")
    (d / "projects").mkdir(parents=True, exist_ok=True)
    return d


def projects_dir() -> Path:
    return data_dir() / "projects"


# ---- 署名鍵 ----

def secret_key() -> bytes:
    path = data_dir() / "secret.key"
    with _lock:
        if not path.exists():
            path.write_bytes(secrets.token_bytes(32))
            try:
                os.chmod(path, 0o600)
            except OSError:
                pass
    return path.read_bytes()


# ---- 利用者 ----

def _users_path() -> Path:
    return data_dir() / "users.json"


def load_users() -> dict:
    p = _users_path()
    if not p.exists():
        return {}
    return json.loads(p.read_text(encoding="utf-8"))


def _save_users(users: dict) -> None:
    p = _users_path()
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(users, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(p)


def hash_password(password: str, salt: bytes | None = None, iterations: int = 310_000) -> str:
    salt = salt or secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iterations)
    return f"pbkdf2_sha256${iterations}${base64.b64encode(salt).decode()}${base64.b64encode(dk).decode()}"


def verify_password(password: str, stored: str) -> bool:
    try:
        algo, it, salt, dk = stored.split("$")
        if algo != "pbkdf2_sha256":
            return False
        calc = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), base64.b64decode(salt), int(it))
        return hmac.compare_digest(calc, base64.b64decode(dk))
    except (ValueError, TypeError):
        return False


def check_password_rule(password: str) -> str | None:
    if len(password) < 10:
        return "パスワードは10文字以上にしてください"
    return None


def add_user(username: str, display: str, password: str, admin: bool = False) -> None:
    if not _USERNAME.match(username):
        raise ValueError("ログイン名は半角英数字と . _ - の2〜32文字にしてください")
    err = check_password_rule(password)
    if err:
        raise ValueError(err)
    with _lock:
        users = load_users()
        if username in users:
            raise ValueError(f"ログイン名「{username}」はすでに使われています")
        users[username] = {"表示名": display or username, "password": hash_password(password),
                           "管理者": bool(admin), "有効": True, "作成日": datetime.now().isoformat(timespec="seconds")}
        _save_users(users)


def set_password(username: str, password: str) -> None:
    err = check_password_rule(password)
    if err:
        raise ValueError(err)
    with _lock:
        users = load_users()
        if username not in users:
            raise ValueError("利用者が見つかりません")
        users[username]["password"] = hash_password(password)
        _save_users(users)


def set_active(username: str, active: bool) -> None:
    with _lock:
        users = load_users()
        if username not in users:
            raise ValueError("利用者が見つかりません")
        users[username]["有効"] = bool(active)
        _save_users(users)


def authenticate(username: str, password: str) -> dict | None:
    user = load_users().get(username)
    if not user or not user.get("有効", True):
        # 存在しない利用者でも同程度の時間をかけ、利用者の有無を推測されにくくする
        verify_password(password, hash_password("dummy-password", iterations=310_000))
        return None
    return user if verify_password(password, user["password"]) else None


# ---- ログインの署名付きトークン ----

SESSION_HOURS = 10


LOCK_FAILURES = 5          # この回数続けて間違えると
LOCK_MINUTES = 15          # この時間ログインできなくする
_failures: dict[str, list[float]] = {}


def _recent(key: str) -> list[float]:
    now = time.time()
    times = [t for t in _failures.get(key, []) if now - t < LOCK_MINUTES * 60]
    _failures[key] = times
    return times


def _keys(username: str, ip: str) -> list[str]:
    keys = [f"u:{username.lower()}"]
    # IIS などの中継（リバースプロキシ）経由では全員が同じアドレスに見えるため、端末ごとには数えない
    if ip and ip not in ("127.0.0.1", "::1", "localhost"):
        keys.append(f"ip:{ip}")
    return keys


def login_locked(username: str, ip: str) -> bool:
    """同じログイン名、または同じ端末から続けて間違えたときは、しばらくログインさせない（総当たり対策）。"""
    with _lock:
        return any(len(_recent(k)) >= LOCK_FAILURES for k in _keys(username, ip))


def login_failed(username: str, ip: str) -> None:
    with _lock:
        for k in _keys(username, ip):
            _failures[k] = _recent(k) + [time.time()]


def login_succeeded(username: str, ip: str) -> None:
    with _lock:
        for k in _keys(username, ip):
            _failures.pop(k, None)


def _pw_tag(user: dict) -> str:
    """パスワードを変えると、それまでのログインが無効になるようにする印。"""
    return hashlib.sha256(str(user.get("password", "")).encode()).hexdigest()[:12]


def make_session(username: str) -> str:
    user = load_users().get(username) or {}
    payload = f"{username}|{int(time.time()) + SESSION_HOURS * 3600}|{_pw_tag(user)}"
    sig = hmac.new(secret_key(), payload.encode(), hashlib.sha256).hexdigest()
    return base64.urlsafe_b64encode(f"{payload}|{sig}".encode()).decode()


def read_session(token: str | None) -> str | None:
    if not token:
        return None
    try:
        raw = base64.urlsafe_b64decode(token.encode()).decode()
        username, exp, tag, sig = raw.split("|")
    except (ValueError, UnicodeDecodeError):
        return None
    expect = hmac.new(secret_key(), f"{username}|{exp}|{tag}".encode(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig.encode("utf-8", "replace"), expect.encode()) or int(exp) < time.time():
        return None
    user = load_users().get(username)
    if not user or not user.get("有効", True) or not hmac.compare_digest(tag.encode(), _pw_tag(user).encode()):
        return None
    return username


def csrf_token(session: str) -> str:
    return hmac.new(secret_key(), f"csrf|{session}".encode(), hashlib.sha256).hexdigest()


# ---- 業務ごとの閲覧権限 ----

def members(project: Path) -> list[str]:
    p = project / MEMBERS_FILE
    if not p.exists():
        return []
    try:
        return [str(x) for x in json.loads(p.read_text(encoding="utf-8")).get("members", [])]
    except (ValueError, AttributeError, TypeError):      # こわれていたら、だれも担当者でないとみなす（管理者が登録し直す）
        return []


def set_members(project: Path, names: list[str]) -> None:
    users = load_users()
    unknown = [n for n in names if n not in users]
    if unknown:
        raise ValueError(f"登録されていないログイン名です: {', '.join(unknown)}")
    path = project / MEMBERS_FILE
    tmp = path.with_name(f"{MEMBERS_FILE}.{secrets.token_hex(4)}.tmp")         # 書いている途中のものを、ほかの画面が読まないように
    tmp.write_text(json.dumps({"members": sorted(set(names))}, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)


def can_access(username: str, project: Path) -> bool:
    user = load_users().get(username) or {}
    return bool(user.get("管理者")) or username in members(project)


# ---- 操作記録 ----

def audit(user: str, action: str, project: str = "", detail: str = "", ip: str = "") -> None:
    rec = {"日時": datetime.now().isoformat(timespec="seconds"), "利用者": user, "操作": action,
           "業務": project, "内容": detail, "接続元": ip}
    with _lock, (data_dir() / "audit.log").open("a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")


def read_audit(limit: int = 300, project: str | None = None) -> list[dict]:
    p = data_dir() / "audit.log"
    if not p.exists():
        return []
    rows = []
    for line in p.read_text(encoding="utf-8", errors="replace").split("\n"):
        try:
            rows.append(json.loads(line))
        except ValueError:                    # 空の行・電源が落ちたときなどの書きかけの行
            continue
    if project:
        rows = [r for r in rows if r.get("業務") == project]
    return rows[-limit:][::-1]
