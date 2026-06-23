#!/usr/bin/env python3
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import sqlite3
import time
from http import cookies
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parent
DB_PATH = ROOT / "fitness.db"
SESSION_COOKIE = "fitness_session"
SESSION_SECONDS = 60 * 60 * 24 * 30
MAX_BODY_BYTES = 250_000
EMAIL_RE = re.compile(r"^[^\s@]+@[^\s@]+\.[^\s@]+$")


def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db() -> None:
    with db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              name TEXT NOT NULL DEFAULT '',
              email TEXT NOT NULL UNIQUE COLLATE NOCASE,
              password_hash TEXT NOT NULL,
              password_salt TEXT NOT NULL,
              created_at INTEGER NOT NULL
            )
            """
        )
        columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(users)").fetchall()
        }
        if "name" not in columns:
            conn.execute("ALTER TABLE users ADD COLUMN name TEXT NOT NULL DEFAULT ''")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sessions (
              token TEXT PRIMARY KEY,
              user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
              created_at INTEGER NOT NULL,
              expires_at INTEGER NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS user_state (
              user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
              state_json TEXT NOT NULL,
              updated_at INTEGER NOT NULL
            )
            """
        )


def hash_password(password: str, salt: bytes | None = None) -> tuple[str, str]:
    if salt is None:
        salt = os.urandom(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 210_000)
    return (
        base64.b64encode(digest).decode("ascii"),
        base64.b64encode(salt).decode("ascii"),
    )


def verify_password(password: str, expected_hash: str, salt_b64: str) -> bool:
    salt = base64.b64decode(salt_b64.encode("ascii"))
    actual_hash, _ = hash_password(password, salt)
    return hmac.compare_digest(actual_hash, expected_hash)


def now() -> int:
    return int(time.time())


class FitnessHandler(SimpleHTTPRequestHandler):
    server_version = "KalorienDnevnik/1.0"

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def end_headers(self) -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_GET(self) -> None:
        if self.path == "/api/me":
            user = self.current_user()
            if not user:
                self.send_json({"authenticated": False}, 401)
                return
            self.send_json({
                "authenticated": True,
                "email": user["email"],
                "name": user["name"] or user["email"],
            })
            return
        if self.path == "/api/state":
            user = self.require_user()
            if not user:
                return
            with db() as conn:
                row = conn.execute(
                    "SELECT state_json FROM user_state WHERE user_id = ?",
                    (user["id"],),
                ).fetchone()
            self.send_json(json.loads(row["state_json"]) if row else {})
            return
        super().do_GET()

    def do_POST(self) -> None:
        if self.path == "/api/register":
            self.register()
            return
        if self.path == "/api/login":
            self.login()
            return
        if self.path == "/api/logout":
            self.logout()
            return
        if self.path == "/api/state":
            self.save_state()
            return
        self.send_json({"error": "Непознат API адрес."}, 404)

    def register(self) -> None:
        data = self.read_json()
        if data is None:
            return

        email = str(data.get("email", "")).strip().lower()
        name = clean_name(str(data.get("name", "")))
        password = str(data.get("password", ""))
        error = validate_credentials(email, password)
        if error:
            self.send_json({"error": error}, 400)
            return
        if not name:
            self.send_json({"error": "Въведи име."}, 400)
            return

        password_hash, password_salt = hash_password(password)
        try:
            with db() as conn:
                cur = conn.execute(
                    """
                    INSERT INTO users (name, email, password_hash, password_salt, created_at)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (name, email, password_hash, password_salt, now()),
                )
                user_id = cur.lastrowid
        except sqlite3.IntegrityError:
            self.send_json({"error": "Вече има акаунт с този имейл."}, 409)
            return

        self.create_session(user_id)
        self.send_json({"ok": True, "email": email, "name": name}, 201)

    def login(self) -> None:
        data = self.read_json()
        if data is None:
            return

        email = str(data.get("email", "")).strip().lower()
        password = str(data.get("password", ""))
        if not email or not password:
            self.send_json({"error": "Въведи имейл и парола."}, 400)
            return

        with db() as conn:
            user = conn.execute(
                "SELECT * FROM users WHERE email = ?",
                (email,),
            ).fetchone()

        if not user or not verify_password(password, user["password_hash"], user["password_salt"]):
            self.send_json({"error": "Грешен имейл или парола."}, 401)
            return

        self.create_session(user["id"])
        self.send_json({"ok": True, "email": user["email"], "name": user["name"] or user["email"]})

    def logout(self) -> None:
        token = self.session_token()
        if token:
            with db() as conn:
                conn.execute("DELETE FROM sessions WHERE token = ?", (token,))
        expired = f"{SESSION_COOKIE}=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax"
        self.send_response(200)
        self.send_header("Set-Cookie", expired)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.end_headers()
        self.wfile.write(json.dumps({"ok": True}).encode("utf-8"))

    def save_state(self) -> None:
        user = self.require_user()
        if not user:
            return
        data = self.read_json()
        if data is None:
            return

        try:
            state_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
        except (TypeError, ValueError):
            self.send_json({"error": "Невалидни данни."}, 400)
            return
        if len(state_json.encode("utf-8")) > MAX_BODY_BYTES:
            self.send_json({"error": "Данните са твърде големи."}, 413)
            return

        with db() as conn:
            conn.execute(
                """
                INSERT INTO user_state (user_id, state_json, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(user_id) DO UPDATE SET
                  state_json = excluded.state_json,
                  updated_at = excluded.updated_at
                """,
                (user["id"], state_json, now()),
            )
        self.send_json({"ok": True})

    def create_session(self, user_id: int) -> None:
        token = secrets.token_urlsafe(32)
        with db() as conn:
            conn.execute("DELETE FROM sessions WHERE expires_at < ?", (now(),))
            conn.execute(
                """
                INSERT INTO sessions (token, user_id, created_at, expires_at)
                VALUES (?, ?, ?, ?)
                """,
                (token, user_id, now(), now() + SESSION_SECONDS),
            )
        cookie = (
            f"{SESSION_COOKIE}={token}; Path=/; Max-Age={SESSION_SECONDS}; "
            "HttpOnly; SameSite=Lax"
        )
        self._pending_cookie = cookie

    def current_user(self) -> sqlite3.Row | None:
        token = self.session_token()
        if not token:
            return None
        with db() as conn:
            row = conn.execute(
                """
                SELECT users.id, users.email, users.name
                FROM sessions
                JOIN users ON users.id = sessions.user_id
                WHERE sessions.token = ? AND sessions.expires_at > ?
                """,
                (token, now()),
            ).fetchone()
        return row

    def require_user(self) -> sqlite3.Row | None:
        user = self.current_user()
        if not user:
            self.send_json({"error": "Нужен е вход в акаунт."}, 401)
            return None
        return user

    def session_token(self) -> str | None:
        raw = self.headers.get("Cookie", "")
        jar = cookies.SimpleCookie()
        try:
            jar.load(raw)
        except cookies.CookieError:
            return None
        morsel = jar.get(SESSION_COOKIE)
        return morsel.value if morsel else None

    def read_json(self) -> dict[str, Any] | None:
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self.send_json({"error": "Невалидна заявка."}, 400)
            return None
        if length <= 0 or length > MAX_BODY_BYTES:
            self.send_json({"error": "Невалиден размер на заявката."}, 413)
            return None
        try:
            payload = self.rfile.read(length).decode("utf-8")
            data = json.loads(payload)
        except (UnicodeDecodeError, json.JSONDecodeError):
            self.send_json({"error": "Очаква се JSON."}, 400)
            return None
        if not isinstance(data, dict):
            self.send_json({"error": "Очаква се JSON обект."}, 400)
            return None
        return data

    def send_json(self, payload: dict[str, Any], status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        pending_cookie = getattr(self, "_pending_cookie", None)
        if pending_cookie:
            self.send_header("Set-Cookie", pending_cookie)
            delattr(self, "_pending_cookie")
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def validate_credentials(email: str, password: str) -> str | None:
    if not EMAIL_RE.match(email):
        return "Въведи валиден имейл."
    if len(password) < 6:
        return "Паролата трябва да е поне 6 символа."
    if len(password) > 200:
        return "Паролата е твърде дълга."
    return None


def clean_name(name: str) -> str:
    return " ".join(name.strip().split())[:80]


def main() -> None:
    init_db()
    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("127.0.0.1", port), FitnessHandler)
    print(f"Kalorien Dnevnik running at http://localhost:{port}/")
    print(f"SQLite database: {DB_PATH}")
    server.serve_forever()


if __name__ == "__main__":
    main()
