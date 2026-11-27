#!/usr/bin/env python3
"""
auth.py
Authentication, CSRF synchronizer token, and multi-worker SQLite rate limiting
for daijo-ceisa-matcher.
"""

import contextlib
import getpass
import hmac
import os
import secrets
import sqlite3
import sys
import time
from functools import wraps
from flask import jsonify, redirect, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

MIN_PASSWORD_LENGTH = 12
# Dummy scrypt hash used to keep credential verification timing uniform on invalid usernames
_DUMMY_SCRYPT_HASH = generate_password_hash("dummy-timing-normalization-secret", method="scrypt")


def hash_password(password: str) -> str:
    """Hash a plaintext password using Werkzeug's scrypt with a unique random salt."""
    if not password or len(password) < MIN_PASSWORD_LENGTH:
        raise ValueError(f"Password must be at least {MIN_PASSWORD_LENGTH} characters long.")
    return generate_password_hash(password, method="scrypt")


def verify_credentials(username: str, password: str, expected_user: str, expected_hash: str) -> bool:
    """Verify username and scrypt password hash in constant-time-safe fashion."""
    if not username or not password or not expected_user or not expected_hash:
        check_password_hash(_DUMMY_SCRYPT_HASH, password or "")
        return False
    user_ok = hmac.compare_digest(username.encode("utf-8"), expected_user.encode("utf-8"))
    # Always run scrypt check regardless of username match to avoid user enumeration timing leaks
    pw_ok = check_password_hash(expected_hash if user_ok else _DUMMY_SCRYPT_HASH, password)
    return user_ok and pw_ok


def ensure_csrf_token() -> str:
    """Return the active session's CSRF token, creating one if absent."""
    token = session.get("csrf_token")
    if not isinstance(token, str) or len(token) < 32:
        token = secrets.token_urlsafe(32)
        session["csrf_token"] = token
    return token


def validate_csrf_token() -> bool:
    """Validate incoming CSRF token from header or form body against session token."""
    expected = session.get("csrf_token")
    provided = request.headers.get("X-CSRF-Token") or request.form.get("csrf_token")
    if not isinstance(expected, str) or not isinstance(provided, str) or not expected or not provided:
        return False
    return hmac.compare_digest(expected.encode("utf-8"), provided.encode("utf-8"))


def login_required(view_func):
    """Require an authenticated session; return 401 JSON for API endpoints or redirect to /login."""
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if not session.get("authenticated") or not session.get("user"):
            if request.path.startswith("/api/"):
                return jsonify({"error": "Sesi tidak valid atau telah berakhir. Silakan login kembali."}), 401
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)

    return wrapped


def csrf_required(view_func):
    """Enforce CSRF synchronizer token validation on state-changing POST routes."""
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if not validate_csrf_token():
            if request.path.startswith("/api/"):
                return jsonify({"error": "Token keamanan (CSRF) tidak valid. Muat ulang halaman dan coba lagi."}), 403
            return jsonify({"error": "Permintaan ditolak (CSRF token tidak valid)."}), 403
        return view_func(*args, **kwargs)

    return wrapped


class RateLimiter:
    """Multi-worker SQLite fixed-window rate limiter using parameterized queries."""

    def __init__(self, db_path: str):
        self.db_path = db_path
        os.makedirs(os.path.dirname(db_path), exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=5.0, isolation_level=None)
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        return conn

    def _init_db(self) -> None:
        with contextlib.closing(self._connect()) as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS rate_limits (
                    bucket_key TEXT PRIMARY KEY,
                    window_start REAL NOT NULL,
                    count INTEGER NOT NULL
                )
                """
            )
        try:
            os.chmod(self.db_path, 0o600)
        except OSError:
            pass

    def check_and_increment(self, bucket_key: str, limit: int, window_seconds: int) -> tuple[bool, int]:
        """
        Check whether bucket_key is under limit in the current window and increment atomically.
        Returns (allowed, retry_after_seconds).
        """
        now = time.time()
        with contextlib.closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")
            try:
                # Opportunistically clean expired entries older than 24h
                conn.execute("DELETE FROM rate_limits WHERE window_start < ?", (now - 86400.0,))
                row = conn.execute(
                    "SELECT window_start, count FROM rate_limits WHERE bucket_key = ?",
                    (bucket_key,),
                ).fetchone()

                if row is None or (now - row[0]) >= window_seconds:
                    conn.execute(
                        """
                        INSERT INTO rate_limits (bucket_key, window_start, count)
                        VALUES (?, ?, 1)
                        ON CONFLICT(bucket_key) DO UPDATE SET window_start = excluded.window_start, count = 1
                        """,
                        (bucket_key, now),
                    )
                    conn.execute("COMMIT")
                    return True, 0

                window_start, count = row
                if count >= limit:
                    retry_after = max(1, int(window_seconds - (now - window_start)))
                    conn.execute("COMMIT")
                    return False, retry_after

                conn.execute(
                    "UPDATE rate_limits SET count = count + 1 WHERE bucket_key = ?",
                    (bucket_key,),
                )
                conn.execute("COMMIT")
                return True, 0
            except Exception:
                conn.execute("ROLLBACK")
                raise


def _cli_main() -> int:
    if len(sys.argv) >= 2 and sys.argv[1] == "hash-password":
        pw = getpass.getpass("Enter operator password (min 12 chars): ")
        confirm = getpass.getpass("Confirm password: ")
        if pw != confirm:
            print("Passwords do not match.", file=sys.stderr)
            return 1
        try:
            print(hash_password(pw))
            return 0
        except ValueError as exc:
            print(f"Error: {exc}", file=sys.stderr)
            return 1
    print("Usage: python3 auth.py hash-password", file=sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(_cli_main())
