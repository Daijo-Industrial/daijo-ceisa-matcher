#!/usr/bin/env python3
"""
app.py
Aplikasi Web Flask Rekonsiliasi Dokumen Pabean CEISA vs IT Inventory.
Production-ready dengan autentikasi sesi (scrypt), proteksi CSRF, rate limiting,
validasi magic-byte file upload, CSP ketat, dan isolasi job per-user (UUID).
"""

import hmac
import json
import logging
import os
import re
import shutil
import tempfile
import time
import uuid
from datetime import timedelta
from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename

from auth import (
    RateLimiter,
    csrf_required,
    ensure_csrf_token,
    login_required,
    validate_csrf_token,
    verify_credentials,
)
from reconcile_engine import (
    export_reconciliation_xlsx,
    run_reconciliation,
)

logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s] %(levelname)s in %(module)s: %(message)s",
)
logger = logging.getLogger(__name__)

CEISA_EXTENSIONS = {".xlsx"}
IT_EXTENSIONS = {".xls"}
XLSX_MAGIC = b"PK\x03\x04"
XLS_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
UUID_PATTERN = re.compile(r"^[a-f0-9]{32}$")


def _load_dotenv_file(env_path: str | None = None) -> None:
    """Load simple KEY=VALUE lines from local .env file without overriding existing env vars."""
    path = env_path or os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if not os.path.isfile(path):
        return
    try:
        with open(path, "r", encoding="utf-8") as f:
            for raw_line in f:
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, val = line.split("=", 1)
                key = key.strip()
                val = val.strip()
                if len(val) >= 2 and val[0] == val[-1] and val[0] in ('"', "'"):
                    val = val[1:-1]
                if key:
                    os.environ.setdefault(key, val)
    except OSError as exc:
        logger.warning(f"Gagal membaca file .env: {exc}")


def _parse_bool(val: str | None, default: bool = False) -> bool:
    if val is None:
        return default
    return val.strip().lower() in ("1", "true", "yes", "on")


def _is_within_dir(base_dir: str, target_path: str) -> bool:
    """Strictly verify target_path resolves inside base_dir (prevents partial-prefix bypass)."""
    base_real = os.path.realpath(base_dir)
    target_real = os.path.realpath(target_path)
    return target_real.startswith(base_real + os.sep)


def is_allowed_file(filename: str, allowed_extensions: set[str]) -> bool:
    """Validasi ekstensi file yang diizinkan."""
    _, ext = os.path.splitext(filename.lower())
    return ext in allowed_extensions


def _has_valid_magic_bytes(file_storage, expected_magic: bytes) -> bool:
    """Inspect leading bytes of an uploaded FileStorage stream and rewind cursor."""
    stream = file_storage.stream
    pos = stream.tell()
    try:
        header = stream.read(len(expected_magic))
        return header == expected_magic
    finally:
        stream.seek(pos)


def save_uploaded_files(
    files,
    prefix: str,
    allowed_extensions: set[str],
    expected_magic: bytes,
    upload_dir: str,
) -> tuple[list[str], list[str], list[str]]:
    """
    Validate extension and file magic bytes, then save safely into upload_dir.
    Returns (saved_paths, invalid_extension_names, invalid_content_names).
    """
    saved_paths = []
    invalid_ext = []
    invalid_content = []
    for idx, file in enumerate(files):
        filename = file.filename or ""
        if not filename:
            continue
        if not is_allowed_file(filename, allowed_extensions):
            invalid_ext.append(filename)
            continue
        if not _has_valid_magic_bytes(file, expected_magic):
            invalid_content.append(filename)
            continue
        cleaned = secure_filename(filename) or f"upload{next(iter(allowed_extensions))}"
        safe_name = f"{prefix}_{idx}_{cleaned}"
        target_path = os.path.join(upload_dir, safe_name)
        if not _is_within_dir(upload_dir, target_path):
            invalid_content.append(filename)
            continue
        file.save(target_path)
        saved_paths.append(target_path)
    return saved_paths, invalid_ext, invalid_content


def cleanup_old_jobs(jobs_dir: str, max_age_seconds: int = 7200, max_active_jobs: int = 200) -> None:
    """Remove expired job directories and cap total active jobs in jobs_dir."""
    now = time.time()
    active_entries = []
    try:
        for entry in os.listdir(jobs_dir):
            if not UUID_PATTERN.match(entry):
                continue
            entry_path = os.path.join(jobs_dir, entry)
            if not os.path.isdir(entry_path) or not _is_within_dir(jobs_dir, entry_path):
                continue
            try:
                mtime = os.path.getmtime(entry_path)
                if now - mtime > max_age_seconds:
                    shutil.rmtree(entry_path, ignore_errors=True)
                else:
                    active_entries.append((mtime, entry_path))
            except OSError:
                pass

        if len(active_entries) > max_active_jobs:
            active_entries.sort(key=lambda item: item[0])
            for _, old_path in active_entries[: len(active_entries) - max_active_jobs]:
                shutil.rmtree(old_path, ignore_errors=True)
    except Exception as exc:
        logger.warning(f"Error during jobs cleanup: {exc}")


def create_app(config_override: dict | None = None) -> Flask:
    """Create and configure the Flask application."""
    if (config_override or {}).get("LOAD_DOTENV", True):
        _load_dotenv_file()

    flask_app = Flask(__name__)

    testing = bool(config_override and config_override.get("TESTING"))
    secret_key = (config_override or {}).get("SECRET_KEY") or os.environ.get("SECRET_KEY", "")
    app_username = (config_override or {}).get("APP_USERNAME") or os.environ.get("APP_USERNAME", "")
    app_password_hash = (config_override or {}).get("APP_PASSWORD_HASH") or os.environ.get("APP_PASSWORD_HASH", "")

    if not testing:
        missing = [
            name
            for name, val in (
                ("SECRET_KEY", secret_key),
                ("APP_USERNAME", app_username),
                ("APP_PASSWORD_HASH", app_password_hash),
            )
            if not val
        ]
        if missing:
            raise RuntimeError(
                f"Konfigurasi keamanan wajib belum disetel: {', '.join(missing)}. "
                "Setel melalui environment variable atau file .env."
            )

    flask_app.secret_key = secret_key
    max_mb = int((config_override or {}).get("MAX_CONTENT_LENGTH_MB") or os.environ.get("MAX_CONTENT_LENGTH_MB", "100"))
    flask_app.config["MAX_CONTENT_LENGTH"] = max_mb * 1024 * 1024
    flask_app.config["MAX_CONTENT_LENGTH_MB"] = max_mb
    flask_app.config["APP_USERNAME"] = app_username
    flask_app.config["APP_PASSWORD_HASH"] = app_password_hash

    cookie_secure = (
        bool(config_override["SESSION_COOKIE_SECURE"])
        if config_override and "SESSION_COOKIE_SECURE" in config_override
        else _parse_bool(os.environ.get("SESSION_COOKIE_SECURE"), default=True)
    )
    flask_app.config["SESSION_COOKIE_HTTPONLY"] = True
    flask_app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
    flask_app.config["SESSION_COOKIE_SECURE"] = cookie_secure
    flask_app.config["SESSION_COOKIE_NAME"] = "__Host-session" if cookie_secure else "daijo_session"
    flask_app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(
        seconds=int(os.environ.get("SESSION_LIFETIME_SECONDS", "7200"))
    )

    if config_override:
        flask_app.config.update(config_override)

    jobs_dir = str(
        flask_app.config.get("JOBS_DIR")
        or os.environ.get("JOBS_DIR")
        or os.path.join(tempfile.gettempdir(), "daijo_reconcile_jobs")
    )
    os.makedirs(jobs_dir, mode=0o700, exist_ok=True)
    flask_app.config["JOBS_DIR"] = jobs_dir
    max_active_jobs = int(flask_app.config.get("MAX_ACTIVE_JOBS") or os.environ.get("MAX_ACTIVE_JOBS", "200"))

    if _parse_bool(os.environ.get("TRUST_PROXY"), default=False):
        flask_app.wsgi_app = ProxyFix(flask_app.wsgi_app, x_for=1, x_proto=1, x_host=1)

    rate_limiter = RateLimiter(os.path.join(jobs_dir, ".ratelimit.sqlite"))
    login_rate_limit = int(flask_app.config.get("LOGIN_RATE_LIMIT") or os.environ.get("LOGIN_RATE_LIMIT", "10"))
    upload_rate_limit = int(flask_app.config.get("UPLOAD_RATE_LIMIT") or os.environ.get("UPLOAD_RATE_LIMIT", "30"))
    rate_window = int(flask_app.config.get("RATE_LIMIT_WINDOW_SECONDS") or os.environ.get("RATE_LIMIT_WINDOW_SECONDS", "300"))

    @flask_app.before_request
    def _reject_disallowed_methods():
        if request.method not in ("GET", "POST", "HEAD", "OPTIONS"):
            return jsonify({"error": "Metode HTTP tidak diizinkan."}), 405
        return None

    @flask_app.after_request
    def _apply_security_headers(response):
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; "
            "script-src 'self'; "
            "style-src 'self'; "
            "img-src 'self' data:; "
            "font-src 'self'; "
            "object-src 'none'; "
            "base-uri 'self'; "
            "form-action 'self'; "
            "frame-ancestors 'none'"
        )
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["Referrer-Policy"] = "no-referrer"
        response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
        if cookie_secure:
            response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
        if not request.path.startswith("/static/"):
            response.headers["Cache-Control"] = "no-store"
        return response

    @flask_app.errorhandler(RequestEntityTooLarge)
    def _handle_413(_err):
        limit_mb = flask_app.config["MAX_CONTENT_LENGTH_MB"]
        return jsonify({"error": f"Total ukuran file melebihi batas maksimal {limit_mb} MB."}), 413

    @flask_app.errorhandler(404)
    def _handle_404(_err):
        if request.path.startswith("/api/"):
            return jsonify({"error": "Endpoint tidak ditemukan."}), 404
        return jsonify({"error": "Halaman tidak ditemukan."}), 404

    @flask_app.errorhandler(405)
    def _handle_405(_err):
        return jsonify({"error": "Metode HTTP tidak diizinkan."}), 405

    @flask_app.errorhandler(500)
    def _handle_500(_err):
        return jsonify({"error": "Terjadi kesalahan internal pada server."}), 500

    @flask_app.route("/health", methods=["GET"])
    def health_check():
        """Endpoint health check minimal untuk monitoring."""
        return jsonify({"status": "healthy", "service": "ceisa-matcher"}), 200

    @flask_app.route("/login", methods=["GET", "POST"])
    def login():
        if session.get("authenticated") and session.get("user"):
            return redirect(url_for("index"))

        error_msg = None
        if request.method == "POST":
            client_ip = request.remote_addr or "unknown"
            allowed, retry_after = rate_limiter.check_and_increment(
                f"login:{client_ip}", limit=login_rate_limit, window_seconds=rate_window
            )
            if not allowed:
                resp = render_template(
                    "login.html",
                    csrf_token=ensure_csrf_token(),
                    error=f"Terlalu banyak percobaan login. Coba lagi dalam {retry_after} detik.",
                )
                return resp, 429, {"Retry-After": str(retry_after)}

            if not validate_csrf_token():
                return render_template(
                    "login.html",
                    csrf_token=ensure_csrf_token(),
                    error="Token keamanan tidak valid. Silakan coba lagi.",
                ), 403

            username = (request.form.get("username") or "").strip()
            password = request.form.get("password") or ""
            if verify_credentials(
                username,
                password,
                flask_app.config["APP_USERNAME"],
                flask_app.config["APP_PASSWORD_HASH"],
            ):
                session.clear()
                session.permanent = True
                session["authenticated"] = True
                session["user"] = flask_app.config["APP_USERNAME"]
                ensure_csrf_token()
                logger.info("Operator login berhasil.")
                return redirect(url_for("index"))

            logger.warning("Percobaan login gagal.")
            error_msg = "Username atau password tidak sesuai."
            return render_template("login.html", csrf_token=ensure_csrf_token(), error=error_msg), 401

        return render_template("login.html", csrf_token=ensure_csrf_token(), error=error_msg)

    @flask_app.route("/logout", methods=["POST"])
    @login_required
    @csrf_required
    def logout():
        session.clear()
        return redirect(url_for("login"))

    @flask_app.route("/", methods=["GET"])
    @login_required
    def index():
        """Halaman utama interface rekonsiliasi."""
        return render_template(
            "index.html",
            csrf_token=ensure_csrf_token(),
            current_user=session.get("user", ""),
            max_upload_mb=flask_app.config["MAX_CONTENT_LENGTH_MB"],
        )

    @flask_app.route("/api/upload-and-reconcile", methods=["POST"])
    @login_required
    @csrf_required
    def upload_and_reconcile():
        """
        Endpoint menerima upload file CEISA dan file IT Inventory,
        menjalankan engine rekonsiliasi, menyimpan hasil ke file Excel khusus job,
        dan mengembalikan data JSON ringkasan & detail beserta job_id.
        """
        owner = session.get("user", "unknown")
        client_ip = request.remote_addr or "unknown"
        allowed, retry_after = rate_limiter.check_and_increment(
            f"upload:{owner}:{client_ip}", limit=upload_rate_limit, window_seconds=rate_window
        )
        if not allowed:
            return (
                jsonify({"error": f"Batas frekuensi unggahan tercapai. Coba lagi dalam {retry_after} detik."}),
                429,
                {"Retry-After": str(retry_after)},
            )

        cleanup_old_jobs(jobs_dir, max_active_jobs=max_active_jobs)

        direction = (request.form.get("direction") or "").strip().lower()
        if direction not in ("masuk", "keluar"):
            return jsonify({"error": "Harap pilih jenis IT Inventory terlebih dahulu: Masuk atau Keluar."}), 400

        ceisa_files = request.files.getlist("ceisa_files")
        it_files = request.files.getlist("it_files")

        if not ceisa_files or not it_files:
            return jsonify({"error": "Harap unggah minimal 1 file CEISA dan 1 file IT Inventory."}), 400

        job_id = uuid.uuid4().hex
        job_dir = os.path.join(jobs_dir, job_id)
        upload_dir = os.path.join(job_dir, "uploads")
        os.makedirs(upload_dir, mode=0o700, exist_ok=True)

        # TODO(security): Integrate antivirus/malware scanning and Office CDR macro-stripping
        # before processing untrusted spreadsheets in high-risk environments.
        try:
            saved_ceisa, invalid_ceisa_ext, invalid_ceisa_content = save_uploaded_files(
                ceisa_files, "ceisa", CEISA_EXTENSIONS, XLSX_MAGIC, upload_dir
            )
            saved_it, invalid_it_ext, invalid_it_content = save_uploaded_files(
                it_files, "it", IT_EXTENSIONS, XLS_MAGIC, upload_dir
            )

            if invalid_ceisa_ext:
                shutil.rmtree(job_dir, ignore_errors=True)
                return jsonify({"error": f"File CEISA harus berekstensi .xlsx: {', '.join(invalid_ceisa_ext)}"}), 400

            if invalid_it_ext:
                shutil.rmtree(job_dir, ignore_errors=True)
                return jsonify({"error": f"File IT Inventory harus berekstensi .xls: {', '.join(invalid_it_ext)}"}), 400

            if invalid_ceisa_content:
                shutil.rmtree(job_dir, ignore_errors=True)
                return jsonify({"error": f"Isi file CEISA bukan format .xlsx yang valid: {', '.join(invalid_ceisa_content)}"}), 400

            if invalid_it_content:
                shutil.rmtree(job_dir, ignore_errors=True)
                return jsonify({"error": f"Isi file IT Inventory bukan format .xls (BIFF8) yang valid: {', '.join(invalid_it_content)}"}), 400

            if not saved_ceisa or not saved_it:
                shutil.rmtree(job_dir, ignore_errors=True)
                return jsonify({"error": "Harap unggah minimal 1 file CEISA (.xlsx) dan 1 file IT Inventory (.xls)."}), 400

            logger.info(
                f"Menjalankan rekonsiliasi [Job {job_id}] ({direction.upper()}): "
                f"{len(saved_ceisa)} CEISA, {len(saved_it)} IT files."
            )

            results = run_reconciliation(saved_ceisa, saved_it, direction=direction)

            export_file_path = os.path.join(job_dir, "Hasil_Rekonsiliasi.xlsx")
            export_reconciliation_xlsx(results, export_file_path)

            meta_path = os.path.join(job_dir, "job_meta.json")
            with open(meta_path, "w", encoding="utf-8") as mf:
                json.dump({"owner": owner, "created_at": time.time()}, mf)

            shutil.rmtree(upload_dir, ignore_errors=True)

            session["latest_job_id"] = job_id
            results["job_id"] = job_id
            return jsonify(results), 200

        except ValueError as exc:
            logger.warning(f"Validasi input gagal pada Job {job_id}: {exc}")
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({"error": str(exc)}), 400

        except Exception as exc:
            logger.error(f"Error internal pada Job {job_id}: {exc}", exc_info=True)
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({"error": "Terjadi kesalahan saat memproses data. Periksa format file Anda."}), 500

    @flask_app.route("/api/export-excel", methods=["GET"])
    @login_required
    def export_excel():
        """
        Unduh laporan hasil rekonsiliasi dalam format Excel (.xlsx).
        Mendukung query parameter ?job_id=... atau session cookie dengan verifikasi kepemilikan.
        """
        job_id = request.args.get("job_id") or session.get("latest_job_id")
        if not job_id or not UUID_PATTERN.match(job_id):
            return jsonify({"error": "Belum ada hasil rekonsiliasi yang tersedia untuk diunduh."}), 400

        job_dir = os.path.join(jobs_dir, job_id)
        export_path = os.path.join(job_dir, "Hasil_Rekonsiliasi.xlsx")
        meta_path = os.path.join(job_dir, "job_meta.json")

        if not _is_within_dir(jobs_dir, job_dir) or not _is_within_dir(job_dir, export_path):
            return jsonify({"error": "Permintaan tidak valid."}), 400

        if not os.path.exists(export_path) or not os.path.exists(meta_path):
            return jsonify({"error": "Sesi laporan telah kedaluwarsa. Silakan jalankan rekonsiliasi ulang."}), 404

        try:
            with open(meta_path, "r", encoding="utf-8") as mf:
                meta = json.load(mf)
        except (OSError, ValueError):
            return jsonify({"error": "Metadata laporan tidak dapat dibaca."}), 404

        job_owner = str(meta.get("owner") or "")
        current_user = str(session.get("user") or "")
        if not job_owner or not current_user or not hmac.compare_digest(job_owner.encode("utf-8"), current_user.encode("utf-8")):
            return jsonify({"error": "Anda tidak memiliki akses ke laporan ini."}), 403

        return send_file(
            export_path,
            as_attachment=True,
            download_name="Hasil_Rekonsiliasi_CEISA_vs_IT_Inventory.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return flask_app


if os.environ.get("DAIJO_DEFER_APP_INIT") != "1":
    app = create_app()


if __name__ == "__main__":
    bind_host = os.environ.get("BIND_HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "5000"))
    debug = _parse_bool(os.environ.get("FLASK_DEBUG"), default=False)
    print("=" * 64)
    print(" Daijo CEISA Matcher (Flask Server)")
    print(f" Akses via Browser: http://{bind_host}:{port}")
    print("=" * 64)
    app.run(host=bind_host, port=port, debug=debug)
