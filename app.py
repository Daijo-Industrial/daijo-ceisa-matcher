#!/usr/bin/env python3
"""
app.py
Aplikasi Web Flask Rekonsiliasi Dokumen Pabean CEISA vs IT Inventory.
Production-ready dengan dukungan multi-user, isolasi file per-job (UUID),
dan kompatibilitas penuh dengan WSGI server (Gunicorn / Waitress).
"""

import os
import re
import sys
import time
import uuid
import shutil
import logging
import tempfile
from flask import Flask, render_template, request, jsonify, send_file, session
from werkzeug.utils import secure_filename

from reconcile_engine import (
    run_reconciliation,
    export_reconciliation_xlsx,
)

# Konfigurasi Logging
logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s] %(levelname)s in %(module)s: %(message)s"
)
logger = logging.getLogger(__name__)

# Inisialisasi Flask App
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", os.urandom(24))

# Batas ukuran payload upload (default 100 MB)
max_mb = int(os.environ.get("MAX_CONTENT_LENGTH_MB", "100"))
app.config["MAX_CONTENT_LENGTH"] = max_mb * 1024 * 1024

# Direktori penyimpanan job rekonsiliasi
JOBS_DIR = os.environ.get("JOBS_DIR", os.path.join(tempfile.gettempdir(), "daijo_reconcile_jobs"))
os.makedirs(JOBS_DIR, exist_ok=True)

CEISA_EXTENSIONS = {".xlsx"}
IT_EXTENSIONS = {".xls"}
UUID_PATTERN = re.compile(r"^[a-f0-9]{32}$")


def is_allowed_file(filename: str, allowed_extensions: set[str]) -> bool:
    """Validasi ekstensi file yang diizinkan."""
    _, ext = os.path.splitext(filename.lower())
    return ext in allowed_extensions


def save_uploaded_files(files, prefix: str, allowed_extensions: set[str], upload_dir: str) -> tuple[list[str], list[str]]:
    """Simpan file upload yang valid dan kumpulkan nama file dengan ekstensi tidak sesuai."""
    saved_paths = []
    invalid_names = []
    for idx, file in enumerate(files):
        filename = file.filename or ""
        if not filename:
            continue
        if not is_allowed_file(filename, allowed_extensions):
            invalid_names.append(filename)
            continue
        safe_name = f"{prefix}_{idx}_{secure_filename(filename)}"
        target_path = os.path.join(upload_dir, safe_name)
        file.save(target_path)
        saved_paths.append(target_path)
    return saved_paths, invalid_names


def cleanup_old_jobs(max_age_seconds: int = 7200) -> None:
    """Bersihkan folder job yang sudah lebih dari max_age_seconds (default 2 jam)."""
    now = time.time()
    try:
        for entry in os.listdir(JOBS_DIR):
            entry_path = os.path.join(JOBS_DIR, entry)
            if os.path.isdir(entry_path):
                try:
                    if now - os.path.getmtime(entry_path) > max_age_seconds:
                        shutil.rmtree(entry_path, ignore_errors=True)
                except OSError:
                    pass
    except Exception as e:
        logger.warning(f"Error during jobs cleanup: {e}")


@app.route("/")
def index():
    """Halaman utama interface rekonsiliasi."""
    return render_template("index.html")


@app.route("/health")
def health_check():
    """Endpoint health check untuk monitoring & cloud orchestrator."""
    return jsonify({"status": "healthy", "service": "ceisa-matcher"}), 200


@app.route("/api/upload-and-reconcile", methods=["POST"])
def upload_and_reconcile():
    """
    Endpoint menerima upload file CEISA dan file IT Inventory,
    menjalankan engine rekonsiliasi, menyimpan hasil ke file Excel khusus job,
    dan mengembalikan data JSON ringkasan & detail beserta job_id.
    """
    cleanup_old_jobs()

    direction = (request.form.get("direction") or "").strip().lower()
    if direction not in ("masuk", "keluar"):
        return jsonify({"error": "Harap pilih jenis IT Inventory terlebih dahulu: Masuk atau Keluar."}), 400

    ceisa_files = request.files.getlist("ceisa_files")
    it_files = request.files.getlist("it_files")

    if not ceisa_files or not it_files:
        return jsonify({"error": "Harap unggah minimal 1 file CEISA dan 1 file IT Inventory."}), 400

    job_id = uuid.uuid4().hex
    job_dir = os.path.join(JOBS_DIR, job_id)
    upload_dir = os.path.join(job_dir, "uploads")
    os.makedirs(upload_dir, exist_ok=True)

    try:
        saved_ceisa, invalid_ceisa = save_uploaded_files(ceisa_files, "ceisa", CEISA_EXTENSIONS, upload_dir)
        saved_it, invalid_it = save_uploaded_files(it_files, "it", IT_EXTENSIONS, upload_dir)

        if invalid_ceisa:
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({
                "error": f"File CEISA harus berekstensi .xlsx: {', '.join(invalid_ceisa)}"
            }), 400

        if invalid_it:
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({
                "error": f"File IT Inventory harus berekstensi .xls: {', '.join(invalid_it)}"
            }), 400

        if not saved_ceisa or not saved_it:
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({
                "error": "Harap unggah minimal 1 file CEISA (.xlsx) dan 1 file IT Inventory (.xls)."
            }), 400

        logger.info(f"Menjalankan rekonsiliasi [Job {job_id}] ({direction.upper()}): {len(saved_ceisa)} CEISA, {len(saved_it)} IT files.")

        # Eksekusi engine rekonsiliasi
        results = run_reconciliation(saved_ceisa, saved_it, direction=direction)

        # Pre-generate file ekspor Excel khusus job ini
        export_file_path = os.path.join(job_dir, "Hasil_Rekonsiliasi.xlsx")
        export_reconciliation_xlsx(results, export_file_path)

        # Bersihkan file upload mentah untuk menghemat ruang disk
        shutil.rmtree(upload_dir, ignore_errors=True)

        # Simpan job_id di session browser
        session["latest_job_id"] = job_id
        results["job_id"] = job_id

        return jsonify(results), 200

    except ValueError as e:
        logger.warning(f"Validasi input gagal pada Job {job_id}: {e}")
        shutil.rmtree(job_dir, ignore_errors=True)
        return jsonify({"error": str(e)}), 400

    except Exception as e:
        logger.error(f"Error pada Job {job_id}: {e}", exc_info=True)
        shutil.rmtree(job_dir, ignore_errors=True)
        return jsonify({"error": f"Terjadi kesalahan saat memproses data: {str(e)}"}), 500


@app.route("/api/export-excel", methods=["GET"])
def export_excel():
    """
    Unduh laporan hasil rekonsiliasi dalam format Excel (.xlsx).
    Mendukung query parameter ?job_id=... atau session cookie.
    """
    job_id = request.args.get("job_id") or session.get("latest_job_id")

    if not job_id or not UUID_PATTERN.match(job_id):
        # Fallback cek jika ada file lokal Hasil_Rekonsiliasi.xlsx
        fallback_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Hasil_Rekonsiliasi.xlsx")
        if os.path.exists(fallback_path):
            return send_file(
                fallback_path,
                as_attachment=True,
                download_name="Hasil_Rekonsiliasi_CEISA_vs_IT_Inventory.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        return jsonify({"error": "Belum ada hasil rekonsiliasi yang tersedia untuk diunduh."}), 400

    export_path = os.path.join(JOBS_DIR, job_id, "Hasil_Rekonsiliasi.xlsx")
    if not os.path.exists(export_path):
        return jsonify({"error": "Sesi laporan telah kedaluwarsa. Silakan jalankan rekonsiliasi ulang."}), 404

    return send_file(
        export_path,
        as_attachment=True,
        download_name="Hasil_Rekonsiliasi_CEISA_vs_IT_Inventory.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "false").lower() in ("true", "1", "t")
    print("=" * 64)
    print(f" Daijo CEISA Matcher (Flask Server)")
    print(f" Akses via Browser: http://localhost:{port}")
    print("=" * 64)
    app.run(host="0.0.0.0", port=port, debug=debug)
