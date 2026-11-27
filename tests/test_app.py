import io
import os
import re
import secrets
import tempfile
import unittest

os.environ["DAIJO_DEFER_APP_INIT"] = "1"

from werkzeug.security import generate_password_hash
from app import create_app

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEST_USER = "operator"
TEST_PASS = "CorrectHorseBatteryStaple!2026"


class FlaskAppSecurityTests(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.app = create_app({
            "TESTING": True,
            "SECRET_KEY": secrets.token_hex(32),
            "APP_USERNAME": TEST_USER,
            "APP_PASSWORD_HASH": generate_password_hash(TEST_PASS, method="scrypt"),
            "JOBS_DIR": self.tmp_dir.name,
            "SESSION_COOKIE_SECURE": False,
            "MAX_CONTENT_LENGTH_MB": 5,
            "LOGIN_RATE_LIMIT": 5,
            "UPLOAD_RATE_LIMIT": 5,
            "RATE_LIMIT_WINDOW_SECONDS": 60,
        })
        self.client = self.app.test_client()

    def tearDown(self):
        self.tmp_dir.cleanup()

    def _get_login_csrf(self) -> str:
        resp = self.client.get("/login")
        self.assertEqual(resp.status_code, 200)
        m = re.search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
        self.assertIsNotNone(m)
        return m.group(1)

    def _login(self) -> str:
        csrf = self._get_login_csrf()
        resp = self.client.post(
            "/login",
            data={"csrf_token": csrf, "username": TEST_USER, "password": TEST_PASS},
            follow_redirects=False,
        )
        self.assertEqual(resp.status_code, 302)
        home = self.client.get("/")
        self.assertEqual(home.status_code, 200)
        m = re.search(r'<meta name="csrf-token" content="([^"]+)"', home.get_data(as_text=True))
        self.assertIsNotNone(m)
        return m.group(1)

    def test_startup_fails_closed_without_required_env(self):
        old_env = {k: os.environ.pop(k, None) for k in ("SECRET_KEY", "APP_USERNAME", "APP_PASSWORD_HASH")}
        try:
            with self.assertRaises(RuntimeError):
                create_app({"TESTING": False, "LOAD_DOTENV": False})
        finally:
            for k, v in old_env.items():
                if v is not None:
                    os.environ[k] = v

    def test_health_and_security_headers(self):
        resp = self.client.get("/health")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.get_json()["status"], "healthy")
        csp = resp.headers.get("Content-Security-Policy", "")
        self.assertIn("default-src 'self'", csp)
        self.assertNotIn("unsafe-inline", csp)
        self.assertEqual(resp.headers.get("X-Content-Type-Options"), "nosniff")
        self.assertEqual(resp.headers.get("X-Frame-Options"), "DENY")
        self.assertEqual(resp.headers.get("Cache-Control"), "no-store")

    def test_auth_csrf_and_method_allowlist(self):
        # Unauthenticated redirects on / and 401 JSON on /api/*
        self.assertEqual(self.client.get("/").status_code, 302)
        self.assertEqual(self.client.post("/api/upload-and-reconcile").status_code, 401)
        self.assertEqual(self.client.get("/api/export-excel").status_code, 401)

        # Disallowed HTTP method rejected
        self.assertEqual(self.client.open("/", method="PUT").status_code, 405)

        # Invalid login returns 401
        csrf = self._get_login_csrf()
        bad_login = self.client.post("/login", data={"csrf_token": csrf, "username": TEST_USER, "password": "wrong"})
        self.assertEqual(bad_login.status_code, 401)

        # Missing CSRF on API upload returns 403 after login
        api_csrf = self._login()
        no_csrf = self.client.post("/api/upload-and-reconcile", data={"direction": "masuk"})
        self.assertEqual(no_csrf.status_code, 403)

        # Logout clears session
        out = self.client.post("/logout", data={"csrf_token": api_csrf})
        self.assertEqual(out.status_code, 302)
        self.assertEqual(self.client.get("/").status_code, 302)

    def test_login_rate_limiting(self):
        csrf = self._get_login_csrf()
        for _ in range(5):
            r = self.client.post("/login", data={"csrf_token": csrf, "username": TEST_USER, "password": "bad"})
            self.assertEqual(r.status_code, 401)
        blocked = self.client.post("/login", data={"csrf_token": csrf, "username": TEST_USER, "password": "bad"})
        self.assertEqual(blocked.status_code, 429)
        self.assertIn("Retry-After", blocked.headers)

    def test_upload_magic_bytes_413_json_and_export_ownership(self):
        api_csrf = self._login()

        # Forged magic bytes in .xlsx/.xls rejected with 400 JSON
        r_magic = self.client.post(
            "/api/upload-and-reconcile",
            headers={"X-CSRF-Token": api_csrf},
            data={
                "direction": "masuk",
                "ceisa_files": (io.BytesIO(b"not-a-zip"), "fake.xlsx"),
                "it_files": (io.BytesIO(b"not-ole"), "fake.xls"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(r_magic.status_code, 400)
        self.assertIn("error", r_magic.get_json())

        # Oversized upload (> 5 MB test limit) returns JSON 413 instead of HTML
        r_413 = self.client.post(
            "/api/upload-and-reconcile",
            headers={"X-CSRF-Token": api_csrf},
            data={
                "direction": "masuk",
                "ceisa_files": (io.BytesIO(b"PK\x03\x04" + b"0" * (6 * 1024 * 1024)), "huge.xlsx"),
                "it_files": (io.BytesIO(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"), "it.xls"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(r_413.status_code, 413)
        self.assertEqual(r_413.content_type, "application/json")
        self.assertIn("error", r_413.get_json())

        # Valid sample upload & export
        c27 = os.path.join(REPO_ROOT, "CEISA27_11-10-2026 - 17-10-2026.xlsx")
        it_in = os.path.join(REPO_ROOT, "masuk oct11-17.xls")
        with open(c27, "rb") as fc, open(it_in, "rb") as fi:
            r_ok = self.client.post(
                "/api/upload-and-reconcile",
                headers={"X-CSRF-Token": api_csrf},
                data={
                    "direction": "masuk",
                    "ceisa_files": (fc, "ceisa27.xlsx"),
                    "it_files": (fi, "masuk.xls"),
                },
                content_type="multipart/form-data",
            )
        self.assertEqual(r_ok.status_code, 200)
        job_id = r_ok.get_json()["job_id"]

        r_dl = self.client.get(f"/api/export-excel?job_id={job_id}")
        self.assertEqual(r_dl.status_code, 200)
        self.assertIn("attachment;", r_dl.headers.get("Content-Disposition", ""))
        r_dl.close()

        # Different user must receive 403 for another user's job_id
        other_app = create_app({
            "TESTING": True,
            "SECRET_KEY": self.app.secret_key,
            "APP_USERNAME": "other_user",
            "APP_PASSWORD_HASH": generate_password_hash(TEST_PASS, method="scrypt"),
            "JOBS_DIR": self.tmp_dir.name,
            "SESSION_COOKIE_SECURE": False,
        })
        other_client = other_app.test_client()
        login_page = other_client.get("/login").get_data(as_text=True)
        other_csrf = re.search(r'name="csrf_token"\s+value="([^"]+)"', login_page).group(1)
        other_client.post("/login", data={"csrf_token": other_csrf, "username": "other_user", "password": TEST_PASS})
        r_forbidden = other_client.get(f"/api/export-excel?job_id={job_id}")
        self.assertEqual(r_forbidden.status_code, 403)

    def test_static_assets_strict_csp_and_upload_rate_limit(self):
        # Verify templates have zero inline <script>, <style>, style=, or on*= attributes
        for tpl_name in ("index.html", "login.html"):
            with open(os.path.join(REPO_ROOT, "templates", tpl_name), "r", encoding="utf-8") as f:
                html = f.read()
            self.assertNotRegex(html, r"<style\b", f"Inline <style> found in {tpl_name}")
            self.assertNotRegex(html, r"\bon[a-z]+\s*=", f"Inline event handler found in {tpl_name}")
            self.assertNotRegex(html, r'\bstyle\s*=\s*["\']', f"Inline style attr found in {tpl_name}")
            self.assertNotIn("fonts.googleapis.com", html)

        js_resp = self.client.get("/static/app.js")
        css_resp = self.client.get("/static/styles.css")
        self.assertEqual(js_resp.status_code, 200)
        self.assertEqual(css_resp.status_code, 200)
        self.assertEqual(js_resp.headers.get("X-Content-Type-Options"), "nosniff")
        js_resp.close()
        css_resp.close()

        # Upload rate limit triggers 429 after 5 uploads in test window
        api_csrf = self._login()
        for _ in range(5):
            r = self.client.post(
                "/api/upload-and-reconcile",
                headers={"X-CSRF-Token": api_csrf},
                data={"direction": "invalid"},
            )
            self.assertEqual(r.status_code, 400)
        r_429 = self.client.post(
            "/api/upload-and-reconcile",
            headers={"X-CSRF-Token": api_csrf},
            data={"direction": "invalid"},
        )
        self.assertEqual(r_429.status_code, 429)
        self.assertIn("Retry-After", r_429.headers)


if __name__ == "__main__":
    unittest.main()
