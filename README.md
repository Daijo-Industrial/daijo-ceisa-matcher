# daijo-ceisa-matcher

Aplikasi rekonsiliasi dokumen pabean CEISA 4.0 Bea Cukai dengan pembukuan IT Inventory (Laporan Pemasukan & Pengeluaran).

Untuk panduan lengkap penggunaan dan cara membaca hasil rekonsiliasi, lihat [GUIDE.md](GUIDE.md).

---

## Dokumen yang Didukung

- **CEISA (`.xlsx`)**: BC 4.0, BC 4.1, BC 2.7, BC 2.3, BC 3.0, BC 2.5 (wajib memiliki sheet `HEADER` dan `BARANG`)
- **IT Inventory (`.xls` BIFF8)**: Laporan Pemasukan & Pengeluaran

---

## Konfigurasi Produksi (`.env`)

Aplikasi mewajibkan variabel lingkungan keamanan (`SECRET_KEY`, `APP_USERNAME`, dan `APP_PASSWORD_HASH` berformat `scrypt`). Salin contoh konfigurasi dan isi nilainya pada server target:

```bash
cp .env.example .env
chmod 600 .env
```

Generate `SECRET_KEY` dan hash password operator:

```bash
python3 -c "import secrets; print(secrets.token_hex(32))"
.venv/bin/python auth.py hash-password
```

---

## Deploy ke Server Target

### Opsi A: Linux Server (`systemd` + Nginx)

1. Salin repository ke `/opt/daijo-ceisa-matcher` dan siapkan user service serta virtual environment:
   ```bash
   sudo useradd --system --no-create-home --shell /usr/sbin/nologin ceisa
   sudo mkdir -p /opt/daijo-ceisa-matcher /etc/daijo-ceisa-matcher
   sudo chown -R ceisa:ceisa /opt/daijo-ceisa-matcher
   cd /opt/daijo-ceisa-matcher
   python3 -m venv .venv
   .venv/bin/pip install -r requirements.txt
   ```
2. Simpan konfigurasi produksi di `/etc/daijo-ceisa-matcher/.env` (`chmod 600`, owner `root:ceisa` atau `ceisa:ceisa`). Untuk reverse proxy HTTPS, set `TRUST_PROXY=true` dan `SESSION_COOKIE_SECURE=true`.
3. Pasang unit `systemd` dan konfigurasi Nginx:
   ```bash
   sudo cp deploy/daijo-ceisa-matcher.service /etc/systemd/system/
   sudo systemctl daemon-reload
   sudo systemctl enable --now daijo-ceisa-matcher
   ```
   Gunakan [deploy/nginx.conf.example](deploy/nginx.conf.example) sebagai referensi virtual host Nginx (`client_max_body_size 110M;`).

### Opsi B: Docker / Docker Compose

```bash
docker compose up -d --build
```

Atau langsung dengan Docker:

```bash
docker build -t ceisa-matcher .
docker run -d -p 127.0.0.1:5000:5000 --env-file .env --name ceisa-app ceisa-matcher
```

---

## Pengembangan & Pengujian Lokal

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m unittest discover -s tests -v
```

Mode CLI tanpa server web:

```bash
.venv/bin/python reconcile_engine.py
```

Hasil rekonsiliasi diekspor langsung ke `Hasil_Rekonsiliasi.xlsx`.

---

## Struktur Proyek

```text
├── app.py                              # Server Flask (Routes, Auth, CSRF, Security Headers, Job Isolation)
├── auth.py                             # Autentikasi scrypt, CSRF token, & SQLite multi-worker rate limiter
├── reconcile_engine.py                 # Engine core pencocokan & parser CEISA (.xlsx) / IT Inventory (.xls)
├── gunicorn.conf.py                    # Konfigurasi Gunicorn produksi
├── docker-compose.yml                  # Konfigurasi Docker Compose produksi
├── deploy/
│   ├── daijo-ceisa-matcher.service     # Unit systemd produksi (/opt/daijo-ceisa-matcher)
│   └── nginx.conf.example              # Contoh reverse proxy Nginx + TLS
├── static/
│   ├── app.js                          # Logika frontend (strict CSP compliant)
│   └── styles.css                      # Stylesheet lokal (tanpa CDN eksternal)
├── templates/
│   ├── index.html                      # Dashboard rekonsiliasi
│   └── login.html                      # Halaman login operator
├── tests/
│   ├── test_app.py                     # Pengujian keamanan, auth, CSRF, rate limit, & endpoint Flask
│   └── test_reconcile_engine.py        # Pengujian regresi & hardening parser CEISA/BIFF8
├── .env.example                        # Template konfigurasi environment
├── requirements.txt                    # Dependensi Python terpin
├── Dockerfile                          # Konfigurasi container produksi + HEALTHCHECK
└── README.md
```
