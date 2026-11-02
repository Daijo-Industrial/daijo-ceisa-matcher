# daijo-ceisa-matcher

Aplikasi rekonsiliasi dokumen pabean CEISA 4.0 Bea Cukai dengan pembukuan IT Inventory (Laporan Pemasukan & Pengeluaran).

---

## Cara Menjalankan

### 1. Web Application (Flask)

#### Instalasi Dependensi
```bash
pip install -r requirements.txt
```

#### Mode Development
```bash
python3 app.py
```
Akses melalui browser di `http://localhost:5000`.

#### Mode Production (Gunicorn)
```bash
gunicorn --bind 0.0.0.0:5000 --workers 2 --threads 4 --timeout 120 app:app
```

---

### 2. Deploy dengan Docker

#### Build Image
```bash
docker build -t ceisa-matcher .
```

#### Jalankan Container
```bash
docker run -d -p 5000:5000 --name ceisa-app ceisa-matcher
```
Aplikasi dapat diakses di `http://localhost:5000` (atau IP server Anda).

---

### 3. Mode CLI (Tanpa Web)

```bash
python3 reconcile_engine.py
```
Hasil rekonsiliasi diekspor langsung ke `Hasil_Rekonsiliasi.xlsx`.

---

## Dokumen yang Didukung

- **CEISA (`.xlsx`)**: BC 4.0, BC 4.1, BC 2.7, BC 2.3, BC 3.0
- **IT Inventory (`.xls` / `.xlsx`)**: Laporan Pemasukan & Pengeluaran

---

## Struktur Proyek

```text
├── app.py                      # Server Flask (Routes, Multi-User Job Management)
├── reconcile_engine.py         # Engine core pencocokan & parsing Excel
├── templates/
│   └── index.html              # Antarmuka web (UI Dashboard & Drag-and-Drop)
├── requirements.txt            # Dependensi Python (Flask, Gunicorn)
├── Dockerfile                  # Konfigurasi container produksi
└── README.md
```
