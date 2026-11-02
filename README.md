# Sistem Rekonsiliasi Dokumen Pabean (CEISA vs IT Inventory)

Aplikasi web dan engine mandiri untuk memverifikasi dan merekonsiliasi data persetujuan dokumen pabean resmi dari **CEISA 4.0 Bea Cukai** (*Ground Truth*) terhadap catatan pembukuan internal **IT Inventory** (Laporan Pemasukan & Pengeluaran barang).

Dikembangkan khusus untuk kebutuhan audit dan kepatuhan Tempat Penimbunan Berikat / Kawasan Berikat PT. Daijo Industrial.

---

## Fitur Utama

- **Zero External Dependencies**: Berjalan murni menggunakan pustaka standar Python 3 (Python 3.8+). Tidak memerlukan instalasi package `pip` (seperti `pandas`, `openpyxl`, atau `xlrd`).
- **Rekonsiliasi 3 Tingkat (Level 1, 2, & 3)**:
  - **Level 1 (Header / Dokumen)**: Memeriksa kelengkapan nomor daftar dan tanggal pendaftaran dokumen pabean antara CEISA dan IT Inventory.
  - **Level 2 (Detail Barang & Quantity)**: Mencocokkan kode barang, nama barang, kode satuan, dan kuantitas per baris dokumen.
  - **Level 3 (Nilai / Harga Barang)**: Membandingkan nilai pabean (Harga Penyerahan / CIF) terhadap nilai pembukuan sistem internal (termasuk deteksi perbedaan valuta IDR vs USD).
- **Deteksi Otomatis Format File**:
  - Membaca format OpenXML modern (`.xlsx`) langsung dari struktur XML.
  - Membaca format binary Excel 97-2003 (`.xls` OLE Compound File / BIFF8) dengan parser *Shared String Table (SST)* presisi.
- **Antarmuka Web Sederhana & Bersih**:
  - Tampilan fokus tindakan (*action-oriented*) tanpa elemen visual yang tidak perlu.
  - Tabel responsif tanpa kotak scroll bersarang (*no capped-height box*) dan tanpa scroll horizontal.
  - Paginasi data 20 baris per halaman dengan pencarian instan.
- **Ekspor Laporan Audit Excel Multi-Sheet**:
  - Menghasilkan file Excel resmi (`Hasil_Rekonsiliasi.xlsx`) berisi sheet ringkasan eksekutif, daftar dokumen belum diinput, selisih barang/nilai, dan dokumen penunggu CEISA.

---

## File yang Dibutuhkan

Aplikasi membandingkan 2 kelompok file:

1. **File CEISA Bea Cukai (`.xlsx`) — *Data Acuan Benar***:
   - Unduhan resmi dari portal CEISA 4.0.
   - Dokumen pabean yang didukung:
     - **BC 4.0** : Pemasukan barang dari TLDDP (Tempat Lain Dalam Daerah Pabean).
     - **BC 4.1** : Pengeluaran hasil produksi ke TLDDP.
     - **BC 2.7** : Mutasi pengeluaran atau pemasukan antar Kawasan Berikat.
     - *(Dapat mengunggah beberapa file sekaligus)*
2. **File IT Inventory Internal (`.xls` atau `.xlsx`) — *Data yang Diperiksa***:
   - Laporan Pemasukan Barang (`masuk...xls`)
   - Laporan Pengeluaran Barang (`keluar...xls`)

---

## Cara Menjalankan

### Opsi A: Melalui Antarmuka Web (Rekomendasi)

Jalankan server aplikasi web:

```bash
python3 server.py
```

Buka peramban (browser) di:
```
http://localhost:5000
```

1. Unggah file CEISA pada kotak 1.
2. Unggah file Masuk & Keluar IT Inventory pada kotak 2.
3. Klik tombol **Jalankan Rekonsiliasi**.
4. Hasil pemeriksaan dapat langsung ditinjau pada web atau diunduh melalui tombol **Unduh Laporan Excel (.xlsx)**.

### Opsi B: Melalui Script Terminal (CLI Langsung)

Jika ingin memproses file langsung dari terminal tanpa web:

```bash
python3 reconcile_engine.py
```

Script akan memproses file Excel yang ada di folder dan otomatis mengekspor hasilnya ke file:
`Hasil_Rekonsiliasi.xlsx`

---

## Struktur Proyek

```
compare/
├── server.py              # Server Web UI (HTTP Server mandiri)
├── reconcile_engine.py    # Engine rekonsiliasi Level 1-3 & parser BIFF8 / OpenXML
├── requirements.txt       # Keterangan spesifikasi Python
├── .gitignore             # Pengabaian file sementara, cache, dan output
└── README.md              # Dokumentasi teknis proyek
```

---

## Panduan Upload ke GitHub (Private Repository)

Untuk mengunggah proyek ini ke repositori privat GitHub Anda:

1. Inisialisasi git dan tambahkan file:
   ```bash
   git init
   git add .
   git commit -m "feat: initial commit sistem rekonsiliasi ceisa vs it inventory"
   ```

2. Ubah nama branch utama ke `main`:
   ```bash
   git branch -M main
   ```

3. Hubungkan ke repositori privat GitHub Anda:
   ```bash
   git remote add origin https://github.com/USERNAME/NAMA_REPOSITORY.git
   ```

4. Unggah (push) kode ke GitHub:
   ```bash
   git push -u origin main
   ```
