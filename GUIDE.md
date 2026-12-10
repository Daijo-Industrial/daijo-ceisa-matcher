# Panduan Operator `daijo-ceisa-matcher`

Buku panduan ini menjelaskan cara menggunakan aplikasi **daijo-ceisa-matcher** untuk melakukan rekonsiliasi data dokumen pabean **CEISA 4.0** dengan laporan **IT Inventory**, serta cara membaca setiap bagian pada halaman hasil.

---

## 1. Cakupan Dokumen & Syarat File

### Arah Dokumen
Aplikasi memisahkan proses rekonsiliasi berdasarkan arah pergerakan barang:
- **Masuk**: `BC 4.0`, `BC 2.7`, `BC 2.3`
- **Keluar**: `BC 4.1`, `BC 3.0`, `BC 2.7`, `BC 2.5`

### Format & Ketentuan File
- **CEISA (`.xlsx`)**:
  - Wajib memiliki sheet `HEADER`, `BARANG`, dan `ENTITAS`.
  - Mendukung upload multi-file mingguan dalam satu batch.
- **IT Inventory (`.xls`)**:
  - Format Excel 97-2003 (`.xls` BIFF8) dari laporan Pemasukan atau Pengeluaran.
- **Rentang Tanggal & Pemisahan Batch**:
  - Gunakan rentang tanggal yang sama antara file CEISA dan IT Inventory.
  - Jalankan dokumen **Masuk** dan **Keluar** pada batch yang terpisah.
  - Jika ada upload file yang tumpang tindih untuk nomor dokumen yang sama, sistem otomatis melakukan deduplikasi agar kuantitas dan nilai tidak terhitung ganda.

---

## 2. Langkah Menjalankan Rekonsiliasi

1. **Login**: Masuk menggunakan akun operator yang telah dikonfigurasi.
2. **Pilih Arah Dokumen**: Klik **Masuk** atau **Keluar** di bagian atas halaman upload.
3. **Upload File**: Seret file atau klik area **CEISA** (`.xlsx`) dan **IT Inventory** (`.xls`). Pastikan total ukuran file tidak melebihi batas batch yang tertera di pojok kiri bawah.
4. **Jalankan**: Klik tombol **Rekonsiliasi** dan tunggu proses selesai hingga halaman **Hasil Rekonsiliasi** muncul.

---

## 3. Memahami Halaman Hasil (`Hasil Rekonsiliasi`)

### A. Ringkasan Atas
Di bagian atas halaman hasil terdapat:
- **Label Mode** (`Masuk` / `Keluar`): menandakan aturan arah dokumen yang dipakai pada proses ini.
- **Baris Ringkasan**: menampilkan persentase kecocokan dokumen (`% cocok`), jumlah dokumen CEISA yang cocok dari total dokumen CEISA, serta total dokumen IT Inventory yang terbaca.
- **Tombol Aksi**:
  - **Ganti File**: kembali ke halaman upload untuk mengubah file atau menjalankan batch baru.
  - **Ekspor Excel**: mengunduh laporan lengkap dalam format `.xlsx`.

---

### B. Penjelasan 5 Tab Hasil

#### 1. `Tidak ada di IT Inventory`
Menampilkan dokumen yang **sudah terdaftar di CEISA**, tetapi **belum ditemukan sama sekali di IT Inventory** (dicocokkan berdasarkan jenis dokumen dan `No. Daftar`).
- **Tindakan**: Input seluruh dokumen beserta item barangnya ke modul Pemasukan/Pengeluaran di IT Inventory.
- **Tips**: Klik baris mana saja pada tabel ini untuk membuka panel **Detail Dokumen** dan melihat daftar lengkap item barangnya.

#### 2. `Selisih Item`
Menampilkan ketidaksesuaian di tingkat **barang (`Kode Barang`)** pada dokumen yang nomor daftarnya **sudah cocok** antara CEISA dan IT Inventory.

Setiap baris memiliki kolom **Status** dengan arti sebagai berikut:

| Status | Arti | Tindakan |
|---|---|---|
| **Item Tidak Ditemukan di IT Inventory** | Dokumen ada di kedua sisi, tetapi kode barang ini hanya ada di CEISA. | Tambahkan item barang tersebut ke dokumen terkait di IT Inventory. |
| **Item Tidak Ada di CEISA** | Dokumen ada di kedua sisi, tetapi kode barang ini hanya ada di IT Inventory. | Periksa kembali input item di IT Inventory karena tidak tercantum di persetujuan pabean CEISA. |
| **Selisih Qty** | Jumlah barang (`Qty`) berbeda melebihi toleransi `0.0001`. | Sesuaikan `Qty` di IT Inventory agar sama dengan CEISA. |
| **Selisih Nilai** | Nilai barang berbeda melebihi toleransi (`100` untuk `IDR`, `1.0` untuk valuta asing), atau kode mata uang (`Valuta`) berbeda. | Sesuaikan nilai atau mata uang pada dokumen IT Inventory. |
| **Beda Satuan** | Kode satuan barang antara CEISA dan IT Inventory berbeda. | Samakan satuan di IT Inventory dengan satuan pada CEISA. |

> **Catatan:** Jika satu item memiliki lebih dari satu jenis selisih (misalnya berbeda pada **Qty** sekaligus **Nilai**), sistem memecahnya menjadi **baris terpisah** agar tiap baris sesuai dengan filter status (`Selisih Qty`, `Selisih Nilai`, `Beda Satuan`).

#### 3. `Menunggu file CEISA`
Menampilkan dokumen yang **ada di IT Inventory** dan jenis dokumennya **valid untuk mode saat ini**, tetapi **tidak ada satupun file CEISA untuk jenis `BC` tersebut yang ikut di-upload** (misalnya ada `BC 2.3` di IT Inventory saat mode Masuk, namun Anda hanya meng-upload file `BC 4.0` dan `BC 2.7`).
- **Tindakan**: Sertakan file `.xlsx` CEISA untuk jenis dokumen tersebut lalu jalankan ulang rekonsiliasi jika ingin mencocokkannya.
- **Tips**: Klik baris dokumen untuk melihat daftar item di dalamnya.

#### 4. `Tidak Ada di CEISA`
Menampilkan dokumen yang **ada di IT Inventory**, namun tidak dapat dicocokkan dengan CEISA. Periksa kolom **Keterangan** untuk mengetahui penyebabnya:
- **File CEISA sudah di-upload, tetapi nomor daftar tidak ditemukan** (`TIDAK_DITEMUKAN_DI_CEISA`):
  - Kemungkinan terjadi salah ketik (*typo*) pada nomor daftar di IT Inventory, dokumen CEISA belum berstatus disetujui, atau dokumen berada di luar rentang tanggal file CEISA yang di-upload.
- **Jenis dokumen tidak sesuai arah laporan** (`ARAH_DOKUMEN_TIDAK_SESUAI`):
  - Dokumen dengan jenis `BC` yang salah arah masuk ke dalam laporan IT Inventory (contoh: dokumen `BC 4.0` muncul di laporan **Keluar**). Periksa kembali data sumber IT Inventory.
- **Tips**: Klik baris dokumen untuk melihat daftar item di dalamnya.

#### 5. `Beda Tanggal`
Menampilkan dokumen yang nomor daftarnya **sudah cocok** antara CEISA dan IT Inventory, tetapi **Tanggal Daftar CEISA** berbeda dengan **Tanggal Dokumen Pabean** di IT Inventory (hanya diperiksa jika kedua tanggal terisi).
- **Tindakan**: Periksa dan sesuaikan tanggal dokumen pabean di IT Inventory agar sama dengan Tanggal Daftar pada CEISA.
- **Tips**: Klik baris dokumen untuk membuka panel **Detail Dokumen**.

---

## 4. Alat Bantu pada Tabel Hasil

- **Pencarian (`Cari no. daftar, kode, barang, entitas...`)**: menyaring baris pada tab yang sedang aktif berdasarkan nomor daftar, nomor aju, kode barang, nama barang, entitas, atau no. BPB.
- **Filter Jenis BC (`Semua BC`)**: menampilkan hanya jenis dokumen tertentu (misalnya `BC 4.0` saja).
- **Filter Status** *(khusus tab `Selisih Item`)*: menyaring berdasarkan `Tidak Ditemukan di IT`, `Tidak Ada di CEISA`, `Selisih Qty`, `Selisih Nilai`, atau `Beda Satuan`.
- **Urutkan Baris**: mengurutkan hasil berdasarkan `Urutan Default`, `No. Daftar (A–Z)`, `Tanggal Terbaru` / `Terlama`, serta khusus tab `Selisih Item` tersedia `Selisih Nilai Terbesar` dan `Selisih Qty Terbesar`.
- **Paginasi**: mengatur jumlah baris per halaman (`20`, `50`, `100`, atau `Semua`).
- **Panel Detail Dokumen**: pada tab `Tidak ada di IT Inventory`, `Menunggu file CEISA`, dan `Tidak Ada di CEISA`, klik baris mana saja untuk melihat rincian seri/baris, kode barang, uraian, satuan, qty, dan nilai.

---

## 5. Ekspor Laporan Excel

Klik tombol **Ekspor Excel** di kanan atas halaman hasil untuk mengunduh file `.xlsx` yang berisi 6 sheet:
1. `Ringkasan` — statistik ringkas batch rekonsiliasi.
2. `Perlu_Ditambah` — daftar dokumen dari tab **Tidak ada di IT Inventory**.
3. `Selisih_Item_Qty_Nilai` — daftar ketidaksesuaian item dari tab **Selisih Item** (termasuk `PEMASOK / PENERIMA`, `URAIAN CEISA`, dan `URAIAN IT INVENTORY`).
4. `Menunggu_File_CEISA` — daftar dokumen dari tab **Menunggu file CEISA**.
5. `Dokumen_IT_Tidak_Ada_CEISA` — daftar dokumen dari tab **Tidak Ada di CEISA**.
6. `Beda_Tanggal` — daftar dokumen dari tab **Beda Tanggal**.
