# daijo-ceisa-matcher

Rekonsiliasi dokumen pabean CEISA 4.0 Bea Cukai dengan pembukuan IT Inventory (Laporan Pemasukan & Pengeluaran).

## Penggunaan

### Web Interface

```bash
python3 server.py
```
Akses melalui browser di `http://localhost:5000`.

### CLI

```bash
python3 reconcile_engine.py
```
Hasil rekonsiliasi diekspor ke `Hasil_Rekonsiliasi.xlsx`.

## Dokumen yang Didukung

- **CEISA (`.xlsx`)**: BC 4.0, BC 4.1, BC 2.7
- **IT Inventory (`.xls` / `.xlsx`)**: Laporan Pemasukan & Pengeluaran
