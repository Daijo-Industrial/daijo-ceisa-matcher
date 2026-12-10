import io
import os
import struct
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

import reconcile_engine as re_eng

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _build_xlsx(sheets_dict, rel_prefix=""):
    """Helper to construct a minimal valid .xlsx archive in memory."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        ct = [
            '<?xml version="1.0" encoding="UTF-8"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        ]
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        wb = [
            '<?xml version="1.0" encoding="UTF-8"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>',
        ]
        for idx, (name, rows) in enumerate(sheets_dict.items(), 1):
            ct.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            wb_rels.append(
                f'<Relationship Id="rId{idx}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="{rel_prefix}worksheets/sheet{idx}.xml"/>'
            )
            wb.append(f'<sheet name="{name}" sheetId="{idx}" r:id="rId{idx}"/>')

            ws = [
                '<?xml version="1.0" encoding="UTF-8"?>',
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>',
            ]
            for r_idx, row in enumerate(rows, 1):
                ws.append(f'<row r="{r_idx}">')
                for c_idx, val in enumerate(row, 1):
                    col_let = re_eng._col_idx_to_letters(c_idx)
                    ref = f"{col_let}{r_idx}"
                    if isinstance(val, (int, float)):
                        ws.append(f'<c r="{ref}"><v>{val}</v></c>')
                    else:
                        ws.append(f'<c r="{ref}" t="inlineStr"><is><t>{val}</t></is></c>')
                ws.append("</row>")
            ws.append("</sheetData></worksheet>")
            z.writestr(f"xl/worksheets/sheet{idx}.xml", "".join(ws))

        ct.append("</Types>")
        wb_rels.append("</Relationships>")
        wb.append("</sheets></workbook>")

        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        z.writestr("xl/workbook.xml", "".join(wb))
    return buf.getvalue()


def _biff_rec(rec_type: int, payload: bytes) -> bytes:
    return struct.pack("<HH", rec_type, len(payload)) + payload


def _biff_label(r: int, c: int, text: str) -> bytes:
    raw = text.encode("latin1")
    return _biff_rec(0x0204, struct.pack("<HHHHB", r, c, 0, len(raw), 0) + raw)


def _biff_number(r: int, c: int, val: float) -> bytes:
    return _biff_rec(0x0203, struct.pack("<HHHd", r, c, 0, val))


def _build_minifat_xls(cells: list[bytes], second_sheet_cells: list[bytes] | None = None) -> bytes:
    """Construct a valid small OLE2 BIFF8 .xls stored inside the MiniFAT (< 4096 bytes)."""
    wb = bytearray()
    # Globals BOF (0x0005) .. EOF
    wb.extend(_biff_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0005, 0, 0)))
    wb.extend(_biff_rec(0x000A, b""))
    # Sheet 1 BOF (0x0010) .. EOF
    wb.extend(_biff_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0010, 0, 0)))
    for rec in cells:
        wb.extend(rec)
    wb.extend(_biff_rec(0x000A, b""))
    # Optional Sheet 2 (should be ignored by parser)
    if second_sheet_cells:
        wb.extend(_biff_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0010, 0, 0)))
        for rec in second_sheet_cells:
            wb.extend(rec)
        wb.extend(_biff_rec(0x000A, b""))

    wb_len = len(wb)
    assert wb_len < 4096
    mini_sec_count = (wb_len + 63) // 64
    mini_stream = bytes(wb).ljust(mini_sec_count * 64, b"\x00")
    # Pad MiniStream to at least one 512-byte sector
    mini_stream_padded = mini_stream.ljust(((len(mini_stream) + 511) // 512) * 512, b"\x00")
    mini_stream_sectors = len(mini_stream_padded) // 512

    # Sector layout (512-byte sectors):
    # 0: FAT
    # 1: Directory
    # 2: MiniFAT
    # 3..(3+mini_stream_sectors-1): Root Entry MiniStream
    fat_entries = [0xFFFFFFFF] * 128
    fat_entries[0] = 0xFFFFFFFD  # FAT sector
    fat_entries[1] = 0xFFFFFFFE  # Dir end
    fat_entries[2] = 0xFFFFFFFE  # MiniFAT end
    for idx in range(mini_stream_sectors):
        sec = 3 + idx
        fat_entries[sec] = (sec + 1) if (idx + 1 < mini_stream_sectors) else 0xFFFFFFFE
    fat_sec = struct.pack("<128I", *fat_entries)

    minifat_entries = [0xFFFFFFFF] * 128
    for idx in range(mini_sec_count):
        minifat_entries[idx] = (idx + 1) if (idx + 1 < mini_sec_count) else 0xFFFFFFFE
    minifat_sec = struct.pack("<128I", *minifat_entries)

    def dir_entry(name_str: str, obj_type: int, start_sec: int, size: int) -> bytes:
        entry = bytearray(128)
        u16 = (name_str + "\x00").encode("utf-16le")
        entry[:len(u16)] = u16
        struct.pack_into("<H", entry, 64, len(u16))
        entry[66] = obj_type
        struct.pack_into("<I", entry, 116, start_sec)
        struct.pack_into("<Q", entry, 120, size)
        return bytes(entry)

    dir_sec = (
        dir_entry("Root Entry", 5, 3, len(mini_stream))
        + dir_entry("Workbook", 2, 0, wb_len)
        + b"\x00" * 256
    )

    header = bytearray(512)
    header[:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<HHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9)
    struct.pack_into("<H", header, 32, 6)
    struct.pack_into("<I", header, 44, 1)       # num FAT sectors
    struct.pack_into("<I", header, 48, 1)       # dir first sector
    struct.pack_into("<I", header, 56, 4096)    # mini stream cutoff
    struct.pack_into("<I", header, 60, 2)       # minifat first sector
    struct.pack_into("<I", header, 64, 1)       # num minifat sectors
    struct.pack_into("<I", header, 68, 0xFFFFFFFE)  # no DIFAT
    difat = [0] + [0xFFFFFFFF] * 108
    struct.pack_into("<109I", header, 76, *difat)

    return bytes(header) + fat_sec + dir_sec + minifat_sec + mini_stream_padded


class ReconcileEngineTests(unittest.TestCase):
    def test_sample_masuk_and_keluar_currency_accuracy(self):
        c40 = os.path.join(REPO_ROOT, "CEISA40_11-10-2026 - 17-10-2026.xlsx")
        c41 = os.path.join(REPO_ROOT, "CEISA41_11-10-2026 - 17-10-2026.xlsx")
        c27 = os.path.join(REPO_ROOT, "CEISA27_11-10-2026 - 17-10-2026.xlsx")
        it_masuk = os.path.join(REPO_ROOT, "masuk oct11-17.xls")
        it_keluar = os.path.join(REPO_ROOT, "keluar oct11-17.xls")

        res_in = re_eng.run_reconciliation([c40, c27], [it_masuk], direction="masuk")
        self.assertEqual(res_in["summary"]["total_ceisa_docs"], 88)
        self.assertEqual(res_in["summary"]["matched_docs_count"], 79)

        res_out = re_eng.run_reconciliation([c41, c27], [it_keluar], direction="keluar")
        self.assertEqual(res_out["summary"]["total_ceisa_docs"], 262)
        self.assertEqual(res_out["summary"]["matched_docs_count"], 260)
        # Only 028086 should remain as a BC 2.7 discrepancy (USD CIF 47 vs IDR 2.82), not all 23 USD items
        bc27_diffs = [x for x in res_out["perlu_diperbaiki_items"] if x["doc_type"] == "BC 2.7"]
        self.assertEqual(len(bc27_diffs), 1)
        self.assertEqual(bc27_diffs[0]["nomor_daftar"], "028086")
        # BC 4.0 inside Keluar IT report should not tell user to upload BC 4.0 CEISA in Keluar mode
        self.assertEqual(res_out["summary"]["menunggu_ceisa_docs_count"], 0)
        self.assertEqual(res_out["unmatched_it_docs"][0]["status"], "ARAH_DOKUMEN_TIDAK_SESUAI")

    def test_duplicate_and_overlapping_uploads_do_not_double_quantities(self):
        c40 = os.path.join(REPO_ROOT, "CEISA40_11-10-2026 - 17-10-2026.xlsx")
        it_masuk = os.path.join(REPO_ROOT, "masuk oct11-17.xls")
        res_single = re_eng.run_reconciliation([c40], [it_masuk], direction="masuk")
        res_dup = re_eng.run_reconciliation([c40, c40], [it_masuk, it_masuk], direction="masuk")
        self.assertEqual(res_single["summary"]["total_ceisa_items"], res_dup["summary"]["total_ceisa_items"])
        self.assertEqual(res_single["summary"]["total_it_items"], res_dup["summary"]["total_it_items"])
        self.assertEqual(res_single["summary"]["perlu_diperbaiki_items_count"], res_dup["summary"]["perlu_diperbaiki_items_count"])

        # Overlapping different files with same document key should also replace rather than double
        xlsx_a = _build_xlsx({
            "HEADER": [
                ["NOMOR AJU", "KODE DOKUMEN", "NOMOR DAFTAR", "TANGGAL DAFTAR", "KODE VALUTA", "HARGA_PENYERAHAN"],
                ["AJU1", "40", "000123", "2026-10-12", "IDR", 10000],
            ],
            "BARANG": [
                ["NOMOR AJU", "SERI BARANG", "KODE BARANG", "URAIAN", "KODE SATUAN", "JUMLAH SATUAN", "HARGA PENYERAHAN"],
                ["AJU1", "1", "ITEM-A", "Barang A", "PCE", 5, 10000],
            ],
            "ENTITAS": [],
        })
        with tempfile.TemporaryDirectory() as td:
            p1 = os.path.join(td, "c1.xlsx")
            p2 = os.path.join(td, "c2.xlsx")
            with open(p1, "wb") as f:
                f.write(xlsx_a)
            with open(p2, "wb") as f:
                f.write(xlsx_a.replace(b"Barang A", b"Barang A Rev"))
            res = re_eng.run_reconciliation([p1, p2], [], direction="masuk")
            self.assertEqual(res["summary"]["total_ceisa_docs"], 1)
            self.assertEqual(res["summary"]["total_ceisa_items"], 1)
            self.assertEqual(res["perlu_ditambah_docs"][0]["total_qty"], 5.0)

    def test_missing_sheets_dtd_and_zip_bomb_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            # Missing HEADER/BARANG
            p_missing = os.path.join(td, "missing.xlsx")
            with open(p_missing, "wb") as f:
                f.write(_build_xlsx({"Sheet1": [["A"], ["B"]]}))
            with self.assertRaises(ValueError):
                re_eng.parse_ceisa_file(p_missing)

            # Leading slash target + inlineStr works
            p_abs = os.path.join(td, "abs.xlsx")
            with open(p_abs, "wb") as f:
                f.write(_build_xlsx({
                    "HEADER": [
                        ["NOMOR AJU", "KODE DOKUMEN", "NOMOR DAFTAR", "TANGGAL DAFTAR", "KODE VALUTA", "CIF"],
                        ["AJU2", "27", "000777", "2026-10-15", "USD", 50],
                    ],
                    "BARANG": [
                        ["NOMOR AJU", "SERI BARANG", "KODE BARANG", "URAIAN", "KODE SATUAN", "JUMLAH SATUAN", "CIF", "HARGA PENYERAHAN"],
                        ["AJU2", "1", "PART-X", "Part X", "PCE", 2, 50, 800000],
                    ],
                }, rel_prefix="/xl/"))
            hdrs, itms = re_eng.parse_ceisa_file(p_abs)
            self.assertIn(("BC 2.7", "777"), hdrs)
            self.assertEqual(itms[0]["nilai"], 50.0)
            self.assertEqual(itms[0]["valuta"], "USD")

            # DTD / ENTITY declaration rejected
            p_dtd = os.path.join(td, "dtd.xlsx")
            with zipfile.ZipFile(p_dtd, "w") as z:
                z.writestr("xl/workbook.xml", '<!DOCTYPE foo [<!ENTITY xxe "bar">]><workbook/>')
                z.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")
            with self.assertRaises(ValueError):
                re_eng.parse_ceisa_file(p_dtd)

            # Member exceeding uncompressed limit rejected
            p_big = os.path.join(td, "big.xlsx")
            old_limit = re_eng.MAX_XLSX_MEMBER_BYTES
            re_eng.MAX_XLSX_MEMBER_BYTES = 128
            try:
                with open(p_big, "wb") as f:
                    f.write(_build_xlsx({"HEADER": [["A"]], "BARANG": [["B"]]}))
                with self.assertRaises(ValueError):
                    re_eng.parse_ceisa_file(p_big)
            finally:
                re_eng.MAX_XLSX_MEMBER_BYTES = old_limit

    def test_xls_minifat_fat_cycle_signed_rk_and_multi_sheet(self):
        # Signed negative RK decoding
        neg_rk = (struct.unpack("<I", struct.pack("<i", -5 << 2))[0]) | 0x02
        self.assertEqual(re_eng._decode_rk(neg_rk), -5.0)
        neg_rk_div100 = (struct.unpack("<I", struct.pack("<i", -125 << 2))[0]) | 0x03
        self.assertEqual(re_eng._decode_rk(neg_rk_div100), -1.25)

        with tempfile.TemporaryDirectory() as td:
            # MiniFAT < 4 KB .xls with 2nd sheet that must not overwrite sheet 1
            s1_cells = [
                _biff_label(0, 0, "LAPORAN PEMASUKAN BARANG"),
                _biff_label(6, 2, "BC 4.0"),
                _biff_number(6, 3, 12345.0),
                _biff_label(6, 8, "SKU-1"),
                _biff_label(6, 9, "Sample Item"),
                _biff_label(6, 10, "PCS"),
                _biff_number(6, 11, 10.0),
                _biff_label(6, 12, "IDR"),
                _biff_number(6, 13, 50000.0),
            ]
            s2_cells = [
                _biff_label(6, 8, "WRONG-SHEET-SKU"),
                _biff_number(6, 11, 999.0),
            ]
            p_mini = os.path.join(td, "mini.xls")
            with open(p_mini, "wb") as f:
                f.write(_build_minifat_xls(s1_cells, second_sheet_cells=s2_cells))
            parsed = re_eng.parse_xls_it_inventory(p_mini, is_keluar=False)
            self.assertEqual(len(parsed), 1)
            self.assertEqual(parsed[0]["doc_no"], "12345")
            self.assertEqual(parsed[0]["item_code"], "SKU-1")
            self.assertEqual(parsed[0]["qty"], 10.0)

            # Corrupt FAT cycle triggers ValueError immediately (no hang)
            raw = bytearray(_build_minifat_xls(s1_cells))
            # Point FAT entry 1 (directory sector) back to itself -> cycle
            struct.pack_into("<I", raw, 512 + 4, 1)
            p_cycle = os.path.join(td, "cycle.xls")
            with open(p_cycle, "wb") as f:
                f.write(raw)
            with self.assertRaises(ValueError):
                re_eng.parse_xls_it_inventory(p_cycle, is_keluar=False)

    def test_export_xlsx_sanitizes_formula_injection(self):
        fake_results = {
            "summary": {
                "direction": "MASUK",
                "timestamp": "2026-11-27 10:00:00",
                "accuracy_rate": 0.0,
                "total_ceisa_docs": 1,
                "matched_docs_count": 0,
                "perlu_ditambah_docs_count": 1,
                "perlu_diperbaiki_items_count": 0,
                "menunggu_ceisa_docs_count": 0,
                "unmatched_it_docs_count": 0,
                "matched_items_count": 0,
            },
            "perlu_ditambah_docs": [{
                "doc_type": "BC 4.0",
                "nomor_daftar": "000111",
                "tanggal_daftar": "2026-10-12",
                "nomor_aju": "AJU111",
                "entitas": "=CMD|'/C calc'!A0",
                "total_items": 1,
                "total_qty": 5,
                "total_nilai": 1000,
                "valuta": "IDR",
                "rekomendasi": "+1+1",
            }],
            "perlu_diperbaiki_items": [],
            "menunggu_ceisa_docs": [],
            "unmatched_it_docs": [],
        }
        with tempfile.TemporaryDirectory() as td:
            out = os.path.join(td, "out.xlsx")
            re_eng.export_reconciliation_xlsx(fake_results, out)
            with zipfile.ZipFile(out) as z:
                sheet2 = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
                ET.fromstring(sheet2)
                self.assertIn("'=CMD|", sheet2)
                self.assertIn("'+1+1", sheet2)

    def test_splits_multi_field_discrepancies_into_separate_rows(self):
        from unittest.mock import patch

        ceisa_headers = {
            ("BC 4.0", "123456"): {
                "nomor_aju": "AJU123",
                "doc_type": "BC 4.0",
                "nomor_daftar": "123456",
                "tanggal_daftar": "2026-10-12",
                "valuta": "IDR",
                "entitas": "PT TEST",
                "total_nilai_header": 100000.0,
            }
        }
        ceisa_items = [{
            "doc_type": "BC 4.0",
            "nomor_daftar": "123456",
            "kode_barang": "ITEM01",
            "nama_barang": "Test Item",
            "satuan": "PCS",
            "qty": 10.0,
            "nilai": 100000.0,
        }]
        it_items = [{
            "doc_type": "BC 4.0",
            "doc_no": "123456",
            "doc_date": "2026-10-12",
            "direction": "MASUK",
            "entity": "PT TEST",
            "bpb_no": "BPB-1",
            "item_code": "ITEM01",
            "item_name": "Test Item",
            "unit": "KG",
            "qty": 12.0,
            "valuta": "IDR",
            "nilai": 150000.0,
        }]
        with tempfile.TemporaryDirectory() as td:
            c_path = os.path.join(td, "ceisa.xlsx")
            i_path = os.path.join(td, "it.xls")
            with open(c_path, "wb") as f:
                f.write(b"ceisa")
            with open(i_path, "wb") as f:
                f.write(b"it")
            with patch.object(re_eng, "parse_ceisa_file", return_value=(ceisa_headers, ceisa_items)), \
                 patch.object(re_eng, "parse_xls_it_inventory", return_value=it_items):
                res = re_eng.run_reconciliation([c_path], [i_path], direction="masuk")

        diffs = res["perlu_diperbaiki_items"]
        self.assertEqual(len(diffs), 3)
        self.assertEqual(res["summary"]["perlu_diperbaiki_items_count"], 3)
        self.assertEqual(
            [(d["status_badge"], d["diff_fields"]) for d in diffs],
            [
                ("Selisih Qty", ["qty"]),
                ("Selisih Nilai", ["nilai"]),
                ("Beda Satuan", ["satuan"]),
            ],
        )

    def test_description_comparison_normalizes_whitespace_and_case(self):
        from unittest.mock import patch

        ceisa_headers = {
            ("BC 4.0", "123456"): {
                "nomor_aju": "AJU123",
                "doc_type": "BC 4.0",
                "nomor_daftar": "123456",
                "tanggal_daftar": "2026-10-12",
                "valuta": "IDR",
                "entitas": "PT TEST",
                "total_nilai_header": 200000.0,
            }
        }
        ceisa_items = [
            {
                "doc_type": "BC 4.0",
                "nomor_daftar": "123456",
                "kode_barang": "SAME01",
                "nama_barang": '  BOLT   M4X10"  ',
                "satuan": "PCS",
                "qty": 10.0,
                "nilai": 100000.0,
            },
            {
                "doc_type": "BC 4.0",
                "nomor_daftar": "123456",
                "kode_barang": "DIFF01",
                "nama_barang": "BOLT M4X10",
                "satuan": "PCS",
                "qty": 10.0,
                "nilai": 100000.0,
            },
        ]
        it_items = [
            {
                "doc_type": "BC 4.0",
                "doc_no": "123456",
                "doc_date": "2026-10-12",
                "direction": "MASUK",
                "entity": "PT TEST",
                "bpb_no": "BPB-1",
                "item_code": "SAME01",
                "item_name": "bolt m4x10",
                "unit": "PCS",
                "qty": 10.0,
                "valuta": "IDR",
                "nilai": 100000.0,
            },
            {
                "doc_type": "BC 4.0",
                "doc_no": "123456",
                "doc_date": "2026-10-12",
                "direction": "MASUK",
                "entity": "PT TEST",
                "bpb_no": "BPB-1",
                "item_code": "DIFF01",
                "item_name": "NUT M4",
                "unit": "PCS",
                "qty": 10.0,
                "valuta": "IDR",
                "nilai": 100000.0,
            },
        ]
        with tempfile.TemporaryDirectory() as td:
            c_path = os.path.join(td, "ceisa.xlsx")
            i_path = os.path.join(td, "it.xls")
            with open(c_path, "wb") as f:
                f.write(b"ceisa")
            with open(i_path, "wb") as f:
                f.write(b"it")
            with patch.object(re_eng, "parse_ceisa_file", return_value=(ceisa_headers, ceisa_items)), \
                 patch.object(re_eng, "parse_xls_it_inventory", return_value=it_items):
                res = re_eng.run_reconciliation([c_path], [i_path], direction="masuk")

        diffs = res["perlu_diperbaiki_items"]
        self.assertEqual(len(diffs), 1)
        self.assertEqual(diffs[0]["kode_barang"], "DIFF01")
        self.assertEqual(diffs[0]["status_badge"], "Beda Uraian")
        self.assertEqual(diffs[0]["diff_fields"], ["uraian"])
        self.assertEqual(diffs[0]["nama_barang_ceisa"], "BOLT M4X10")
        self.assertEqual(diffs[0]["nama_barang_it"], "NUT M4")

        with tempfile.TemporaryDirectory() as td:
            out_xlsx = os.path.join(td, "out.xlsx")
            re_eng.export_reconciliation_xlsx(res, out_xlsx)
            with zipfile.ZipFile(out_xlsx) as z:
                sheet3 = z.read("xl/worksheets/sheet3.xml").decode("utf-8")
                ET.fromstring(sheet3)
                self.assertIn("PEMASOK / PENERIMA", sheet3)
                self.assertIn("URAIAN CEISA", sheet3)
                self.assertIn("URAIAN IT INVENTORY", sheet3)
                self.assertIn("PT TEST", sheet3)
                self.assertIn("BOLT M4X10", sheet3)
                self.assertIn("NUT M4", sheet3)
                self.assertNotIn("REKOMENDASI", sheet3)

    def test_date_mismatch_emits_beda_tanggal_docs_only_when_both_non_empty(self):
        from unittest.mock import patch

        ceisa_headers = {
            ("BC 4.0", "111111"): {
                "nomor_aju": "AJU111",
                "doc_type": "BC 4.0",
                "nomor_daftar": "111111",
                "tanggal_daftar": "2026-10-12",
                "valuta": "IDR",
                "entitas": "PT TEST",
                "total_nilai_header": 100000.0,
            },
            ("BC 4.0", "222222"): {
                "nomor_aju": "AJU222",
                "doc_type": "BC 4.0",
                "nomor_daftar": "222222",
                "tanggal_daftar": "2026-10-12",
                "valuta": "IDR",
                "entitas": "PT TEST",
                "total_nilai_header": 100000.0,
            },
        }
        ceisa_items = [
            {
                "doc_type": "BC 4.0",
                "nomor_daftar": "111111",
                "kode_barang": "ITEM01",
                "nama_barang": "Test Item",
                "satuan": "PCS",
                "qty": 10.0,
                "nilai": 100000.0,
            },
            {
                "doc_type": "BC 4.0",
                "nomor_daftar": "222222",
                "kode_barang": "ITEM02",
                "nama_barang": "Test Item 2",
                "satuan": "PCS",
                "qty": 10.0,
                "nilai": 100000.0,
            },
        ]
        it_items = [
            {
                "doc_type": "BC 4.0",
                "doc_no": "111111",
                "doc_date": "2026-10-13",
                "direction": "MASUK",
                "entity": "PT TEST",
                "bpb_no": "BPB-1",
                "item_code": "ITEM01",
                "item_name": "Test Item",
                "unit": "PCS",
                "qty": 10.0,
                "valuta": "IDR",
                "nilai": 100000.0,
            },
            {
                "doc_type": "BC 4.0",
                "doc_no": "222222",
                "doc_date": "",
                "direction": "MASUK",
                "entity": "PT TEST",
                "bpb_no": "BPB-2",
                "item_code": "ITEM02",
                "item_name": "Test Item 2",
                "unit": "PCS",
                "qty": 10.0,
                "valuta": "IDR",
                "nilai": 100000.0,
            },
        ]
        with tempfile.TemporaryDirectory() as td:
            c_path = os.path.join(td, "ceisa.xlsx")
            i_path = os.path.join(td, "it.xls")
            with open(c_path, "wb") as f:
                f.write(b"ceisa")
            with open(i_path, "wb") as f:
                f.write(b"it")
            with patch.object(re_eng, "parse_ceisa_file", return_value=(ceisa_headers, ceisa_items)), \
                 patch.object(re_eng, "parse_xls_it_inventory", return_value=it_items):
                res = re_eng.run_reconciliation([c_path], [i_path], direction="masuk")

            self.assertEqual(res["summary"]["beda_tanggal_docs_count"], 1)
            self.assertEqual(len(res["beda_tanggal_docs"]), 1)
            self.assertEqual(res["beda_tanggal_docs"][0]["nomor_daftar"], "111111")
            self.assertEqual(res["beda_tanggal_docs"][0]["tanggal_ceisa"], "2026-10-12")
            self.assertEqual(res["beda_tanggal_docs"][0]["tanggal_it"], "2026-10-13")

            out_xlsx = os.path.join(td, "out.xlsx")
            re_eng.export_reconciliation_xlsx(res, out_xlsx)
            with zipfile.ZipFile(out_xlsx) as z:
                wb = z.read("xl/workbook.xml").decode("utf-8")
                self.assertIn("Beda_Tanggal", wb)

    def test_entitas_priority_is_direction_aware_for_masuk_and_keluar(self):
        raw = _build_xlsx({
            "HEADER": [
                ["NOMOR AJU", "KODE DOKUMEN", "NOMOR DAFTAR", "TANGGAL DAFTAR", "KODE VALUTA", "HARGA_PENYERAHAN"],
                ["AJU01", "40", "111111", "2026-10-12", "IDR", 100000],
                ["AJU02", "27", "222222", "2026-10-12", "IDR", 100000],
                ["AJU03", "23", "333333", "2026-10-12", "USD", 1000],
            ],
            "BARANG": [
                ["NOMOR AJU", "KODE BARANG", "URAIAN", "KODE SATUAN", "JUMLAH SATUAN", "HARGA_PENYERAHAN"],
                ["AJU01", "ITEM1", "Barang 1", "PCS", 10, 100000],
                ["AJU02", "ITEM2", "Barang 2", "PCS", 10, 100000],
                ["AJU03", "ITEM3", "Barang 3", "PCS", 10, 1000],
            ],
            "ENTITAS": [
                ["NOMOR AJU", "KODE ENTITAS", "NAMA ENTITAS"],
                ["AJU01", "3", "PT SENDIRI"],
                ["AJU01", "7", "PT SENDIRI"],
                ["AJU01", "9", "PT PEMASOK MASUK"],
                ["AJU02", "3", "PT TPB ASAL"],
                ["AJU02", "7", "PT SENDIRI"],
                ["AJU02", "8", "PT PENERIMA KELUAR"],
                ["AJU03", "3", "PT SENDIRI"],
                ["AJU03", "5", "SUPPLIER BC23"],
                ["AJU03", "7", "PT SENDIRI"],
            ],
        })
        with tempfile.TemporaryDirectory() as td:
            xlsx_path = os.path.join(td, "ceisa.xlsx")
            with open(xlsx_path, "wb") as f:
                f.write(raw)
            hdrs_in, _ = re_eng.parse_ceisa_file(xlsx_path, direction="masuk")
            self.assertEqual(hdrs_in[("BC 4.0", "111111")]["entitas"], "PT PEMASOK MASUK")
            self.assertEqual(hdrs_in[("BC 2.7", "222222")]["entitas"], "PT TPB ASAL")
            self.assertEqual(hdrs_in[("BC 2.3", "333333")]["entitas"], "SUPPLIER BC23")

            hdrs_out, _ = re_eng.parse_ceisa_file(xlsx_path, direction="keluar")
            self.assertEqual(hdrs_out[("BC 2.7", "222222")]["entitas"], "PT PENERIMA KELUAR")

    def test_item_code_with_and_without_dot_are_distinct(self):
        self.assertNotEqual(
            re_eng.normalize_item_code("ABC."),
            re_eng.normalize_item_code("ABC"),
        )
        self.assertNotEqual(
            re_eng.normalize_item_code("A.1"),
            re_eng.normalize_item_code("A1"),
        )


if __name__ == "__main__":
    unittest.main()
