#!/usr/bin/env python3
"""
reconcile_engine.py
Engine Rekonsiliasi Dokumen Pabean CEISA (Ground Truth) vs IT Inventory (Masuk & Keluar)
Level 1: Dokumen / Header
Level 2: Detail Barang, Quantity, Satuan
Level 3: Nilai / Harga Barang (Rupiah / Valuta)
"""

import os
import re
import struct
import zipfile
import collections
import datetime
import xml.etree.ElementTree as ET
import xml.sax.saxutils

_INVALID_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def sanitize_xml_text(text: str) -> str:
    """Remove control characters illegal in XML 1.0."""
    return _INVALID_XML_CHARS_RE.sub("", text)


def _format_number(val: float) -> str:
    """Format a numeric value with thousands separators and no trailing .0."""
    s = f"{val:,.4f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s

MASUK_CEISA_TYPES = {"BC 4.0", "BC 2.7", "BC 2.3"}
KELUAR_CEISA_TYPES = {"BC 4.1", "BC 3.0", "BC 2.7", "BC 2.5"}

_DOC_TYPE_PATTERNS = [
    (re.compile(r"2\.7|(?:^|\D)27(?:\.0)?(?:\D|$)"), "BC 2.7"),
    (re.compile(r"4\.0|(?:^|\D)40(?:\.0)?(?:\D|$)"), "BC 4.0"),
    (re.compile(r"4\.1|(?:^|\D)41(?:\.0)?(?:\D|$)"), "BC 4.1"),
    (re.compile(r"2\.3|(?:^|\D)23(?:\.0)?(?:\D|$)"), "BC 2.3"),
    (re.compile(r"3\.0|(?:^|\D)30(?:\.0)?(?:\D|$)"), "BC 3.0"),
    (re.compile(r"2\.5|(?:^|\D)25(?:\.0)?(?:\D|$)"), "BC 2.5"),
]


# Normalisasi Jenis Dokumen
def normalize_doc_type(raw):
    s = str(raw).strip().upper()
    for pattern, canonical in _DOC_TYPE_PATTERNS:
        if pattern.search(s):
            return canonical
    return s

# Normalisasi Nomor Dokumen (menghilangkan leading zeros agar matching konsisten)
def normalize_doc_no(raw):
    s = str(raw).strip()
    clean = s.lstrip("0")
    return clean if clean else "0"

# Normalisasi Kode Barang
def normalize_item_code(raw):
    s = str(raw).strip().upper()
    return s.rstrip(".")

# Normalisasi Satuan
def normalize_unit(raw):
    s = str(raw).strip().upper()
    if s in ["PCE", "PCS", "PIECE", "PIECES"]:
        return "PCE"
    if s in ["NIU", "UNIT", "UNT"]:
        return "NIU"
    if s in ["KGM", "KG"]:
        return "KGM"
    if s in ["MTR", "METER"]:
        return "MTR"
    return s

def format_excel_date(raw):
    if not raw:
        return ""
    if isinstance(raw, (int, float)):
        try:
            # Excel base date: 1899-12-30
            dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(raw))
            return dt.strftime("%Y-%m-%d")
        except:
            return str(raw)
    s = str(raw).strip()
    return s.split("T")[0] if "T" in s else s

# -------------------------------------------------------------
# Parser CEISA (.xlsx)
# -------------------------------------------------------------
def parse_ceisa_file(filepath, default_doc_type=""):
    if not os.path.exists(filepath):
        return {}, []
    if not zipfile.is_zipfile(filepath):
        raise ValueError(f"File CEISA '{os.path.basename(filepath)}' bukan file .xlsx yang valid.")

    with zipfile.ZipFile(filepath) as z:
        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_tree = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_tree.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                shared_strings.append("".join(si.itertext()))

        wb_tree = ET.fromstring(z.read("xl/workbook.xml"))
        rels_tree = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            r.attrib.get("Id"): "xl/" + r.attrib.get("Target")
            for r in rels_tree.findall(".//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        }
        sheet_targets = {
            s.attrib.get("name"): rel_map.get(s.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
            for s in wb_tree.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet")
        }

        def read_sheet(target_path):
            if not target_path or target_path not in z.namelist():
                return []
            s_tree = ET.fromstring(z.read(target_path))
            rows = s_tree.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row")
            if not rows:
                return []

            headers = {}
            for c in rows[0].findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c"):
                v = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                t = c.attrib.get("t")
                val = shared_strings[int(v.text)] if (v is not None and t == "s") else (v.text if v is not None else "")
                headers["".join(filter(str.isalpha, c.attrib.get("r")))] = val.strip()

            data = []
            for r in rows[1:]:
                row_map = {}
                for c in r.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c"):
                    v = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                    t = c.attrib.get("t")
                    val = shared_strings[int(v.text)] if (v is not None and t == "s") else (v.text if v is not None else "")
                    col_letter = "".join(filter(str.isalpha, c.attrib.get("r")))
                    row_map[headers.get(col_letter, col_letter)] = val.strip()
                data.append(row_map)
            return data

        headers_rows = read_sheet(sheet_targets.get("HEADER"))
        barang_rows = read_sheet(sheet_targets.get("BARANG"))
        entitas_rows = read_sheet(sheet_targets.get("ENTITAS"))

        # Map entitas (penerima / pemasok)
        entitas_by_aju = {}
        for e in entitas_rows:
            aju = e.get("NOMOR AJU", "").strip()
            nama_ent = (e.get("NAMA") or e.get("NAMA ENTITAS") or "").strip()
            kode_ent = e.get("KODE ENTITAS", "").strip()
            # Prioritaskan kode entitas penerima (3) atau pengirim/pemasok (7 / 8)
            if aju and nama_ent:
                if aju not in entitas_by_aju or kode_ent in ["3", "7", "8"]:
                    entitas_by_aju[aju] = nama_ent

        # Headers indexed by (doc_type, norm_doc_no) and by nomor_aju
        headers_by_key = {}
        aju_to_header = {}

        for h in headers_rows:
            aju = h.get("NOMOR AJU", "").strip()
            raw_dtype = h.get("KODE DOKUMEN", "") or default_doc_type
            dtype = normalize_doc_type(raw_dtype)
            no_daftar = h.get("NOMOR DAFTAR", "").strip()
            tgl_daftar = format_excel_date(h.get("TANGGAL DAFTAR", ""))
            valuta = h.get("KODE VALUTA", "IDR").strip() or "IDR"

            # Hitung total nilai header
            nilai_total = 0.0
            for k in ["HARGA_PENYERAHAN", "CIF", "HARGA PENYERAHAN", "DASAR PENGENAAN PAJAK", "NILAI BARANG", "FOB"]:
                if h.get(k):
                    try:
                        v = float(h.get(k))
                        if v > 0:
                            nilai_total = v
                            break
                    except:
                        pass

            hdr_info = {
                "doc_type": dtype,
                "nomor_aju": aju,
                "nomor_daftar": no_daftar,
                "tanggal_daftar": tgl_daftar,
                "valuta": valuta,
                "nilai_total": nilai_total,
                "entitas": entitas_by_aju.get(aju, ""),
                "kantor": h.get("KODE KANTOR", ""),
                "tujuan": h.get("KODE TUJUAN PENGIRIMAN", ""),
            }

            if aju:
                aju_to_header[aju] = hdr_info

            norm_no = normalize_doc_no(no_daftar)
            if norm_no and norm_no != "0":
                headers_by_key[(dtype, norm_no)] = hdr_info

        # Barang items
        items = []
        for b in barang_rows:
            aju = b.get("NOMOR AJU", "").strip()
            h_info = aju_to_header.get(aju, {})
            dtype = h_info.get("doc_type", default_doc_type)
            no_daftar = h_info.get("nomor_daftar", "")

            try:
                qty = float(b.get("JUMLAH SATUAN", 0))
            except:
                qty = 0.0

            nilai = 0.0
            for k in ["HARGA PENYERAHAN", "CIF", "NILAI BARANG", "HARGA PEROLEHAN", "FOB"]:
                if b.get(k):
                    try:
                        v = float(b.get(k))
                        if v > 0:
                            nilai = v
                            break
                    except:
                        pass

            item_obj = {
                "source": "CEISA",
                "doc_type": dtype,
                "nomor_aju": aju,
                "nomor_daftar": no_daftar,
                "tanggal_daftar": h_info.get("tanggal_daftar", ""),
                "entitas": h_info.get("entitas", ""),
                "seri_barang": b.get("SERI BARANG", "").strip(),
                "kode_barang": b.get("KODE BARANG", "").strip(),
                "nama_barang": b.get("URAIAN", "").strip(),
                "satuan": normalize_unit(b.get("KODE SATUAN", "")),
                "satuan_raw": b.get("KODE SATUAN", "").strip(),
                "qty": qty,
                "nilai": nilai,
            }
            items.append(item_obj)

        return headers_by_key, items

# -------------------------------------------------------------
# Parser IT Inventory (.xls BIFF8)
# -------------------------------------------------------------
def parse_xls_it_inventory(filepath, is_keluar=None):
    if not os.path.exists(filepath):
        return []

    with open(filepath, "rb") as f:
        data = f.read()

    # OLE Compound File sector reader
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError(f"File IT Inventory '{os.path.basename(filepath)}' bukan file .xls (BIFF8) yang valid.")

    sector_size = 1 << struct.unpack_from("<H", data, 30)[0]
    dir_first_sector = struct.unpack_from("<I", data, 48)[0]
    difat_first_sector = struct.unpack_from("<I", data, 68)[0]
    num_difat_sectors = struct.unpack_from("<I", data, 72)[0]

    difat = [struct.unpack_from("<I", data, 76 + 4*i)[0] for i in range(109)]
    d_sec = difat_first_sector
    for _ in range(num_difat_sectors):
        if d_sec >= 0xFFFFFFFC:
            break
        sec_offset = 512 + d_sec * sector_size
        if sec_offset + sector_size > len(data):
            break
        entries = struct.unpack_from(f"<{sector_size//4}I", data, sec_offset)
        difat.extend(entries[:-1])
        d_sec = entries[-1]

    fat = []
    for s_idx in difat:
        if s_idx >= 0xFFFFFFFC:
            continue
        sec_offset = 512 + s_idx * sector_size
        if sec_offset + sector_size <= len(data):
            fat.extend(struct.unpack_from(f"<{sector_size//4}I", data, sec_offset))

    dir_data = bytearray()
    s = dir_first_sector
    while s < 0xFFFFFFFC and s < len(fat):
        sec_offset = 512 + s * sector_size
        dir_data.extend(data[sec_offset:sec_offset+sector_size])
        s = fat[s]

    wb_data = None
    for i in range(0, len(dir_data), 128):
        entry = dir_data[i:i+128]
        name_len = struct.unpack_from("<H", entry, 64)[0]
        name = entry[:name_len].decode("utf-16le", errors="ignore").rstrip("\x00")
        start_sec = struct.unpack_from("<I", entry, 116)[0]
        size = struct.unpack_from("<Q", entry, 120)[0]
        if name.lower() in ["workbook", "book"]:
            wb_data = bytearray()
            curr = start_sec
            while curr < 0xFFFFFFFC and curr < len(fat):
                sec_offset = 512 + curr * sector_size
                wb_data.extend(data[sec_offset:sec_offset+sector_size])
                curr = fat[curr]
            wb_data = wb_data[:size]
            break

    if not wb_data:
        return []

    # Collect SST blocks (SST record and any immediately following CONTINUE records)
    pos = 0
    sst_blocks = []
    while pos + 4 <= len(wb_data):
        rec_type, rec_len = struct.unpack_from("<HH", wb_data, pos)
        if rec_type == 0x00FC: # SST
            sst_blocks.append(wb_data[pos+4:pos+4+rec_len])
            cur = pos + 4 + rec_len
            while cur + 4 <= len(wb_data):
                nt, nl = struct.unpack_from("<HH", wb_data, cur)
                if nt == 0x003C: # CONTINUE
                    sst_blocks.append(wb_data[cur+4:cur+4+nl])
                    cur += 4 + nl
                else:
                    break
            break
        pos += 4 + rec_len

    class BiffRecordReader:
        def __init__(self, blocks):
            self.blocks = blocks
            self.b_idx = 0
            self.offset = 0

        def eof(self):
            return self.b_idx >= len(self.blocks)

        def read_bytes(self, n):
            res = bytearray()
            while n > 0 and self.b_idx < len(self.blocks):
                cur_block = self.blocks[self.b_idx]
                avail = len(cur_block) - self.offset
                take = min(n, avail)
                res.extend(cur_block[self.offset:self.offset+take])
                self.offset += take
                n -= take
                if self.offset >= len(cur_block):
                    self.b_idx += 1
                    self.offset = 0
            return bytes(res)

        def read_string_chars(self, cch, is_unicode):
            chars = []
            rem_chars = cch
            cur_u = is_unicode

            while rem_chars > 0 and self.b_idx < len(self.blocks):
                cur_block = self.blocks[self.b_idx]
                bytes_per_char = 2 if cur_u else 1
                avail_bytes = len(cur_block) - self.offset
                avail_chars = avail_bytes // bytes_per_char

                take_chars = min(rem_chars, avail_chars)
                take_bytes = take_chars * bytes_per_char
                raw = cur_block[self.offset:self.offset+take_bytes]
                self.offset += take_bytes
                rem_chars -= take_chars

                if cur_u:
                    chars.append(raw.decode("utf-16le", errors="ignore"))
                else:
                    chars.append(raw.decode("latin1", errors="ignore"))

                if rem_chars > 0 and self.offset >= len(cur_block):
                    self.b_idx += 1
                    self.offset = 0
                    if self.b_idx < len(self.blocks):
                        # Next CONTINUE block starts with 1-byte compression flag
                        cur_u = bool(self.blocks[self.b_idx][0] & 0x01)
                        self.offset = 1 # skip compression flag

            return "".join(chars)

    sst = []
    if sst_blocks:
        reader = BiffRecordReader(sst_blocks)
        header_bytes = reader.read_bytes(8)
        if len(header_bytes) == 8:
            total_strings, uniq_strings = struct.unpack("<II", header_bytes)
            for _ in range(uniq_strings):
                if reader.eof():
                    break
                len_bytes = reader.read_bytes(3)
                if len(len_bytes) < 3:
                    break
                cch = struct.unpack("<H", len_bytes[:2])[0]
                flags = len_bytes[2]
                is_u = bool(flags & 0x01)
                rich = bool(flags & 0x08)
                ext = bool(flags & 0x04)

                rc = 0
                if rich:
                    rc_bytes = reader.read_bytes(2)
                    if len(rc_bytes) == 2:
                        rc = struct.unpack("<H", rc_bytes)[0]
                el = 0
                if ext:
                    el_bytes = reader.read_bytes(4)
                    if len(el_bytes) == 4:
                        el = struct.unpack("<I", el_bytes)[0]

                s = reader.read_string_chars(cch, is_u)
                if rc > 0:
                    reader.read_bytes(rc * 4)
                if el > 0:
                    reader.read_bytes(el)

                sst.append(s)

    # Parse cells
    cells = {}
    pos = 0
    while pos + 4 <= len(wb_data):
        rec_type, rec_len = struct.unpack_from("<HH", wb_data, pos)
        rec = wb_data[pos+4:pos+4+rec_len]
        pos += 4 + rec_len
        if rec_type == 0x00FD: # LABELSST
            r, c, xf, idx = struct.unpack_from("<HHHI", rec, 0)
            cells[(r, c)] = sst[idx] if idx < len(sst) else ""
        elif rec_type == 0x0204: # LABEL (BIFF8 UnicodeString)
            if len(rec) >= 9:
                r, c, xf, cch, flags = struct.unpack_from("<HHHHB", rec, 0)
                is_u = bool(flags & 0x01)
                char_bytes = cch * 2 if is_u else cch
                cells[(r, c)] = rec[9:9+char_bytes].decode("utf-16le" if is_u else "latin1", errors="ignore")
        elif rec_type == 0x0203: # NUMBER
            r, c, xf = struct.unpack_from("<HHH", rec, 0)
            cells[(r, c)] = struct.unpack_from("<d", rec, 6)[0]
        elif rec_type == 0x027E: # RK
            r, c, xf, rk = struct.unpack_from("<HHHI", rec, 0)
            v = (rk >> 2) if (rk & 0x02) else struct.unpack("<d", struct.pack("<II", 0, rk & 0xfffffffc))[0]
            if rk & 0x01:
                v /= 100.0
            cells[(r, c)] = v
        elif rec_type == 0x00BD: # MULRK
            r, fc = struct.unpack_from("<HH", rec, 0)
            lc = struct.unpack_from("<H", rec, rec_len - 2)[0]
            off = 4
            for c in range(fc, lc + 1):
                xf, rk = struct.unpack_from("<HI", rec, off)
                off += 6
                v = (rk >> 2) if (rk & 0x02) else struct.unpack("<d", struct.pack("<II", 0, rk & 0xfffffffc))[0]
                if rk & 0x01:
                    v /= 100.0
                cells[(r, c)] = v

    # Deteksi & validasi arah laporan (MASUK vs KELUAR) dari header sel
    header_text = " ".join(
        str(v).upper() for (r, _c), v in cells.items() if r <= 6 and isinstance(v, str)
    )
    detected_keluar = None
    if "PENGELUARAN" in header_text:
        detected_keluar = True
    elif "PEMASUKAN" in header_text or "PEMASUKKAN" in header_text:
        detected_keluar = False

    if is_keluar is None:
        if detected_keluar is not None:
            is_keluar = detected_keluar
        else:
            is_keluar = (
                b"PENGELUARAN" in data
                or "PENGELUARAN".encode("utf-16le") in data
                or "keluar" in os.path.basename(filepath).lower()
            )
    elif detected_keluar is not None and detected_keluar != is_keluar:
        expected = "Pengeluaran (Keluar)" if is_keluar else "Pemasukan (Masuk)"
        actual = "Laporan Pengeluaran" if detected_keluar else "Laporan Pemasukan"
        raise ValueError(
            f"File '{os.path.basename(filepath)}' adalah {actual}, tidak sesuai dengan pilihan {expected}."
        )

    items = []
    max_r = max((r for r, c in cells.keys()), default=0)
    start_r = 7 if is_keluar else 6

    keluar_doc_col = 3
    if is_keluar:
        for (r, c), v in cells.items():
            if r <= 6 and isinstance(v, str) and v.strip().upper() == "JENIS" and c in (3, 4, 5):
                keluar_doc_col = c
                break

    cur_doc_type = ""
    cur_doc_no = ""
    cur_doc_date = ""
    cur_bpb_no = ""
    cur_bpb_date = ""
    cur_entity = ""

    for r in range(start_r, max_r + 1):
        if is_keluar:
            for cand_col in (3, 4, 5):
                cand_val = str(cells.get((r, cand_col), "")).strip().upper()
                if cand_val.startswith("BC ") or cand_val.startswith("BC."):
                    keluar_doc_col = cand_col
                    break
            c0 = keluar_doc_col
            dtype = str(cells.get((r, c0), "")).strip()
            dno = str(cells.get((r, c0 + 2), "")).strip()
            ddate = cells.get((r, c0 + 4), "")
            bpb_no = str(cells.get((r, c0 + 6), "")).strip()
            bpb_date = cells.get((r, c0 + 8), "")
            entity = str(cells.get((r, c0 + 10), "")).strip()
            item_code = str(cells.get((r, c0 + 13), "")).strip()
            item_name = str(cells.get((r, c0 + 15), "")).strip()
            unit = str(cells.get((r, c0 + 17), "")).strip()
            qty = cells.get((r, c0 + 19), 0)
            valuta = str(cells.get((r, c0 + 21), "")).strip()
            nilai = cells.get((r, c0 + 23), 0)
            nopol = str(cells.get((r, c0 + 25), "")).strip()
        else:
            dtype = str(cells.get((r, 2), "")).strip()
            dno = str(cells.get((r, 3), "")).strip()
            ddate = cells.get((r, 4), "")
            bpb_no = str(cells.get((r, 5), "")).strip()
            bpb_date = cells.get((r, 6), "")
            entity = str(cells.get((r, 7), "")).strip()
            item_code = str(cells.get((r, 8), "")).strip()
            item_name = str(cells.get((r, 9), "")).strip()
            unit = str(cells.get((r, 10), "")).strip()
            qty = cells.get((r, 11), 0)
            valuta = str(cells.get((r, 12), "")).strip()
            nilai = cells.get((r, 13), 0)
            nopol = str(cells.get((r, 14), "")).strip()

        if dtype:
            cur_doc_type = dtype
        if dno:
            cur_doc_no = dno
        if ddate:
            cur_doc_date = ddate
        if bpb_no:
            cur_bpb_no = bpb_no
        if bpb_date:
            cur_bpb_date = bpb_date
        if entity:
            cur_entity = entity

        if item_code or item_name or qty:
            try:
                qty_f = float(qty)
            except:
                qty_f = 0.0
            try:
                nilai_f = float(nilai)
            except:
                nilai_f = 0.0

            items.append({
                "source": "IT_INVENTORY",
                "row": r + 1,
                "direction": "KELUAR" if is_keluar else "MASUK",
                "doc_type": normalize_doc_type(cur_doc_type),
                "doc_type_raw": cur_doc_type,
                "doc_no": cur_doc_no,
                "doc_date": format_excel_date(cur_doc_date),
                "bpb_no": cur_bpb_no,
                "bpb_date": format_excel_date(cur_bpb_date),
                "entity": cur_entity,
                "item_code": item_code,
                "item_name": item_name,
                "unit": normalize_unit(unit),
                "unit_raw": unit,
                "qty": qty_f,
                "valuta": valuta or "IDR",
                "nilai": nilai_f,
                "nopol": nopol,
            })

    return items

# -------------------------------------------------------------
# Engine Rekonsiliasi (Ground Truth: CEISA)
# -------------------------------------------------------------
def run_reconciliation(ceisa_files, it_files, direction=None):
    """
    ceisa_files: list of filepaths OR list of tuples [(filepath, default_doc_type)]
    it_files: list of filepaths OR list of tuples [(filepath, is_keluar)]
    direction: optional 'masuk' or 'keluar' to enforce IT Inventory report direction
    """
    forced_keluar = None
    if direction is not None:
        dir_norm = str(direction).strip().lower()
        if dir_norm == "masuk":
            forced_keluar = False
        elif dir_norm == "keluar":
            forced_keluar = True
        else:
            raise ValueError(f"Jenis laporan IT Inventory tidak valid: '{direction}'.")

    # 1. Parse all CEISA files
    all_ceisa_headers = {}
    all_ceisa_items = []
    provided_ceisa_types = set()

    for item in ceisa_files:
        if isinstance(item, (tuple, list)):
            path = item[0]
            dtype = item[1] if len(item) > 1 else ""
        else:
            path = item
            dtype = ""

        if os.path.exists(path):
            hdrs, itms = parse_ceisa_file(path, dtype)
            # Detect doc types present in headers
            file_types = {dt for (dt, _) in hdrs.keys()}
            if forced_keluar is not None:
                allowed = KELUAR_CEISA_TYPES if forced_keluar else MASUK_CEISA_TYPES
                disallowed = sorted(dt for dt in file_types if dt not in allowed)
                if disallowed:
                    mode_label = "Keluar" if forced_keluar else "Masuk"
                    allowed_str = ", ".join(sorted(allowed))
                    raise ValueError(
                        f"File CEISA '{os.path.basename(path)}' memuat {', '.join(disallowed)}, tidak sesuai dengan mode {mode_label} (hanya mendukung: {allowed_str})."
                    )
            provided_ceisa_types.update(file_types)
            all_ceisa_headers.update(hdrs)
            all_ceisa_items.extend(itms)

    # 2. Parse all IT Inventory files
    all_it_items = []
    for item in it_files:
        if isinstance(item, (tuple, list)):
            path = item[0]
            is_keluar = item[1] if len(item) > 1 else forced_keluar
        else:
            path = item
            is_keluar = forced_keluar

        if os.path.exists(path):
            items = parse_xls_it_inventory(path, is_keluar)
            all_it_items.extend(items)

    # 3. Group IT Inventory items by document key: (doc_type, norm_doc_no)
    it_docs = collections.defaultdict(list)
    it_headers = {}
    for item in all_it_items:
        dtype = item["doc_type"]
        norm_no = normalize_doc_no(item["doc_no"])
        key = (dtype, norm_no)
        it_docs[key].append(item)
        if key not in it_headers:
            it_headers[key] = {
                "doc_type": dtype,
                "doc_no": item["doc_no"],
                "doc_date": item["doc_date"],
                "direction": item["direction"],
                "entity": item["entity"],
                "bpb_no": item["bpb_no"],
            }

    # 4. Group CEISA items by document key: (doc_type, norm_doc_no)
    ceisa_docs = collections.defaultdict(list)
    for item in all_ceisa_items:
        dtype = item["doc_type"]
        norm_no = normalize_doc_no(item["nomor_daftar"])
        key = (dtype, norm_no)
        ceisa_docs[key].append(item)

    # ---------------------------------------------------------
    # Kategori Hasil Rekonsiliasi
    # ---------------------------------------------------------
    perlu_ditambah_docs = []      # Ada di CEISA tapi belum ada di IT Inventory
    perlu_diperbaiki_items = []   # Ada di kedua sisi tapi beda Qty atau beda Nilai
    menunggu_ceisa_docs = []      # Ada di IT Inventory tapi jenisnya belum ada file CEISA (misal BC 2.3)
    unmatched_it_docs = []        # Dokumen IT Inventory jenisnya didukung tp nomor tdk ditemukan di CEISA
    matched_items = []            # Cocok 100%

    matched_doc_keys = set()
    total_ceisa_docs = len(all_ceisa_headers)
    total_it_docs = len(it_headers)

    # Check CEISA Ground Truth against IT Inventory
    for key, c_hdr in all_ceisa_headers.items():
        dtype, norm_no = key
        c_items = ceisa_docs.get(key, [])
        total_c_qty = sum(x["qty"] for x in c_items)
        total_c_nilai = sum(x["nilai"] for x in c_items)

        if key not in it_docs:
            # Dokumen ada di CEISA tapi belum ada di IT Inventory sama sekali
            perlu_ditambah_docs.append({
                "status": "DOKUMEN_BELUM_DIINPUT",
                "doc_type": dtype,
                "nomor_aju": c_hdr["nomor_aju"],
                "nomor_daftar": c_hdr["nomor_daftar"],
                "tanggal_daftar": c_hdr["tanggal_daftar"],
                "entitas": c_hdr["entitas"],
                "total_items": len(c_items),
                "total_qty": total_c_qty,
                "total_nilai": total_c_nilai,
                "valuta": c_hdr["valuta"],
                "rekomendasi": "Input seluruh dokumen dan barang ini ke sistem IT Inventory (Pemasukan/Pengeluaran).",
                "items": c_items
            })
        else:
            # Dokumen ada di kedua sisi -> Cek detail barang (Level 2 & 3)
            matched_doc_keys.add(key)
            i_items = it_docs[key]
            i_hdr = it_headers[key]

            # Aggregasi items by normalized item_code
            ceisa_code_map = collections.defaultdict(lambda: {"qty": 0.0, "nilai": 0.0, "items": []})
            for itm in c_items:
                c_code = normalize_item_code(itm["kode_barang"])
                ceisa_code_map[c_code]["qty"] += itm["qty"]
                ceisa_code_map[c_code]["nilai"] += itm["nilai"]
                ceisa_code_map[c_code]["items"].append(itm)

            it_code_map = collections.defaultdict(lambda: {"qty": 0.0, "nilai": 0.0, "items": []})
            for itm in i_items:
                i_code = normalize_item_code(itm["item_code"])
                it_code_map[i_code]["qty"] += itm["qty"]
                it_code_map[i_code]["nilai"] += itm["nilai"]
                it_code_map[i_code]["items"].append(itm)

            all_codes = set(ceisa_code_map.keys()) | set(it_code_map.keys())

            for code in sorted(all_codes):
                c_info = ceisa_code_map.get(code)
                i_info = it_code_map.get(code)

                if c_info and not i_info:
                    # Item ada di CEISA tapi tidak ada di IT Inventory
                    rep_itm = c_info["items"][0]
                    perlu_diperbaiki_items.append({
                        "kategori": "ITEM_PERLU_DITAMBAH",
                        "status_badge": "Item Tidak Ditemukan di IT Inventory",
                        "doc_type": dtype,
                        "nomor_aju": c_hdr["nomor_aju"],
                        "nomor_daftar": c_hdr["nomor_daftar"],
                        "tanggal_daftar": c_hdr["tanggal_daftar"],
                        "kode_barang": rep_itm["kode_barang"],
                        "nama_barang": rep_itm["nama_barang"],
                        "valuta": c_hdr.get("valuta", "IDR"),
                        "satuan_ceisa": rep_itm["satuan"],
                        "satuan_it": "-",
                        "qty_ceisa": c_info["qty"],
                        "qty_it": 0.0,
                        "delta_qty": -c_info["qty"],
                        "nilai_ceisa": c_info["nilai"],
                        "nilai_it": 0.0,
                        "delta_nilai": -c_info["nilai"],
                        "diff_fields": [],
                        "rekomendasi": f"Tambahkan item barang {code} ke dokumen {c_hdr['nomor_daftar']} di IT Inventory.",
                    })
                elif i_info and not c_info:
                    # Item ada di IT Inventory tapi tidak ada di CEISA
                    rep_itm = i_info["items"][0]
                    perlu_diperbaiki_items.append({
                        "kategori": "ITEM_TIDAK_ADA_DI_CEISA",
                        "status_badge": "Item Tidak Ada di CEISA",
                        "doc_type": dtype,
                        "nomor_aju": c_hdr["nomor_aju"],
                        "nomor_daftar": c_hdr["nomor_daftar"],
                        "tanggal_daftar": c_hdr["tanggal_daftar"],
                        "kode_barang": rep_itm["item_code"],
                        "nama_barang": rep_itm["item_name"],
                        "valuta": rep_itm.get("valuta") or c_hdr.get("valuta") or "IDR",
                        "satuan_ceisa": "-",
                        "satuan_it": rep_itm["unit"],
                        "qty_ceisa": 0.0,
                        "qty_it": i_info["qty"],
                        "delta_qty": i_info["qty"],
                        "nilai_ceisa": 0.0,
                        "nilai_it": i_info["nilai"],
                        "delta_nilai": i_info["nilai"],
                        "diff_fields": [],
                        "rekomendasi": f"Periksa item {code}; tidak tercantum pada persetujuan pabean CEISA.",
                    })
                else:
                    # Item ada di kedua sisi -> Cek selisih Qty & Nilai
                    c_rep = c_info["items"][0]
                    i_rep = i_info["items"][0]

                    delta_qty = round(i_info["qty"] - c_info["qty"], 4)
                    delta_nilai = round(i_info["nilai"] - c_info["nilai"], 2)

                    is_qty_diff = abs(delta_qty) > 0.0001
                    # Toleransi nilai selisih 100 rupiah / mata uang
                    is_nilai_diff = abs(delta_nilai) > 100.0 and (c_info["nilai"] > 0 or i_info["nilai"] > 0)
                    is_unit_diff = c_rep["satuan"] != i_rep["unit"] and c_rep["satuan"] and i_rep["unit"]

                    if is_qty_diff or is_nilai_diff or is_unit_diff:
                        item_valuta = c_hdr.get("valuta") or i_rep.get("valuta") or "IDR"
                        reasons = []
                        if is_qty_diff:
                            verb = "Tambah" if delta_qty < 0 else "Kurangi"
                            sign = "-" if delta_qty < 0 else "+"
                            mag = _format_number(abs(delta_qty))
                            reasons.append(f"{verb} Qty {mag} di IT (Δ {sign}{mag})")
                        if is_nilai_diff:
                            verb = "Tambah" if delta_nilai < 0 else "Kurangi"
                            sign = "-" if delta_nilai < 0 else "+"
                            mag = _format_number(abs(delta_nilai))
                            reasons.append(f"{verb} Nilai {item_valuta} {mag} di IT (Δ {sign}{mag})")
                        if is_unit_diff:
                            reasons.append(f"Ubah Satuan IT: {i_rep['unit']} -> {c_rep['satuan']}")

                        badge_parts = []
                        if is_qty_diff:
                            badge_parts.append("Qty")
                        if is_nilai_diff:
                            badge_parts.append("Nilai")
                        if is_unit_diff:
                            badge_parts.append("Satuan")
                        badge = "Beda Satuan" if badge_parts == ["Satuan"] else "Selisih " + " & ".join(badge_parts)

                        diff_fields = [
                            name
                            for name, active in (
                                ("qty", is_qty_diff),
                                ("nilai", is_nilai_diff),
                                ("satuan", is_unit_diff),
                            )
                            if active
                        ]
                        perlu_diperbaiki_items.append({
                            "kategori": "SELISIH_QTY_NILAI",
                            "status_badge": badge,
                            "doc_type": dtype,
                            "nomor_aju": c_hdr["nomor_aju"],
                            "nomor_daftar": c_hdr["nomor_daftar"],
                            "tanggal_daftar": c_hdr["tanggal_daftar"],
                            "kode_barang": c_rep["kode_barang"],
                            "nama_barang": c_rep["nama_barang"] or i_rep["item_name"],
                            "valuta": item_valuta,
                            "satuan_ceisa": c_rep["satuan"],
                            "satuan_it": i_rep["unit"],
                            "qty_ceisa": c_info["qty"],
                            "qty_it": i_info["qty"],
                            "delta_qty": delta_qty,
                            "nilai_ceisa": c_info["nilai"],
                            "nilai_it": i_info["nilai"],
                            "delta_nilai": delta_nilai,
                            "diff_fields": diff_fields,
                            "rekomendasi": "; ".join(reasons),
                        })
                    else:
                        # 100% Cocok
                        matched_items.append({
                            "doc_type": dtype,
                            "nomor_aju": c_hdr["nomor_aju"],
                            "nomor_daftar": c_hdr["nomor_daftar"],
                            "tanggal_daftar": c_hdr["tanggal_daftar"],
                            "kode_barang": c_rep["kode_barang"],
                            "nama_barang": c_rep["nama_barang"] or i_rep["item_name"],
                            "satuan": c_rep["satuan"],
                            "qty": c_info["qty"],
                            "nilai": c_info["nilai"],
                        })

    # Check IT Inventory documents that are not matched
    for key, i_hdr in it_headers.items():
        if key in matched_doc_keys:
            continue

        dtype, norm_no = key
        items_under_doc = it_docs[key]
        total_it_qty = sum(x["qty"] for x in items_under_doc)
        total_it_nilai = sum(x["nilai"] for x in items_under_doc)
        doc_valuta = items_under_doc[0].get("valuta", "IDR") if items_under_doc else "IDR"

        if dtype not in provided_ceisa_types:
            # Belum ada file CEISA-nya (misal BC 2.3, atau BC 2.7 Masuk jika tidak ada file CEISA Masuk)
            menunggu_ceisa_docs.append({
                "status": "MENUNGGU_FILE_CEISA",
                "doc_type": dtype,
                "nomor_daftar": i_hdr["doc_no"],
                "tanggal_daftar": i_hdr["doc_date"],
                "direction": i_hdr["direction"],
                "entitas": i_hdr["entity"],
                "bpb_no": i_hdr["bpb_no"],
                "total_items": len(items_under_doc),
                "total_qty": total_it_qty,
                "total_nilai": total_it_nilai,
                "valuta": doc_valuta,
                "flag": f"Belum ada file {dtype} CEISA pembanding",
                "rekomendasi": f"Sertakan file {dtype} CEISA jika ingin direkonsiliasi.",
                "items": items_under_doc
            })
        else:
            # Jenis dokumennya ada (misal BC 4.0 atau BC 4.1), tapi nomornya tidak ditemukan di file CEISA
            unmatched_it_docs.append({
                "status": "TIDAK_DITEMUKAN_DI_CEISA",
                "doc_type": dtype,
                "nomor_daftar": i_hdr["doc_no"],
                "tanggal_daftar": i_hdr["doc_date"],
                "direction": i_hdr["direction"],
                "entitas": i_hdr["entity"],
                "bpb_no": i_hdr["bpb_no"],
                "total_items": len(items_under_doc),
                "total_qty": total_it_qty,
                "total_nilai": total_it_nilai,
                "valuta": doc_valuta,
                "rekomendasi": "Periksa kemungkinan typo nomor pabean atau dokumen belum disetujui / beda periode penarikan data CEISA.",
                "items": items_under_doc
            })

    # Summary Stats
    matched_docs_count = len(matched_doc_keys)
    accuracy_rate = round((matched_docs_count / total_ceisa_docs * 100), 1) if total_ceisa_docs > 0 else 0.0

    return {
        "summary": {
            "direction": ("KELUAR" if forced_keluar else "MASUK") if forced_keluar is not None else "AUTO",
            "total_ceisa_docs": total_ceisa_docs,
            "total_it_docs": total_it_docs,
            "matched_docs_count": matched_docs_count,
            "accuracy_rate": accuracy_rate,
            "perlu_ditambah_docs_count": len(perlu_ditambah_docs),
            "perlu_diperbaiki_items_count": len(perlu_diperbaiki_items),
            "menunggu_ceisa_docs_count": len(menunggu_ceisa_docs),
            "unmatched_it_docs_count": len(unmatched_it_docs),
            "matched_items_count": len(matched_items),
            "total_ceisa_items": len(all_ceisa_items),
            "total_it_items": len(all_it_items),
            "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        },
        "perlu_ditambah_docs": perlu_ditambah_docs,
        "perlu_diperbaiki_items": perlu_diperbaiki_items,
        "menunggu_ceisa_docs": menunggu_ceisa_docs,
        "unmatched_it_docs": unmatched_it_docs,
        "matched_items": matched_items[:200], # batasi untuk respons web agar ringan
    }

# -------------------------------------------------------------
# Generator File Excel (.xlsx) Hasil Rekonsiliasi
# -------------------------------------------------------------
def export_reconciliation_xlsx(results, output_path):
    sheets = {}

    # Sheet 1: Summary Dashboard
    s = results["summary"]
    direction_label = s.get("direction", "AUTO")
    if direction_label == "MASUK":
        supported_desc = "Dokumen BC 4.0, BC 2.7, BC 2.3 dari CEISA"
    elif direction_label == "KELUAR":
        supported_desc = "Dokumen BC 4.1, BC 3.0, BC 2.7, BC 2.5 dari CEISA"
    else:
        supported_desc = "Dokumen BC 4.0, BC 4.1, BC 2.7, BC 2.3, BC 3.0, BC 2.5 dari CEISA"

    sheets["Ringkasan"] = [
        ["LAPORAN REKONSILIASI DOKUMEN PABEAN CEISA VS IT INVENTORY"],
        ["Waktu Pemeriksaan", s["timestamp"]],
        ["Jenis Laporan IT Inventory", direction_label],
        ["Basis Data Benar (Ground Truth)", "Dokumen Resmi CEISA Bea Cukai"],
        [],
        ["INDIKATOR", "JUMLAH", "KETERANGAN"],
        ["Tingkat Keselarasan Dokumen (% Match)", f"{s['accuracy_rate']}%", "Persentase dokumen CEISA yang ada di IT Inventory"],
        ["Total Dokumen CEISA (Ground Truth)", s["total_ceisa_docs"], supported_desc],
        ["Dokumen IT Inventory Yang Cocok", s["matched_docs_count"], "Dokumen yang terdata di kedua sistem"],
        ["Dokumen CEISA Belum Diinput (Perlu Ditambah)", s["perlu_ditambah_docs_count"], "Ada di CEISA tapi belum dicatat di IT Inventory"],
        ["Item Barang Selisih (Perlu Diperbaiki)", s["perlu_diperbaiki_items_count"], "Perbedaan Qty, Nilai, atau Satuan"],
        ["Dokumen Menunggu File CEISA", s["menunggu_ceisa_docs_count"], "Dokumen IT Inventory yang belum di-upload file CEISA-nya (e.g. BC 2.3)"],
        ["Dokumen IT Inventory Tidak Ditemukan di CEISA", s["unmatched_it_docs_count"], "Nomor dokumen tercatat di IT namun tidak ada di CEISA"],
        ["Item Barang Cocok 100%", s["matched_items_count"], "Barang dengan Qty & Nilai sesuai"],
    ]

    # Sheet 2: Perlu Ditambah ke IT Inventory
    p_rows = [
        ["NO", "JENIS DOKUMEN", "NOMOR DAFTAR", "TANGGAL DAFTAR", "NOMOR AJU", "PEMASOK / PENERIMA", "JUMLAH ITEM", "TOTAL QTY", "TOTAL NILAI", "VALUTA", "REKOMENDASI TINDAKAN"]
    ]
    for idx, d in enumerate(results["perlu_ditambah_docs"], 1):
        p_rows.append([
            idx,
            d["doc_type"],
            d["nomor_daftar"],
            d["tanggal_daftar"],
            d["nomor_aju"],
            d["entitas"],
            d["total_items"],
            d["total_qty"],
            d["total_nilai"],
            d["valuta"],
            d["rekomendasi"]
        ])
    sheets["Perlu_Ditambah"] = p_rows

    # Sheet 3: Perlu Diperbaiki (Selisih Qty & Nilai)
    fix_rows = [
        ["NO", "JENIS DOK", "NOMOR DAFTAR", "TGL DAFTAR", "NOMOR AJU", "KODE BARANG", "URAIAN / NAMA BARANG", "STATUS", "SATUAN CEISA", "SATUAN IT", "QTY CEISA", "QTY IT INVENTORY", "SELISIH QTY (DELTA)", "VALUTA", "NILAI CEISA", "NILAI IT INVENTORY", "SELISIH NILAI (DELTA)", "REKOMENDASI"]
    ]
    for idx, itm in enumerate(results["perlu_diperbaiki_items"], 1):
        fix_rows.append([
            idx,
            itm["doc_type"],
            itm["nomor_daftar"],
            itm["tanggal_daftar"],
            itm["nomor_aju"],
            itm["kode_barang"],
            itm["nama_barang"],
            itm["status_badge"],
            itm["satuan_ceisa"],
            itm["satuan_it"],
            itm["qty_ceisa"],
            itm["qty_it"],
            itm["delta_qty"],
            itm.get("valuta", "IDR"),
            itm["nilai_ceisa"],
            itm["nilai_it"],
            itm["delta_nilai"],
            itm["rekomendasi"]
        ])
    sheets["Selisih_Item_Qty_Nilai"] = fix_rows

    # Sheet 4: Menunggu File CEISA
    wait_rows = [
        ["NO", "JENIS DOKUMEN", "NOMOR DAFTAR", "TANGGAL", "ARAH", "PEMASOK / PENERIMA", "NO BUKTI / BPB", "TOTAL ITEM", "TOTAL QTY", "TOTAL NILAI", "FLAG STATUS", "REKOMENDASI"]
    ]
    for idx, d in enumerate(results["menunggu_ceisa_docs"], 1):
        wait_rows.append([
            idx,
            d["doc_type"],
            d["nomor_daftar"],
            d["tanggal_daftar"],
            d["direction"],
            d["entitas"],
            d["bpb_no"],
            d["total_items"],
            d["total_qty"],
            d["total_nilai"],
            d["flag"],
            d["rekomendasi"]
        ])
    sheets["Menunggu_File_CEISA"] = wait_rows

    # Sheet 5: Unmatched IT Docs
    un_rows = [
        ["NO", "JENIS DOKUMEN", "NOMOR DAFTAR", "TANGGAL", "ARAH", "PEMASOK / PENERIMA", "NO BUKTI / BPB", "TOTAL ITEM", "TOTAL QTY", "TOTAL NILAI", "REKOMENDASI"]
    ]
    for idx, d in enumerate(results["unmatched_it_docs"], 1):
        un_rows.append([
            idx,
            d["doc_type"],
            d["nomor_daftar"],
            d["tanggal_daftar"],
            d["direction"],
            d["entitas"],
            d["bpb_no"],
            d["total_items"],
            d["total_qty"],
            d["total_nilai"],
            d["rekomendasi"]
        ])
    sheets["Dokumen_IT_Tidak_Ada_CEISA"] = un_rows

    # Build XLSX zip archive
    z = zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED)
    
    ct = [
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>",
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>",
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>",
        "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>",
    ]
    for i in range(1, len(sheets) + 1):
        ct.append(f"<Override PartName=\"/xl/worksheets/sheet{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>")
    ct.append("</Types>")
    z.writestr("[Content_Types].xml", "\n".join(ct))

    rels = [
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>",
        "</Relationships>"
    ]
    z.writestr("_rels/.rels", "\n".join(rels))

    wb_rels = [
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        "<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>",
    ]
    for i, sname in enumerate(sheets.keys(), 1):
        wb_rels.append(f"<Relationship Id=\"rId{i}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{i}.xml\"/>")
    wb_rels.append("</Relationships>")
    z.writestr("xl/_rels/workbook.xml.rels", "\n".join(wb_rels))

    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Segoe UI"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"""
    z.writestr("xl/styles.xml", styles)

    wb = [
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
        "<sheets>"
    ]
    for i, sname in enumerate(sheets.keys(), 1):
        esc_name = xml.sax.saxutils.escape(sname)
        wb.append(f"<sheet name=\"{esc_name}\" sheetId=\"{i}\" r:id=\"rId{i}\"/>")
    wb.append("</sheets></workbook>")
    z.writestr("xl/workbook.xml", "\n".join(wb))

    for i, (sname, rows) in enumerate(sheets.items(), 1):
        ws = [
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
            "<sheetData>"
        ]
        for r_idx, row in enumerate(rows, 1):
            ws.append(f"<row r=\"{r_idx}\">")
            for c_idx, val in enumerate(row, 1):
                col_let = ""
                n = c_idx
                while n > 0:
                    n, rem = divmod(n - 1, 26)
                    col_let = chr(65 + rem) + col_let
                cell_ref = f"{col_let}{r_idx}"
                if val is None or val == "":
                    continue
                elif isinstance(val, (int, float)):
                    ws.append(f"<c r=\"{cell_ref}\"><v>{val}</v></c>")
                else:
                    esc = xml.sax.saxutils.escape(sanitize_xml_text(str(val)))
                    ws.append(f"<c r=\"{cell_ref}\" t=\"inlineStr\"><is><t>{esc}</t></is></c>")
            ws.append("</row>")
        ws.append("</sheetData></worksheet>")
        z.writestr(f"xl/worksheets/sheet{i}.xml", "\n".join(ws))

    z.close()
    return output_path

if __name__ == "__main__":
    files = [f for f in os.listdir(".") if f.endswith((".xlsx", ".xls")) and not f.startswith("Hasil_Rekonsiliasi")]
    ceisa = [f for f in files if "ceisa" in f.lower()]
    it_files = [f for f in files if "masuk" in f.lower() or "keluar" in f.lower()]

    if not ceisa or not it_files:
        print("Penggunaan: python3 reconcile_engine.py")
        print("Pastikan terdapat file CEISA (.xlsx) dan file IT Inventory (.xls/.xlsx) di folder ini.")
        sys.exit(1)

    res = run_reconciliation(ceisa, it_files)
    export_reconciliation_xlsx(res, "Hasil_Rekonsiliasi.xlsx")
    s = res["summary"]
    print(f"Rekonsiliasi selesai: {s['matched_docs_count']} dokumen cocok dari {s['total_ceisa_docs']} dokumen CEISA ({s['accuracy_rate']}%).")
    print(f"Perlu ditambah: {s['perlu_ditambah_docs_count']} dokumen | Selisih item: {s['perlu_diperbaiki_items_count']}")
    print("Hasil diekspor ke Hasil_Rekonsiliasi.xlsx")
