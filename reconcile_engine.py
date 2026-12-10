#!/usr/bin/env python3
"""
reconcile_engine.py
Engine Rekonsiliasi Dokumen Pabean CEISA (Ground Truth) vs IT Inventory (Masuk & Keluar)
Level 1: Dokumen / Header
Level 2: Detail Barang, Quantity, Satuan
Level 3: Nilai / Harga Barang (Rupiah / Valuta)
"""

import collections
import datetime
import hashlib
import math
import os
import posixpath
import re
import struct
import sys
import xml.etree.ElementTree as ET
import xml.sax.saxutils
import zipfile

_INVALID_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_XML_DANGEROUS_DECL_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_NUMERIC_TRAILING_ZERO_RE = re.compile(r"^(\d+)\.0+$")
_MULTI_SPACE_RE = re.compile(r"\s+")
_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _normalize_desc(text):
    """Normalize item description for comparison (ignore double quotes, collapse whitespace, uppercase)."""
    cleaned = str(text or "").replace('"', "")
    return _MULTI_SPACE_RE.sub(" ", cleaned).strip().upper()

MAX_XLSX_MEMBER_BYTES = 50 * 1024 * 1024   # 50 MB per uncompressed XML entry
MAX_XLSX_TOTAL_BYTES = 200 * 1024 * 1024   # 200 MB total uncompressed XML budget
VALUE_TOLERANCE_IDR = 100.0
VALUE_TOLERANCE_FOREIGN = 1.0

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

_UNIT_ALIASES = {
    "PCE": "PCE",
    "PCS": "PCE",
    "PIECE": "PCE",
    "PIECES": "PCE",
    "NIU": "NIU",
    "UNIT": "NIU",
    "UNT": "NIU",
    "KGM": "KGM",
    "KG": "KGM",
    "MTR": "MTR",
    "METER": "MTR",
}

_SUMMARY_KEYWORDS = ("TOTAL", "SUBTOTAL", "SUB TOTAL", "GRAND TOTAL", "JUMLAH")


def sanitize_xml_text(text: str) -> str:
    """Remove control characters illegal in XML 1.0."""
    return _INVALID_XML_CHARS_RE.sub("", text)


def _sanitize_spreadsheet_text(text: str) -> str:
    """Neutralize formula-injection prefixes on untrusted string cells."""
    cleaned = sanitize_xml_text(text)
    if cleaned and cleaned[0] in _FORMULA_PREFIXES:
        return "'" + cleaned
    return cleaned


def _format_number(val: float) -> str:
    """Format a numeric value with thousands separators and no trailing .0."""
    s = f"{val:,.4f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def _cell_to_str(raw) -> str:
    """Convert cell value to string, preserving integer identity on float cells."""
    if raw is None:
        return ""
    if isinstance(raw, float):
        if math.isfinite(raw) and raw.is_integer():
            return str(int(raw))
        return str(raw)
    return str(raw)


def _parse_float(raw, default: float = 0.0) -> float:
    """Parse numeric field safely, handling comma-less/finite checks."""
    if raw is None or raw == "":
        return default
    try:
        val = float(raw)
        return val if math.isfinite(val) else default
    except (ValueError, TypeError):
        return default


def _sha256_file(filepath: str) -> str:
    """Compute SHA-256 hex digest of a file in chunks."""
    digest = hashlib.sha256()
    with open(filepath, "rb") as f:
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def _col_idx_to_letters(idx: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A)."""
    col_let = ""
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        col_let = chr(65 + rem) + col_let
    return col_let


# Normalisasi Jenis Dokumen
def normalize_doc_type(raw):
    s = _cell_to_str(raw).strip().upper()
    for pattern, canonical in _DOC_TYPE_PATTERNS:
        if pattern.search(s):
            return canonical
    return s


# Normalisasi Nomor Dokumen (menghilangkan leading zeros agar matching konsisten)
def normalize_doc_no(raw):
    s = _cell_to_str(raw).strip()
    m = _NUMERIC_TRAILING_ZERO_RE.match(s)
    if m:
        s = m.group(1)
    clean = s.lstrip("0")
    return clean if clean else "0"


# Normalisasi Kode Barang
def normalize_item_code(raw):
    return _cell_to_str(raw).strip().upper()


# Normalisasi Satuan
def normalize_unit(raw):
    s = _cell_to_str(raw).strip().upper()
    return _UNIT_ALIASES.get(s, s)


def format_excel_date(raw):
    if not raw:
        return ""
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        try:
            # Excel base date: 1899-12-30
            dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(raw))
            return dt.strftime("%Y-%m-%d")
        except (OverflowError, ValueError):
            return str(raw)
    s = str(raw).strip()
    return s.split("T")[0] if "T" in s else s


def _safe_read_xml_from_zip(z: zipfile.ZipFile, member_path: str, total_tracker: list[int]) -> ET.Element:
    """Read and parse an XML member from a zip archive with Zip-bomb and DTD/ENTITY guards."""
    info = z.getinfo(member_path)
    if info.file_size > MAX_XLSX_MEMBER_BYTES:
        raise ValueError(f"Entri XML '{member_path}' melebihi batas ukuran aman ({MAX_XLSX_MEMBER_BYTES} byte).")

    chunks = []
    read_bytes = 0
    with z.open(info, "r") as stream:
        while True:
            chunk = stream.read(65536)
            if not chunk:
                break
            read_bytes += len(chunk)
            if read_bytes > MAX_XLSX_MEMBER_BYTES:
                raise ValueError(f"Entri XML '{member_path}' terdeteksi melebihi batas dekompresi.")
            total_tracker[0] += len(chunk)
            if total_tracker[0] > MAX_XLSX_TOTAL_BYTES:
                raise ValueError("Total ukuran XML terkompresi dalam file .xlsx melebihi batas aman.")
            chunks.append(chunk)

    raw = b"".join(chunks)
    if _XML_DANGEROUS_DECL_RE.search(raw):
        raise ValueError("File .xlsx memuat deklarasi DTD/ENTITY yang tidak diizinkan.")
    try:
        return ET.fromstring(raw)
    except ET.ParseError as exc:
        raise ValueError(f"Struktur XML '{member_path}' pada file .xlsx tidak valid.") from exc


def _resolve_zip_rel_target(raw_target: str) -> str:
    """Resolve an OOXML workbook relationship Target cleanly inside xl/."""
    target = (raw_target or "").strip().replace("\\", "/")
    if not target:
        return ""
    if target.startswith("/"):
        norm = posixpath.normpath(target.lstrip("/"))
    else:
        norm = posixpath.normpath(posixpath.join("xl", target))
    if norm.startswith("..") or "/../" in norm:
        return ""
    return norm


def _extract_xlsx_cell_value(cell_el: ET.Element, shared_strings: list[str], ns: str) -> str:
    """Extract string value from an OOXML <c> element across common cell types."""
    t = cell_el.attrib.get("t")
    if t == "inlineStr":
        is_el = cell_el.find(f"{ns}is")
        return "".join(is_el.itertext()) if is_el is not None else ""

    v = cell_el.find(f"{ns}v")
    if v is None or v.text is None:
        return ""
    if t == "s":
        try:
            idx = int(v.text)
            return shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
        except ValueError:
            return ""
    return v.text


# -------------------------------------------------------------
# Parser CEISA (.xlsx)
# -------------------------------------------------------------
def _pick_entitas(candidates, dtype, direction=None):
    """Pick the counterparty entity name based on document type, direction, and KODE ENTITAS."""
    if not candidates:
        return ""
    dir_norm = str(direction).strip().lower() if direction is not None else ""
    if dir_norm not in ("masuk", "keluar"):
        if dtype in ("BC 4.0", "BC 2.3"):
            dir_norm = "masuk"
        elif dtype in ("BC 4.1", "BC 3.0", "BC 2.5"):
            dir_norm = "keluar"

    if dir_norm == "masuk":
        if dtype == "BC 2.7":
            # Pada BC 2.7 Masuk, 3 adalah TPB asal (pemasok) dan 8 adalah TPB penerima (perusahaan sendiri)
            priority = {"9": 4, "3": 3, "7": 2, "8": 1}
        else:
            # BC 2.3 menggunakan kode 5 (Pemasok) / 9 (Pengirim); BC 4.0 menggunakan kode 9 (Pengirim)
            priority = {"5": 5, "9": 4, "8": 3, "7": 2, "3": 1}
    elif dir_norm == "keluar":
        priority = {"8": 5, "6": 4, "7": 3, "9": 2, "3": 1}
    else:
        priority = {"8": 5, "5": 4, "9": 3, "7": 2, "3": 1}

    best_name = ""
    best_rank = -1
    for kode_ent, nama_ent in candidates:
        rank = priority.get(kode_ent, 0)
        if rank > best_rank:
            best_rank = rank
            best_name = nama_ent
    return best_name


def parse_ceisa_file(filepath, default_doc_type="", direction=None):
    if not os.path.exists(filepath):
        return {}, []
    if not zipfile.is_zipfile(filepath):
        raise ValueError(f"File CEISA '{os.path.basename(filepath)}' bukan file .xlsx yang valid.")

    main_ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    doc_rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    total_tracker = [0]

    with zipfile.ZipFile(filepath) as z:
        names = set(z.namelist())
        if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
            raise ValueError(f"File CEISA '{os.path.basename(filepath)}' tidak memiliki struktur workbook .xlsx yang valid.")

        shared_strings = []
        if "xl/sharedStrings.xml" in names:
            ss_tree = _safe_read_xml_from_zip(z, "xl/sharedStrings.xml", total_tracker)
            for si in ss_tree.findall(f".//{main_ns}si"):
                shared_strings.append("".join(si.itertext()))

        wb_tree = _safe_read_xml_from_zip(z, "xl/workbook.xml", total_tracker)
        rels_tree = _safe_read_xml_from_zip(z, "xl/_rels/workbook.xml.rels", total_tracker)

        rel_map = {}
        for r in rels_tree.findall(f".//{rel_ns}Relationship"):
            rid = r.attrib.get("Id")
            target = _resolve_zip_rel_target(r.attrib.get("Target", ""))
            if rid and target:
                rel_map[rid] = target

        sheet_targets = {}
        for s in wb_tree.findall(f".//{main_ns}sheet"):
            sname = (s.attrib.get("name") or "").strip()
            rid = s.attrib.get(f"{doc_rel_ns}id")
            if sname and rid in rel_map:
                sheet_targets[sname] = rel_map[rid]

        if "HEADER" not in sheet_targets or "BARANG" not in sheet_targets:
            raise ValueError(
                f"File CEISA '{os.path.basename(filepath)}' wajib memiliki sheet HEADER dan BARANG."
            )

        def read_sheet(target_path):
            if not target_path or target_path not in names:
                return []
            s_tree = _safe_read_xml_from_zip(z, target_path, total_tracker)
            rows = s_tree.findall(f".//{main_ns}row")
            if not rows:
                return []

            headers = {}
            for col_pos, c in enumerate(rows[0].findall(f".//{main_ns}c"), 1):
                ref = c.attrib.get("r", "")
                col_letter = "".join(filter(str.isalpha, ref)) or _col_idx_to_letters(col_pos)
                headers[col_letter] = _extract_xlsx_cell_value(c, shared_strings, main_ns).strip()

            data = []
            for r in rows[1:]:
                row_map = {}
                for col_pos, c in enumerate(r.findall(f".//{main_ns}c"), 1):
                    ref = c.attrib.get("r", "")
                    col_letter = "".join(filter(str.isalpha, ref)) or _col_idx_to_letters(col_pos)
                    val = _extract_xlsx_cell_value(c, shared_strings, main_ns).strip()
                    row_map[headers.get(col_letter, col_letter)] = val
                if any(row_map.values()):
                    data.append(row_map)
            return data

        headers_rows = read_sheet(sheet_targets.get("HEADER"))
        barang_rows = read_sheet(sheet_targets.get("BARANG"))
        entitas_rows = read_sheet(sheet_targets.get("ENTITAS"))

        # Kumpulkan kandidat entitas per NOMOR AJU; pemilihan prioritas dilakukan per arah dokumen
        entitas_candidates_by_aju = collections.defaultdict(list)
        for e in entitas_rows:
            aju = e.get("NOMOR AJU", "").strip()
            nama_ent = (e.get("NAMA") or e.get("NAMA ENTITAS") or "").strip()
            kode_ent = e.get("KODE ENTITAS", "").strip()
            if aju and nama_ent:
                entitas_candidates_by_aju[aju].append((kode_ent, nama_ent))

        # Headers indexed by (doc_type, norm_doc_no) and by nomor_aju
        headers_by_key = {}
        aju_to_header = {}

        for h in headers_rows:
            aju = h.get("NOMOR AJU", "").strip()
            raw_dtype = h.get("KODE DOKUMEN", "") or default_doc_type
            dtype = normalize_doc_type(raw_dtype)
            no_daftar = h.get("NOMOR DAFTAR", "").strip()
            tgl_daftar = format_excel_date(h.get("TANGGAL DAFTAR", ""))
            valuta = (h.get("KODE VALUTA") or "IDR").strip().upper() or "IDR"

            if valuta == "IDR":
                hdr_value_keys = [
                    "HARGA_PENYERAHAN",
                    "HARGA PENYERAHAN",
                    "DASAR PENGENAAN PAJAK",
                    "NILAI BARANG",
                    "CIF RUPIAH",
                    "CIF",
                    "FOB",
                ]
            else:
                hdr_value_keys = [
                    "CIF",
                    "FOB",
                    "HARGA EKSPOR",
                    "NILAI BARANG",
                    "HARGA_PENYERAHAN",
                    "HARGA PENYERAHAN",
                    "DASAR PENGENAAN PAJAK",
                ]

            nilai_total = 0.0
            for k in hdr_value_keys:
                v = _parse_float(h.get(k), 0.0)
                if v > 0:
                    nilai_total = v
                    break

            hdr_info = {
                "doc_type": dtype,
                "nomor_aju": aju,
                "nomor_daftar": no_daftar,
                "tanggal_daftar": tgl_daftar,
                "valuta": valuta,
                "nilai_total": nilai_total,
                "entitas": _pick_entitas(entitas_candidates_by_aju.get(aju, []), dtype, direction=direction),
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
            dtype = h_info.get("doc_type", normalize_doc_type(default_doc_type))
            no_daftar = h_info.get("nomor_daftar", "")
            valuta = (h_info.get("valuta") or "IDR").upper()
            qty = _parse_float(b.get("JUMLAH SATUAN"), 0.0)

            if valuta == "IDR":
                item_value_keys = [
                    "HARGA PENYERAHAN",
                    "HARGA_PENYERAHAN",
                    "CIF RUPIAH",
                    "HARGA PEROLEHAN",
                    "NILAI BARANG",
                    "CIF",
                    "FOB",
                    "HARGA EKSPOR",
                ]
            else:
                item_value_keys = [
                    "CIF",
                    "FOB",
                    "HARGA EKSPOR",
                    "NILAI BARANG",
                    "HARGA PENYERAHAN",
                    "HARGA_PENYERAHAN",
                    "HARGA PEROLEHAN",
                ]

            nilai = 0.0
            for k in item_value_keys:
                v = _parse_float(b.get(k), 0.0)
                if v > 0:
                    nilai = v
                    break

            nilai_idr = 0.0
            for k in ["HARGA PENYERAHAN", "HARGA_PENYERAHAN", "CIF RUPIAH", "HARGA PEROLEHAN"]:
                v = _parse_float(b.get(k), 0.0)
                if v > 0:
                    nilai_idr = v
                    break

            items.append({
                "source": "CEISA",
                "doc_type": dtype,
                "nomor_aju": aju,
                "nomor_daftar": no_daftar,
                "tanggal_daftar": h_info.get("tanggal_daftar", ""),
                "entitas": h_info.get("entitas", ""),
                "valuta": valuta,
                "seri_barang": b.get("SERI BARANG", "").strip(),
                "kode_barang": b.get("KODE BARANG", "").strip(),
                "nama_barang": b.get("URAIAN", "").strip(),
                "satuan": normalize_unit(b.get("KODE SATUAN", "")),
                "satuan_raw": b.get("KODE SATUAN", "").strip(),
                "qty": qty,
                "nilai": nilai,
                "nilai_idr": nilai_idr,
            })

        return headers_by_key, items


# -------------------------------------------------------------
# Helper OLE2 / BIFF8 (.xls)
# -------------------------------------------------------------
def _decode_rk(rk: int) -> float:
    """Decode BIFF8 RK 32-bit packed number (handling signed 30-bit integers)."""
    if rk & 0x02:
        signed_rk = struct.unpack("<i", struct.pack("<I", rk))[0]
        v = float(signed_rk >> 2)
    else:
        v = struct.unpack("<d", struct.pack("<II", 0, rk & 0xFFFFFFFC))[0]
    if rk & 0x01:
        v /= 100.0
    return v


def _read_ole_chain(data: bytes, fat: list[int], start_sector: int, sector_size: int) -> bytearray:
    """Follow an OLE regular FAT sector chain with cycle and bounds protection."""
    buf = bytearray()
    visited = set()
    curr = start_sector
    while curr < 0xFFFFFFFC:
        if curr in visited:
            raise ValueError("Struktur OLE .xls rusak (terdapat siklus rantai FAT).")
        if curr >= len(fat):
            break
        visited.add(curr)
        sec_offset = 512 + curr * sector_size
        if sec_offset + sector_size > len(data):
            break
        buf.extend(data[sec_offset:sec_offset + sector_size])
        curr = fat[curr]
    return buf


def _read_ole_mini_chain(mini_stream: bytes, minifat: list[int], start_sector: int, mini_sector_size: int) -> bytearray:
    """Follow an OLE MiniFAT chain inside the Root Entry MiniStream with cycle protection."""
    buf = bytearray()
    visited = set()
    curr = start_sector
    while curr < 0xFFFFFFFC:
        if curr in visited:
            raise ValueError("Struktur OLE .xls rusak (terdapat siklus rantai MiniFAT).")
        if curr >= len(minifat):
            break
        visited.add(curr)
        off = curr * mini_sector_size
        if off >= len(mini_stream):
            break
        buf.extend(mini_stream[off:off + mini_sector_size])
        curr = minifat[curr]
    return buf


def _extract_biff8_workbook_stream(data: bytes, filepath: str) -> bytearray | None:
    """Extract the Workbook / Book BIFF8 stream from an OLE2 compound file."""
    if len(data) < 512 or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError(f"File IT Inventory '{os.path.basename(filepath)}' bukan file .xls (BIFF8) yang valid.")

    sector_shift = struct.unpack_from("<H", data, 30)[0]
    mini_sector_shift = struct.unpack_from("<H", data, 32)[0]
    if sector_shift not in (9, 12) or mini_sector_shift > 12:
        raise ValueError(f"Header ukuran sektor OLE pada '{os.path.basename(filepath)}' tidak valid.")

    sector_size = 1 << sector_shift
    mini_sector_size = 1 << mini_sector_shift
    dir_first_sector = struct.unpack_from("<I", data, 48)[0]
    mini_stream_cutoff = struct.unpack_from("<I", data, 56)[0]
    minifat_first_sector = struct.unpack_from("<I", data, 60)[0]
    num_minifat_sectors = struct.unpack_from("<I", data, 64)[0]
    difat_first_sector = struct.unpack_from("<I", data, 68)[0]
    num_difat_sectors = struct.unpack_from("<I", data, 72)[0]

    difat = [struct.unpack_from("<I", data, 76 + 4 * i)[0] for i in range(109)]
    d_sec = difat_first_sector
    visited_difat = set()
    for _ in range(num_difat_sectors):
        if d_sec >= 0xFFFFFFFC or d_sec in visited_difat:
            break
        visited_difat.add(d_sec)
        sec_offset = 512 + d_sec * sector_size
        if sec_offset + sector_size > len(data):
            break
        entries = struct.unpack_from(f"<{sector_size // 4}I", data, sec_offset)
        difat.extend(entries[:-1])
        d_sec = entries[-1]

    fat = []
    for s_idx in difat:
        if s_idx >= 0xFFFFFFFC:
            continue
        sec_offset = 512 + s_idx * sector_size
        if sec_offset + sector_size <= len(data):
            fat.extend(struct.unpack_from(f"<{sector_size // 4}I", data, sec_offset))

    dir_data = _read_ole_chain(data, fat, dir_first_sector, sector_size)
    if len(dir_data) < 128:
        return None

    # Root entry (index 0) provides MiniStream
    root_start = struct.unpack_from("<I", dir_data, 116)[0]
    root_size = struct.unpack_from("<Q", dir_data, 120)[0]
    mini_stream = b""
    minifat = []
    if root_start < 0xFFFFFFFC and root_size > 0:
        mini_stream = bytes(_read_ole_chain(data, fat, root_start, sector_size)[:root_size])
        if minifat_first_sector < 0xFFFFFFFC and num_minifat_sectors > 0:
            mf_raw = _read_ole_chain(data, fat, minifat_first_sector, sector_size)
            mf_count = len(mf_raw) // 4
            minifat = list(struct.unpack_from(f"<{mf_count}I", mf_raw, 0))

    for i in range(0, len(dir_data) - 127, 128):
        entry = dir_data[i:i + 128]
        obj_type = entry[66]
        if obj_type != 2:  # 2 = stream
            continue
        name_len = min(struct.unpack_from("<H", entry, 64)[0], 64)
        name = entry[:name_len].decode("utf-16le", errors="ignore").rstrip("\x00")
        if name.lower() not in ("workbook", "book"):
            continue
        start_sec = struct.unpack_from("<I", entry, 116)[0]
        size = struct.unpack_from("<Q", entry, 120)[0]
        if size == 0:
            return None
        if size < mini_stream_cutoff and mini_stream and minifat:
            wb_data = _read_ole_mini_chain(mini_stream, minifat, start_sec, mini_sector_size)
        else:
            wb_data = _read_ole_chain(data, fat, start_sec, sector_size)
        return wb_data[:size]
    return None


class _BiffRecordReader:
    """Sequential reader over SST + CONTINUE BIFF8 blocks."""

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
            res.extend(cur_block[self.offset:self.offset + take])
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
            raw = cur_block[self.offset:self.offset + take_bytes]
            self.offset += take_bytes
            rem_chars -= take_chars

            if cur_u:
                chars.append(raw.decode("utf-16le", errors="ignore"))
            else:
                chars.append(raw.decode("latin1", errors="ignore"))

            if rem_chars > 0 and self.offset >= len(cur_block):
                self.b_idx += 1
                self.offset = 0
                if self.b_idx < len(self.blocks) and len(self.blocks[self.b_idx]) > 0:
                    cur_u = bool(self.blocks[self.b_idx][0] & 0x01)
                    self.offset = 1
        return "".join(chars)


def _parse_biff8_sst(wb_data: bytearray) -> list[str]:
    """Parse BIFF8 Shared String Table (0x00FC) + CONTINUE (0x003C) records."""
    pos = 0
    sst_blocks = []
    while pos + 4 <= len(wb_data):
        rec_type, rec_len = struct.unpack_from("<HH", wb_data, pos)
        end = pos + 4 + rec_len
        if end > len(wb_data):
            break
        if rec_type == 0x00FC:
            sst_blocks.append(wb_data[pos + 4:end])
            cur = end
            while cur + 4 <= len(wb_data):
                nt, nl = struct.unpack_from("<HH", wb_data, cur)
                next_end = cur + 4 + nl
                if next_end > len(wb_data) or nt != 0x003C:
                    break
                sst_blocks.append(wb_data[cur + 4:next_end])
                cur = next_end
            break
        pos = end

    if not sst_blocks:
        return []

    sst = []
    reader = _BiffRecordReader(sst_blocks)
    header_bytes = reader.read_bytes(8)
    if len(header_bytes) != 8:
        return sst

    _, uniq_strings = struct.unpack("<II", header_bytes)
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

    return sst


def _parse_biff8_first_sheet_cells(wb_data: bytearray, sst: list[str]) -> dict[tuple[int, int], object]:
    """Parse cell records from the first worksheet substream (BOF 0x0010 .. EOF)."""
    cells: dict[tuple[int, int], object] = {}
    pos = 0
    in_target_sheet = False
    saw_sheet_bof = False
    last_formula_rc = None

    while pos + 4 <= len(wb_data):
        rec_type, rec_len = struct.unpack_from("<HH", wb_data, pos)
        end = pos + 4 + rec_len
        if end > len(wb_data):
            break
        rec = wb_data[pos + 4:end]
        pos = end

        if rec_type == 0x0809:  # BOF
            if len(rec) >= 4:
                substream_type = struct.unpack_from("<H", rec, 2)[0]
                if substream_type == 0x0010:  # Worksheet
                    if saw_sheet_bof:
                        break
                    saw_sheet_bof = True
                    in_target_sheet = True
                elif substream_type != 0x0005 and saw_sheet_bof:
                    break
            continue

        if rec_type == 0x000A:  # EOF
            if in_target_sheet:
                break
            continue

        if saw_sheet_bof and not in_target_sheet:
            continue

        if rec_type == 0x00FD and len(rec) >= 10:  # LABELSST
            r, c, _, idx = struct.unpack_from("<HHHI", rec, 0)
            cells[(r, c)] = sst[idx] if idx < len(sst) else ""
        elif rec_type == 0x0204 and len(rec) >= 9:  # LABEL
            r, c, _, cch, flags = struct.unpack_from("<HHHHB", rec, 0)
            is_u = bool(flags & 0x01)
            char_bytes = cch * 2 if is_u else cch
            cells[(r, c)] = rec[9:9 + char_bytes].decode("utf-16le" if is_u else "latin1", errors="ignore")
        elif rec_type == 0x0203 and len(rec) >= 14:  # NUMBER
            r, c, _ = struct.unpack_from("<HHH", rec, 0)
            cells[(r, c)] = struct.unpack_from("<d", rec, 6)[0]
        elif rec_type == 0x027E and len(rec) >= 10:  # RK
            r, c, _, rk = struct.unpack_from("<HHHI", rec, 0)
            cells[(r, c)] = _decode_rk(rk)
        elif rec_type == 0x00BD and len(rec) >= 6:  # MULRK
            r, fc = struct.unpack_from("<HH", rec, 0)
            lc = struct.unpack_from("<H", rec, len(rec) - 2)[0]
            off = 4
            for c in range(fc, lc + 1):
                if off + 6 > len(rec) - 2:
                    break
                _, rk = struct.unpack_from("<HI", rec, off)
                off += 6
                cells[(r, c)] = _decode_rk(rk)
        elif rec_type == 0x0006 and len(rec) >= 14:  # FORMULA (cached numeric or string marker)
            r, c, _ = struct.unpack_from("<HHH", rec, 0)
            raw_val = rec[6:14]
            if raw_val[6:8] == b"\xff\xff":
                if raw_val[0] == 0:
                    last_formula_rc = (r, c)
            else:
                cells[(r, c)] = struct.unpack_from("<d", raw_val, 0)[0]
                last_formula_rc = None
        elif rec_type == 0x0207 and last_formula_rc and len(rec) >= 3:  # STRING (formula result)
            cch, flags = struct.unpack_from("<HB", rec, 0)
            is_u = bool(flags & 0x01)
            char_bytes = cch * 2 if is_u else cch
            cells[last_formula_rc] = rec[3:3 + char_bytes].decode("utf-16le" if is_u else "latin1", errors="ignore")
            last_formula_rc = None

    return cells


# -------------------------------------------------------------
# Parser IT Inventory (.xls BIFF8)
# -------------------------------------------------------------
def parse_xls_it_inventory(filepath, is_keluar=None):
    if not os.path.exists(filepath):
        return []

    with open(filepath, "rb") as f:
        data = f.read()

    wb_data = _extract_biff8_workbook_stream(data, filepath)
    if not wb_data:
        return []

    sst = _parse_biff8_sst(wb_data)
    cells = _parse_biff8_first_sheet_cells(wb_data, sst)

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
    max_r = max((r for r, _c in cells.keys()), default=0)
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
                cand_val = _cell_to_str(cells.get((r, cand_col), "")).strip().upper()
                if cand_val.startswith("BC ") or cand_val.startswith("BC."):
                    keluar_doc_col = cand_col
                    break
            c0 = keluar_doc_col
            dtype = _cell_to_str(cells.get((r, c0), "")).strip()
            dno = _cell_to_str(cells.get((r, c0 + 2), "")).strip()
            ddate = cells.get((r, c0 + 4), "")
            bpb_no = _cell_to_str(cells.get((r, c0 + 6), "")).strip()
            bpb_date = cells.get((r, c0 + 8), "")
            entity = _cell_to_str(cells.get((r, c0 + 10), "")).strip()
            item_code = _cell_to_str(cells.get((r, c0 + 13), "")).strip()
            item_name = _cell_to_str(cells.get((r, c0 + 15), "")).strip()
            unit = _cell_to_str(cells.get((r, c0 + 17), "")).strip()
            qty = cells.get((r, c0 + 19), 0)
            valuta = _cell_to_str(cells.get((r, c0 + 21), "")).strip().upper()
            nilai = cells.get((r, c0 + 23), 0)
            nopol = _cell_to_str(cells.get((r, c0 + 25), "")).strip()
        else:
            dtype = _cell_to_str(cells.get((r, 2), "")).strip()
            dno = _cell_to_str(cells.get((r, 3), "")).strip()
            ddate = cells.get((r, 4), "")
            bpb_no = _cell_to_str(cells.get((r, 5), "")).strip()
            bpb_date = cells.get((r, 6), "")
            entity = _cell_to_str(cells.get((r, 7), "")).strip()
            item_code = _cell_to_str(cells.get((r, 8), "")).strip()
            item_name = _cell_to_str(cells.get((r, 9), "")).strip()
            unit = _cell_to_str(cells.get((r, 10), "")).strip()
            qty = cells.get((r, 11), 0)
            valuta = _cell_to_str(cells.get((r, 12), "")).strip().upper()
            nilai = cells.get((r, 13), 0)
            nopol = _cell_to_str(cells.get((r, 14), "")).strip()

        # Skip trailing subtotal / grand-total footer rows without item codes
        row_label = f"{dtype} {dno} {entity} {item_name}".upper()
        if not item_code and any(row_label.strip().startswith(kw) for kw in _SUMMARY_KEYWORDS):
            continue

        # Reset secondary document metadata if a new document number explicitly begins
        is_new_doc = bool(dno and dno != cur_doc_no)
        if dtype:
            cur_doc_type = dtype
        if dno:
            cur_doc_no = dno
            if is_new_doc:
                cur_doc_date = ddate or ""
                cur_bpb_no = bpb_no
                cur_bpb_date = bpb_date or ""
                cur_entity = entity
        else:
            if ddate:
                cur_doc_date = ddate
            if bpb_no:
                cur_bpb_no = bpb_no
            if bpb_date:
                cur_bpb_date = bpb_date
            if entity:
                cur_entity = entity

        if ddate:
            cur_doc_date = ddate
        if bpb_no:
            cur_bpb_no = bpb_no
        if bpb_date:
            cur_bpb_date = bpb_date
        if entity:
            cur_entity = entity

        if item_code or item_name or qty:
            qty_f = _parse_float(qty, 0.0)
            nilai_f = _parse_float(nilai, 0.0)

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
    allowed_ceisa_types = None
    if direction is not None:
        dir_norm = str(direction).strip().lower()
        if dir_norm == "masuk":
            forced_keluar = False
            allowed_ceisa_types = MASUK_CEISA_TYPES
        elif dir_norm == "keluar":
            forced_keluar = True
            allowed_ceisa_types = KELUAR_CEISA_TYPES
        else:
            raise ValueError(f"Jenis laporan IT Inventory tidak valid: '{direction}'.")

    # 1. Parse all CEISA files (deduplicating identical files & overlapping doc keys)
    all_ceisa_headers = {}
    ceisa_docs = collections.defaultdict(list)
    provided_ceisa_types = set()
    seen_ceisa_hashes = set()

    for item in ceisa_files:
        if isinstance(item, (tuple, list)):
            path = item[0]
            dtype = item[1] if len(item) > 1 else ""
        else:
            path = item
            dtype = ""

        if not os.path.exists(path):
            continue
        file_hash = _sha256_file(path)
        if file_hash in seen_ceisa_hashes:
            continue
        seen_ceisa_hashes.add(file_hash)

        hdrs, itms = parse_ceisa_file(path, dtype, direction=direction)
        file_types = {dt for (dt, _) in hdrs.keys()}
        if allowed_ceisa_types is not None:
            disallowed = sorted(dt for dt in file_types if dt not in allowed_ceisa_types)
            if disallowed:
                mode_label = "Keluar" if forced_keluar else "Masuk"
                allowed_str = ", ".join(sorted(allowed_ceisa_types))
                raise ValueError(
                    f"File CEISA '{os.path.basename(path)}' memuat {', '.join(disallowed)}, "
                    f"tidak sesuai dengan mode {mode_label} (hanya mendukung: {allowed_str})."
                )

        provided_ceisa_types.update(file_types)
        all_ceisa_headers.update(hdrs)

        file_items_by_doc = collections.defaultdict(list)
        for itm in itms:
            key = (itm["doc_type"], normalize_doc_no(itm["nomor_daftar"]))
            file_items_by_doc[key].append(itm)
        # Replace per-document items on overlapping uploads rather than doubling
        for key, doc_items in file_items_by_doc.items():
            ceisa_docs[key] = doc_items

    all_ceisa_items = [itm for doc_items in ceisa_docs.values() for itm in doc_items]

    # 2. Parse all IT Inventory files (deduplicating identical uploaded files)
    all_it_items = []
    seen_it_hashes = set()
    for item in it_files:
        if isinstance(item, (tuple, list)):
            path = item[0]
            is_keluar = item[1] if len(item) > 1 else forced_keluar
        else:
            path = item
            is_keluar = forced_keluar

        if not os.path.exists(path):
            continue
        file_hash = _sha256_file(path)
        if file_hash in seen_it_hashes:
            continue
        seen_it_hashes.add(file_hash)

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

    # ---------------------------------------------------------
    # Kategori Hasil Rekonsiliasi
    # ---------------------------------------------------------
    perlu_ditambah_docs = []      # Ada di CEISA tapi belum ada di IT Inventory
    perlu_diperbaiki_items = []   # Ada di kedua sisi tapi beda Qty, Nilai, Valuta, Satuan, atau Uraian
    beda_tanggal_docs = []        # Dokumen cocok, tetapi Tanggal Daftar CEISA != Tanggal Dokumen Pabean IT
    menunggu_ceisa_docs = []      # Ada di IT Inventory tapi jenisnya belum ada file CEISA (misal BC 2.3)
    unmatched_it_docs = []        # Dokumen IT Inventory tdk ditemukan di CEISA atau beda arah
    matched_items = []            # Cocok 100%

    matched_doc_keys = set()
    total_ceisa_docs = len(all_ceisa_headers)
    total_it_docs = len(it_headers)
    total_ceisa_item_groups = 0

    for key, c_hdr in all_ceisa_headers.items():
        dtype, _ = key
        c_items = ceisa_docs.get(key, [])
        total_c_qty = sum(x["qty"] for x in c_items)
        total_c_nilai = sum(x["nilai"] for x in c_items)

        ceisa_code_map = collections.defaultdict(lambda: {"qty": 0.0, "nilai": 0.0, "items": []})
        for itm in c_items:
            c_code = normalize_item_code(itm["kode_barang"])
            ceisa_code_map[c_code]["qty"] += itm["qty"]
            ceisa_code_map[c_code]["nilai"] += itm["nilai"]
            ceisa_code_map[c_code]["items"].append(itm)
        total_ceisa_item_groups += len(ceisa_code_map)

        if key not in it_docs:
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
                "items": c_items,
            })
        else:
            matched_doc_keys.add(key)
            i_items = it_docs[key]
            i_hdr_info = it_headers.get(key, {})
            doc_entitas = c_hdr.get("entitas") or i_hdr_info.get("entity") or "-"

            c_date = (c_hdr.get("tanggal_daftar") or "").strip()
            i_date = (i_hdr_info.get("doc_date") or "").strip()
            if c_date and i_date and c_date != i_date:
                beda_tanggal_docs.append({
                    "doc_type": dtype,
                    "nomor_aju": c_hdr["nomor_aju"],
                    "nomor_daftar": c_hdr["nomor_daftar"],
                    "tanggal_daftar": c_date,
                    "tanggal_ceisa": c_date,
                    "tanggal_it": i_date,
                    "entitas": doc_entitas,
                    "bpb_no": i_hdr_info.get("bpb_no", ""),
                    "total_items": len(c_items),
                    "total_qty": total_c_qty,
                    "total_nilai": total_c_nilai,
                    "valuta": c_hdr.get("valuta", "IDR"),
                    "rekomendasi": f"Sesuaikan tanggal dokumen pabean di IT Inventory ({i_date}) agar sama dengan Tanggal Daftar CEISA ({c_date}).",
                    "items": c_items,
                })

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
                    rep_itm = c_info["items"][0]
                    perlu_diperbaiki_items.append({
                        "kategori": "ITEM_PERLU_DITAMBAH",
                        "status_badge": "Item Tidak Ditemukan di IT Inventory",
                        "doc_type": dtype,
                        "nomor_aju": c_hdr["nomor_aju"],
                        "nomor_daftar": c_hdr["nomor_daftar"],
                        "tanggal_daftar": c_hdr["tanggal_daftar"],
                        "entitas": doc_entitas,
                        "kode_barang": rep_itm["kode_barang"],
                        "nama_barang": rep_itm["nama_barang"],
                        "nama_barang_ceisa": rep_itm["nama_barang"],
                        "nama_barang_it": "-",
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
                    rep_itm = i_info["items"][0]
                    perlu_diperbaiki_items.append({
                        "kategori": "ITEM_TIDAK_ADA_DI_CEISA",
                        "status_badge": "Item Tidak Ada di CEISA",
                        "doc_type": dtype,
                        "nomor_aju": c_hdr["nomor_aju"],
                        "nomor_daftar": c_hdr["nomor_daftar"],
                        "tanggal_daftar": c_hdr["tanggal_daftar"],
                        "entitas": doc_entitas,
                        "kode_barang": rep_itm["item_code"],
                        "nama_barang": rep_itm["item_name"],
                        "nama_barang_ceisa": "-",
                        "nama_barang_it": rep_itm["item_name"],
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
                    c_rep = c_info["items"][0]
                    i_rep = i_info["items"][0]
                    c_valuta = (c_hdr.get("valuta") or "IDR").upper()
                    i_valuta = (i_rep.get("valuta") or "IDR").upper()

                    delta_qty = round(i_info["qty"] - c_info["qty"], 4)
                    delta_nilai = round(i_info["nilai"] - c_info["nilai"], 2)

                    is_qty_diff = abs(delta_qty) > 0.0001
                    is_valuta_diff = (c_valuta != i_valuta) and (c_info["nilai"] > 0 or i_info["nilai"] > 0)
                    tol_nilai = VALUE_TOLERANCE_IDR if (c_valuta == "IDR" and i_valuta == "IDR") else VALUE_TOLERANCE_FOREIGN
                    is_nilai_diff = (abs(delta_nilai) > tol_nilai or is_valuta_diff) and (c_info["nilai"] > 0 or i_info["nilai"] > 0)
                    is_unit_diff = bool(c_rep["satuan"] != i_rep["unit"] and c_rep["satuan"] and i_rep["unit"])
                    c_desc = c_rep["nama_barang"]
                    i_desc = i_rep["item_name"]
                    is_desc_diff = bool(c_desc and i_desc and _normalize_desc(c_desc) != _normalize_desc(i_desc))

                    if is_qty_diff or is_nilai_diff or is_unit_diff or is_desc_diff:
                        item_valuta = c_valuta or i_valuta or "IDR"
                        split_entries = []
                        if is_qty_diff:
                            verb = "Tambah" if delta_qty < 0 else "Kurangi"
                            sign = "-" if delta_qty < 0 else "+"
                            mag = _format_number(abs(delta_qty))
                            split_entries.append(("qty", "Selisih Qty", f"{verb} Qty {mag} di IT (Δ {sign}{mag})"))
                        if is_nilai_diff:
                            nilai_reasons = []
                            if is_valuta_diff:
                                nilai_reasons.append(f"Ubah Valuta IT: {i_valuta} -> {c_valuta}")
                            if abs(delta_nilai) > tol_nilai and (c_info["nilai"] > 0 or i_info["nilai"] > 0):
                                verb = "Tambah" if delta_nilai < 0 else "Kurangi"
                                sign = "-" if delta_nilai < 0 else "+"
                                mag = _format_number(abs(delta_nilai))
                                nilai_reasons.append(f"{verb} Nilai {item_valuta} {mag} di IT (Δ {sign}{mag})")
                            split_entries.append(("nilai", "Selisih Nilai", "; ".join(nilai_reasons)))
                        if is_unit_diff:
                            split_entries.append(("satuan", "Beda Satuan", f"Ubah Satuan IT: {i_rep['unit']} -> {c_rep['satuan']}"))
                        if is_desc_diff:
                            split_entries.append(("uraian", "Beda Uraian", f"Sesuaikan Uraian IT: {i_desc} -> {c_desc}"))

                        for field_name, badge, rec_text in split_entries:
                            perlu_diperbaiki_items.append({
                                "kategori": "SELISIH_QTY_NILAI",
                                "status_badge": badge,
                                "doc_type": dtype,
                                "nomor_aju": c_hdr["nomor_aju"],
                                "nomor_daftar": c_hdr["nomor_daftar"],
                                "tanggal_daftar": c_hdr["tanggal_daftar"],
                                "entitas": doc_entitas,
                                "kode_barang": c_rep["kode_barang"],
                                "nama_barang": c_desc or i_desc,
                                "nama_barang_ceisa": c_desc,
                                "nama_barang_it": i_desc,
                                "valuta": item_valuta,
                                "valuta_it": i_valuta,
                                "satuan_ceisa": c_rep["satuan"],
                                "satuan_it": i_rep["unit"],
                                "qty_ceisa": c_info["qty"],
                                "qty_it": i_info["qty"],
                                "delta_qty": delta_qty,
                                "nilai_ceisa": c_info["nilai"],
                                "nilai_it": i_info["nilai"],
                                "delta_nilai": delta_nilai,
                                "diff_fields": [field_name],
                                "rekomendasi": rec_text,
                            })
                    else:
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

        dtype, _ = key
        items_under_doc = it_docs[key]
        total_it_qty = sum(x["qty"] for x in items_under_doc)
        total_it_nilai = sum(x["nilai"] for x in items_under_doc)
        doc_valuta = items_under_doc[0].get("valuta", "IDR") if items_under_doc else "IDR"

        is_disallowed_for_mode = allowed_ceisa_types is not None and dtype not in allowed_ceisa_types
        if dtype not in provided_ceisa_types and not is_disallowed_for_mode:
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
                "items": items_under_doc,
            })
        else:
            if is_disallowed_for_mode:
                mode_label = "Keluar" if forced_keluar else "Masuk"
                rec = f"Jenis dokumen '{dtype}' tidak sesuai untuk laporan {mode_label}; periksa input IT Inventory."
                status_flag = "ARAH_DOKUMEN_TIDAK_SESUAI"
            else:
                rec = "Periksa kemungkinan typo nomor pabean atau dokumen belum disetujui / beda periode penarikan data CEISA."
                status_flag = "TIDAK_DITEMUKAN_DI_CEISA"
            unmatched_it_docs.append({
                "status": status_flag,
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
                "rekomendasi": rec,
                "items": items_under_doc,
            })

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
            "beda_tanggal_docs_count": len(beda_tanggal_docs),
            "menunggu_ceisa_docs_count": len(menunggu_ceisa_docs),
            "unmatched_it_docs_count": len(unmatched_it_docs),
            "matched_items_count": len(matched_items),
            "total_ceisa_item_groups": total_ceisa_item_groups,
            "total_ceisa_items": len(all_ceisa_items),
            "total_it_items": len(all_it_items),
            "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
        "perlu_ditambah_docs": perlu_ditambah_docs,
        "perlu_diperbaiki_items": perlu_diperbaiki_items,
        "beda_tanggal_docs": beda_tanggal_docs,
        "menunggu_ceisa_docs": menunggu_ceisa_docs,
        "unmatched_it_docs": unmatched_it_docs,
        "matched_items": matched_items[:200],
    }


# -------------------------------------------------------------
# Generator File Excel (.xlsx) Hasil Rekonsiliasi
# -------------------------------------------------------------
def export_reconciliation_xlsx(results, output_path):
    sheets = {}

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
        ["Item Barang Selisih (Perlu Diperbaiki)", s["perlu_diperbaiki_items_count"], "Perbedaan Qty, Nilai, Satuan, atau Uraian"],
        ["Dokumen Beda Tanggal", s.get("beda_tanggal_docs_count", 0), "Tanggal Daftar CEISA berbeda dengan Tanggal Dokumen Pabean IT Inventory"],
        ["Dokumen Menunggu File CEISA", s["menunggu_ceisa_docs_count"], "Dokumen IT Inventory yang belum di-upload file CEISA-nya (e.g. BC 2.3)"],
        ["Dokumen IT Inventory Tidak Ditemukan di CEISA", s["unmatched_it_docs_count"], "Nomor dokumen tercatat di IT namun tidak ada di CEISA / beda arah"],
        ["Item Barang Cocok 100%", s["matched_items_count"], "Grup kode barang per dokumen dengan Qty & Nilai sesuai"],
    ]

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
            d["rekomendasi"],
        ])
    sheets["Perlu_Ditambah"] = p_rows

    fix_rows = [
        [
            "NO", "JENIS DOK", "NOMOR DAFTAR", "TGL DAFTAR", "NOMOR AJU",
            "PEMASOK / PENERIMA", "KODE BARANG", "URAIAN / NAMA BARANG", "STATUS",
            "URAIAN CEISA", "URAIAN IT INVENTORY",
            "SATUAN CEISA", "SATUAN IT", "QTY CEISA", "QTY IT INVENTORY",
            "SELISIH QTY (DELTA)", "VALUTA", "NILAI CEISA", "NILAI IT INVENTORY",
            "SELISIH NILAI (DELTA)",
        ]
    ]
    for idx, itm in enumerate(results["perlu_diperbaiki_items"], 1):
        fix_rows.append([
            idx,
            itm["doc_type"],
            itm["nomor_daftar"],
            itm["tanggal_daftar"],
            itm["nomor_aju"],
            itm.get("entitas", "-"),
            itm["kode_barang"],
            itm["nama_barang"],
            itm["status_badge"],
            itm.get("nama_barang_ceisa", "-"),
            itm.get("nama_barang_it", "-"),
            itm["satuan_ceisa"],
            itm["satuan_it"],
            itm["qty_ceisa"],
            itm["qty_it"],
            itm["delta_qty"],
            itm.get("valuta", "IDR"),
            itm["nilai_ceisa"],
            itm["nilai_it"],
            itm["delta_nilai"],
        ])
    sheets["Selisih_Item_Qty_Nilai"] = fix_rows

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
            d["rekomendasi"],
        ])
    sheets["Menunggu_File_CEISA"] = wait_rows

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
            d["rekomendasi"],
        ])
    sheets["Dokumen_IT_Tidak_Ada_CEISA"] = un_rows

    dt_rows = [
        ["NO", "JENIS DOKUMEN", "NOMOR DAFTAR", "NOMOR AJU", "PEMASOK / PENERIMA", "TANGGAL CEISA", "TANGGAL IT INVENTORY", "NO BUKTI / BPB", "REKOMENDASI"]
    ]
    for idx, d in enumerate(results.get("beda_tanggal_docs", []), 1):
        dt_rows.append([
            idx,
            d["doc_type"],
            d["nomor_daftar"],
            d["nomor_aju"],
            d["entitas"],
            d["tanggal_ceisa"],
            d["tanggal_it"],
            d["bpb_no"],
            d["rekomendasi"],
        ])
    sheets["Beda_Tanggal"] = dt_rows

    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
        ct = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for i in range(1, len(sheets) + 1):
            ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        ct.append("</Types>")
        z.writestr("[Content_Types].xml", "\n".join(ct))

        rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
            "</Relationships>",
        ]
        z.writestr("_rels/.rels", "\n".join(rels))

        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        ]
        for i in range(1, len(sheets) + 1):
            wb_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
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
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            "<sheets>",
        ]
        for i, sname in enumerate(sheets.keys(), 1):
            esc_name = xml.sax.saxutils.escape(sname)
            wb.append(f'<sheet name="{esc_name}" sheetId="{i}" r:id="rId{i}"/>')
        wb.append("</sheets></workbook>")
        z.writestr("xl/workbook.xml", "\n".join(wb))

        for i, (_sname, rows) in enumerate(sheets.items(), 1):
            ws = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
                "<sheetData>",
            ]
            for r_idx, row in enumerate(rows, 1):
                ws.append(f'<row r="{r_idx}">')
                for c_idx, val in enumerate(row, 1):
                    cell_ref = f"{_col_idx_to_letters(c_idx)}{r_idx}"
                    if val is None or val == "":
                        continue
                    if isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(val):
                        ws.append(f'<c r="{cell_ref}"><v>{val}</v></c>')
                    else:
                        esc = xml.sax.saxutils.escape(_sanitize_spreadsheet_text(str(val)))
                        ws.append(f'<c r="{cell_ref}" t="inlineStr"><is><t>{esc}</t></is></c>')
                ws.append("</row>")
            ws.append("</sheetData></worksheet>")
            z.writestr(f"xl/worksheets/sheet{i}.xml", "\n".join(ws))

    return output_path


if __name__ == "__main__":
    files = [f for f in os.listdir(".") if f.endswith((".xlsx", ".xls")) and not f.startswith("Hasil_Rekonsiliasi")]
    ceisa = [f for f in files if "ceisa" in f.lower()]
    it_files = [f for f in files if "masuk" in f.lower() or "keluar" in f.lower()]

    if not ceisa or not it_files:
        print("Penggunaan: python3 reconcile_engine.py")
        print("Pastikan terdapat file CEISA (.xlsx) dan file IT Inventory (.xls) di folder ini.")
        sys.exit(1)

    res = run_reconciliation(ceisa, it_files)
    export_reconciliation_xlsx(res, "Hasil_Rekonsiliasi.xlsx")
    s = res["summary"]
    print(f"Rekonsiliasi selesai: {s['matched_docs_count']} dokumen cocok dari {s['total_ceisa_docs']} dokumen CEISA ({s['accuracy_rate']}%).")
    print(f"Perlu ditambah: {s['perlu_ditambah_docs_count']} dokumen | Selisih item: {s['perlu_diperbaiki_items_count']}")
    print("Hasil diekspor ke Hasil_Rekonsiliasi.xlsx")
