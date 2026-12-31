#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
=============================================================================
  DATA PROCESSING WORKSTATION - HIGH-SPEED ENGINE (v2.0 GUI CORE)
  Copyright (c) Hendrawan 2026. All rights reserved.
=============================================================================
  Dirancang khusus untuk kecepatan tinggi & konsumsi memori rendah:
    - Streaming Excel read  (openpyxl read_only=True, data_only=True)
    - Streaming Excel write (openpyxl write_only=True)
    - Single-pass unique / composite-unique & O(1) Enum set lookups
    - Pre-compiled Regex patterns
    - Thread-safe progress callback & cancellation support
    - Atomic file writes & anti-double-encryption header (DPWLOCK1)
=============================================================================
"""

import base64
import csv
import datetime
import glob
import hashlib
import json
import os
import re
import sys
import tempfile
import threading
import time
from collections import defaultdict
from typing import Any, Callable, Dict, List, Optional, Tuple

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    openpyxl = None
    OPENPYXL_AVAILABLE = False

try:
    from cryptography.fernet import Fernet, InvalidToken
    CRYPTO_AVAILABLE = True
except ImportError:
    Fernet = None
    InvalidToken = Exception
    CRYPTO_AVAILABLE = False

APP_NAME = "DATA PROCESSING WORKSTATION"
APP_VERSION = "v2.0 GUI"
COPYRIGHT_TEXT = "Copyright (c) Hendrawan 2026"
CONFIG_MASTER_FILENAME = "config_master.xlsx"
VALIDATOR_TEMPLATES_FILENAME = "validator_templates.json"
LOCK_MAGIC_HEADER = b"DPWLOCK1"

ProgressCB = Optional[Callable[[int, int, str], None]]

REGEX_PRESETS: Dict[str, Tuple[str, str]] = {
    "Email Valid": (r"^[\w\.-]+@[\w\.-]+\.\w+$", "Format Email Valid"),
    "Nomor Telepon (10-14 digit)": (r"^[0-9]{10,14}$", "Nomor Telepon (10-14 Digit)"),
    "Alphanumeric Kapital & Angka": (r"^[A-Z0-9]+$", "Alphanumeric Kapital & Angka"),
    "Huruf Kecil (a-z)": (r"^[a-z]+$", "Hanya Huruf Kecil (a-z)"),
    "Huruf Besar (A-Z)": (r"^[A-Z]+$", "Hanya Huruf Besar (A-Z)"),
    "Huruf Campuran (a-z / A-Z)": (r"^[a-zA-Z]+$", "Hanya Huruf (a-z / A-Z)"),
    "Nama / Huruf & Spasi": (r"^[a-zA-Z\s]+$", "Nama / Huruf & Spasi Saja"),
}

FORMAT_MAP: Dict[str, str] = {
    "XLSX": ".xlsx",
    "TXT": ".txt",
    "CSV_MIN": ".csv",
    "CSV_ALL": ".csv",
}


class OperationCancelled(Exception):
    """Dilempar saat pengguna menekan tombol Batal pada proses background."""


def _check_cancel(cancel_event: Optional[threading.Event]) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise OperationCancelled("Proses dibatalkan oleh pengguna.")


def clean_path(path: str) -> str:
    cleaned = path.strip()
    if cleaned.startswith("&"):
        cleaned = cleaned[1:].strip()
    return cleaned.strip(" \"'")


def get_unique_timestamp() -> str:
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


def get_cell(row: List[str], idx: int, strip_val: bool = True) -> str:
    if idx < 0 or idx >= len(row) or row[idx] is None:
        return ""
    val = str(row[idx])
    return val.strip() if strip_val else val


def detect_text_delimiter(sample_content: str) -> Optional[str]:
    delimiters = [",", ";", "\t", "|"]
    counts = {d: sample_content.count(d) for d in delimiters}
    best = max(delimiters, key=lambda d: counts[d])
    return best if counts[best] > 0 else None


def save_file_safely(
    save_func: Callable[[str], None],
    target_filename: str,
    cancel_event: Optional[threading.Event] = None,
    status_cb: Optional[Callable[[str], None]] = None,
    max_wait_seconds: int = 60,
) -> None:
    elapsed = 0
    interval = 2
    while True:
        _check_cancel(cancel_event)
        try:
            save_func(target_filename)
            return
        except PermissionError:
            if elapsed >= max_wait_seconds:
                raise PermissionError(
                    f"File '{os.path.basename(target_filename)}' masih terkunci/terbuka setelah {max_wait_seconds} detik. "
                    "Tutup file tersebut di Excel lalu coba lagi."
                )
            if status_cb:
                status_cb(
                    f"File '{os.path.basename(target_filename)}' sedang dibuka aplikasi lain. "
                    f"Menunggu ditutup... ({elapsed}s/{max_wait_seconds}s)"
                )
            time.sleep(interval)
            elapsed += interval


# =============================================================================
# HIGH-SPEED UNIVERSAL I/O ENGINE (STREAMING OPENPYXL + FAST CSV)
# =============================================================================
def inspect_file_sheets(
    file_path: str,
    has_header: bool = True,
    single_column_raw: bool = False,
) -> Dict[str, List[str]]:
    """
    Membaca daftar sheet & header dengan sangat cepat (tanpa memuat seluruh baris ke RAM).
    """
    file_path = clean_path(file_path)
    if not file_path or not os.path.exists(file_path):
        raise FileNotFoundError(f"File tidak ditemukan: {file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xls":
        raise ValueError("Format Excel lama (.xls / Excel 97-2003) tidak didukung. Simpan ulang ke .xlsx atau .csv.")

    result: Dict[str, List[str]] = {}
    if ext in (".xlsx", ".xlsm"):
        if not OPENPYXL_AVAILABLE:
            raise RuntimeError("Library 'openpyxl' belum terpasang. Jalankan: pip install openpyxl")
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            for sname in wb.sheetnames:
                ws = wb[sname]
                headers: List[str] = []
                for row in ws.iter_rows(values_only=True):
                    if row and any(c is not None and str(c).strip() != "" for c in row):
                        headers = [str(c).strip() if c is not None else "" for c in row]
                        break
                if headers:
                    result[sname] = headers
        finally:
            wb.close()
    else:
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            first_row: List[str] = []
            if single_column_raw:
                for line in f:
                    s = line.rstrip("\r\n")
                    if s.strip() != "":
                        first_row = [s]
                        break
            else:
                sample = f.read(8192)
                f.seek(0)
                delim = detect_text_delimiter(sample)
                if delim is None:
                    for line in f:
                        s = line.rstrip("\r\n")
                        if s.strip() != "":
                            first_row = [s]
                            break
                else:
                    reader = csv.reader(f, delimiter=delim)
                    for row in reader:
                        if row and any(str(c).strip() != "" for c in row):
                            first_row = [str(c).strip() for c in row]
                            break
            if first_row:
                if has_header:
                    result["Text_Data"] = [c.strip() for c in first_row]
                else:
                    result["Text_Data"] = [f"Kolom_{i + 1}" for i in range(len(first_row))]
    return result


def get_text_sample_line(file_path: str) -> str:
    """Mengambil baris non-kosong pertama untuk preview deteksi header CSV/TXT."""
    file_path = clean_path(file_path)
    if not os.path.exists(file_path):
        return ""
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".xlsx", ".xlsm", ".xls"):
        return ""
    try:
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            for line in f:
                s = line.rstrip("\r\n")
                if s.strip():
                    return s
    except OSError:
        return ""
    return ""


def load_sheets_fast(
    file_path: str,
    has_header: bool = True,
    preserve_whitespace: bool = False,
    single_column_raw: bool = False,
    only_sheet: Optional[str] = None,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Tuple[List[str], List[List[str]]]]:
    """
    Pembaca file cepat berbasis read_only streaming untuk Excel & buffering efisien untuk CSV/TXT.
    """
    file_path = clean_path(file_path)
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File tidak ditemukan: {file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xls":
        raise ValueError("Format Excel lama (.xls / Excel 97-2003) tidak didukung. Simpan ulang ke .xlsx atau .csv.")

    sheets_data: Dict[str, Tuple[List[str], List[List[str]]]] = {}

    if ext in (".xlsx", ".xlsm"):
        if not OPENPYXL_AVAILABLE:
            raise RuntimeError("Library 'openpyxl' belum terpasang. Jalankan: pip install openpyxl")
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            targets = [only_sheet] if (only_sheet and only_sheet in wb.sheetnames) else list(wb.sheetnames)
            for sname in targets:
                ws = wb[sname]
                headers: List[str] = []
                rows_data: List[List[str]] = []
                for idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if idx % 2000 == 0:
                        _check_cancel(cancel_event)
                    if not row:
                        continue
                    if preserve_whitespace:
                        parsed = ["" if c is None else str(c) for c in row]
                    else:
                        parsed = ["" if c is None else str(c).strip() for c in row]
                    if not any(x.strip() for x in parsed):
                        continue
                    if not headers:
                        headers = [h.strip() for h in parsed]
                    else:
                        rows_data.append(parsed)
                if headers:
                    sheets_data[sname] = (headers, rows_data)
        finally:
            wb.close()
    else:
        all_rows: List[List[str]] = []
        with open(file_path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
            if single_column_raw:
                for idx, line in enumerate(f):
                    if idx % 5000 == 0:
                        _check_cancel(cancel_event)
                    s = line.rstrip("\r\n")
                    if s.strip() == "":
                        continue
                    all_rows.append([s if preserve_whitespace else s.strip()])
            else:
                sample = f.read(8192)
                f.seek(0)
                delim = detect_text_delimiter(sample)
                if delim is None:
                    for idx, line in enumerate(f):
                        if idx % 5000 == 0:
                            _check_cancel(cancel_event)
                        s = line.rstrip("\r\n")
                        if s.strip() == "":
                            continue
                        all_rows.append([s if preserve_whitespace else s.strip()])
                else:
                    reader = csv.reader(f, delimiter=delim, skipinitialspace=not preserve_whitespace)
                    for idx, row in enumerate(reader):
                        if idx % 5000 == 0:
                            _check_cancel(cancel_event)
                        if not row:
                            continue
                        if preserve_whitespace:
                            parsed = [str(c) for c in row]
                        else:
                            parsed = [str(c).strip() for c in row]
                        if not any(x.strip() for x in parsed):
                            continue
                        all_rows.append(parsed)

        if all_rows:
            if has_header:
                headers = [h.strip() for h in all_rows[0]]
                rows_data = all_rows[1:]
            else:
                num_cols = max(len(r) for r in all_rows)
                headers = [f"Kolom_{i + 1}" for i in range(num_cols)]
                rows_data = all_rows
            sheets_data["Text_Data"] = (headers, rows_data)

    return sheets_data


def _write_xlsx_fast(
    path: str,
    sheets: List[Tuple[str, Optional[List[str]], List[List[str]]]],
    cancel_event: Optional[threading.Event] = None,
) -> None:
    """Penulisan Excel berkecepatan tinggi dengan openpyxl write_only=True."""
    if not OPENPYXL_AVAILABLE:
        raise RuntimeError("Library 'openpyxl' belum terpasang. Jalankan: pip install openpyxl")
    wb = openpyxl.Workbook(write_only=True)
    for title, headers, rows in sheets:
        ws = wb.create_sheet(title=(title or "Data")[:30])
        if headers:
            ws.append(headers)
        for idx, r in enumerate(rows):
            if idx % 5000 == 0:
                _check_cancel(cancel_event)
            ws.append(r)
    wb.save(path)


def export_tabular_fast(
    output_base_path: str,
    fmt: str,
    headers: Optional[List[str]],
    rows: List[List[str]],
    sheet_title: str = "Data",
    include_header: bool = True,
    raw_single_col_txt: bool = False,
    cancel_event: Optional[threading.Event] = None,
    status_cb: Optional[Callable[[str], None]] = None,
) -> str:
    """Menyimpan data tabular ke XLSX (write_only fast mode), TXT, CSV_MIN, atau CSV_ALL."""
    fmt = fmt.upper()
    if fmt == "XLSX":
        out_file = output_base_path + ".xlsx"
        hdr = headers if include_header else None
        save_file_safely(
            lambda p: _write_xlsx_fast(p, [(sheet_title, hdr, rows)], cancel_event=cancel_event),
            out_file,
            cancel_event=cancel_event,
            status_cb=status_cb,
        )
        return out_file

    if fmt == "TXT":
        out_file = output_base_path + ".txt"

        def _write_txt(p: str) -> None:
            with open(p, "w", encoding="utf-8", newline="") as f:
                if raw_single_col_txt:
                    if include_header and headers:
                        f.write("\t".join(str(x) for x in headers) + "\n")
                    f.writelines("\t".join(str(x) for x in r) + "\n" for r in rows)
                else:
                    writer = csv.writer(f, delimiter="\t", quoting=csv.QUOTE_MINIMAL)
                    if include_header and headers:
                        writer.writerow(headers)
                    writer.writerows(rows)

        save_file_safely(_write_txt, out_file, cancel_event=cancel_event, status_cb=status_cb)
        return out_file

    out_file = output_base_path + ".csv"
    quoting_mode = csv.QUOTE_ALL if fmt == "CSV_ALL" else csv.QUOTE_MINIMAL

    def _write_csv(p: str) -> None:
        with open(p, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f, quoting=quoting_mode)
            if include_header and headers:
                writer.writerow(headers)
            writer.writerows(rows)

    save_file_safely(_write_csv, out_file, cancel_event=cancel_event, status_cb=status_cb)
    return out_file


# =============================================================================
# MODUL 1: FILE SPLITTER
# =============================================================================
def split_file(
    input_path: str,
    sheet_name: Optional[str],
    chunk_size: int,
    fmt: str,
    output_dir: str,
    output_prefix: str,
    has_header: bool = True,
    progress_cb: ProgressCB = None,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    if chunk_size <= 0:
        raise ValueError("Jumlah baris per file harus lebih dari 0.")

    sheets = load_sheets_fast(input_path, has_header=has_header, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau sheet tidak ditemukan.")

    target_sheet = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target_sheet]
    total_rows = len(rows)
    if total_rows == 0:
        raise ValueError("Tidak ada baris data untuk dipecah.")

    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    prefix = f"{output_prefix}_{ts}" if output_prefix else f"hasil_pecah_{ts}"
    total_parts = (total_rows + chunk_size - 1) // chunk_size
    created_files: List[str] = []

    for part_idx, start_i in enumerate(range(0, total_rows, chunk_size), 1):
        _check_cancel(cancel_event)
        chunk = rows[start_i: start_i + chunk_size]
        base_out = os.path.join(output_dir, f"{prefix}_part_{part_idx}")
        saved = export_tabular_fast(
            base_out, fmt, headers, chunk, sheet_title=f"Part_{part_idx}",
            cancel_event=cancel_event,
        )
        created_files.append(saved)
        if progress_cb:
            progress_cb(part_idx, total_parts, f"Menyimpan part {part_idx}/{total_parts}...")

    return {
        "files": created_files,
        "total_rows": total_rows,
        "parts": len(created_files),
        "output_dir": output_dir,
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 2: MULTI-MODE DATA MERGER
# =============================================================================
def collect_merge_files(mode: str, folder: str, manual_files: Optional[List[str]] = None, prefix: str = "") -> List[str]:
    if mode == "manual":
        return [os.path.abspath(clean_path(p)) for p in (manual_files or []) if os.path.isfile(clean_path(p))]
    folder = clean_path(folder)
    if not os.path.isdir(folder):
        raise FileNotFoundError(f"Folder tidak ditemukan: {folder}")
    if mode == "prefix":
        if not prefix.strip():
            raise ValueError("Prefix nama file tidak boleh kosong.")
        cands = sorted(glob.glob(os.path.join(folder, f"{prefix.strip()}*.*")))
        return [os.path.abspath(p) for p in cands if os.path.isfile(p)]
    found: List[str] = []
    for pat in ("*.csv", "*.txt", "*.xlsx", "*.xlsm", "*.dat", "*.prn"):
        found.extend(glob.glob(os.path.join(folder, pat)))
    return sorted({os.path.abspath(p) for p in found if os.path.isfile(p)})


def merge_files(
    files: List[str],
    fmt: str,
    output_dir: str,
    output_name: str,
    text_has_header: bool = True,
    progress_cb: ProgressCB = None,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    if not files:
        raise ValueError("Tidak ada file yang dipilih untuk digabungkan.")

    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    out_base_name = f"{output_name}_{ts}" if output_name else f"master_gabungan_{ts}"
    out_base = os.path.join(output_dir, out_base_name)
    planned_out = os.path.abspath(out_base + FORMAT_MAP.get(fmt.upper(), ".xlsx"))
    valid_files = [os.path.abspath(f) for f in files if os.path.abspath(f) != planned_out]

    master_headers: List[str] = []
    master_rows: List[List[str]] = []
    merged_count = 0

    for idx, fpath in enumerate(valid_files, 1):
        _check_cancel(cancel_event)
        sheets = load_sheets_fast(fpath, has_header=text_has_header, cancel_event=cancel_event)
        if sheets:
            first_key = next(iter(sheets))
            headers, rows = sheets[first_key]
            if not master_headers:
                master_headers = headers
            master_rows.extend(rows)
            merged_count += 1
        if progress_cb:
            progress_cb(idx, len(valid_files), f"Membaca {os.path.basename(fpath)}...")

    if not master_headers and not master_rows:
        raise ValueError("Tidak ada data yang berhasil dibaca.")

    saved = export_tabular_fast(
        out_base, fmt, master_headers, master_rows, sheet_title="MasterData",
        cancel_event=cancel_event,
    )
    return {
        "output_file": saved,
        "files_merged": merged_count,
        "total_rows": len(master_rows),
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 3: INTERACTIVE DATA VALIDATOR (8 RULE ENGINES)
# =============================================================================
def validate_date_value(date_str: str, date_format: str) -> bool:
    if not date_str:
        return False
    s = str(date_str).strip()
    if date_format == "iso":
        if len(s) != 8 or not s.isdigit():
            return False
        try:
            datetime.date(int(s[0:4]), int(s[4:6]), int(s[6:8]))
            return True
        except ValueError:
            return False
    if date_format == "as400":
        if len(s) != 7 or not s.isdigit():
            return False
        flag, yr, mo, dy = int(s[0]), int(s[1:3]), int(s[3:5]), int(s[5:7])
        if flag == 0:
            full_yr = 1900 + yr
        elif flag == 1:
            full_yr = 2000 + yr
        else:
            return False
        try:
            datetime.date(full_yr, mo, dy)
            return True
        except ValueError:
            return False
    return False


def empty_sheet_rules() -> Dict[str, Any]:
    return {
        "unique_cols": [],
        "composite_unique_rules": [],
        "required_cols": [],
        "numeric_cols": [],
        "length_rules": {},
        "date_rules": {},
        "regex_rules": {},
        "if_then_rules": [],
        "enum_rules": [],
    }


def load_enum_reference_set(
    ref_file: str,
    sheet_name: Optional[str],
    col_names: List[str],
    has_header: bool = True,
) -> set:
    sheets = load_sheets_fast(ref_file, has_header=has_header, only_sheet=sheet_name)
    if not sheets:
        raise ValueError("File referensi kosong.")
    sname = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[sname]
    indices = [headers.index(c) for c in col_names if c in headers]
    if len(indices) != len(col_names):
        raise ValueError("Sebagian kolom referensi tidak ditemukan di file master.")
    allowed = set()
    if len(indices) == 1:
        ci = indices[0]
        for r in rows:
            v = get_cell(r, ci)
            if v:
                allowed.add(v)
    else:
        for r in rows:
            combo = tuple(get_cell(r, ci) for ci in indices)
            if any(combo):
                allowed.add(combo)
    return allowed


def validate_workbook(
    input_path: str,
    rules_per_sheet: Dict[str, Dict[str, Any]],
    output_mode: str = "excel",  # "report" | "excel" | "txt"
    output_dir: Optional[str] = None,
    output_prefix: str = "",
    has_header: bool = True,
    progress_cb: ProgressCB = None,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    all_sheets = load_sheets_fast(input_path, has_header=has_header, cancel_event=cancel_event)
    if not all_sheets:
        raise ValueError("File input kosong atau tidak valid.")

    sheet_names = list(all_sheets.keys())
    out_dir = output_dir or os.path.dirname(os.path.abspath(input_path))
    os.makedirs(out_dir, exist_ok=True)
    ts = get_unique_timestamp()

    master_errors: List[Dict[str, Any]] = []
    errors_by_sheet: Dict[str, List[Dict[str, Any]]] = {}
    valid_sheets_out: List[Tuple[str, Optional[List[str]], List[List[str]]]] = []
    audit_report: Dict[str, Dict[str, Any]] = {}
    total_rows_scanned = 0
    grand_total_rows = sum(len(all_sheets[s][1]) for s in sheet_names) or 1

    for sname in sheet_names:
        _check_cancel(cancel_event)
        headers, rows_data = all_sheets[sname]
        r_dict = rules_per_sheet.get(sname) or empty_sheet_rules()

        h_index = {h: i for i, h in enumerate(headers)}
        mapped_unique = [h_index[c] for c in r_dict["unique_cols"] if c in h_index]
        mapped_comp_u = [
            (cu, [h_index[c] for c in cu])
            for cu in r_dict["composite_unique_rules"]
            if all(c in h_index for c in cu)
        ]
        mapped_req = [h_index[c] for c in r_dict["required_cols"] if c in h_index]
        mapped_num = [h_index[c] for c in r_dict["numeric_cols"] if c in h_index]
        mapped_len = [(h_index[c], info) for c, info in r_dict["length_rules"].items() if c in h_index]
        mapped_date = [(h_index[c], ftype) for c, ftype in r_dict["date_rules"].items() if c in h_index]
        mapped_regex = [
            (h_index[c], re.compile(info["pattern"]), info["pattern"], info["desc"])
            for c, info in r_dict["regex_rules"].items()
            if c in h_index
        ]
        mapped_if_then = [
            {
                "c_idx": h_index[it["cond_col"]],
                "trigger_mode": it["trigger_mode"],
                "c_val": it["cond_val"],
                "t_idx": h_index[it["target_col"]],
                "t_col_name": it["target_col"],
                "action_mode": it["action_mode"],
                "t_val": it["target_val"],
            }
            for it in r_dict["if_then_rules"]
            if it["cond_col"] in h_index and it["target_col"] in h_index
        ]
        mapped_enum = [
            {
                "is_multi": en.get("is_multi", False),
                "col_indices": [h_index[c] for c in en.get("col_names", [en["col_name"]])],
                "col_names": en.get("col_names", [en["col_name"]]),
                "col_name": en["col_name"],
                "allowed_set": en["allowed_set"],
            }
            for en in r_dict["enum_rules"]
            if all(c in h_index for c in en.get("col_names", [en["col_name"]]))
        ]

        has_any_rule = any((
            mapped_unique, mapped_comp_u, mapped_req, mapped_num,
            mapped_len, mapped_date, mapped_regex, mapped_if_then, mapped_enum,
        ))
        if not has_any_rule:
            valid_sheets_out.append((sname, headers, rows_data))
            total_rows_scanned += len(rows_data)
            continue

        skey = f"Sheet: {sname}"
        audit_report[skey] = {}
        if mapped_unique:
            audit_report[skey]["1. Cek Keunikan Kolom (Single)"] = {headers[c]: {} for c in mapped_unique}
        if mapped_comp_u:
            audit_report[skey]["1b. Cek Keunikan Kombinasi (Multi-Kolom)"] = {
                f"Kombinasi [{', '.join(cu[0])}]": {} for cu in mapped_comp_u
            }
        if mapped_req:
            audit_report[skey]["2. Cek Kolom Wajib Diisi"] = {headers[c]: [] for c in mapped_req}
        if mapped_num:
            audit_report[skey]["3. Cek Tipe Angka Murni"] = {headers[c]: [] for c in mapped_num}
        if mapped_len:
            audit_report[skey]["4. Cek Batas Panjang Karakter"] = {headers[c]: [] for c, _ in mapped_len}
        if mapped_date:
            audit_report[skey]["5. Cek Validasi Tanggal"] = {headers[c]: [] for c, _ in mapped_date}
        if mapped_regex:
            audit_report[skey]["6. Cek Pola Format (Regex)"] = {headers[c]: [] for c, _, _, _ in mapped_regex}
        if mapped_if_then:
            audit_report[skey]["7. Cek Syarat Bersyarat (IF-THEN)"] = {it["t_col_name"]: [] for it in mapped_if_then}
        if mapped_enum:
            audit_report[skey]["8. Cek Enum / List of Values (LOV)"] = {en["col_name"]: [] for en in mapped_enum}

        # Pre-pass single & composite unique tracker
        unique_tracker: Dict[int, Dict[str, List[int]]] = {c: defaultdict(list) for c in mapped_unique}
        for idx, row in enumerate(rows_data, 1):
            for c in mapped_unique:
                val = get_cell(row, c)
                if val:
                    unique_tracker[c][val].append(idx)

        comp_trackers = []
        for cu_names, cu_indices in mapped_comp_u:
            cd: Dict[Tuple[str, ...], List[int]] = defaultdict(list)
            for idx, row in enumerate(rows_data, 1):
                kv = tuple(get_cell(row, ci) for ci in cu_indices)
                if any(kv):
                    cd[kv].append(idx)
            comp_trackers.append((cu_names, cu_indices, cd))

        valid_rows: List[List[str]] = []
        errors_by_sheet[sname] = []

        for idx, row in enumerate(rows_data, 1):
            if idx % 1000 == 0:
                _check_cancel(cancel_event)
                if progress_cb:
                    progress_cb(total_rows_scanned + idx, grand_total_rows, f"Memindai [{sname}] baris {idx:,}...")

            row_errors: List[Tuple[str, str, str, str]] = []

            for c in mapped_unique:
                val = get_cell(row, c)
                if val:
                    occ = unique_tracker[c][val]
                    if len(occ) > 1 and idx != occ[0]:
                        msg = f'bernilai "{val}" duplikat (baris: {", ".join(map(str, occ))})'
                        row_errors.append(("1. Cek Keunikan Kolom (Single)", headers[c], val, msg))

            for cu_names, cu_indices, cd in comp_trackers:
                kv = tuple(get_cell(row, ci) for ci in cu_indices)
                if any(kv):
                    occ = cd[kv]
                    if len(occ) > 1 and idx != occ[0]:
                        cstr = " + ".join(f"{cu_names[i]}='{kv[i]}'" for i in range(len(kv)))
                        msg = f'kombinasi [{cstr}] duplikat (baris: {", ".join(map(str, occ))})'
                        row_errors.append(("1b. Cek Keunikan Kombinasi (Multi-Kolom)", f"Kombinasi [{', '.join(cu_names)}]", str(kv), msg))

            for c in mapped_req:
                if not get_cell(row, c):
                    row_errors.append(("2. Cek Kolom Wajib Diisi", headers[c], "", "wajib diisi (kosong)"))

            for c in mapped_num:
                val = get_cell(row, c)
                if val:
                    try:
                        float(val)
                    except ValueError:
                        row_errors.append(("3. Cek Tipe Angka Murni", headers[c], val, f'bukan angka murni ("{val}")'))

            for c, l_info in mapped_len:
                val = get_cell(row, c)
                l_mode, l_val, v_len = l_info["mode"], l_info["val"], len(val)
                if l_mode == "exact" and v_len != l_val:
                    row_errors.append(("4. Cek Batas Panjang Karakter", headers[c], val, f"panjang salah (harus tepat {l_val}, ada {v_len})"))
                elif l_mode == "max" and v_len > l_val:
                    row_errors.append(("4. Cek Batas Panjang Karakter", headers[c], val, f"melebihi max {l_val} (ada {v_len})"))
                elif l_mode == "min" and v_len < l_val:
                    row_errors.append(("4. Cek Batas Panjang Karakter", headers[c], val, f"kurang dari min {l_val} (ada {v_len})"))

            for c, ftype in mapped_date:
                val = get_cell(row, c)
                if val and not validate_date_value(val, ftype):
                    row_errors.append(("5. Cek Validasi Tanggal", headers[c], val, f"tanggal tidak valid ({ftype.upper()})"))

            for c, compiled, pat_str, desc in mapped_regex:
                val = get_cell(row, c)
                if val and not compiled.match(val):
                    row_errors.append(("6. Cek Pola Format (Regex)", headers[c], val, f"gagal format [{desc} | Pola: {pat_str}]"))

            for it in mapped_if_then:
                ca = get_cell(row, it["c_idx"])
                met = (
                    (it["trigger_mode"] == "equals" and ca == it["c_val"])
                    or (it["trigger_mode"] == "not_empty" and ca != "")
                    or (it["trigger_mode"] == "empty" and ca == "")
                )
                if met:
                    ta = get_cell(row, it["t_idx"])
                    if it["action_mode"] == "wajib_terisi" and not ta:
                        row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], ta, "syarat terpenuhi, target kosong"))
                    elif it["action_mode"] == "harus_angka":
                        if not ta:
                            row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], ta, "syarat terpenuhi, target kosong (harus angka)"))
                        else:
                            try:
                                float(ta)
                            except ValueError:
                                row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], ta, f'syarat terpenuhi, target bukan angka ("{ta}")'))
                    elif it["action_mode"] == "harus_sama_dengan" and ta != it["t_val"]:
                        row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], ta, f'harus "{it["t_val"]}", ditemukan "{ta}"'))

            for en in mapped_enum:
                if en["is_multi"]:
                    kv = tuple(get_cell(row, ci) for ci in en["col_indices"])
                    if any(kv) and kv not in en["allowed_set"]:
                        cstr = " + ".join(f"{en['col_names'][i]}='{kv[i]}'" for i in range(len(kv)))
                        row_errors.append(("8. Cek Enum / List of Values (LOV)", en["col_name"], " | ".join(kv), f"kombinasi [{cstr}] tidak terdaftar"))
                else:
                    val = get_cell(row, en["col_indices"][0])
                    if val and val not in en["allowed_set"]:
                        row_errors.append(("8. Cek Enum / List of Values (LOV)", en["col_name"], val, f'nilai "{val}" tidak terdaftar'))

            if row_errors:
                alasan = " ; ".join(f"Kolom [{e[1]}] {e[3]}" for e in row_errors)
                rec = {"sheet": sname, "baris": idx, "data": row, "alasan": alasan}
                master_errors.append(rec)
                errors_by_sheet[sname].append(rec)
                for cat, col_name, val_key, msg in row_errors:
                    if cat in ("1. Cek Keunikan Kolom (Single)", "1b. Cek Keunikan Kombinasi (Multi-Kolom)"):
                        audit_report[skey][cat][col_name].setdefault(val_key, msg)
                    else:
                        audit_report[skey][cat][col_name].append({"baris": idx, "pesan": msg, "data": val_key})
            else:
                valid_rows.append(row)

        total_rows_scanned += len(rows_data)
        valid_sheets_out.append((sname, headers, valid_rows))

    # Build readable report text
    lines = [
        "=" * 74,
        "  HASIL AUDIT VALIDASI DATA LINTAS SHEET (FULL REPORT)",
        f"  {COPYRIGHT_TEXT} | {ts}",
        "=" * 74,
        f"  File Sumber                  : {os.path.basename(input_path)}",
        f"  Total Baris Dipindai         : {total_rows_scanned:,} baris",
        f"  Total Baris Error Ditemukan  : {len(master_errors):,} baris",
        "=" * 74,
    ]
    for skey, cat_dict in audit_report.items():
        lines.append(f"\n[{skey.upper()}]")
        lines.append("-" * 74)
        for cat, col_dict in cat_dict.items():
            lines.append(f"  KATEGORI: {cat}")
            for col_name, err_c in col_dict.items():
                if isinstance(err_c, dict):
                    if not err_c:
                        lines.append(f"    [OK]  [{col_name}] -> AMAN (0 duplikat)")
                    else:
                        lines.append(f"    [ERR] [{col_name}] ({len(err_c)} grup duplikat)")
                        for msg in err_c.values():
                            lines.append(f"          * {msg}")
                else:
                    if not err_c:
                        lines.append(f"    [OK]  [{col_name}] -> AMAN (0 error)")
                    else:
                        lines.append(f"    [ERR] [{col_name}] ({len(err_c)} error)")
                        lines.append(f"          Contoh: {err_c[0]['pesan']}")
                        for item in err_c[:200]:
                            lines.append(f"          - Baris {str(item['baris']).ljust(5)} | Data: \"{item['data']}\"")
                        if len(err_c) > 200:
                            lines.append(f"          ... ({len(err_c) - 200:,} baris error lainnya lihat file Excel/TXT)")
    report_text = "\n".join(lines)

    output_files: List[str] = []
    if output_mode == "txt":
        base = f"{output_prefix}_{ts}" if output_prefix else f"hasil_report_validasi_{ts}"
        txt_path = os.path.join(out_dir, base + ".txt")

        def _write_report(p: str) -> None:
            with open(p, "w", encoding="utf-8") as f:
                f.write(report_text + "\n")

        save_file_safely(_write_report, txt_path, cancel_event=cancel_event)
        output_files.append(txt_path)
    elif output_mode == "excel":
        base = f"{output_prefix}_{ts}" if output_prefix else f"hasil_validasi_{ts}"
        valid_path = os.path.join(out_dir, base + "_lolos.xlsx")
        error_path = os.path.join(out_dir, base + "_error_log.xlsx")

        save_file_safely(lambda p: _write_xlsx_fast(p, valid_sheets_out, cancel_event=cancel_event), valid_path, cancel_event=cancel_event)

        sheets_with_err = [s for s in sheet_names if errors_by_sheet.get(s)]
        err_sheets_out: List[Tuple[str, Optional[List[str]], List[List[str]]]] = []
        if len(sheets_with_err) <= 1:
            eh = all_sheets[sheets_with_err[0]][0] if sheets_with_err else all_sheets[sheet_names[0]][0]
            erows = [[e["sheet"], e["baris"], e["alasan"]] + e["data"] for e in master_errors]
            err_sheets_out.append(("LogError", ["Sheet", "No_Baris_Data", "Keterangan_Error"] + eh, erows))
        else:
            sum_rows = [[e["sheet"], e["baris"], e["alasan"]] for e in master_errors]
            err_sheets_out.append(("Ringkasan_Error", ["Sheet", "No_Baris_Data", "Keterangan_Error"], sum_rows))
            for sname in sheets_with_err:
                erows = [[e["baris"], e["alasan"]] + e["data"] for e in errors_by_sheet[sname]]
                err_sheets_out.append((f"Err_{sname}"[:30], ["No_Baris_Data", "Keterangan_Error"] + all_sheets[sname][0], erows))
        save_file_safely(lambda p: _write_xlsx_fast(p, err_sheets_out, cancel_event=cancel_event), error_path, cancel_event=cancel_event)
        output_files.extend([valid_path, error_path])

    if progress_cb:
        progress_cb(grand_total_rows, grand_total_rows, "Pemindaian selesai.")

    return {
        "total_rows": total_rows_scanned,
        "error_rows": len(master_errors),
        "valid_rows": max(0, total_rows_scanned - len(master_errors)),
        "report_text": report_text,
        "errors": master_errors,
        "output_files": output_files,
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 4: FILE CONVERTER
# =============================================================================
def convert_file(
    input_path: str,
    sheet_name: Optional[str],
    fmt: str,
    output_dir: str,
    output_name: str,
    has_header: bool = True,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    sheets = load_sheets_fast(input_path, has_header=has_header, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau tidak valid.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    out_base = os.path.join(output_dir, f"{output_name}_{ts}" if output_name else f"hasil_konversi_{ts}")
    saved = export_tabular_fast(out_base, fmt, headers, rows, sheet_title=target, cancel_event=cancel_event)
    return {
        "output_file": saved,
        "total_rows": len(rows),
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 5: DATA PROFILER
# =============================================================================
def profile_sheet_metrics(headers: List[str], rows_data: List[List[str]]) -> List[Dict[str, Any]]:
    total_rows = len(rows_data)
    metrics: List[Dict[str, Any]] = []
    for col_idx, col_name in enumerate(headers):
        filled = 0
        ws_count = 0
        uniq = set()
        for r in rows_data:
            raw = get_cell(r, col_idx, strip_val=False)
            stripped = raw.strip()
            if stripped != "":
                filled += 1
                uniq.add(stripped)
                if raw != stripped:
                    ws_count += 1
            elif raw != "":
                ws_count += 1
        empty = total_rows - filled
        comp = (filled / total_rows * 100.0) if total_rows > 0 else 0.0
        if empty > 0 and comp < 50.0:
            status = "Banyak Kosong"
        elif ws_count > 0:
            status = f"Spasi Ekstra ({ws_count:,})"
        else:
            status = "Sehat"
        metrics.append({
            "no": col_idx + 1,
            "col_name": col_name,
            "filled": filled,
            "empty": empty,
            "completeness": comp,
            "unique": len(uniq),
            "whitespace_count": ws_count,
            "status": status,
        })
    return metrics


def profile_file(
    input_path: str,
    sheet_name: Optional[str] = None,
    has_header: bool = True,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    sheets = load_sheets_fast(input_path, has_header=has_header, preserve_whitespace=True, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau tidak valid.")
    reports: Dict[str, Dict[str, Any]] = {}
    for sname, (headers, rows) in sheets.items():
        reports[sname] = {
            "total_rows": len(rows),
            "total_cols": len(headers),
            "metrics": profile_sheet_metrics(headers, rows),
        }
    return {"sheets": reports, "elapsed": time.perf_counter() - t0}


# =============================================================================
# MODUL 6: DATA SEARCHER
# =============================================================================
def search_rows(
    input_path: str,
    sheet_name: Optional[str],
    keyword: str,
    target_column: Optional[str] = None,
    has_header: bool = True,
    limit: int = 500,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    kw = keyword.strip().lower()
    if not kw:
        raise ValueError("Kata kunci pencarian tidak boleh kosong.")
    sheets = load_sheets_fast(input_path, has_header=has_header, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau tidak valid.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    col_idx = headers.index(target_column) if (target_column and target_column in headers) else None

    matches: List[Tuple[int, List[str]]] = []
    for r_idx, row in enumerate(rows, 1):
        if r_idx % 5000 == 0:
            _check_cancel(cancel_event)
        hit = (kw in get_cell(row, col_idx).lower()) if col_idx is not None else any(kw in str(c).lower() for c in row)
        if hit:
            matches.append((r_idx, row))

    return {
        "headers": headers,
        "total_matches": len(matches),
        "matches": matches[:limit],
        "sheet_name": target,
        "truncated": len(matches) > limit,
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 7: WHITESPACE SANITIZER
# =============================================================================
def analyze_whitespace(
    input_path: str,
    sheet_name: Optional[str],
    has_header: bool = True,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    sheets = load_sheets_fast(input_path, has_header=has_header, preserve_whitespace=True, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau tidak valid.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    analysis = []
    for idx, col in enumerate(headers):
        dirty = sum(1 for r in rows if (raw := get_cell(r, idx, strip_val=False)) != raw.strip())
        analysis.append({"no": idx + 1, "col_idx": idx, "col_name": col, "dirty_count": dirty})
    return {
        "sheet_name": target,
        "headers": headers,
        "total_rows": len(rows),
        "analysis": analysis,
        "elapsed": time.perf_counter() - t0,
    }


def sanitize_whitespace(
    input_path: str,
    sheet_name: Optional[str],
    target_cols: List[str],
    fmt: str,
    output_dir: str,
    output_name: str,
    has_header: bool = True,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    if not target_cols:
        raise ValueError("Pilih minimal 1 kolom untuk dibersihkan.")
    sheets = load_sheets_fast(input_path, has_header=has_header, preserve_whitespace=True, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File kosong atau tidak valid.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    col_indices = [headers.index(c) for c in target_cols if c in headers]

    cleaned_cells = 0
    cleaned_rows: List[List[str]] = []
    for r in rows:
        nr = list(r)
        for ci in col_indices:
            if ci < len(nr) and nr[ci]:
                s = str(nr[ci])
                st = s.strip()
                if s != st:
                    cleaned_cells += 1
                    nr[ci] = st
        cleaned_rows.append(nr)

    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    out_base = os.path.join(output_dir, f"{output_name}_{ts}" if output_name else f"data_bersih_{ts}")
    saved = export_tabular_fast(out_base, fmt, headers, cleaned_rows, sheet_title=target, cancel_event=cancel_event)
    return {
        "output_file": saved,
        "cleaned_cells": cleaned_cells,
        "total_rows": len(cleaned_rows),
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 8 & 9: CONFIG MASTER & FIXED-WIDTH ENGINE
# =============================================================================
def get_default_config_path(filename: str = CONFIG_MASTER_FILENAME) -> str:
    """
    Menentukan lokasi config_master.xlsx yang pasti dapat ditulis:
    1. Jika sudah ada di folder kerja aktif (cwd), gunakan itu.
    2. Jika ada/bisa ditulis di folder EXE/skrip, gunakan itu.
    3. Jika folder EXE/skrip read-only, gunakan ~/DataWorkstation/config_master.xlsx.
    """
    cwd_candidate = os.path.abspath(filename)
    if os.path.exists(cwd_candidate) and os.access(os.path.dirname(cwd_candidate) or ".", os.W_OK):
        return cwd_candidate

    if getattr(sys, "frozen", False):
        app_dir = os.path.dirname(os.path.abspath(sys.executable))
    else:
        app_dir = os.path.dirname(os.path.abspath(__file__))

    app_candidate = os.path.join(app_dir, filename)
    if os.access(app_dir, os.W_OK):
        return app_candidate

    fallback_dir = os.path.join(os.path.expanduser("~"), "DataWorkstation")
    os.makedirs(fallback_dir, exist_ok=True)
    return os.path.join(fallback_dir, filename)


def _normalize_config_path(config_path: Optional[str]) -> str:
    if not config_path or config_path == CONFIG_MASTER_FILENAME:
        return get_default_config_path(CONFIG_MASTER_FILENAME)
    return os.path.abspath(clean_path(config_path))


def _atomic_save_workbook(wb: Any, target_path: str, max_wait_seconds: int = 3) -> None:
    """Menyimpan workbook Excel secara atomic agar file config tidak pernah korup."""
    target_abs = os.path.abspath(target_path)
    dir_name = os.path.dirname(target_abs) or "."
    os.makedirs(dir_name, exist_ok=True)

    def _do(dest: str) -> None:
        fd, tmp_path = tempfile.mkstemp(prefix=".dpw_cfg_", suffix=".xlsx", dir=dir_name)
        os.close(fd)
        try:
            wb.save(tmp_path)
            os.replace(tmp_path, dest)
            tmp_path = ""
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    save_file_safely(_do, target_abs, max_wait_seconds=max_wait_seconds)


def load_master_config(
    config_path: Optional[str] = CONFIG_MASTER_FILENAME,
    max_wait_seconds: int = 3,
) -> Dict[str, Dict[str, Any]]:
    if not OPENPYXL_AVAILABLE:
        raise RuntimeError("Library 'openpyxl' belum terpasang. Jalankan: pip install openpyxl")
    resolved_path = _normalize_config_path(config_path)
    if not os.path.exists(resolved_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Master_Group"
        ws.append(["Group_ID", "Nama_Group", "Keterangan_Dokumen", "Urutan", "Nama_Kolom_Baru", "Length"])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 1, "NO_REK", 10])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 2, "KODE_TX", 3])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 3, "NOMINAL", 15])
        _atomic_save_workbook(wb, resolved_path, max_wait_seconds=max_wait_seconds)

    groups: Dict[str, Dict[str, Any]] = {}
    wb = openpyxl.load_workbook(resolved_path, read_only=True, data_only=True)
    try:
        ws = wb.active
        if ws is None and wb.sheetnames:
            ws = wb[wb.sheetnames[0]]
        if ws is None:
            return groups
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or row[0] is None or str(row[0]).strip() == "":
                continue
            gid = str(row[0]).strip()
            gname = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            gdesc = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
            try:
                seq = int(float(row[3])) if len(row) > 3 and row[3] is not None and str(row[3]).strip() != "" else 1
            except (ValueError, TypeError):
                seq = 1
            cname = str(row[4]).strip() if len(row) > 4 and row[4] is not None else ""
            try:
                clen = int(float(row[5])) if len(row) > 5 and row[5] is not None and str(row[5]).strip() != "" else 0
            except (ValueError, TypeError):
                clen = 0
            if gid not in groups:
                groups[gid] = {"nama_group": gname, "keterangan": gdesc, "kolom_rules": []}
            if cname and clen > 0:
                groups[gid]["kolom_rules"].append({"urutan": seq, "kolom": cname, "length": clen})
    finally:
        wb.close()

    for g in groups.values():
        g["kolom_rules"].sort(key=lambda r: r["urutan"])
    return groups


def save_master_config(
    groups: Dict[str, Dict[str, Any]],
    config_path: Optional[str] = CONFIG_MASTER_FILENAME,
    max_wait_seconds: int = 3,
) -> str:
    """Menyimpan seluruh template ke config_master.xlsx menggunakan standard Workbook + atomic replace."""
    if not OPENPYXL_AVAILABLE:
        raise RuntimeError("Library 'openpyxl' belum terpasang. Jalankan: pip install openpyxl")
    resolved_path = _normalize_config_path(config_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master_Group"
    ws.append(["Group_ID", "Nama_Group", "Keterangan_Dokumen", "Urutan", "Nama_Kolom_Baru", "Length"])

    for gid, ginfo in groups.items():
        clean_gid = str(gid).strip()
        if not clean_gid:
            continue
        gname = str(ginfo.get("nama_group", "")).strip()
        gdesc = str(ginfo.get("keterangan", "")).strip()
        for idx, r in enumerate(ginfo.get("kolom_rules", []), 1):
            cname = str(r.get("kolom", "")).strip()
            try:
                clen = int(r.get("length", 0))
            except (ValueError, TypeError):
                continue
            if not cname or clen <= 0:
                continue
            try:
                urutan = int(r.get("urutan", idx))
            except (ValueError, TypeError):
                urutan = idx
            ws.append([clean_gid, gname, gdesc, urutan, cname, clen])

    _atomic_save_workbook(wb, resolved_path, max_wait_seconds=max_wait_seconds)
    return resolved_path


def slice_fixed_width_line(raw_text: str, rules: List[Dict[str, Any]]) -> List[str]:
    frags: List[str] = []
    pos = 0
    for rule in rules:
        length = rule["length"]
        frags.append(raw_text[pos: pos + length])
        pos += length
    return frags


def build_fixed_width_line(row: List[str], rules: List[Dict[str, Any]], mapped_indices: List[Optional[int]]) -> str:
    buf: List[str] = []
    for i, rule in enumerate(rules):
        req_len = rule["length"]
        ci = mapped_indices[i] if i < len(mapped_indices) else None
        val = get_cell(row, ci, strip_val=True) if ci is not None else ""
        buf.append(val[:req_len] if len(val) > req_len else val.ljust(req_len, " "))
    return "".join(buf)


def split_fixed_width(
    input_path: str,
    sheet_name: Optional[str],
    source_col: str,
    group_id: str,
    rules: List[Dict[str, Any]],
    fmt: str,
    output_dir: str,
    output_name: str,
    has_header: bool = False,
    single_column_raw: bool = True,
    include_original: bool = False,
    include_header: bool = True,
    trim_parts: bool = False,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    sheets = load_sheets_fast(
        input_path, has_header=has_header, preserve_whitespace=True,
        single_column_raw=single_column_raw, only_sheet=sheet_name, cancel_event=cancel_event,
    )
    if not sheets:
        raise ValueError("File sumber kosong.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    src_idx = headers.index(source_col) if source_col in headers else 0

    split_hdrs = [r["kolom"] for r in rules]
    final_hdrs = (headers + split_hdrs) if include_original else split_hdrs
    processed: List[List[str]] = []
    for r in rows:
        raw = get_cell(r, src_idx, strip_val=False)
        frags = slice_fixed_width_line(raw, rules)
        if trim_parts:
            frags = [f.strip() for f in frags]
        processed.append((list(r) + frags) if include_original else frags)

    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    base = os.path.splitext(os.path.basename(input_path))[0]
    out_base = os.path.join(output_dir, f"{output_name}_{ts}" if output_name else f"{base}_{group_id}_split_{ts}")
    saved = export_tabular_fast(out_base, fmt, final_hdrs, processed, sheet_title=group_id, include_header=include_header, cancel_event=cancel_event)
    return {
        "output_file": saved,
        "total_rows": len(processed),
        "preview": processed[:5],
        "headers": final_hdrs,
        "elapsed": time.perf_counter() - t0,
    }


def build_fixed_width(
    input_path: str,
    sheet_name: Optional[str],
    group_id: str,
    rules: List[Dict[str, Any]],
    mapped_indices: List[Optional[int]],
    fmt: str,
    output_dir: str,
    output_name: str,
    has_header: bool = True,
    include_original: bool = False,
    include_header: bool = True,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    t0 = time.perf_counter()
    sheets = load_sheets_fast(input_path, has_header=has_header, only_sheet=sheet_name, cancel_event=cancel_event)
    if not sheets:
        raise ValueError("File sumber kosong.")
    target = sheet_name if (sheet_name and sheet_name in sheets) else next(iter(sheets))
    headers, rows = sheets[target]
    final_hdrs = (headers + [f"{group_id}_FIXED_STR"]) if include_original else [f"{group_id}_FIXED_STR"]

    processed: List[List[str]] = []
    for r in rows:
        line = build_fixed_width_line(r, rules, mapped_indices)
        processed.append((list(r) + [line]) if include_original else [line])

    os.makedirs(output_dir, exist_ok=True)
    ts = get_unique_timestamp()
    base = os.path.splitext(os.path.basename(input_path))[0]
    out_base = os.path.join(output_dir, f"{output_name}_{ts}" if output_name else f"{base}_{group_id}_concat_{ts}")
    saved = export_tabular_fast(
        out_base, fmt, final_hdrs, processed, sheet_title=group_id,
        include_header=include_header, raw_single_col_txt=not include_original, cancel_event=cancel_event,
    )
    return {
        "output_file": saved,
        "total_rows": len(processed),
        "line_length": sum(r["length"] for r in rules),
        "preview": processed[:5],
        "elapsed": time.perf_counter() - t0,
    }


# =============================================================================
# MODUL 10: FILE LOCKER & UNLOCKER (PBKDF2 + FERNET AES + ATOMIC WRITE)
# =============================================================================
def generate_key_from_password(password: str, salt: bytes) -> bytes:
    kdf = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 100000)
    return base64.urlsafe_b64encode(kdf)


def _atomic_write_bytes(target_path: str, payload: bytes, cancel_event: Optional[threading.Event] = None) -> None:
    target_abs = os.path.abspath(target_path)
    dir_name = os.path.dirname(target_abs)
    tmp_path: Optional[str] = None

    def _do(dest: str) -> None:
        nonlocal tmp_path
        fd, tmp_path = tempfile.mkstemp(prefix=".dpw_tmp_", dir=dir_name)
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(payload)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_path, dest)
            tmp_path = None
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    save_file_safely(_do, target_abs, cancel_event=cancel_event)


def encrypt_file(file_path: str, password: str, cancel_event: Optional[threading.Event] = None) -> Dict[str, Any]:
    t0 = time.perf_counter()
    if not CRYPTO_AVAILABLE:
        raise RuntimeError("Library 'cryptography' belum terpasang. Jalankan: pip install cryptography")
    file_path = clean_path(file_path)
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File tidak ditemukan: {file_path}")
    if not password:
        raise ValueError("Sandi enkripsi tidak boleh kosong.")

    with open(file_path, "rb") as f:
        data = f.read()
    if data.startswith(LOCK_MAGIC_HEADER):
        raise ValueError("File ini sudah terenkripsi (mencegah double-encryption).")

    salt = os.urandom(16)
    key = generate_key_from_password(password, salt)
    payload = LOCK_MAGIC_HEADER + salt + Fernet(key).encrypt(data)
    _atomic_write_bytes(file_path, payload, cancel_event=cancel_event)
    return {"file": file_path, "size": len(payload), "elapsed": time.perf_counter() - t0}


def decrypt_file(file_path: str, password: str, cancel_event: Optional[threading.Event] = None) -> Dict[str, Any]:
    t0 = time.perf_counter()
    if not CRYPTO_AVAILABLE:
        raise RuntimeError("Library 'cryptography' belum terpasang. Jalankan: pip install cryptography")
    file_path = clean_path(file_path)
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File tidak ditemukan: {file_path}")
    if not password:
        raise ValueError("Sandi pembuka tidak boleh kosong.")

    with open(file_path, "rb") as f:
        payload = f.read()
    body = payload[len(LOCK_MAGIC_HEADER):] if payload.startswith(LOCK_MAGIC_HEADER) else payload
    if len(body) < 16:
        raise ValueError("File bukan file terenkripsi yang valid atau rusak.")

    salt, enc = body[:16], body[16:]
    key = generate_key_from_password(password, salt)
    try:
        dec = Fernet(key).decrypt(enc)
    except InvalidToken:
        raise ValueError("Sandi salah atau file bukan hasil enkripsi yang valid.")
    _atomic_write_bytes(file_path, dec, cancel_event=cancel_event)
    return {"file": file_path, "size": len(dec), "elapsed": time.perf_counter() - t0}


# =============================================================================
# MODUL 3: PENYIMPANAN TEMPLATE KONFIGURASI VALIDATOR (JSON)
# =============================================================================
def count_validator_rules(rules_per_sheet: Dict[str, Dict[str, Any]]) -> int:
    total = 0
    for rd in (rules_per_sheet or {}).values():
        total += (
            len(rd.get("unique_cols", []))
            + len(rd.get("composite_unique_rules", []))
            + len(rd.get("required_cols", []))
            + len(rd.get("numeric_cols", []))
            + len(rd.get("length_rules", {}))
            + len(rd.get("date_rules", {}))
            + len(rd.get("regex_rules", {}))
            + len(rd.get("if_then_rules", []))
            + len(rd.get("enum_rules", []))
        )
    return total


def serialize_validator_rules(rules_per_sheet: Dict[str, Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """Mengubah struktur aturan validasi (termasuk set & tuple) menjadi JSON-safe."""
    out: Dict[str, Dict[str, Any]] = {}
    for sname, rd in rules_per_sheet.items():
        enums_out: List[Dict[str, Any]] = []
        for en in rd.get("enum_rules", []):
            is_multi = bool(en.get("is_multi", False))
            raw_set = en.get("allowed_set", set())
            if is_multi:
                values = sorted([list(v) for v in raw_set], key=lambda x: tuple(str(i) for i in x))
            else:
                values = sorted(str(v) for v in raw_set)
            enums_out.append({
                "is_multi": is_multi,
                "col_names": list(en.get("col_names", [en.get("col_name", "")])),
                "col_name": str(en.get("col_name", "")),
                "allowed_values": values,
            })

        sheet_obj = {
            "unique_cols": list(rd.get("unique_cols", [])),
            "composite_unique_rules": [list(x) for x in rd.get("composite_unique_rules", [])],
            "required_cols": list(rd.get("required_cols", [])),
            "numeric_cols": list(rd.get("numeric_cols", [])),
            "length_rules": {str(k): {"mode": v["mode"], "val": int(v["val"])} for k, v in rd.get("length_rules", {}).items()},
            "date_rules": {str(k): str(v) for k, v in rd.get("date_rules", {}).items()},
            "regex_rules": {str(k): {"pattern": str(v["pattern"]), "desc": str(v.get("desc", ""))} for k, v in rd.get("regex_rules", {}).items()},
            "if_then_rules": [dict(x) for x in rd.get("if_then_rules", [])],
            "enum_rules": enums_out,
        }
        if count_validator_rules({sname: sheet_obj}) > 0:
            out[str(sname)] = sheet_obj
    return out


def deserialize_validator_rules(raw_rules: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    """Memulihkan JSON template menjadi struktur aturan siap pakai validate_workbook()."""
    out: Dict[str, Dict[str, Any]] = {}
    if not isinstance(raw_rules, dict):
        raise ValueError("Format aturan template tidak valid.")
    for sname, rd in raw_rules.items():
        if not isinstance(rd, dict):
            continue
        sheet_rules = empty_sheet_rules()
        sheet_rules["unique_cols"] = [str(c) for c in rd.get("unique_cols", [])]
        sheet_rules["composite_unique_rules"] = [[str(c) for c in cu] for cu in rd.get("composite_unique_rules", [])]
        sheet_rules["required_cols"] = [str(c) for c in rd.get("required_cols", [])]
        sheet_rules["numeric_cols"] = [str(c) for c in rd.get("numeric_cols", [])]
        sheet_rules["length_rules"] = {
            str(k): {"mode": str(v.get("mode", "exact")), "val": int(v.get("val", 0))}
            for k, v in rd.get("length_rules", {}).items()
            if isinstance(v, dict)
        }
        sheet_rules["date_rules"] = {str(k): str(v) for k, v in rd.get("date_rules", {}).items()}
        sheet_rules["regex_rules"] = {
            str(k): {"pattern": str(v["pattern"]), "desc": str(v.get("desc", "Regex"))}
            for k, v in rd.get("regex_rules", {}).items()
            if isinstance(v, dict) and "pattern" in v
        }
        sheet_rules["if_then_rules"] = [dict(x) for x in rd.get("if_then_rules", []) if isinstance(x, dict)]
        enums_in: List[Dict[str, Any]] = []
        for en in rd.get("enum_rules", []):
            if not isinstance(en, dict):
                continue
            is_multi = bool(en.get("is_multi", False))
            vals = en.get("allowed_values", en.get("allowed_set", []))
            if is_multi:
                allowed = {tuple(str(x) for x in v) for v in vals}
            else:
                allowed = {str(v) for v in vals}
            col_names = [str(c) for c in en.get("col_names", [en.get("col_name", "")])]
            enums_in.append({
                "is_multi": is_multi,
                "col_names": col_names,
                "col_name": str(en.get("col_name", col_names[0] if col_names else "")),
                "allowed_set": allowed,
            })
        sheet_rules["enum_rules"] = enums_in
        out[str(sname)] = sheet_rules
    return out


def _normalize_validator_templates_path(path: Optional[str]) -> str:
    if not path or path == VALIDATOR_TEMPLATES_FILENAME:
        return get_default_config_path(VALIDATOR_TEMPLATES_FILENAME)
    return os.path.abspath(clean_path(path))


def load_validator_templates(path: Optional[str] = VALIDATOR_TEMPLATES_FILENAME) -> Dict[str, Dict[str, Any]]:
    resolved = _normalize_validator_templates_path(path)
    if not os.path.exists(resolved):
        return {}
    with open(resolved, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        return {}
    raw_templates = data.get("templates", data) if "templates" in data and isinstance(data["templates"], dict) else data
    result: Dict[str, Dict[str, Any]] = {}
    for name, entry in raw_templates.items():
        if not isinstance(entry, dict):
            continue
        raw_rules = entry.get("rules", entry)
        result[str(name)] = {
            "saved_at": str(entry.get("saved_at", "")),
            "rules": deserialize_validator_rules(raw_rules),
        }
    return result


def save_validator_templates(
    templates: Dict[str, Dict[str, Any]],
    path: Optional[str] = VALIDATOR_TEMPLATES_FILENAME,
) -> str:
    resolved = _normalize_validator_templates_path(path)
    payload = {
        "version": 1,
        "templates": {
            str(name): {
                "saved_at": str(entry.get("saved_at", get_unique_timestamp())),
                "rules": serialize_validator_rules(entry.get("rules", {})),
            }
            for name, entry in templates.items()
        },
    }
    raw = json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8")
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    _atomic_write_bytes(resolved, raw)
    return resolved


def export_validator_template_file(
    dest_path: str,
    name: str,
    rules_per_sheet: Dict[str, Dict[str, Any]],
) -> str:
    resolved = os.path.abspath(clean_path(dest_path))
    payload = {
        "version": 1,
        "name": name.strip() or "template_validasi",
        "saved_at": get_unique_timestamp(),
        "rules": serialize_validator_rules(rules_per_sheet),
    }
    raw = json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8")
    os.makedirs(os.path.dirname(resolved) or ".", exist_ok=True)
    _atomic_write_bytes(resolved, raw)
    return resolved


def import_validator_template_file(src_path: str) -> Tuple[str, Dict[str, Dict[str, Any]]]:
    resolved = os.path.abspath(clean_path(src_path))
    with open(resolved, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict) or "rules" not in data:
        raise ValueError("File JSON bukan template validasi yang valid.")
    name = str(data.get("name", "")).strip() or os.path.splitext(os.path.basename(resolved))[0]
    return name, deserialize_validator_rules(data["rules"])
