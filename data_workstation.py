#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
=============================================================================
  DATA PROCESSING WORKSTATION - ALL-IN-ONE CLI UTILITY SUITE (v2.0)
  Copyright (c) Hendrawan 2026. All rights reserved.
=============================================================================
  Fitur Utama:
    [1] Universal File Splitter         [6] Data Searcher & Detail Finder
    [2] Universal Multi-Mode Merger     [7] Whitespace Sanitizer
    [3] Interactive Data Validator      [8] Fixed-Width Splitter (MID)
    [4] Universal File Converter        [9] Fixed-Width Builder (CONCAT)
    [5] Advanced Data Profiler          [10] Universal File Locker (AES)
=============================================================================
"""

import os
import sys
import csv
import glob
import re
import datetime
import time
import getpass
import base64
import hashlib
import tempfile
from typing import Dict, List, Optional, Tuple, Any, Callable

# -----------------------------------------------------------------------------
# OPTIONAL THIRD-PARTY DEPENDENCIES (GRACEFUL DEGRADATION)
# -----------------------------------------------------------------------------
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
APP_VERSION = "v2.0"
COPYRIGHT_TEXT = "Copyright (c) Hendrawan 2026"
CONFIG_MASTER_FILENAME = "config_master.xlsx"
LOCK_MAGIC_HEADER = b"DPWLOCK1"  # 8-byte signature anti double-encryption


# =============================================================================
# CLI UI / UX ENGINE (ZERO EXTERNAL DEPENDENCIES, WINDOWS & UNIX SAFE)
# =============================================================================
def _init_windows_ansi() -> bool:
    """Aktifkan ANSI VT100 escape sequences pada terminal Windows 10/11."""
    if os.name != "nt":
        return True
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
        mode = ctypes.c_ulong()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
            if kernel32.SetConsoleMode(handle, mode.value | ENABLE_VIRTUAL_TERMINAL_PROCESSING):
                return True
    except Exception:
        pass
    return False


def _supports_utf8() -> bool:
    """Deteksi apakah stdout mendukung karakter box-drawing UTF-8."""
    encoding = (getattr(sys.stdout, "encoding", None) or "").lower()
    return "utf" in encoding


class UI:
    """Mesin tampilan CLI modern dengan dukungan warna ANSI & fallback ASCII."""

    ANSI_ENABLED = (
        sys.stdout.isatty()
        and os.environ.get("NO_COLOR") is None
        and _init_windows_ansi()
    )
    UTF8_ENABLED = _supports_utf8()
    WIDTH = 76

    # ANSI codes
    RESET = "\033[0m" if ANSI_ENABLED else ""
    BOLD = "\033[1m" if ANSI_ENABLED else ""
    DIM = "\033[2m" if ANSI_ENABLED else ""

    CYAN = "\033[96m" if ANSI_ENABLED else ""
    BLUE = "\033[94m" if ANSI_ENABLED else ""
    GREEN = "\033[92m" if ANSI_ENABLED else ""
    YELLOW = "\033[93m" if ANSI_ENABLED else ""
    RED = "\033[91m" if ANSI_ENABLED else ""
    MAGENTA = "\033[95m" if ANSI_ENABLED else ""
    WHITE = "\033[97m" if ANSI_ENABLED else ""
    GRAY = "\033[90m" if ANSI_ENABLED else ""

    # Box drawing characters (auto-fallback to ASCII on legacy consoles)
    TL = "╭" if UTF8_ENABLED else "+"
    TR = "╮" if UTF8_ENABLED else "+"
    BL = "╰" if UTF8_ENABLED else "+"
    BR = "╯" if UTF8_ENABLED else "+"
    H = "─" if UTF8_ENABLED else "-"
    V = "│" if UTF8_ENABLED else "|"
    ML = "├" if UTF8_ENABLED else "+"
    MR = "┤" if UTF8_ENABLED else "+"
    ARROW = "❯" if UTF8_ENABLED else ">"
    BULLET = "•" if UTF8_ENABLED else "*"
    SEP_ARROW = "›" if UTF8_ENABLED else ">"

    @classmethod
    def clear(cls) -> None:
        if not sys.stdout.isatty():
            return
        os.system("cls" if os.name == "nt" else "clear")

    @classmethod
    def _strip_ansi(cls, text: str) -> str:
        return re.sub(r"\033\[[0-9;]*m", "", text)

    @classmethod
    def rule(cls, char: Optional[str] = None, color: Optional[str] = None) -> None:
        c = char or cls.H
        col = color if color is not None else cls.GRAY
        print(f"{col}{c * cls.WIDTH}{cls.RESET}")

    @classmethod
    def banner(cls, title: str, subtitle: str = "", breadcrumb: str = "") -> None:
        inner = cls.WIDTH - 2
        print(f"{cls.CYAN}{cls.TL}{cls.H * inner}{cls.TR}{cls.RESET}")
        title_str = f" {title} "
        pad_total = max(0, inner - len(title_str))
        pad_l = pad_total // 2
        pad_r = pad_total - pad_l
        print(
            f"{cls.CYAN}{cls.V}{cls.RESET}"
            f"{' ' * pad_l}{cls.BOLD}{cls.WHITE}{title_str}{cls.RESET}{' ' * pad_r}"
            f"{cls.CYAN}{cls.V}{cls.RESET}"
        )
        if subtitle:
            sub_str = f" {subtitle} "
            sp_total = max(0, inner - len(sub_str))
            sp_l = sp_total // 2
            sp_r = sp_total - sp_l
            print(
                f"{cls.CYAN}{cls.V}{cls.RESET}"
                f"{' ' * sp_l}{cls.DIM}{sub_str}{cls.RESET}{' ' * sp_r}"
                f"{cls.CYAN}{cls.V}{cls.RESET}"
            )
        print(f"{cls.CYAN}{cls.BL}{cls.H * inner}{cls.BR}{cls.RESET}")
        if breadcrumb:
            print(f"  {cls.GRAY}{breadcrumb}{cls.RESET}")
            cls.rule()

    @classmethod
    def section(cls, title: str) -> None:
        print(f"\n{cls.BOLD}{cls.CYAN}{cls.BULLET} {title}{cls.RESET}")
        print(f"{cls.GRAY}{cls.H * min(cls.WIDTH, max(40, len(title) + 8))}{cls.RESET}")

    @classmethod
    def menu_item(cls, key: str, label: str, desc: str = "", accent: Optional[str] = None) -> None:
        col = accent or cls.CYAN
        badge_raw = f"[{key}]".ljust(4)
        key_badge = f"{col}{cls.BOLD}{badge_raw}{cls.RESET}"
        if desc:
            print(f"  {key_badge}  {cls.WHITE}{label.ljust(22)}{cls.RESET} {cls.GRAY}{desc}{cls.RESET}")
        else:
            print(f"  {key_badge}  {cls.WHITE}{label}{cls.RESET}")

    @classmethod
    def info(cls, msg: str) -> None:
        print(f"  {cls.CYAN}[INFO]{cls.RESET} {msg}")

    @classmethod
    def ok(cls, msg: str) -> None:
        print(f"  {cls.GREEN}[OK]{cls.RESET}   {msg}")

    @classmethod
    def warn(cls, msg: str) -> None:
        print(f"  {cls.YELLOW}[WARN]{cls.RESET} {msg}")

    @classmethod
    def err(cls, msg: str) -> None:
        print(f"  {cls.RED}[ERR]{cls.RESET}  {msg}")

    @classmethod
    def ask(cls, prompt: str, default: Optional[str] = None) -> str:
        suffix = f" {cls.GRAY}[Default: {default}]{cls.RESET}" if default is not None else ""
        ans = input(f"\n  {cls.CYAN}{cls.ARROW}{cls.RESET} {prompt}{suffix}: ").strip()
        if not ans and default is not None:
            return default
        return ans

    @classmethod
    def ask_yes_no(cls, prompt: str, default: bool = False) -> bool:
        def_str = "Y/n" if default else "y/N"
        ans = input(f"  {cls.CYAN}{cls.ARROW}{cls.RESET} {prompt} {cls.GRAY}[{def_str}]{cls.RESET}: ").strip().lower()
        if not ans:
            return default
        return ans in ("y", "ya", "yes")

    @classmethod
    def pause(cls, msg: str = "Tekan ENTER untuk melanjutkan...") -> None:
        print()
        cls.rule()
        input(f"  {cls.GREEN}[✓]{cls.RESET} {msg} " if cls.UTF8_ENABLED else f"  [OK] {msg} ")

    @classmethod
    def progress(cls, current: int, total: int, prefix: str = "Memproses") -> None:
        if total <= 0:
            return
        pct = min(100.0, (current / total) * 100.0)
        bar_len = 26
        filled = int(bar_len * current // total)
        fill_char = "█" if cls.UTF8_ENABLED else "#"
        empty_char = "░" if cls.UTF8_ENABLED else "-"
        bar = f"{cls.GREEN}{fill_char * filled}{cls.GRAY}{empty_char * (bar_len - filled)}{cls.RESET}"
        end_char = "\n" if current >= total else "\r"
        print(f"  {cls.CYAN}[...]{cls.RESET} {prefix}: [{bar}] {pct:5.1f}% ({current:,}/{total:,})", end=end_char, flush=True)

    @classmethod
    def table(cls, headers: List[str], rows: List[List[str]], max_col_width: int = 28) -> None:
        if not headers:
            return
        col_widths = [min(max_col_width, len(str(h))) for h in headers]
        for row in rows:
            for idx in range(min(len(headers), len(row))):
                visible_len = len(cls._strip_ansi(str(row[idx])))
                col_widths[idx] = min(max_col_width, max(col_widths[idx], visible_len))

        def fmt_cell(val: str, width: int) -> str:
            raw = str(val)
            plain = cls._strip_ansi(raw)
            if len(plain) > width:
                # Truncate plain text safely if no ANSI, else leave ANSI intact
                if raw == plain:
                    return raw[: max(1, width - 1)] + ("…" if cls.UTF8_ENABLED else ".")
                return raw
            pad = width - len(plain)
            return raw + (" " * pad)

        top = "  " + cls.GRAY + cls.TL + ("┬" if cls.UTF8_ENABLED else "+").join(cls.H * (w + 2) for w in col_widths) + cls.TR + cls.RESET
        mid = "  " + cls.GRAY + cls.ML + ("┼" if cls.UTF8_ENABLED else "+").join(cls.H * (w + 2) for w in col_widths) + cls.MR + cls.RESET
        bot = "  " + cls.GRAY + cls.BL + ("┴" if cls.UTF8_ENABLED else "+").join(cls.H * (w + 2) for w in col_widths) + cls.BR + cls.RESET

        print(top)
        hdr_cells = [f" {cls.BOLD}{cls.CYAN}{fmt_cell(headers[i], col_widths[i])}{cls.RESET} " for i in range(len(headers))]
        print(f"  {cls.GRAY}{cls.V}{cls.RESET}" + f"{cls.GRAY}{cls.V}{cls.RESET}".join(hdr_cells) + f"{cls.GRAY}{cls.V}{cls.RESET}")
        print(mid)
        for row in rows:
            cells = []
            for i in range(len(headers)):
                val = row[i] if i < len(row) else ""
                cells.append(f" {fmt_cell(val, col_widths[i])} ")
            print(f"  {cls.GRAY}{cls.V}{cls.RESET}" + f"{cls.GRAY}{cls.V}{cls.RESET}".join(cells) + f"{cls.GRAY}{cls.V}{cls.RESET}")
        print(bot)


# =============================================================================
# CORE HELPERS & UNIVERSAL FILE I/O ENGINE
# =============================================================================
def clean_path(path: str) -> str:
    """Membersihkan path dari tanda kutip, spasi, atau prefix drag-and-drop PowerShell (&)."""
    cleaned = path.strip()
    if cleaned.startswith("&"):
        cleaned = cleaned[1:].strip()
    return cleaned.strip(" \"'")


def get_unique_timestamp() -> str:
    """Menghasilkan string timestamp unik YYYYMMDD_HHMMSS."""
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


def get_cell(row: List[str], idx: int, strip_val: bool = True) -> str:
    """Mengambil isi sel dengan aman meskipun panjang baris lebih pendek dari header."""
    if idx < 0 or idx >= len(row) or row[idx] is None:
        return ""
    val = str(row[idx])
    return val.strip() if strip_val else val


def require_openpyxl(feature_name: str = "Fitur Excel (.xlsx)") -> bool:
    if not OPENPYXL_AVAILABLE:
        UI.err(f"{feature_name} memerlukan library 'openpyxl'.")
        UI.info("Install dengan perintah: pip install openpyxl")
        return False
    return True


def require_cryptography() -> bool:
    if not CRYPTO_AVAILABLE:
        UI.err("Modul 10 (File Locker) memerlukan library 'cryptography'.")
        UI.info("Install dengan perintah: pip install cryptography")
        return False
    return True


def save_file_safely(save_func: Callable[[str], None], target_filename: str) -> bool:
    """
    Wrapper penyimpanan file anti-gagal.
    Jika file terkunci/sedang dibuka (PermissionError), menunggu hingga 60 detik
    sambil mengecek setiap 3 detik agar pengguna sempat menutup file.
    """
    max_wait_seconds = 60
    check_interval = 3
    elapsed_time = 0

    while True:
        try:
            save_func(target_filename)
            if elapsed_time > 0:
                print()
            return True
        except PermissionError:
            if elapsed_time == 0:
                UI.warn(f"File '{os.path.basename(target_filename)}' sedang dibuka oleh aplikasi lain (misal: Excel).")
                UI.info("Mohon tutup file tersebut agar proses dapat dilanjutkan (maks. tunggu 60 detik)...")

            if elapsed_time >= max_wait_seconds:
                print()
                UI.err(f"Gagal menyimpan '{os.path.basename(target_filename)}': masih terkunci setelah 60 detik.")
                return False

            time.sleep(check_interval)
            elapsed_time += check_interval
            print(f"    Menunggu file ditutup... ({elapsed_time}s / {max_wait_seconds}s)   ", end="\r", flush=True)
        except Exception as e:
            UI.err(f"Gagal menyimpan file: {e}")
            return False


def show_columns_reference(headers: List[str], sheet_name: str = "") -> None:
    title = f"DAFTAR KOLOM (SHEET: {sheet_name})" if sheet_name else "DAFTAR KOLOM FILE"
    UI.section(title)
    rows = [[str(idx), h] for idx, h in enumerate(headers, 1)]
    UI.table(["No", "Nama Kolom"], rows, max_col_width=52)


def resolve_input_file(prompt_msg: str = "Masukkan nama file / path / Drag & Drop (atau 'b' batal)") -> Optional[str]:
    raw_input_name = UI.ask(prompt_msg)
    if not raw_input_name or raw_input_name.lower() in ("b", "0", "back"):
        return None

    cleaned = clean_path(raw_input_name)
    if os.path.exists(cleaned):
        return cleaned

    for ext in [".xlsx", ".xlsm", ".csv", ".txt", ".dat", ".prn"]:
        candidate = cleaned + ext
        if os.path.exists(candidate):
            return candidate

    return cleaned


def resolve_column_index(col_input: str, headers: List[str]) -> Optional[int]:
    """Resolusi input nomor kolom (1-based) atau nama kolom (exact lalu partial match)."""
    val = col_input.strip()
    if not val:
        return None
    if val.isdigit():
        idx = int(val) - 1
        return idx if 0 <= idx < len(headers) else None

    low = val.lower()
    for i, h in enumerate(headers):
        if h.lower() == low:
            return i
    for i, h in enumerate(headers):
        if low in h.lower():
            return i
    return None


def resolve_multi_columns(cols_str: str, headers: List[str]) -> Tuple[List[int], List[str]]:
    """Resolusi input daftar kolom dipisah koma menjadi (indices, invalid_tokens)."""
    parts = [p.strip() for p in cols_str.split(",") if p.strip()]
    indices: List[int] = []
    invalid: List[str] = []
    for p in parts:
        idx = resolve_column_index(p, headers)
        if idx is None:
            invalid.append(p)
        else:
            indices.append(idx)
    return indices, invalid


def select_sheet_interactive(all_sheets: Dict[str, Tuple[List[str], List[List[str]]]], label: str = "sumber") -> Optional[str]:
    sheet_names = list(all_sheets.keys())
    if not sheet_names:
        return None
    if len(sheet_names) == 1:
        UI.info(f"Otomatis memilih Sheet: {UI.BOLD}{sheet_names[0]}{UI.RESET}")
        return sheet_names[0]

    UI.section(f"PILIH SHEET FILE {label.upper()}")
    for idx, sname in enumerate(sheet_names, 1):
        row_cnt = len(all_sheets[sname][1])
        UI.menu_item(str(idx), sname, f"({row_cnt:,} baris)")
    UI.menu_item("0", "Batal / Kembali", accent=UI.GRAY)

    while True:
        pil = UI.ask(f"Pilih nomor Sheet (1-{len(sheet_names)}, atau 0 batal)", default="1")
        if pil == "0" or pil.lower() == "b":
            return None
        if pil.isdigit() and 1 <= int(pil) <= len(sheet_names):
            return sheet_names[int(pil) - 1]
        UI.warn("Nomor sheet tidak valid. Silakan coba lagi.")


def select_output_format(default: str = "1", allow_cancel: bool = False) -> Optional[str]:
    UI.section("PILIH FORMAT OUTPUT TUJUAN")
    UI.menu_item("1", "XLSX", "Microsoft Excel Workbook (.xlsx)")
    UI.menu_item("2", "TXT", "Tab-separated values / Raw text (.txt)")
    UI.menu_item("3", "CSV (Standar)", "Minimal quoting (.csv)")
    UI.menu_item("4", "CSV (Full Quote)", "Semua sel dibungkus tanda kutip ganda (.csv)")
    if allow_cancel:
        UI.menu_item("0", "Kembali / Batal", accent=UI.GRAY)

    valid = {"1", "2", "3", "4"} | ({"0"} if allow_cancel else set())
    while True:
        pil = UI.ask("Pilihan format", default=default)
        if pil in valid:
            if pil == "0":
                return None
            if pil == "1" and not require_openpyxl("Ekspor ke format XLSX"):
                continue
            return pil
        UI.warn("Pilihan tidak valid. Masukkan angka 1-4.")


def export_tabular_data(
    output_base_path: str,
    fmt: str,
    headers: Optional[List[str]],
    rows: List[List[str]],
    sheet_title: str = "Data",
    include_header: bool = True,
    raw_single_col_txt: bool = False,
) -> Optional[str]:
    """
    Helper terpusat untuk menyimpan data tabular ke XLSX / TXT / CSV-min / CSV-all
    dengan proteksi save_file_safely(). Mengembalikan path file jika berhasil, None jika gagal.
    """
    if fmt == "1":
        if not require_openpyxl("Ekspor ke format XLSX"):
            return None
        out_file = output_base_path + ".xlsx"

        def _write_xlsx(p: str) -> None:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = (sheet_title or "Data")[:30]
            if include_header and headers:
                ws.append(headers)
            for r in rows:
                ws.append(r)
            wb.save(p)

        return out_file if save_file_safely(_write_xlsx, out_file) else None

    if fmt == "2":
        out_file = output_base_path + ".txt"

        def _write_txt(p: str) -> None:
            with open(p, "w", encoding="utf-8", newline="") as f:
                if raw_single_col_txt:
                    if include_header and headers:
                        f.write("\t".join(str(x) for x in headers) + "\n")
                    for r in rows:
                        f.write("\t".join(str(x) for x in r) + "\n")
                else:
                    writer = csv.writer(f, delimiter="\t", quoting=csv.QUOTE_MINIMAL)
                    if include_header and headers:
                        writer.writerow(headers)
                    writer.writerows(rows)

        return out_file if save_file_safely(_write_txt, out_file) else None

    out_file = output_base_path + ".csv"
    quoting_mode = csv.QUOTE_ALL if fmt == "4" else csv.QUOTE_MINIMAL

    def _write_csv(p: str) -> None:
        with open(p, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f, quoting=quoting_mode)
            if include_header and headers:
                writer.writerow(headers)
            writer.writerows(rows)

    return out_file if save_file_safely(_write_csv, out_file) else None


def detect_text_delimiter(sample_content: str) -> Optional[str]:
    """
    Mendeteksi delimiter dari sampel konten file teks/CSV.
    Mengembalikan None jika tidak ditemukan delimiter sama sekali (single-column / fixed-width).
    """
    possible_delimiters = [",", ";", "\t", "|"]
    counts = {d: sample_content.count(d) for d in possible_delimiters}
    best_delim = max(possible_delimiters, key=lambda d: counts[d])
    return best_delim if counts[best_delim] > 0 else None


def load_all_sheets_data(
    file_path: str,
    force_txt_header_choice: Optional[bool] = None,
    preserve_whitespace: bool = False,
    single_column_raw: bool = False,
) -> Dict[str, Tuple[List[str], List[List[str]]]]:
    """
    Mesin pembaca file universal (XLSX/XLSM/CSV/TXT/DAT/PRN).
    - preserve_whitespace=True mempertahankan spasi kiri/kanan pada Excel MAUPUN CSV/TXT.
    - single_column_raw=True membaca tiap baris teks utuh sebagai 1 kolom (ideal untuk Fixed-Width).
    - Mendeteksi ekstensi .xls legacy dan memberi pesan error yang jelas.
    """
    file_path = clean_path(file_path)
    if not os.path.exists(file_path):
        UI.err(f"File tidak ditemukan: {file_path}")
        return {}

    sheets_data: Dict[str, Tuple[List[str], List[List[str]]]] = {}
    ext = os.path.splitext(file_path)[1].lower()

    if ext == ".xls":
        UI.err("Format Excel lama (.xls / Excel 97-2003) tidak didukung langsung oleh 'openpyxl'.")
        UI.info("Silakan simpan ulang file tersebut sebagai '.xlsx' atau '.csv' terlebih dahulu.")
        return {}

    try:
        if ext in (".xlsx", ".xlsm"):
            if not require_openpyxl("Membaca file Excel (.xlsx/.xlsm)"):
                return {}
            wb = openpyxl.load_workbook(file_path, data_only=True)
            try:
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    rows_data: List[List[str]] = []
                    headers: List[str] = []
                    for row in ws.iter_rows(values_only=True):
                        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
                            continue
                        if preserve_whitespace:
                            parsed_row = [str(cell) if cell is not None else "" for cell in row]
                        else:
                            parsed_row = [str(cell).strip() if cell is not None else "" for cell in row]

                        if not headers:
                            headers = [h.strip() for h in parsed_row]
                        else:
                            rows_data.append(parsed_row)

                    if headers:
                        sheets_data[sname] = (headers, rows_data)
            finally:
                wb.close()
        else:
            all_raw_rows: List[List[str]] = []
            with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
                if single_column_raw:
                    for line in f:
                        cleaned_line = line.rstrip("\r\n")
                        if cleaned_line.strip() == "":
                            continue
                        all_raw_rows.append([cleaned_line if preserve_whitespace else cleaned_line.strip()])
                else:
                    sample_content = f.read(4096)
                    f.seek(0)
                    detected_delimiter = detect_text_delimiter(sample_content)
                    if detected_delimiter is None:
                        for line in f:
                            cleaned_line = line.rstrip("\r\n")
                            if cleaned_line.strip() == "":
                                continue
                            all_raw_rows.append([cleaned_line if preserve_whitespace else cleaned_line.strip()])
                    else:
                        reader = csv.reader(
                            f,
                            delimiter=detected_delimiter,
                            skipinitialspace=not preserve_whitespace,
                        )
                        for row in reader:
                            if not row or all(str(col).strip() == "" for col in row):
                                continue
                            if preserve_whitespace:
                                all_raw_rows.append([str(col) for col in row])
                            else:
                                all_raw_rows.append([str(col).strip() for col in row])

            if all_raw_rows:
                has_header = force_txt_header_choice
                if has_header is None:
                    sample_preview = all_raw_rows[0]
                    UI.info(f"Sampel Baris ke-1 ({os.path.basename(file_path)}):")
                    preview_str = str(sample_preview)
                    if len(preview_str) > 100:
                        preview_str = preview_str[:97] + "..."
                    print(f"    {UI.GRAY}{preview_str}{UI.RESET}")
                    has_header = UI.ask_yes_no("Apakah baris ke-1 di atas adalah HEADER (Nama Kolom)?", default=False)

                if has_header:
                    headers = [h.strip() for h in all_raw_rows[0]]
                    rows_data = all_raw_rows[1:]
                else:
                    num_cols = max(len(r) for r in all_raw_rows)
                    headers = [f"Kolom_{i + 1}" for i in range(num_cols)]
                    rows_data = all_raw_rows

                sheets_data["Text_Data"] = (headers, rows_data)
    except Exception as e:
        UI.err(f"Gagal membaca file '{os.path.basename(file_path)}': {e}")

    return sheets_data


def load_all_sheets_raw(
    file_path: str,
    force_txt_header_choice: Optional[bool] = None,
    single_column_raw: bool = False,
) -> Dict[str, Tuple[List[str], List[List[str]]]]:
    """Membaca file Excel maupun TXT/CSV dengan mempertahankan seluruh spasi mentah."""
    return load_all_sheets_data(
        file_path,
        force_txt_header_choice=force_txt_header_choice,
        preserve_whitespace=True,
        single_column_raw=single_column_raw,
    )


# =============================================================================
# MODUL 1: UNIVERSAL FILE SPLITTER
# =============================================================================
def run_splitter() -> None:
    UI.clear()
    UI.banner(
        "MODUL 1: UNIVERSAL FILE SPLITTER",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 1: File Splitter",
    )

    input_filename = resolve_input_file("Masukkan file input (nama / path / Drag & Drop, 'b' batal)")
    if not input_filename:
        return
    if not os.path.exists(input_filename):
        UI.err(f"File tidak ditemukan: {input_filename}")
        UI.pause()
        return

    UI.ok(f"File terdeteksi: {input_filename}")
    all_sheets = load_all_sheets_data(input_filename)
    if not all_sheets:
        UI.warn("File terbaca kosong atau tidak valid.")
        UI.pause()
        return

    sheet_name = select_sheet_interactive(all_sheets, "input")
    if not sheet_name:
        return

    headers, rows_data = all_sheets[sheet_name]
    total_rows = len(rows_data)
    UI.info(f"Sheet '{sheet_name}' berisi {total_rows:,} baris data dan {len(headers)} kolom.")
    if total_rows == 0:
        UI.warn("Tidak ada baris data untuk dipecah.")
        UI.pause()
        return

    chunk_raw = UI.ask("Masukkan jumlah baris per file pecahan (contoh: 1000)")
    try:
        chunk_size = int(chunk_raw)
        if chunk_size <= 0:
            raise ValueError()
    except ValueError:
        UI.err("Jumlah baris harus berupa angka bulat positif!")
        UI.pause()
        return

    est_parts = (total_rows + chunk_size - 1) // chunk_size
    UI.info(f"Perkiraan jumlah file pecahan yang akan dibuat: {est_parts} file.")

    choice = select_output_format(default="3", allow_cancel=True)
    if not choice:
        return

    timestamp_str = get_unique_timestamp()
    default_prefix = f"hasil_pecah_{timestamp_str}"
    prefix_in = UI.ask("Masukkan nama awalan file output", default=default_prefix)
    output_prefix = prefix_in if prefix_in == default_prefix else f"{prefix_in}_{timestamp_str}"
    dir_path = os.path.dirname(os.path.abspath(input_filename))

    UI.section("MEMPROSES PEMECAHAN FILE")
    created_count = 0
    for part_idx, start_i in enumerate(range(0, total_rows, chunk_size), 1):
        chunk = rows_data[start_i: start_i + chunk_size]
        base_out = os.path.join(dir_path, f"{output_prefix}_part_{part_idx}")
        saved_path = export_tabular_data(base_out, choice, headers, chunk, sheet_title=f"Part_{part_idx}")
        if not saved_path:
            UI.err(f"Proses dihentikan pada part ke-{part_idx}.")
            break
        created_count += 1
        UI.progress(created_count, est_parts, prefix="Menyimpan pecahan")

    if created_count > 0:
        UI.ok(f"Selesai! {created_count} file pecahan berhasil disimpan di: {dir_path}")
    UI.pause()


# =============================================================================
# MODUL 2: UNIVERSAL MULTI-MODE DATA MERGER
# =============================================================================
def run_merger() -> None:
    UI.clear()
    UI.banner(
        "MODUL 2: UNIVERSAL MULTI-MODE DATA MERGER",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 2: Data Merger",
    )

    UI.section("PILIH METODE PENGGABUNGAN")
    UI.menu_item("1", "Manual List", "Input nama / drag-and-drop file satu per satu")
    UI.menu_item("2", "Prefix Match", "Gabungkan semua file dengan awalan nama tertentu")
    UI.menu_item("3", "Full Folder", "Otomatis baca seluruh file data dalam 1 folder")
    UI.menu_item("0", "Kembali ke Menu Utama", accent=UI.GRAY)

    mode = UI.ask("Pilih mode (0-3)")
    if mode in ("0", "b", ""):
        return

    files_to_merge: List[str] = []
    folder_path = "."

    if mode == "1":
        folder_path = clean_path(UI.ask("Path folder referensi", default="."))
        UI.info("Masukkan nama file / path / Drag & Drop satu per satu. Ketik 'done' jika selesai.")
        while True:
            raw_f = UI.ask("File berikutnya (ketik 'done' selesai)")
            if not raw_f or raw_f.lower() == "done":
                break
            found_path = clean_path(raw_f)
            if not os.path.exists(found_path):
                for ext in ["", ".csv", ".txt", ".xlsx", ".xlsm", ".dat", ".prn"]:
                    candidate = os.path.join(folder_path, found_path + ext)
                    if os.path.exists(candidate):
                        found_path = candidate
                        break
            if os.path.exists(found_path) and os.path.isfile(found_path):
                files_to_merge.append(os.path.abspath(found_path))
                UI.ok(f"Ditambahkan ({len(files_to_merge)}): {os.path.basename(found_path)}")
            else:
                UI.warn(f"File '{raw_f}' tidak ditemukan.")

    elif mode == "2":
        folder_path = clean_path(UI.ask("Path folder target", default="."))
        prefix = UI.ask("Masukkan kata depan (prefix) nama file")
        if not prefix:
            UI.err("Prefix tidak boleh kosong.")
            UI.pause()
            return
        candidates = sorted(glob.glob(os.path.join(folder_path, f"{prefix}*.*")))
        files_to_merge = [os.path.abspath(p) for p in candidates if os.path.isfile(p)]

    elif mode == "3":
        folder_path = clean_path(UI.ask("Path folder target (atau Drag & Drop folder)", default="."))
        if not os.path.isdir(folder_path):
            UI.err(f"Folder tidak ditemukan: {folder_path}")
            UI.pause()
            return
        for pat in ["*.csv", "*.txt", "*.xlsx", "*.xlsm", "*.dat", "*.prn"]:
            files_to_merge.extend(glob.glob(os.path.join(folder_path, pat)))
        files_to_merge = sorted({os.path.abspath(p) for p in files_to_merge if os.path.isfile(p)})
    else:
        UI.err("Pilihan mode tidak valid.")
        UI.pause()
        return

    if not files_to_merge:
        UI.warn("Tidak ada file yang terkumpul untuk digabungkan.")
        UI.pause()
        return

    folder_path = os.path.abspath(folder_path)
    UI.ok(f"Terkumpul {len(files_to_merge)} file untuk digabungkan.")

    choice = select_output_format(default="1", allow_cancel=True)
    if not choice:
        return

    timestamp_str = get_unique_timestamp()
    default_out = f"master_gabungan_{timestamp_str}"
    out_in = UI.ask("Masukkan nama file hasil gabungan", default=default_out)
    output_name = out_in if out_in == default_out else f"{out_in}_{timestamp_str}"
    output_base = os.path.join(folder_path, output_name)

    ext_map = {"1": ".xlsx", "2": ".txt", "3": ".csv", "4": ".csv"}
    planned_output = os.path.abspath(output_base + ext_map[choice])
    files_to_merge = [f for f in files_to_merge if os.path.abspath(f) != planned_output]

    # Tanyakan preferensi header teks/CSV SEKALI jika ada file non-Excel
    has_text_files = any(os.path.splitext(f)[1].lower() not in (".xlsx", ".xlsm") for f in files_to_merge)
    forced_txt_header: Optional[bool] = None
    if has_text_files:
        first_txt = next(f for f in files_to_merge if os.path.splitext(f)[1].lower() not in (".xlsx", ".xlsm"))
        UI.info(f"Ditemukan file teks/CSV (contoh: {os.path.basename(first_txt)}).")
        forced_txt_header = UI.ask_yes_no(
            "Apakah baris ke-1 pada semua file teks/CSV adalah HEADER (Nama Kolom)?",
            default=True,
        )

    UI.section("MENGGABUNGKAN FILE")
    master_headers: List[str] = []
    master_rows: List[List[str]] = []
    processed_files = 0

    for idx, file_path in enumerate(files_to_merge, 1):
        sheets = load_all_sheets_data(file_path, force_txt_header_choice=forced_txt_header)
        if sheets:
            first_key = list(sheets.keys())[0]
            headers, rows = sheets[first_key]
            if not master_headers:
                master_headers = headers
            master_rows.extend(rows)
            processed_files += 1
        UI.progress(idx, len(files_to_merge), prefix="Membaca file")

    if not master_rows and not master_headers:
        UI.warn("Tidak ada data yang berhasil dibaca dari file-file tersebut.")
        UI.pause()
        return

    saved_path = export_tabular_data(output_base, choice, master_headers, master_rows, sheet_title="MasterData")
    if saved_path:
        UI.ok(f"Berhasil menggabungkan {processed_files} file ({len(master_rows):,} baris)!")
        UI.info(f"Lokasi output: {saved_path}")
    UI.pause()


# =============================================================================
# MODUL 3: UNIVERSAL INTERACTIVE DATA VALIDATOR
# =============================================================================
def validate_date_value(date_str: str, date_format: str) -> bool:
    """Validasi tanggal kalender valid untuk format ISO (YYYYMMDD) atau AS/400 (CYYMMDD)."""
    if not date_str or not str(date_str).strip():
        return False
    date_str = str(date_str).strip()
    if date_format == "iso":
        if len(date_str) != 8 or not date_str.isdigit():
            return False
        try:
            datetime.date(int(date_str[0:4]), int(date_str[4:6]), int(date_str[6:8]))
            return True
        except ValueError:
            return False
    if date_format == "as400":
        if len(date_str) != 7 or not date_str.isdigit():
            return False
        flag = int(date_str[0])
        yr = int(date_str[1:3])
        mo = int(date_str[3:5])
        dy = int(date_str[5:7])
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


def _empty_sheet_rules() -> Dict[str, Any]:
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


def _count_sheet_rules(rd: Dict[str, Any]) -> int:
    return (
        len(rd["unique_cols"])
        + len(rd["composite_unique_rules"])
        + len(rd["required_cols"])
        + len(rd["numeric_cols"])
        + len(rd["length_rules"])
        + len(rd["date_rules"])
        + len(rd["regex_rules"])
        + len(rd["if_then_rules"])
        + len(rd["enum_rules"])
    )


def _render_rules_summary(sheet_names: List[str], rules_per_sheet: Dict[str, Dict[str, Any]]) -> int:
    total_rules = 0
    for sname in sheet_names:
        rd = rules_per_sheet[sname]
        cnt = _count_sheet_rules(rd)
        if cnt == 0:
            continue
        total_rules += cnt
        print(f"\n  {UI.BOLD}{UI.CYAN}Sheet: [{sname}]{UI.RESET} ({cnt} aturan)")
        if rd["unique_cols"]:
            print(f"    {UI.BULLET} Unique (Single) : {', '.join(rd['unique_cols'])}")
        for cu in rd["composite_unique_rules"]:
            print(f"    {UI.BULLET} Unique (Multi)  : Kombinasi [{', '.join(cu)}]")
        if rd["required_cols"]:
            print(f"    {UI.BULLET} Required        : {', '.join(rd['required_cols'])}")
        if rd["numeric_cols"]:
            print(f"    {UI.BULLET} Numeric         : {', '.join(rd['numeric_cols'])}")
        if rd["length_rules"]:
            items = [f"{k} ({v['mode'].upper()}: {v['val']})" for k, v in rd["length_rules"].items()]
            print(f"    {UI.BULLET} Length          : {', '.join(items)}")
        if rd["date_rules"]:
            items = [f"{k} ({v.upper()})" for k, v in rd["date_rules"].items()]
            print(f"    {UI.BULLET} Date            : {', '.join(items)}")
        for r_col, r_info in rd["regex_rules"].items():
            print(f"    {UI.BULLET} Regex           : [{r_col}] {r_info['desc']} (Pola: {r_info['pattern']})")
        for r_it in rd["if_then_rules"]:
            print(
                f"    {UI.BULLET} IF-THEN         : IF [{r_it['cond_col']} {r_it['trigger_mode']} '{r_it['cond_val']}'] "
                f"THEN [{r_it['target_col']}] {r_it['action_mode']}"
            )
        for r_en in rd["enum_rules"]:
            kind = "Enum (Multi)" if r_en.get("is_multi") else "Enum (Single)"
            print(f"    {UI.BULLET} {kind.ljust(15)} : {r_en['col_name']} ({r_en['source_type']})")
    return total_rules


def run_validator() -> None:
    UI.clear()
    UI.banner(
        "MODUL 3: UNIVERSAL INTERACTIVE DATA VALIDATOR",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 3: Data Validator",
    )

    input_filename = resolve_input_file("Masukkan file input (nama / path / Drag & Drop, 'b' batal)")
    if not input_filename:
        return
    if not os.path.exists(input_filename):
        UI.err(f"File tidak ditemukan: {input_filename}")
        UI.pause()
        return

    UI.ok(f"File terdeteksi: {input_filename}")
    all_sheets = load_all_sheets_data(input_filename)
    if not all_sheets:
        UI.warn("File terbaca kosong atau gagal dimuat.")
        UI.pause()
        return

    sheet_names = list(all_sheets.keys())
    UI.info(f"Ditemukan {len(sheet_names)} Sheet: {', '.join(sheet_names)}")

    UI.section("PILIH BENTUK OUTPUT VALIDASI")
    UI.menu_item("1", "Terminal Report Only", "Tampilkan laporan audit langsung di layar")
    UI.menu_item("2", "Export Excel Output", "Simpan file '_lolos.xlsx' & '_error_log.xlsx'")
    UI.menu_item("3", "Terminal + File TXT", "Tampilkan laporan & simpan audit log ke .txt")
    UI.menu_item("0", "Batal / Kembali", accent=UI.GRAY)

    output_mode_choice = UI.ask("Pilih mode output (0-3)", default="2")
    if output_mode_choice in ("0", "b"):
        return
    if output_mode_choice not in ("1", "2", "3"):
        output_mode_choice = "2"
    if output_mode_choice == "2" and not require_openpyxl("Mode output Excel (_lolos.xlsx & _error_log.xlsx)"):
        UI.pause()
        return

    dir_path = os.path.dirname(os.path.abspath(input_filename))
    timestamp_str = get_unique_timestamp()
    rules_per_sheet: Dict[str, Dict[str, Any]] = {s: _empty_sheet_rules() for s in sheet_names}

    # --- Loop Konfigurasi Aturan ---
    while True:
        UI.clear()
        total_active = sum(_count_sheet_rules(rules_per_sheet[s]) for s in sheet_names)
        UI.banner(
            "MODUL 3: KONFIGURASI ATURAN VALIDASI LINTAS SHEET",
            f"Total Aturan Aktif: {total_active} | File: {os.path.basename(input_filename)}",
            f"Workstation {UI.SEP_ARROW} Modul 3 {UI.SEP_ARROW} Konfigurasi Aturan",
        )

        sheet_rows = [
            [str(i), s, f"{len(all_sheets[s][1]):,}", str(_count_sheet_rules(rules_per_sheet[s]))]
            for i, s in enumerate(sheet_names, 1)
        ]
        UI.table(["No", "Nama Sheet", "Total Baris", "Aturan"], sheet_rows, max_col_width=32)

        UI.section("TAMBAH / KELOLA ATURAN VALIDASI")
        UI.menu_item("1", "Unique", "Cek duplikasi (Single / Kombinasi Multi-Kolom)")
        UI.menu_item("2", "Required", "Kolom wajib diisi (tidak boleh kosong)")
        UI.menu_item("3", "Numeric", "Kolom harus berupa angka murni")
        UI.menu_item("4", "Length", "Panjang karakter (Exact / Max / Min)")
        UI.menu_item("5", "Date", "Validasi tanggal kalender (ISO / AS400)")
        UI.menu_item("6", "Regex Pattern", "Pola format (Preset / Custom Regex tervalidasi)")
        UI.menu_item("7", "IF-THEN", "Aturan bersyarat antar kolom")
        UI.menu_item("8", "Enum / LOV", "Cocokkan terhadap daftar nilai (Single / Multi-Kolom)")
        UI.rule()
        UI.menu_item("9", "Lihat Ringkasan", "Review seluruh aturan aktif", accent=UI.YELLOW)
        UI.menu_item("R", "Reset Aturan", "Hapus aturan pada sheet tertentu / semua", accent=UI.RED)
        UI.menu_item("0", "JALANKAN PEMINDAIAN", "Eksekusi validasi seluruh sheet", accent=UI.GREEN)
        UI.menu_item("B", "Kembali ke Menu Utama", "Batalkan proses", accent=UI.GRAY)

        choice = UI.ask("Pilih menu (1-9, R, 0, B)").upper()

        if choice == "B":
            return

        if choice == "9":
            UI.clear()
            UI.banner("MODUL 3: RINGKASAN ATURAN VALIDASI", COPYRIGHT_TEXT)
            if _render_rules_summary(sheet_names, rules_per_sheet) == 0:
                UI.warn("Belum ada aturan validasi yang ditambahkan.")
            UI.pause()
            continue

        if choice == "R":
            target_r = select_sheet_interactive(all_sheets, "yang akan di-reset aturannya")
            if target_r and UI.ask_yes_no(f"Yakin hapus semua aturan pada Sheet [{target_r}]?", default=False):
                rules_per_sheet[target_r] = _empty_sheet_rules()
                UI.ok(f"Semua aturan pada Sheet [{target_r}] telah dikosongkan.")
                UI.pause()
            continue

        if choice == "0":
            UI.section("RINGKASAN AKHIR SEBELUM EKSEKUSI")
            total_rules_count = _render_rules_summary(sheet_names, rules_per_sheet)
            if total_rules_count == 0:
                UI.warn("Belum ada aturan validasi yang ditambahkan!")
            if UI.ask_yes_no("Jalankan pemindaian data sekarang?", default=True):
                break
            continue

        if choice not in {"1", "2", "3", "4", "5", "6", "7", "8"}:
            UI.warn("Pilihan menu tidak valid.")
            UI.pause()
            continue

        target_sheet = select_sheet_interactive(all_sheets, "target aturan")
        if not target_sheet:
            continue

        headers, _ = all_sheets[target_sheet]
        show_columns_reference(headers, target_sheet)

        # --- [1] UNIQUE ---
        if choice == "1":
            UI.menu_item("1", "Single Column Unique", "1 kolom harus unik")
            UI.menu_item("2", "Composite Unique", "Kombinasi beberapa kolom harus unik")
            UI.menu_item("B", "Kembali", accent=UI.GRAY)
            u_type = UI.ask("Pilih tipe unique (1/2/B)").upper()
            if u_type == "1":
                c_in = UI.ask("Nomor / Nama Kolom yang HARUS UNIK ('b' batal)")
                if c_in.upper() != "B":
                    c_idx = resolve_column_index(c_in, headers)
                    if c_idx is not None:
                        col_name = headers[c_idx]
                        if col_name not in rules_per_sheet[target_sheet]["unique_cols"]:
                            rules_per_sheet[target_sheet]["unique_cols"].append(col_name)
                        UI.ok(f"Aturan Unique (Single) ditambahkan pada [{col_name}].")
                    else:
                        UI.err(f"Kolom '{c_in}' tidak ditemukan.")
            elif u_type == "2":
                cols_str = UI.ask("Nomor / Nama Kolom kombinasi (pisah koma, cth: 1,2; 'b' batal)")
                if cols_str.upper() != "B":
                    c_indices, invalid = resolve_multi_columns(cols_str, headers)
                    if invalid:
                        UI.err(f"Kolom tidak dikenali: {', '.join(invalid)}")
                    elif len(c_indices) >= 2:
                        resolved = [headers[i] for i in c_indices]
                        rules_per_sheet[target_sheet]["composite_unique_rules"].append(resolved)
                        UI.ok(f"Aturan Unique (Multi) ditambahkan: [{', '.join(resolved)}].")
                    else:
                        UI.warn("Minimal pilih 2 kolom valid untuk kombinasi unik.")
            UI.pause()

        # --- [2] REQUIRED ---
        elif choice == "2":
            c_in = UI.ask("Nomor / Nama Kolom WAJIB DIISI (bisa pisah koma, cth: 1,3; 'b' batal)")
            if c_in.upper() != "B":
                c_indices, invalid = resolve_multi_columns(c_in, headers)
                for ci in c_indices:
                    cn = headers[ci]
                    if cn not in rules_per_sheet[target_sheet]["required_cols"]:
                        rules_per_sheet[target_sheet]["required_cols"].append(cn)
                    UI.ok(f"Aturan Required ditambahkan pada [{cn}].")
                if invalid:
                    UI.warn(f"Kolom dilewati (tidak ditemukan): {', '.join(invalid)}")
            UI.pause()

        # --- [3] NUMERIC ---
        elif choice == "3":
            c_in = UI.ask("Nomor / Nama Kolom ANGKA MURNI (bisa pisah koma; 'b' batal)")
            if c_in.upper() != "B":
                c_indices, invalid = resolve_multi_columns(c_in, headers)
                for ci in c_indices:
                    cn = headers[ci]
                    if cn not in rules_per_sheet[target_sheet]["numeric_cols"]:
                        rules_per_sheet[target_sheet]["numeric_cols"].append(cn)
                    UI.ok(f"Aturan Numeric ditambahkan pada [{cn}].")
                if invalid:
                    UI.warn(f"Kolom dilewati (tidak ditemukan): {', '.join(invalid)}")
            UI.pause()

        # --- [4] LENGTH ---
        elif choice == "4":
            c_in = UI.ask("Nomor / Nama Kolom untuk Panjang Karakter ('b' batal)")
            if c_in.upper() != "B":
                c_idx = resolve_column_index(c_in, headers)
                if c_idx is None:
                    UI.err(f"Kolom '{c_in}' tidak ditemukan.")
                else:
                    col_name = headers[c_idx]
                    UI.menu_item("1", "Exact Length", "Panjang harus sama persis")
                    UI.menu_item("2", "Max Length", "Panjang maksimal")
                    UI.menu_item("3", "Min Length", "Panjang minimal")
                    l_mode = UI.ask("Pilih mode panjang (1-3)", default="1")
                    selected_mode = {"1": "exact", "2": "max", "3": "min"}.get(l_mode, "exact")
                    len_str = UI.ask(f"Jumlah karakter batas untuk mode [{selected_mode.upper()}]")
                    if len_str.isdigit() and int(len_str) >= 0:
                        rules_per_sheet[target_sheet]["length_rules"][col_name] = {
                            "mode": selected_mode,
                            "val": int(len_str),
                        }
                        UI.ok(f"Aturan Length ({selected_mode.upper()} {len_str}) ditambahkan pada [{col_name}].")
                    else:
                        UI.err("Batas panjang karakter harus angka bulat >= 0.")
            UI.pause()

        # --- [5] DATE ---
        elif choice == "5":
            c_in = UI.ask("Nomor / Nama Kolom Tanggal ('b' batal)")
            if c_in.upper() != "B":
                c_idx = resolve_column_index(c_in, headers)
                if c_idx is None:
                    UI.err(f"Kolom '{c_in}' tidak ditemukan.")
                else:
                    col_name = headers[c_idx]
                    UI.menu_item("1", "ISO", "YYYYMMDD (8 digit)")
                    UI.menu_item("2", "AS/400 Julian", "CYYMMDD (7 digit, C=0:19xx, C=1:20xx)")
                    fmt_c = UI.ask("Pilih format tanggal (1/2)")
                    if fmt_c in ("1", "2"):
                        f_type = "iso" if fmt_c == "1" else "as400"
                        rules_per_sheet[target_sheet]["date_rules"][col_name] = f_type
                        UI.ok(f"Aturan Date ({f_type.upper()}) ditambahkan pada [{col_name}].")
                    else:
                        UI.err("Pilihan format tanggal tidak valid.")
            UI.pause()

        # --- [6] REGEX (DENGAN VALIDASI KOMPILASI) ---
        elif choice == "6":
            c_in = UI.ask("Nomor / Nama Kolom target Regex ('b' batal)")
            if c_in.upper() != "B":
                c_idx = resolve_column_index(c_in, headers)
                if c_idx is None:
                    UI.err(f"Kolom '{c_in}' tidak ditemukan.")
                else:
                    col_name = headers[c_idx]
                    UI.section("PILIH PRESET POLA REGEX")
                    UI.menu_item("1", "Email Valid", r"^[\w\.-]+@[\w\.-]+\.\w+$")
                    UI.menu_item("2", "Nomor Telepon / HP", r"^[0-9]{10,14}$")
                    UI.menu_item("3", "Alphanumeric Kapital", r"^[A-Z0-9]+$")
                    UI.menu_item("4", "Hanya Huruf", "Pilih a-z, A-Z, atau campuran")
                    UI.menu_item("5", "Nama / Huruf & Spasi", r"^[a-zA-Z\s]+$")
                    UI.menu_item("6", "Custom Regex", "Masukkan pola regex manual")
                    rc = UI.ask("Pilih jenis pola (1-6)")
                    pattern, desc = "", ""
                    if rc == "1":
                        pattern, desc = r"^[\w\.-]+@[\w\.-]+\.\w+$", "Format Email Valid"
                    elif rc == "2":
                        pattern, desc = r"^[0-9]{10,14}$", "Nomor Telepon (10-14 Digit)"
                    elif rc == "3":
                        pattern, desc = r"^[A-Z0-9]+$", "Alphanumeric Kapital & Angka"
                    elif rc == "4":
                        UI.menu_item("A", "Huruf Kecil Saja (a-z)")
                        UI.menu_item("B", "Huruf Besar Saja (A-Z)")
                        UI.menu_item("C", "Huruf Campuran (a-z / A-Z)")
                        sub = UI.ask("Pilih variasi (A/B/C)", default="C").upper()
                        if sub == "A":
                            pattern, desc = r"^[a-z]+$", "Hanya Huruf Kecil (a-z)"
                        elif sub == "B":
                            pattern, desc = r"^[A-Z]+$", "Hanya Huruf Besar (A-Z)"
                        else:
                            pattern, desc = r"^[a-zA-Z]+$", "Hanya Huruf (a-z / A-Z)"
                    elif rc == "5":
                        pattern, desc = r"^[a-zA-Z\s]+$", "Nama / Huruf & Spasi Saja"
                    elif rc == "6":
                        pattern = UI.ask("Masukkan pola Custom Regex")
                        desc = f"Custom: {pattern}"
                    else:
                        UI.err("Pilihan pola tidak valid.")

                    if pattern:
                        try:
                            re.compile(pattern)
                            rules_per_sheet[target_sheet]["regex_rules"][col_name] = {
                                "pattern": pattern,
                                "desc": desc,
                            }
                            UI.ok(f"Aturan Regex [{desc}] ditambahkan pada [{col_name}].")
                        except re.error as regex_err:
                            UI.err(f"Pola Regex tidak valid ({regex_err}). Aturan tidak disimpan.")
            UI.pause()

        # --- [7] IF-THEN ---
        elif choice == "7":
            cond_in = UI.ask("1. Pilih Kolom SYARAT (Nomor/Nama; 'b' batal)")
            if cond_in.upper() != "B":
                c_idx = resolve_column_index(cond_in, headers)
                if c_idx is None:
                    UI.err("Kolom syarat tidak ditemukan.")
                else:
                    cond_col = headers[c_idx]
                    UI.menu_item("1", "Sama dengan nilai tertentu (equals)")
                    UI.menu_item("2", "Tidak kosong (not_empty)")
                    UI.menu_item("3", "Kosong (empty)")
                    tc = UI.ask(f"Kondisi pemicu pada [{cond_col}] (1-3)")
                    cond_val = ""
                    trigger_mode = ""
                    if tc == "1":
                        cond_val = UI.ask("Nilai spesifik pemicu")
                        trigger_mode = "equals"
                    elif tc == "2":
                        trigger_mode = "not_empty"
                    elif tc == "3":
                        trigger_mode = "empty"

                    if not trigger_mode:
                        UI.err("Pilihan kondisi tidak valid.")
                    else:
                        t_in = UI.ask("2. Pilih Kolom TARGET (Nomor/Nama)")
                        t_idx = resolve_column_index(t_in, headers)
                        if t_idx is None:
                            UI.err("Kolom target tidak ditemukan.")
                        else:
                            target_col = headers[t_idx]
                            UI.menu_item("1", "Wajib Terisi")
                            UI.menu_item("2", "Harus Angka Murni")
                            UI.menu_item("3", "Harus Sama Dengan nilai tertentu")
                            ac = UI.ask(f"Aturan wajib pada [{target_col}] (1-3)")
                            t_val = ""
                            action_mode = ""
                            if ac == "1":
                                action_mode = "wajib_terisi"
                            elif ac == "2":
                                action_mode = "harus_angka"
                            elif ac == "3":
                                t_val = UI.ask("Nilai wajib pada target")
                                action_mode = "harus_sama_dengan"

                            if action_mode:
                                rules_per_sheet[target_sheet]["if_then_rules"].append({
                                    "cond_col": cond_col,
                                    "trigger_mode": trigger_mode,
                                    "cond_val": cond_val,
                                    "target_col": target_col,
                                    "action_mode": action_mode,
                                    "target_val": t_val,
                                })
                                UI.ok("Aturan IF-THEN berhasil ditambahkan!")
                            else:
                                UI.err("Pilihan aturan target tidak valid.")
            UI.pause()

        # --- [8] ENUM / LOV ---
        elif choice == "8":
            UI.menu_item("1", "Single Column Enum", "Validasi 1 kolom terhadap daftar nilai")
            UI.menu_item("2", "Composite Multi-Column Enum", "Validasi kombinasi beberapa kolom")
            UI.menu_item("B", "Kembali", accent=UI.GRAY)
            e_type = UI.ask("Pilih tipe Enum (1/2/B)").upper()
            if e_type not in ("1", "2"):
                continue

            target_cols: List[str] = []
            if e_type == "1":
                c_in = UI.ask("Nomor / Nama Kolom Target ('b' batal)")
                if c_in.upper() == "B":
                    continue
                ci = resolve_column_index(c_in, headers)
                if ci is None:
                    UI.err("Kolom tidak ditemukan.")
                    UI.pause()
                    continue
                target_cols = [headers[ci]]
            else:
                cols_str = UI.ask("Nomor / Nama Kolom Target (pisah koma, cth: 1,2; 'b' batal)")
                if cols_str.upper() == "B":
                    continue
                c_indices, invalid = resolve_multi_columns(cols_str, headers)
                if invalid or len(c_indices) < 2:
                    UI.err("Minimal pilih 2 kolom valid dan pastikan seluruh kolom ditemukan.")
                    UI.pause()
                    continue
                target_cols = [headers[i] for i in c_indices]

            UI.menu_item("1", "Ketik Manual Daftar Nilai")
            UI.menu_item("2", "Ambil Referensi dari File Eksternal")
            src_choice = UI.ask("Pilih sumber referensi (1/2)")

            allowed_values: set = set()
            source_desc = ""

            if src_choice == "1":
                if e_type == "1":
                    raw_vals = UI.ask("Masukkan daftar nilai valid (pisah koma)")
                    allowed_values = {v.strip() for v in raw_vals.split(",") if v.strip()}
                    source_desc = f"Manual Input ({len(allowed_values)} opsi)"
                else:
                    num_t = len(target_cols)
                    sample_pair = "|".join(f"Val{i + 1}" for i in range(num_t))
                    UI.info(f"Format: pisahkan kolom dengan '|', pisahkan kombinasi dengan ',' (cth: {sample_pair})")
                    raw_vals = UI.ask("Masukkan daftar kombinasi nilai valid")
                    for combo_str in raw_vals.split(","):
                        combo_str = combo_str.strip()
                        if not combo_str:
                            continue
                        vals = tuple(v.strip() for v in combo_str.split("|"))
                        if len(vals) == num_t:
                            allowed_values.add(vals)
                        else:
                            UI.warn(f"Kombinasi '{combo_str}' dilewati (jumlah elemen harus {num_t}).")
                    source_desc = f"Manual Multi-Kolom ({len(allowed_values)} kombinasi)"

            elif src_choice == "2":
                ref_file = resolve_input_file("Masukkan path file referensi master ('b' batal)")
                if not ref_file or not os.path.exists(ref_file):
                    UI.err("File referensi tidak ditemukan.")
                    UI.pause()
                    continue
                ref_sheets = load_all_sheets_data(ref_file)
                if not ref_sheets:
                    UI.warn("File referensi kosong.")
                    UI.pause()
                    continue
                ref_sname = select_sheet_interactive(ref_sheets, "referensi")
                if not ref_sname:
                    continue
                ref_headers, ref_rows = ref_sheets[ref_sname]
                show_columns_reference(ref_headers, ref_sname)

                if e_type == "1":
                    rc_in = UI.ask("Pilih Nomor / Nama Kolom Acuan di file referensi")
                    rc_idx = resolve_column_index(rc_in, ref_headers)
                    if rc_idx is None:
                        UI.err("Kolom acuan tidak valid.")
                        UI.pause()
                        continue
                    for rr in ref_rows:
                        v = get_cell(rr, rc_idx)
                        if v:
                            allowed_values.add(v)
                    source_desc = f"File: {os.path.basename(ref_file)} [{ref_headers[rc_idx]}] ({len(allowed_values)} nilai)"
                else:
                    num_t = len(target_cols)
                    UI.info(f"Pilih {num_t} kolom acuan sesuai urutan: {', '.join(target_cols)}")
                    rc_str = UI.ask(f"Masukkan {num_t} Nomor/Nama Kolom Acuan (pisah koma)")
                    rc_indices, rc_inv = resolve_multi_columns(rc_str, ref_headers)
                    if rc_inv or len(rc_indices) != num_t:
                        UI.err(f"Jumlah kolom acuan valid harus tepat {num_t}.")
                        UI.pause()
                        continue
                    for rr in ref_rows:
                        combo = tuple(get_cell(rr, ri) for ri in rc_indices)
                        if any(combo):
                            allowed_values.add(combo)
                    rc_names = [ref_headers[i] for i in rc_indices]
                    source_desc = f"File: {os.path.basename(ref_file)} [{', '.join(rc_names)}] ({len(allowed_values)} kombinasi)"

            if allowed_values:
                is_multi = e_type == "2"
                rule_label = f"Kombinasi [{', '.join(target_cols)}]" if is_multi else target_cols[0]
                rules_per_sheet[target_sheet]["enum_rules"].append({
                    "is_multi": is_multi,
                    "col_names": target_cols,
                    "col_name": rule_label,
                    "source_type": source_desc,
                    "allowed_set": allowed_values,
                })
                UI.ok(f"Aturan Enum berhasil ditambahkan pada [{rule_label}].")
            else:
                UI.warn("Tidak ada daftar nilai referensi valid yang ditambahkan.")
            UI.pause()

    # --- Eksekusi Pemindaian ---
    UI.section("MEMINDAI DATA SELURUH SHEET")
    master_error_reports: List[Dict[str, Any]] = []
    errors_by_sheet: Dict[str, List[Dict[str, Any]]] = {}
    global_audit_report: Dict[str, Dict[str, Any]] = {}

    wb_v = openpyxl.Workbook() if output_mode_choice == "2" else None
    wb_e = openpyxl.Workbook() if output_mode_choice == "2" else None
    if wb_v is not None:
        wb_v.remove(wb_v.active)
    if wb_e is not None:
        wb_e.remove(wb_e.active)

    for sname in sheet_names:
        headers, rows_data = all_sheets[sname]
        r_dict = rules_per_sheet[sname]

        mapped_unique = [headers.index(c) for c in r_dict["unique_cols"] if c in headers]
        mapped_composite_unique = [
            (cu, [headers.index(c) for c in cu])
            for cu in r_dict["composite_unique_rules"]
            if all(c in headers for c in cu)
        ]
        mapped_required = [headers.index(c) for c in r_dict["required_cols"] if c in headers]
        mapped_numeric = [headers.index(c) for c in r_dict["numeric_cols"] if c in headers]
        mapped_length = {headers.index(c): info for c, info in r_dict["length_rules"].items() if c in headers}
        mapped_date = {headers.index(c): f for c, f in r_dict["date_rules"].items() if c in headers}
        mapped_regex = {
            headers.index(c): {"compiled": re.compile(info["pattern"]), **info}
            for c, info in r_dict["regex_rules"].items()
            if c in headers
        }
        mapped_if_then = [
            {
                "c_idx": headers.index(it["cond_col"]),
                "trigger_mode": it["trigger_mode"],
                "c_val": it["cond_val"],
                "t_idx": headers.index(it["target_col"]),
                "t_col_name": it["target_col"],
                "action_mode": it["action_mode"],
                "t_val": it["target_val"],
            }
            for it in r_dict["if_then_rules"]
            if it["cond_col"] in headers and it["target_col"] in headers
        ]
        mapped_enum = [
            {
                "is_multi": en.get("is_multi", False),
                "col_indices": [headers.index(c) for c in en.get("col_names", [en["col_name"]])],
                "col_names": en.get("col_names", [en["col_name"]]),
                "col_name": en["col_name"],
                "allowed_set": en["allowed_set"],
                "source_type": en["source_type"],
            }
            for en in r_dict["enum_rules"]
            if all(c in headers for c in en.get("col_names", [en["col_name"]]))
        ]

        sheet_total_check = (
            len(mapped_unique)
            + len(mapped_composite_unique)
            + len(mapped_required)
            + len(mapped_numeric)
            + len(mapped_length)
            + len(mapped_date)
            + len(mapped_regex)
            + len(mapped_if_then)
            + len(mapped_enum)
        )

        if sheet_total_check == 0:
            if wb_v is not None:
                ws_v = wb_v.create_sheet(title=sname[:30])
                ws_v.append(headers)
                for r in rows_data:
                    ws_v.append(r)
            continue

        sheet_audit_key = f"Sheet: {sname}"
        global_audit_report[sheet_audit_key] = {}
        if mapped_unique:
            global_audit_report[sheet_audit_key]["1. Cek Keunikan Kolom (Single)"] = {headers[c]: {} for c in mapped_unique}
        if mapped_composite_unique:
            global_audit_report[sheet_audit_key]["1b. Cek Keunikan Kombinasi (Multi-Kolom)"] = {
                f"Kombinasi [{', '.join(cu[0])}]": {} for cu in mapped_composite_unique
            }
        if mapped_required:
            global_audit_report[sheet_audit_key]["2. Cek Kolom Wajib Diisi"] = {headers[c]: [] for c in mapped_required}
        if mapped_numeric:
            global_audit_report[sheet_audit_key]["3. Cek Tipe Angka Murni"] = {headers[c]: [] for c in mapped_numeric}
        if mapped_length:
            global_audit_report[sheet_audit_key]["4. Cek Batas Panjang Karakter"] = {headers[c]: [] for c in mapped_length}
        if mapped_date:
            global_audit_report[sheet_audit_key]["5. Cek Validasi Tanggal"] = {headers[c]: [] for c in mapped_date}
        if mapped_regex:
            global_audit_report[sheet_audit_key]["6. Cek Pola Format (Regex)"] = {headers[c]: [] for c in mapped_regex}
        if mapped_if_then:
            global_audit_report[sheet_audit_key]["7. Cek Syarat Bersyarat (IF-THEN)"] = {
                it["t_col_name"]: [] for it in mapped_if_then
            }
        if mapped_enum:
            global_audit_report[sheet_audit_key]["8. Cek Enum / List of Values (LOV)"] = {
                en["col_name"]: [] for en in mapped_enum
            }

        # Pre-pass tracker untuk unique single & composite
        unique_tracker: Dict[int, Dict[str, List[int]]] = {c_idx: {} for c_idx in mapped_unique}
        for idx, row in enumerate(rows_data, start=1):
            for c_idx in mapped_unique:
                val = get_cell(row, c_idx)
                if val:
                    unique_tracker[c_idx].setdefault(val, []).append(idx)

        composite_trackers = []
        for cu_names, cu_indices in mapped_composite_unique:
            comp_dict: Dict[Tuple[str, ...], List[int]] = {}
            for idx, row in enumerate(rows_data, start=1):
                key_vals = tuple(get_cell(row, ci) for ci in cu_indices)
                if any(key_vals):
                    comp_dict.setdefault(key_vals, []).append(idx)
            composite_trackers.append((cu_names, cu_indices, comp_dict))

        valid_rows: List[List[str]] = []
        errors_by_sheet[sname] = []
        total_r = len(rows_data)

        for idx, row in enumerate(rows_data, start=1):
            if total_r >= 500 and (idx % 250 == 0 or idx == total_r):
                UI.progress(idx, total_r, prefix=f"Audit [{sname}]")
            row_errors: List[Tuple[str, str, str, str]] = []

            # 1. Single Unique
            for c_idx in mapped_unique:
                val = get_cell(row, c_idx)
                if val:
                    occ = unique_tracker[c_idx][val]
                    if len(occ) > 1 and idx != occ[0]:
                        msg = f'bernilai "{val}" duplikat (muncul di baris: {", ".join(map(str, occ))})'
                        row_errors.append(("1. Cek Keunikan Kolom (Single)", headers[c_idx], val, msg))

            # 1b. Composite Unique
            for cu_names, cu_indices, comp_dict in composite_trackers:
                key_vals = tuple(get_cell(row, ci) for ci in cu_indices)
                if any(key_vals):
                    occ = comp_dict[key_vals]
                    if len(occ) > 1 and idx != occ[0]:
                        combo_str = " + ".join(f"{cu_names[i]}='{key_vals[i]}'" for i in range(len(key_vals)))
                        msg = f'kombinasi [{combo_str}] duplikat (baris: {", ".join(map(str, occ))})'
                        combo_label = f"Kombinasi [{', '.join(cu_names)}]"
                        row_errors.append(("1b. Cek Keunikan Kombinasi (Multi-Kolom)", combo_label, str(key_vals), msg))

            # 2. Required (aman untuk baris pendek!)
            for c_idx in mapped_required:
                if not get_cell(row, c_idx):
                    row_errors.append(("2. Cek Kolom Wajib Diisi", headers[c_idx], "", "wajib diisi (kosong)"))

            # 3. Numeric
            for c_idx in mapped_numeric:
                val = get_cell(row, c_idx)
                if val:
                    try:
                        float(val)
                    except ValueError:
                        row_errors.append(("3. Cek Tipe Angka Murni", headers[c_idx], val, f'bukan angka murni ("{val}")'))

            # 4. Length
            for c_idx, l_info in mapped_length.items():
                val = get_cell(row, c_idx)
                l_mode = l_info["mode"]
                l_val = l_info["val"]
                v_len = len(val)
                err_msg = ""
                if l_mode == "exact" and v_len != l_val:
                    err_msg = f"panjang salah (harus tepat {l_val} karakter, ada {v_len})"
                elif l_mode == "max" and v_len > l_val:
                    err_msg = f"melebihi batas max (maksimal {l_val} karakter, ada {v_len})"
                elif l_mode == "min" and v_len < l_val:
                    err_msg = f"kurang dari batas min (minimal {l_val} karakter, ada {v_len})"
                if err_msg:
                    row_errors.append(("4. Cek Batas Panjang Karakter", headers[c_idx], val, err_msg))

            # 5. Date
            for c_idx, f_type in mapped_date.items():
                val = get_cell(row, c_idx)
                if val and not validate_date_value(val, f_type):
                    row_errors.append(("5. Cek Validasi Tanggal", headers[c_idx], val, f"tanggal tidak valid ({f_type.upper()})"))

            # 6. Regex
            for c_idx, r_info in mapped_regex.items():
                val = get_cell(row, c_idx)
                if val and not r_info["compiled"].match(val):
                    err_detail = f'gagal memenuhi format [{r_info["desc"]} | Pola: {r_info["pattern"]}]'
                    row_errors.append(("6. Cek Pola Format (Regex)", headers[c_idx], val, err_detail))

            # 7. IF-THEN
            for it in mapped_if_then:
                c_actual = get_cell(row, it["c_idx"])
                cond_met = (
                    (it["trigger_mode"] == "equals" and c_actual == it["c_val"])
                    or (it["trigger_mode"] == "not_empty" and c_actual != "")
                    or (it["trigger_mode"] == "empty" and c_actual == "")
                )
                if cond_met:
                    t_actual = get_cell(row, it["t_idx"])
                    if it["action_mode"] == "wajib_terisi" and not t_actual:
                        row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], t_actual, "syarat terpenuhi, tapi kolom target kosong"))
                    elif it["action_mode"] == "harus_angka":
                        if not t_actual:
                            row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], t_actual, "syarat terpenuhi, tapi target kosong (harus angka)"))
                        else:
                            try:
                                float(t_actual)
                            except ValueError:
                                row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], t_actual, f'syarat terpenuhi, tapi target bukan angka ("{t_actual}")'))
                    elif it["action_mode"] == "harus_sama_dengan" and t_actual != it["t_val"]:
                        row_errors.append(("7. Cek Syarat Bersyarat (IF-THEN)", it["t_col_name"], t_actual, f'syarat terpenuhi, tapi target salah (harus "{it["t_val"]}", ada "{t_actual}")'))

            # 8. Enum / LOV
            for en in mapped_enum:
                if en["is_multi"]:
                    key_vals = tuple(get_cell(row, ci) for ci in en["col_indices"])
                    if any(key_vals) and key_vals not in en["allowed_set"]:
                        combo_str = " + ".join(f"{en['col_names'][i]}='{key_vals[i]}'" for i in range(len(key_vals)))
                        row_errors.append((
                            "8. Cek Enum / List of Values (LOV)",
                            en["col_name"],
                            " | ".join(key_vals),
                            f"kombinasi [{combo_str}] tidak terdaftar di referensi valid",
                        ))
                else:
                    val = get_cell(row, en["col_indices"][0])
                    if val and val not in en["allowed_set"]:
                        row_errors.append((
                            "8. Cek Enum / List of Values (LOV)",
                            en["col_name"],
                            val,
                            f'nilai "{val}" tidak terdaftar di referensi valid',
                        ))

            if row_errors:
                flat_alasan = " ; ".join(f"Kolom [{err[1]}] {err[3]}" for err in row_errors)
                err_rec = {"sheet": sname, "baris": idx, "data": row, "alasan": flat_alasan}
                master_error_reports.append(err_rec)
                errors_by_sheet[sname].append(err_rec)

                for cat_val, col_name, val_key, msg in row_errors:
                    if cat_val in ("1. Cek Keunikan Kolom (Single)", "1b. Cek Keunikan Kombinasi (Multi-Kolom)"):
                        global_audit_report[sheet_audit_key][cat_val][col_name].setdefault(val_key, msg)
                    else:
                        global_audit_report[sheet_audit_key][cat_val][col_name].append({
                            "baris": idx,
                            "pesan": msg,
                            "data": val_key,
                        })
            else:
                valid_rows.append(row)

        if wb_v is not None:
            ws_v = wb_v.create_sheet(title=sname[:30])
            ws_v.append(headers)
            for vr in valid_rows:
                ws_v.append(vr)

    # Susun sheet error log dengan header yang akurat per sheet!
    if wb_e is not None:
        sheets_with_err = [s for s in sheet_names if errors_by_sheet.get(s)]
        if len(sheets_with_err) <= 1:
            ws_e = wb_e.create_sheet(title="LogError")
            err_headers = all_sheets[sheets_with_err[0]][0] if sheets_with_err else all_sheets[sheet_names[0]][0]
            ws_e.append(["Sheet", "No_Baris_Data", "Keterangan_Error"] + err_headers)
            for err in master_error_reports:
                ws_e.append([err["sheet"], err["baris"], err["alasan"]] + err["data"])
        else:
            ws_sum = wb_e.create_sheet(title="Ringkasan_Error")
            ws_sum.append(["Sheet", "No_Baris_Data", "Keterangan_Error"])
            for err in master_error_reports:
                ws_sum.append([err["sheet"], err["baris"], err["alasan"]])
            for sname in sheets_with_err:
                ws_se = wb_e.create_sheet(title=f"Err_{sname}"[:30])
                ws_se.append(["No_Baris_Data", "Keterangan_Error"] + all_sheets[sname][0])
                for err in errors_by_sheet[sname]:
                    ws_se.append([err["baris"], err["alasan"]] + err["data"])

    # Susun Laporan Teks Audit
    report_lines = [
        "=" * 74,
        "  HASIL AUDIT VALIDASI DATA LINTAS SHEET (FULL REPORT)",
        f"  {COPYRIGHT_TEXT} | {get_unique_timestamp()}",
        "=" * 74,
        f"  File Sumber                  : {os.path.basename(input_filename)}",
        f"  Total Baris Error Ditemukan  : {len(master_error_reports):,} baris",
        "=" * 74,
    ]
    for sheet_key, cat_dict in global_audit_report.items():
        report_lines.append(f"\n[{sheet_key.upper()}]")
        report_lines.append("-" * 74)
        for cat_val, col_dict in cat_dict.items():
            report_lines.append(f"  KATEGORI: {cat_val}")
            for col_name, err_content in col_dict.items():
                if isinstance(err_content, dict):
                    if not err_content:
                        report_lines.append(f"    [OK]  [{col_name}] -> AMAN (0 duplikat)")
                    else:
                        report_lines.append(f"    [ERR] [{col_name}] ({len(err_content)} grup duplikat)")
                        for _, msg in err_content.items():
                            report_lines.append(f"          * {msg}")
                else:
                    if not err_content:
                        report_lines.append(f"    [OK]  [{col_name}] -> AMAN (0 error)")
                    else:
                        report_lines.append(f"    [ERR] [{col_name}] ({len(err_content)} error)")
                        report_lines.append(f"          Contoh: {err_content[0]['pesan']}")
                        for item in err_content:
                            report_lines.append(f"          - Baris {str(item['baris']).ljust(5)} | Data: \"{item['data']}\"")

    full_report_text = "\n".join(report_lines)

    if output_mode_choice in ("1", "3"):
        print("\n" + full_report_text)

    if output_mode_choice == "3":
        default_txt = f"hasil_report_validasi_{timestamp_str}"
        txt_in = UI.ask("Nama file report TXT", default=default_txt)
        txt_name = f"{txt_in}.txt" if txt_in == default_txt else f"{txt_in}_{timestamp_str}.txt"
        txt_path = os.path.join(dir_path, txt_name)

        def _save_rep(p: str) -> None:
            with open(p, "w", encoding="utf-8") as f_txt:
                f_txt.write(full_report_text + "\n")

        if save_file_safely(_save_rep, txt_path):
            UI.ok(f"Report audit disimpan di: {txt_path}")

    if output_mode_choice == "2" and wb_v is not None and wb_e is not None:
        default_base = f"hasil_validasi_{timestamp_str}"
        out_in = UI.ask("Nama awalan file output Excel", default=default_base)
        output_base = out_in if out_in == default_base else f"{out_in}_{timestamp_str}"

        valid_filename = os.path.join(dir_path, output_base + "_lolos.xlsx")
        error_filename = os.path.join(dir_path, output_base + "_error_log.xlsx")

        if save_file_safely(lambda p: wb_v.save(p), valid_filename):
            UI.ok(f"File Lolos Validasi : {valid_filename}")
        if save_file_safely(lambda p: wb_e.save(p), error_filename):
            UI.ok(f"File Log Error      : {error_filename}")

    UI.pause()


# =============================================================================
# MODUL 4: UNIVERSAL FILE CONVERTER
# =============================================================================
def run_converter() -> None:
    UI.clear()
    UI.banner(
        "MODUL 4: UNIVERSAL FILE CONVERTER",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 4: File Converter",
    )

    path = resolve_input_file("Masukkan file untuk dikonversi (nama / path / Drag & Drop, 'b' batal)")
    if not path:
        return
    if not os.path.exists(path):
        UI.err(f"File tidak ditemukan: {path}")
        UI.pause()
        return

    sheets = load_all_sheets_data(path)
    if not sheets:
        UI.pause()
        return

    target_sheet = select_sheet_interactive(sheets, "yang akan dikonversi")
    if not target_sheet:
        return

    headers, rows_data = sheets[target_sheet]
    fmt = select_output_format(default="1", allow_cancel=True)
    if not fmt:
        return

    timestamp_str = get_unique_timestamp()
    default_out = f"hasil_konversi_{timestamp_str}"
    out_in = UI.ask("Masukkan nama file output", default=default_out)
    nama_out = out_in if out_in == default_out else f"{out_in}_{timestamp_str}"
    dir_path = os.path.dirname(os.path.abspath(path))

    saved = export_tabular_data(os.path.join(dir_path, nama_out), fmt, headers, rows_data, sheet_title=target_sheet)
    if saved:
        UI.ok(f"Berhasil dikonversi ke: {saved} ({len(rows_data):,} baris)")
    UI.pause()


# =============================================================================
# MODUL 5: ADVANCED DATA PROFILER (MEDICAL CHECK-UP)
# =============================================================================
def profile_sheet_metrics(headers: List[str], rows_data: List[List[str]]) -> List[Dict[str, Any]]:
    """Menghitung metrik kelengkapan, keunikan, dan deteksi spasi ekstra secara akurat."""
    total_rows = len(rows_data)
    metrics: List[Dict[str, Any]] = []

    for col_idx, col_name in enumerate(headers):
        filled_count = 0
        whitespace_count = 0
        unique_vals = set()

        for r in rows_data:
            raw_val = get_cell(r, col_idx, strip_val=False)
            stripped = raw_val.strip()
            if stripped != "":
                filled_count += 1
                unique_vals.add(stripped)
                if raw_val != stripped:
                    whitespace_count += 1
            elif raw_val != "":
                # Sel berisi hanya spasi saja!
                whitespace_count += 1

        empty_count = total_rows - filled_count
        completeness = (filled_count / total_rows * 100.0) if total_rows > 0 else 0.0

        if empty_count > 0 and completeness < 50.0:
            status = f"{UI.RED}Banyak Kosong{UI.RESET}"
        elif whitespace_count > 0:
            status = f"{UI.YELLOW}Spasi Ekstra ({whitespace_count:,}){UI.RESET}"
        else:
            status = f"{UI.GREEN}Sehat{UI.RESET}"

        metrics.append({
            "col_idx": col_idx,
            "col_name": col_name,
            "filled": filled_count,
            "empty": empty_count,
            "completeness": completeness,
            "unique": len(unique_vals),
            "whitespace_count": whitespace_count,
            "status": status,
        })
    return metrics


def run_profiler() -> None:
    UI.clear()
    UI.banner(
        "MODUL 5: ADVANCED DATA PROFILER (MEDICAL CHECK-UP)",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 5: Data Profiler",
    )

    path = resolve_input_file("Masukkan file untuk di-profiling (nama / path / Drag & Drop, 'b' batal)")
    if not path:
        return
    if not os.path.exists(path):
        UI.err(f"File tidak ditemukan: {path}")
        UI.pause()
        return

    # FIX: Gunakan load_all_sheets_raw agar spasi ekstra benar-benar terdeteksi!
    sheets = load_all_sheets_raw(path)
    if not sheets:
        UI.pause()
        return

    for sname, (headers, rows_data) in sheets.items():
        UI.section(f"LAPORAN MEDICAL CHECK-UP — SHEET: [{sname}]")
        UI.info(f"Total Baris Data: {len(rows_data):,} | Total Kolom: {len(headers)}")
        metrics = profile_sheet_metrics(headers, rows_data)
        table_rows = [
            [
                str(m["col_idx"] + 1),
                m["col_name"],
                f"{m['completeness']:.1f}%",
                f"{m['empty']:,}",
                f"{m['unique']:,}",
                m["status"],
            ]
            for m in metrics
        ]
        UI.table(["No", "Nama Kolom", "Terisi", "Kosong", "Unik", "Status / Anomali"], table_rows, max_col_width=24)

    UI.pause()


# =============================================================================
# MODUL 6: DATA SEARCHER & DETAIL FINDER
# =============================================================================
def run_searcher() -> None:
    UI.clear()
    UI.banner(
        "MODUL 6: DATA SEARCHER & DETAIL FINDER",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 6: Data Searcher",
    )

    path = resolve_input_file("Masukkan file yang akan dicari (nama / path / Drag & Drop, 'b' batal)")
    if not path:
        return
    if not os.path.exists(path):
        UI.err(f"File tidak ditemukan: {path}")
        UI.pause()
        return

    sheets = load_all_sheets_data(path)
    if not sheets:
        UI.pause()
        return

    target_sheet = select_sheet_interactive(sheets, "pencarian")
    if not target_sheet:
        return

    headers, rows_data = sheets[target_sheet]

    while True:
        UI.clear()
        UI.banner(
            f"MODUL 6: PENCARIAN DATA — SHEET: {target_sheet}",
            f"Total Data: {len(rows_data):,} baris | {len(headers)} kolom",
            f"Workstation {UI.SEP_ARROW} Modul 6 {UI.SEP_ARROW} {target_sheet}",
        )
        UI.menu_item("1", "General Search", "Cari kata kunci di semua kolom")
        UI.menu_item("2", "Targeted Search", "Cari pada 1 kolom spesifik")
        UI.menu_item("0", "Kembali ke Menu Utama", accent=UI.GRAY)

        mode = UI.ask("Pilih mode pencarian (0-2)")
        if mode in ("0", "b", ""):
            break
        if mode not in ("1", "2"):
            UI.warn("Pilihan tidak valid.")
            UI.pause()
            continue

        target_col_idx: Optional[int] = None
        if mode == "2":
            show_columns_reference(headers, target_sheet)
            col_pil = UI.ask("Nomor atau Nama Kolom target ('b' batal)")
            if col_pil.lower() == "b":
                continue
            target_col_idx = resolve_column_index(col_pil, headers)
            if target_col_idx is None:
                UI.err("Kolom tidak ditemukan.")
                UI.pause()
                continue

        while True:
            scope_lbl = f"Kolom [{headers[target_col_idx]}]" if target_col_idx is not None else "Semua Kolom"
            keyword = UI.ask(f"Kata kunci di {scope_lbl} (ketik 'back' untuk ganti mode)")
            if not keyword or keyword.lower() == "back":
                break

            kw_low = keyword.lower()
            found_results: List[Tuple[int, List[str]]] = []
            for row_idx, row in enumerate(rows_data, start=1):
                if target_col_idx is not None:
                    if kw_low in get_cell(row, target_col_idx).lower():
                        found_results.append((row_idx, row))
                else:
                    if any(kw_low in str(cell).lower() for cell in row):
                        found_results.append((row_idx, row))

            UI.section(f"HASIL PENCARIAN: '{keyword}' ({len(found_results):,} cocok)")
            if not found_results:
                UI.warn("Tidak ada data yang cocok ditemukan.")
            else:
                display_limit = 50
                for r_idx, row in found_results[:display_limit]:
                    print(f"\n  {UI.BOLD}{UI.CYAN}Baris ke-{r_idx}{UI.RESET}")
                    for c_idx, val in enumerate(row):
                        col_name = headers[c_idx] if c_idx < len(headers) else f"Kolom_{c_idx + 1}"
                        if str(val).strip():
                            print(f"    {UI.GRAY}{col_name.ljust(22)} :{UI.RESET} {val}")
                if len(found_results) > display_limit:
                    UI.warn(f"Menampilkan {display_limit} hasil pertama dari total {len(found_results):,} baris cocok.")


# =============================================================================
# MODUL 7: WHITESPACE SANITIZER
# =============================================================================
def run_sanitizer() -> None:
    UI.clear()
    UI.banner(
        "MODUL 7: WHITESPACE SANITIZER & SPASI CLEANER",
        COPYRIGHT_TEXT,
        f"Workstation {UI.SEP_ARROW} Modul 7: Whitespace Sanitizer",
    )

    path = resolve_input_file("Masukkan file yang akan dibersihkan (nama / path / Drag & Drop, 'b' batal)")
    if not path:
        return
    if not os.path.exists(path):
        UI.err(f"File tidak ditemukan: {path}")
        UI.pause()
        return

    # FIX: load_all_sheets_raw kini mempertahankan spasi mentah di Excel MAUPUN CSV/TXT!
    sheets = load_all_sheets_raw(path)
    if not sheets:
        UI.pause()
        return

    dir_path = os.path.dirname(os.path.abspath(path))
    timestamp_str = get_unique_timestamp()

    for sname, (headers, rows_data) in sheets.items():
        UI.section(f"ANALISIS SPASI TERSEMBUNYI — SHEET: [{sname}] ({len(rows_data):,} baris)")
        dirty_cols: List[Tuple[int, str, int]] = []
        table_rows: List[List[str]] = []

        for col_idx, col_name in enumerate(headers):
            dirty_cnt = sum(
                1 for r in rows_data
                if (raw := get_cell(r, col_idx, strip_val=False)) != raw.strip()
            )
            if dirty_cnt > 0:
                dirty_cols.append((col_idx, col_name, dirty_cnt))
                status = f"{UI.YELLOW}{dirty_cnt:,} baris kotor{UI.RESET}"
            else:
                status = f"{UI.GREEN}Bersih{UI.RESET}"
            table_rows.append([str(col_idx + 1), col_name, status])

        UI.table(["No", "Nama Kolom", "Status Spasi Kiri/Kanan"], table_rows, max_col_width=32)

        if not dirty_cols:
            UI.ok(f"Sheet [{sname}] sudah bersih dari spasi sampah!")
            continue

        UI.menu_item("1", "Global Strip", "Bersihkan semua kolom kotor sekaligus")
        UI.menu_item("2", "Pilih Kolom", "Bersihkan kolom tertentu saja")
        UI.menu_item("0", "Lewati Sheet Ini", accent=UI.GRAY)
        opt = UI.ask("Pilih opsi pembersihan (0-2)", default="1")
        if opt in ("0", "b"):
            continue

        target_indices: List[int] = []
        if opt == "1":
            target_indices = [c[0] for c in dirty_cols]
        elif opt == "2":
            cols_in = UI.ask("Nomor / Nama kolom yang dibersihkan (pisah koma)")
            target_indices, invalid = resolve_multi_columns(cols_in, headers)
            if invalid:
                UI.warn(f"Kolom tidak dikenali: {', '.join(invalid)}")

        if not target_indices:
            UI.warn("Tidak ada kolom valid yang dipilih.")
            continue

        fmt = select_output_format(default="1", allow_cancel=True)
        if not fmt:
            continue

        default_out = f"data_bersih_{timestamp_str}"
        out_in = UI.ask("Nama file output bersih", default=default_out)
        nama_out = out_in if out_in == default_out else f"{out_in}_{timestamp_str}"

        cleaned_rows: List[List[str]] = []
        for r in rows_data:
            new_row = list(r)
            for c_idx in target_indices:
                if c_idx < len(new_row) and new_row[c_idx]:
                    new_row[c_idx] = str(new_row[c_idx]).strip()
            cleaned_rows.append(new_row)

        saved = export_tabular_data(os.path.join(dir_path, nama_out), fmt, headers, cleaned_rows, sheet_title=sname)
        if saved:
            UI.ok(f"File bersih disimpan di: {saved}")

    UI.pause()


# =============================================================================
# MODUL 8 & 9: CONFIG MASTER HELPER (FIXED-WIDTH TEMPLATES)
# =============================================================================
def load_master_config(config_path: str = CONFIG_MASTER_FILENAME) -> Dict[str, Dict[str, Any]]:
    """Membaca template fixed-width dari config_master.xlsx dan mengurutkan kolom berdasarkan 'Urutan'."""
    if not require_openpyxl("Master Config Fixed-Width (config_master.xlsx)"):
        return {}

    config_path = clean_path(config_path)
    if not os.path.exists(config_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Master_Group"
        ws.append(["Group_ID", "Nama_Group", "Keterangan_Dokumen", "Urutan", "Nama_Kolom_Baru", "Length"])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 1, "NO_REK", 10])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 2, "KODE_TX", 3])
        ws.append(["LOG_TX_01", "Log Transaksi Core Banking", "Contoh template fixed-width transaksi harian", 3, "NOMINAL", 15])
        save_file_safely(lambda p: wb.save(p), config_path)

    groups_data: Dict[str, Dict[str, Any]] = {}
    try:
        wb = openpyxl.load_workbook(config_path, data_only=True)
        try:
            ws = wb.active
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                g_id = str(row[0]).strip()
                g_name = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                g_desc = str(row[2]).strip() if len(row) > 2 and row[2] else ""
                try:
                    seq = int(row[3]) if len(row) > 3 and row[3] is not None else 1
                except ValueError:
                    seq = 1
                col_name = str(row[4]).strip() if len(row) > 4 and row[4] else ""
                try:
                    length_val = int(row[5]) if len(row) > 5 and row[5] is not None else 0
                except ValueError:
                    length_val = 0

                if g_id not in groups_data:
                    groups_data[g_id] = {
                        "nama_group": g_name,
                        "keterangan": g_desc,
                        "kolom_rules": [],
                    }
                if col_name and length_val > 0:
                    groups_data[g_id]["kolom_rules"].append({
                        "urutan": seq,
                        "kolom": col_name,
                        "length": length_val,
                    })
        finally:
            wb.close()

        # FIX: Pastikan urutan kolom selalu terurut sesuai kolom 'Urutan'
        for g_info in groups_data.values():
            g_info["kolom_rules"].sort(key=lambda r: r["urutan"])
    except Exception as e:
        UI.err(f"Gagal membaca master config: {e}")

    return groups_data


def save_master_config_to_excel(groups_data: Dict[str, Dict[str, Any]], config_path: str = CONFIG_MASTER_FILENAME) -> bool:
    if not require_openpyxl("Menyimpan Master Config"):
        return False

    def _save(p: str) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Master_Group"
        ws.append(["Group_ID", "Nama_Group", "Keterangan_Dokumen", "Urutan", "Nama_Kolom_Baru", "Length"])
        for g_id, g_info in groups_data.items():
            for idx, col_rule in enumerate(g_info["kolom_rules"], 1):
                ws.append([
                    g_id,
                    g_info["nama_group"],
                    g_info["keterangan"],
                    col_rule.get("urutan", idx),
                    col_rule["kolom"],
                    col_rule["length"],
                ])
        wb.save(p)

    return save_file_safely(_save, config_path)


def select_group_template(groups_data: Dict[str, Dict[str, Any]], action_label: str) -> Optional[str]:
    if not groups_data:
        UI.warn("Belum ada Group Template. Buat terlebih dahulu melalui Modul 8 -> Menu [4].")
        UI.pause()
        return None

    UI.section(f"PILIH GROUP TEMPLATE ({action_label})")
    g_keys = list(groups_data.keys())
    rows = []
    for idx, g_id in enumerate(g_keys, 1):
        g_info = groups_data[g_id]
        total_len = sum(c["length"] for c in g_info["kolom_rules"])
        rows.append([str(idx), g_id, g_info["nama_group"], str(len(g_info["kolom_rules"])), f"{total_len} char"])
    UI.table(["No", "Group ID", "Nama Group", "Kolom", "Total Panjang"], rows, max_col_width=28)

    g_pil = UI.ask("Pilih nomor Group atau ketik Group ID ('0' batal)")
    if not g_pil or g_pil in ("0", "b", "B"):
        return None

    if g_pil.isdigit():
        idx = int(g_pil) - 1
        if 0 <= idx < len(g_keys):
            return g_keys[idx]
    else:
        exact = [k for k in g_keys if k.lower() == g_pil.lower()]
        if exact:
            return exact[0]
        partial = [k for k in g_keys if g_pil.lower() in k.lower()]
        if len(partial) == 1:
            return partial[0]

    UI.err(f"Group '{g_pil}' tidak ditemukan atau ambigu.")
    UI.pause()
    return None


def show_all_groups(groups_data: Dict[str, Dict[str, Any]], keyword: Optional[str] = None) -> None:
    matched = []
    for g_id, g_info in groups_data.items():
        if not keyword or (
            keyword in g_id.lower()
            or keyword in g_info["nama_group"].lower()
            or keyword in g_info["keterangan"].lower()
        ):
            matched.append((g_id, g_info))

    if not matched:
        UI.warn("Tidak ada Group Template yang cocok.")
        return

    for g_id, g_info in matched:
        total_len = sum(c["length"] for c in g_info["kolom_rules"])
        UI.section(f"[{g_id}] {g_info['nama_group']} ({len(g_info['kolom_rules'])} kolom | {total_len} char)")
        if g_info["keterangan"]:
            UI.info(f"Keterangan: {g_info['keterangan']}")
        rows = [[str(r["urutan"]), r["kolom"], f"{r['length']} char"] for r in g_info["kolom_rules"]]
        UI.table(["Urutan", "Nama Kolom", "Panjang (Length)"], rows, max_col_width=32)


def slice_fixed_width_line(raw_text: str, rules: List[Dict[str, Any]]) -> List[str]:
    """Memotong string fixed-width sesuai panjang karakter tiap rule tanpa menghilangkan offset spasi."""
    fragments: List[str] = []
    pos = 0
    for rule in rules:
        length = rule["length"]
        fragments.append(raw_text[pos: pos + length])
        pos += length
    return fragments


def build_fixed_width_line(row: List[str], rules: List[Dict[str, Any]], mapped_col_indices: List[Optional[int]]) -> str:
    """Menggabungkan kolom menjadi 1 string fixed-width dengan right-padding spasi / truncate."""
    parts: List[str] = []
    for rule_idx, rule in enumerate(rules):
        req_len = rule["length"]
        c_idx = mapped_col_indices[rule_idx] if rule_idx < len(mapped_col_indices) else None
        val = get_cell(row, c_idx, strip_val=True) if c_idx is not None else ""
        if len(val) > req_len:
            val = val[:req_len]
        else:
            val = val.ljust(req_len, " ")
        parts.append(val)
    return "".join(parts)


# =============================================================================
# MODUL 8: ADVANCED FIXED-WIDTH TEXT SPLITTER (MID-FUNCTION)
# =============================================================================
def run_advanced_splitter() -> None:
    if not require_openpyxl("Modul 8 (Master Config Excel)"):
        UI.pause()
        return

    while True:
        UI.clear()
        groups_data = load_master_config()
        UI.banner(
            "MODUL 8: ADVANCED FIXED-WIDTH TEXT SPLITTER (MID)",
            f"Config: {CONFIG_MASTER_FILENAME} | Template Tersedia: {len(groups_data)}",
            f"Workstation {UI.SEP_ARROW} Modul 8: Fixed-Width Splitter",
        )
        UI.menu_item("1", "Jalankan Pemotongan Teks", "Pilih Group Template & potong string fixed-width")
        UI.menu_item("2", "Cari & Filter Template", "Cari berdasarkan ID / Nama / Deskripsi")
        UI.menu_item("3", "Lihat Semua Template", "Tampilkan seluruh daftar & rincian panjang kolom")
        UI.menu_item("4", "Tambah Template Baru", "Buat Group Template secara interaktif")
        UI.menu_item("5", "Edit Template (CLI)", "Ubah nama, deskripsi, atau aturan kolom")
        UI.menu_item("6", "Hapus Template", "Hapus Group Template dari master config")
        UI.menu_item("7", "Buka Config di Excel", "Edit langsung file config_master.xlsx")
        UI.menu_item("0", "Kembali ke Menu Utama", accent=UI.GRAY)

        pil = UI.ask("Pilih menu (0-7)")
        if pil in ("0", "b", ""):
            break

        if pil == "1":
            selected_gid = select_group_template(groups_data, "PEMOTONGAN / MID")
            if not selected_gid:
                continue
            selected_group = groups_data[selected_gid]

            input_filename = resolve_input_file("Masukkan file sumber data teks panjang ('b' batal)")
            if not input_filename or not os.path.exists(input_filename):
                if input_filename:
                    UI.err("File sumber tidak ditemukan.")
                    UI.pause()
                continue

            ext = os.path.splitext(input_filename)[1].lower()
            is_plain_text = ext not in (".xlsx", ".xlsm")
            single_col_raw = False
            if is_plain_text:
                single_col_raw = UI.ask_yes_no(
                    "Baca tiap baris sebagai 1 string fixed-width utuh (tanpa pecah koma/tab)?",
                    default=True,
                )

            # FIX: Pertahankan spasi awal/akhir agar posisi pemotongan MID tidak bergeser!
            all_sheets = load_all_sheets_raw(input_filename, single_column_raw=single_col_raw)
            if not all_sheets:
                UI.pause()
                continue

            target_sheet = select_sheet_interactive(all_sheets, "sumber")
            if not target_sheet:
                continue
            headers, rows_data = all_sheets[target_sheet]

            if len(headers) == 1:
                src_col_idx = 0
                UI.info(f"Otomatis memilih kolom sumber: [{headers[0]}]")
            else:
                show_columns_reference(headers, target_sheet)
                c_in = UI.ask("Pilih Nomor / Nama Kolom teks panjang yang akan dipotong")
                src_col_idx = resolve_column_index(c_in, headers)
                if src_col_idx is None:
                    UI.err("Kolom sumber tidak valid.")
                    UI.pause()
                    continue

            include_orig = UI.ask_yes_no("Sertakan semua kolom asli di file output?", default=False)
            include_hdr = UI.ask_yes_no("Masukkan baris header (nama kolom)?", default=True)
            trim_parts = UI.ask_yes_no("Rapikan spasi kiri/kanan pada hasil potongan tiap kolom?", default=False)

            out_fmt = select_output_format(default="1", allow_cancel=True)
            if not out_fmt:
                continue

            rules = selected_group["kolom_rules"]
            split_headers = [r["kolom"] for r in rules]
            new_headers = (headers + split_headers) if include_orig else split_headers

            processed_rows: List[List[str]] = []
            for row in rows_data:
                raw_text = get_cell(row, src_col_idx, strip_val=False)
                fragments = slice_fixed_width_line(raw_text, rules)
                if trim_parts:
                    fragments = [f.strip() for f in fragments]
                processed_rows.append((list(row) + fragments) if include_orig else fragments)

            dir_path = os.path.dirname(os.path.abspath(input_filename))
            timestamp_str = get_unique_timestamp()
            base_name = os.path.splitext(os.path.basename(input_filename))[0]
            default_out = f"{base_name}_{selected_gid}_split_{timestamp_str}"
            out_in = UI.ask("Nama file output", default=default_out)
            out_base = out_in if out_in == default_out else f"{out_in}_{timestamp_str}"

            saved = export_tabular_data(
                os.path.join(dir_path, out_base),
                out_fmt,
                new_headers,
                processed_rows,
                sheet_title=selected_gid,
                include_header=include_hdr,
            )
            if saved:
                UI.ok(f"Berhasil memecah {len(processed_rows):,} baris -> {saved}")
            UI.pause()

        elif pil == "2":
            kw = UI.ask("Kata kunci pencarian (ID / Nama / Deskripsi)").lower()
            if kw:
                show_all_groups(groups_data, keyword=kw)
            UI.pause()

        elif pil == "3":
            show_all_groups(groups_data)
            UI.pause()

        elif pil == "4":
            UI.section("TAMBAH GROUP TEMPLATE BARU")
            while True:
                g_id = UI.ask("ID Group Unik (contoh: LOG_ATM_02; 'b' batal)").upper()
                if g_id == "B" or not g_id:
                    g_id = ""
                    break
                if g_id in groups_data:
                    UI.warn(f"Group ID [{g_id}] sudah ada! Gunakan ID lain.")
                    continue
                break
            if not g_id:
                continue

            g_name = UI.ask("Nama Group / Dokumen", default=g_id)
            g_desc = UI.ask("Keterangan singkat", default="")
            kolom_rules: List[Dict[str, Any]] = []
            seq = 1
            UI.info("Masukkan aturan kolom secara berurutan. Ketik 'done' jika selesai.")
            while True:
                col_name = UI.ask(f"Kolom ke-{seq} — Nama Kolom (ketik 'done' selesai)")
                if col_name.lower() == "done":
                    if not kolom_rules:
                        UI.warn("Minimal harus ada 1 aturan kolom!")
                        continue
                    break
                if not col_name:
                    continue
                len_str = UI.ask(f"Kolom ke-{seq} [{col_name}] — Panjang Karakter (Length)")
                if not len_str.isdigit() or int(len_str) <= 0:
                    UI.err("Panjang karakter harus berupa angka bulat positif!")
                    continue
                kolom_rules.append({"urutan": seq, "kolom": col_name, "length": int(len_str)})
                UI.ok(f"Ditambahkan: [{seq}] {col_name} ({len_str} char)")
                seq += 1

            groups_data[g_id] = {"nama_group": g_name, "keterangan": g_desc, "kolom_rules": kolom_rules}
            if save_master_config_to_excel(groups_data):
                UI.ok(f"Group Template [{g_id}] disimpan ke {CONFIG_MASTER_FILENAME}!")
            UI.pause()

        elif pil == "5":
            target_id = select_group_template(groups_data, "EDIT TEMPLATE")
            if not target_id:
                continue
            cur = groups_data[target_id]
            new_name = UI.ask("Nama Group baru", default=cur["nama_group"])
            new_desc = UI.ask("Keterangan baru", default=cur["keterangan"])
            new_rules = cur["kolom_rules"]
            if UI.ask_yes_no("Buat ulang seluruh aturan kolom?", default=False):
                new_rules = []
                seq = 1
                while True:
                    cn = UI.ask(f"Kolom ke-{seq} (ketik 'done' selesai)")
                    if cn.lower() == "done":
                        break
                    ls = UI.ask(f"Panjang karakter [{cn}]")
                    if ls.isdigit() and int(ls) > 0:
                        new_rules.append({"urutan": seq, "kolom": cn, "length": int(ls)})
                        seq += 1
                    else:
                        UI.warn("Panjang tidak valid, dilewati.")
            if new_rules:
                groups_data[target_id] = {"nama_group": new_name, "keterangan": new_desc, "kolom_rules": new_rules}
                if save_master_config_to_excel(groups_data):
                    UI.ok(f"Template [{target_id}] berhasil diperbarui!")
            else:
                UI.warn("Aturan kolom kosong, perubahan dibatalkan.")
            UI.pause()

        elif pil == "6":
            target_id = select_group_template(groups_data, "HAPUS TEMPLATE")
            if not target_id:
                continue
            if UI.ask_yes_no(f"Yakin menghapus Group [{target_id}] secara permanen?", default=False):
                del groups_data[target_id]
                if save_master_config_to_excel(groups_data):
                    UI.ok(f"Group [{target_id}] berhasil dihapus.")
            UI.pause()

        elif pil == "7":
            abs_cfg = os.path.abspath(CONFIG_MASTER_FILENAME)
            UI.info(f"Membuka file config: {abs_cfg}")
            try:
                if os.name == "nt":
                    os.startfile(abs_cfg)
                elif sys.platform == "darwin":
                    os.system(f'open "{abs_cfg}"')
                else:
                    os.system(f'xdg-open "{abs_cfg}"')
                UI.ok("Perintah buka file dikirim ke sistem operasi.")
            except Exception as e:
                UI.warn(f"Tidak dapat membuka otomatis ({e}). Silakan buka manual.")
            UI.pause()


# =============================================================================
# MODUL 9: ADVANCED FIXED-WIDTH TEXT BUILDER (CONCAT & PADDING)
# =============================================================================
def run_advanced_builder() -> None:
    if not require_openpyxl("Modul 9 (Master Config Excel)"):
        UI.pause()
        return

    while True:
        UI.clear()
        groups_data = load_master_config()
        UI.banner(
            "MODUL 9: ADVANCED FIXED-WIDTH TEXT BUILDER (CONCAT)",
            f"Config: {CONFIG_MASTER_FILENAME} | Template Tersedia: {len(groups_data)}",
            f"Workstation {UI.SEP_ARROW} Modul 9: Fixed-Width Builder",
        )
        UI.menu_item("1", "Jalankan Builder (Concat)", "Gabung & padding kolom menjadi string fixed-width")
        UI.menu_item("2", "Cari & Filter Template", "Cari Group Template berdasarkan ID / Nama / Deskripsi")
        UI.menu_item("3", "Lihat Semua Template", "Tampilkan seluruh daftar & rincian panjang kolom")
        UI.menu_item("0", "Kembali ke Menu Utama", accent=UI.GRAY)

        pil = UI.ask("Pilih menu (0-3)")
        if pil in ("0", "b", ""):
            break

        if pil == "1":
            selected_gid = select_group_template(groups_data, "PENGGABUNGAN / CONCAT")
            if not selected_gid:
                continue
            selected_group = groups_data[selected_gid]
            rules = selected_group["kolom_rules"]

            input_filename = resolve_input_file("Masukkan file sumber data mentah ('b' batal)")
            if not input_filename or not os.path.exists(input_filename):
                if input_filename:
                    UI.err("File sumber tidak ditemukan.")
                    UI.pause()
                continue

            all_sheets = load_all_sheets_data(input_filename)
            if not all_sheets:
                UI.pause()
                continue

            target_sheet = select_sheet_interactive(all_sheets, "sumber")
            if not target_sheet:
                continue
            headers, rows_data = all_sheets[target_sheet]
            show_columns_reference(headers, target_sheet)

            UI.section(f"TARGET KOLOM TEMPLATE [{selected_gid}] ({len(rules)} kolom)")
            rule_rows = [[str(r["urutan"]), r["kolom"], f"{r['length']} char"] for r in rules]
            UI.table(["Urutan", "Field Target", "Panjang Wajib"], rule_rows, max_col_width=32)

            UI.section("METODE PEMETAAN KOLOM SUMBER")
            UI.menu_item("1", "Manual Satu per Satu", "Pilih kolom sumber untuk tiap field target")
            UI.menu_item("2", "Input Daftar Koma", "Contoh: 2, 3, 4 (gunakan '-' untuk kosong/spasi)")
            UI.menu_item("3", "Skip / Anulir Kolom", "Gunakan sisa kolom secara otomatis")
            UI.menu_item("4", "Otomatis Sesuai Urutan", "Urutan kolom 1..N sesuai file sumber")
            map_mode = UI.ask("Pilih metode pemetaan (1-4)", default="4")

            mapped_col_indices: List[Optional[int]] = []

            if map_mode == "1":
                for r in rules:
                    while True:
                        c_in = UI.ask(f"Kolom sumber untuk [{r['kolom']}] (ketik '-' untuk kosong/spasi)")
                        if c_in == "-":
                            mapped_col_indices.append(None)
                            break
                        ci = resolve_column_index(c_in, headers)
                        if ci is not None:
                            mapped_col_indices.append(ci)
                            break
                        UI.warn("Kolom tidak valid. Coba lagi.")

            elif map_mode == "2":
                comma_in = UI.ask(f"Masukkan {len(rules)} nomor/nama kolom (pisah koma, '-' = kosong)")
                parts = [p.strip() for p in comma_in.split(",") if p.strip()]
                for p in parts[:len(rules)]:
                    if p == "-":
                        mapped_col_indices.append(None)
                    else:
                        mapped_col_indices.append(resolve_column_index(p, headers))

            elif map_mode == "3":
                skip_in = UI.ask("Nomor kolom yang DI-SKIP (pisah koma)")
                skip_set = {int(p.strip()) - 1 for p in skip_in.split(",") if p.strip().isdigit()}
                active_indices = [i for i in range(len(headers)) if i not in skip_set]
                mapped_col_indices = [i for i in active_indices[:len(rules)]]

            else:
                mapped_col_indices = [i for i in range(min(len(headers), len(rules)))]

            # FIX: Jangan diam-diam mengisi slot kurang dengan kolom 0! Isi spasi kosong (None) + beri peringatan.
            if len(mapped_col_indices) < len(rules):
                missing_cnt = len(rules) - len(mapped_col_indices)
                UI.warn(f"Jumlah kolom sumber kurang {missing_cnt} field dari template; field sisa akan diisi spasi kosong.")
                mapped_col_indices.extend([None] * missing_cnt)

            include_orig = UI.ask_yes_no("Sertakan semua kolom asli di file output?", default=False)
            include_hdr = UI.ask_yes_no("Masukkan baris header (nama kolom)?", default=True)
            out_fmt = select_output_format(default="2", allow_cancel=True)
            if not out_fmt:
                continue

            final_headers = (headers + [f"{selected_gid}_FIXED_STR"]) if include_orig else [f"{selected_gid}_FIXED_STR"]
            processed_rows: List[List[str]] = []
            for row in rows_data:
                fixed_str = build_fixed_width_line(row, rules, mapped_col_indices)
                processed_rows.append((list(row) + [fixed_str]) if include_orig else [fixed_str])

            dir_path = os.path.dirname(os.path.abspath(input_filename))
            timestamp_str = get_unique_timestamp()
            base_name = os.path.splitext(os.path.basename(input_filename))[0]
            default_out = f"{base_name}_{selected_gid}_concat_{timestamp_str}"
            out_in = UI.ask("Nama file output", default=default_out)
            out_base = out_in if out_in == default_out else f"{out_in}_{timestamp_str}"
            total_target_len = sum(r["length"] for r in rules)

            saved = export_tabular_data(
                os.path.join(dir_path, out_base),
                out_fmt,
                final_headers,
                processed_rows,
                sheet_title=selected_gid,
                include_header=include_hdr,
                raw_single_col_txt=not include_orig,
            )
            if saved:
                UI.ok(f"Berhasil membangun {len(processed_rows):,} baris ({total_target_len} char/baris) -> {saved}")
            UI.pause()

        elif pil == "2":
            kw = UI.ask("Kata kunci pencarian (ID / Nama / Deskripsi)").lower()
            if kw:
                show_all_groups(groups_data, keyword=kw)
            UI.pause()

        elif pil == "3":
            show_all_groups(groups_data)
            UI.pause()


# =============================================================================
# MODUL 10: UNIVERSAL FILE LOCKER & UNLOCKER (PBKDF2 + FERNET AES)
# =============================================================================
def generate_key_from_password(password: str, salt: bytes) -> bytes:
    """Menurunkan kunci Fernet 32-byte dari password menggunakan PBKDF2-HMAC-SHA256 (100.000 iterasi)."""
    kdf = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 100000)
    return base64.urlsafe_b64encode(kdf)


def _atomic_write_bytes(target_path: str, payload: bytes) -> bool:
    """Menulis file secara atomic melalui file sementara agar file asli tidak rusak bila gagal di tengah proses."""
    target_abs = os.path.abspath(target_path)
    dir_name = os.path.dirname(target_abs)
    tmp_path: Optional[str] = None

    def _do_atomic(dest: str) -> None:
        nonlocal tmp_path
        fd, tmp_path = tempfile.mkstemp(prefix=".dpw_tmp_", dir=dir_name)
        try:
            with os.fdopen(fd, "wb") as tmp_f:
                tmp_f.write(payload)
                tmp_f.flush()
                os.fsync(tmp_f.fileno())
            os.replace(tmp_path, dest)
            tmp_path = None
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass

    return save_file_safely(_do_atomic, target_abs)


def encrypt_file_module(file_path: str, password: str) -> bool:
    """Mengenkripsi file dengan magic header anti-double-encrypt dan penulisan atomic."""
    if not require_cryptography():
        return False
    if not os.path.exists(file_path):
        UI.err(f"File '{file_path}' tidak ditemukan!")
        return False
    if not password:
        UI.err("Sandi enkripsi tidak boleh kosong!")
        return False

    try:
        with open(file_path, "rb") as f:
            original_data = f.read()

        if original_data.startswith(LOCK_MAGIC_HEADER):
            UI.warn("File ini terdeteksi SUDAH terenkripsi oleh Workstation (mencegah double-encryption)!")
            return False

        salt = os.urandom(16)
        key = generate_key_from_password(password, salt)
        encrypted_data = Fernet(key).encrypt(original_data)
        payload = LOCK_MAGIC_HEADER + salt + encrypted_data

        if _atomic_write_bytes(file_path, payload):
            UI.ok(f"File berhasil dikunci/dienkripsi secara aman: {os.path.basename(file_path)}")
            return True
        return False
    except Exception as e:
        UI.err(f"Terjadi kesalahan saat enkripsi: {e}")
        return False


def decrypt_file_module(file_path: str, password: str) -> bool:
    """
    Membuka file terenkripsi secara atomic.
    Mendukung format baru (dengan header DPWLOCK1) MAUPUN format lama (tanpa header).
    """
    if not require_cryptography():
        return False
    if not os.path.exists(file_path):
        UI.err(f"File '{file_path}' tidak ditemukan!")
        return False
    if not password:
        UI.err("Sandi pembuka tidak boleh kosong!")
        return False

    try:
        with open(file_path, "rb") as f:
            payload = f.read()

        if payload.startswith(LOCK_MAGIC_HEADER):
            body = payload[len(LOCK_MAGIC_HEADER):]
        else:
            body = payload  # Backward compatibility untuk file terenkripsi versi v1

        if len(body) < 16:
            UI.err("File bukan file terenkripsi yang valid atau sudah rusak.")
            return False

        salt = body[:16]
        encrypted_data = body[16:]
        key = generate_key_from_password(password, salt)
        decrypted_data = Fernet(key).decrypt(encrypted_data)

        if _atomic_write_bytes(file_path, decrypted_data):
            UI.ok(f"File berhasil didekripsi dan dipulihkan: {os.path.basename(file_path)}")
            return True
        return False
    except InvalidToken:
        UI.err("Sandi salah atau file bukan hasil enkripsi yang valid!")
        return False
    except Exception as e:
        UI.err(f"Terjadi kesalahan saat dekripsi: {e}")
        return False


def run_file_locker() -> None:
    if not require_cryptography():
        UI.pause()
        return

    while True:
        UI.clear()
        UI.banner(
            "MODUL 10: UNIVERSAL FILE LOCKER & UNLOCKER (AES)",
            "PBKDF2-HMAC-SHA256 (100k) + Fernet AES + Atomic Write",
            f"Workstation {UI.SEP_ARROW} Modul 10: File Locker",
        )
        UI.menu_item("1", "Enkripsi File", "Kunci file apa saja dengan sandi & anti double-encrypt")
        UI.menu_item("2", "Dekripsi File", "Buka kunci file terenkripsi (v1 & v2 kompatibel)")
        UI.menu_item("0", "Kembali ke Menu Utama", accent=UI.GRAY)

        choice = UI.ask("Pilih menu (0-2)")
        if choice in ("0", "b", ""):
            break

        if choice == "1":
            path = resolve_input_file("Masukkan path file yang akan dikunci ('b' batal)")
            if not path:
                continue
            if not os.path.exists(path):
                UI.err("File tidak ditemukan.")
                UI.pause()
                continue
            password = getpass.getpass("  > Masukkan Sandi Enkripsi   : ")
            if not password:
                UI.err("Sandi tidak boleh kosong!")
                UI.pause()
                continue
            confirm = getpass.getpass("  > Konfirmasi Sandi Enkripsi : ")
            if password != confirm:
                UI.err("Sandi tidak cocok! Proses dibatalkan.")
                UI.pause()
                continue
            encrypt_file_module(path, password)
            UI.pause()

        elif choice == "2":
            path = resolve_input_file("Masukkan path file yang akan dibuka ('b' batal)")
            if not path:
                continue
            if not os.path.exists(path):
                UI.err("File tidak ditemukan.")
                UI.pause()
                continue
            password = getpass.getpass("  > Masukkan Sandi Pembuka    : ")
            decrypt_file_module(path, password)
            UI.pause()
        else:
            UI.warn("Pilihan tidak valid.")
            UI.pause()


# =============================================================================
# MENU UTAMA WORKSTATION
# =============================================================================
def _status_badge(ok: bool, label: str) -> str:
    return f"{UI.GREEN}{label}: OK{UI.RESET}" if ok else f"{UI.YELLOW}{label}: Belum Terpasang{UI.RESET}"


def main() -> None:
    module_map: Dict[str, Callable[[], None]] = {
        "1": run_splitter,
        "2": run_merger,
        "3": run_validator,
        "4": run_converter,
        "5": run_profiler,
        "6": run_searcher,
        "7": run_sanitizer,
        "8": run_advanced_splitter,
        "9": run_advanced_builder,
        "10": run_file_locker,
    }

    while True:
        UI.clear()
        UI.banner(f"{APP_NAME} ({APP_VERSION})", COPYRIGHT_TEXT)
        print(
            f"  {UI.GRAY}Status Modul:{UI.RESET} "
            f"{_status_badge(OPENPYXL_AVAILABLE, 'Excel (openpyxl)')}  "
            f"{UI.GRAY}|{UI.RESET}  "
            f"{_status_badge(CRYPTO_AVAILABLE, 'Enkripsi (cryptography)')}"
        )
        print(f"  {UI.GRAY}Folder Aktif:{UI.RESET} {os.getcwd()}")
        UI.rule()

        print(f"  {UI.BOLD}{UI.CYAN}OPERASI FILE & TABULAR{UI.RESET}")
        UI.menu_item("1", "File Splitter", "Pecah file besar menjadi beberapa bagian")
        UI.menu_item("2", "Data Merger", "Gabungkan banyak file / isi 1 folder penuh")
        UI.menu_item("3", "Data Validator", "Audit lintas sheet (Unique, Regex, IF-THEN, Enum)")
        UI.menu_item("4", "File Converter", "Konversi silang (.xlsx, .csv, .txt)")
        UI.menu_item("5", "Data Profiler", "Medical check-up (% terisi, unik, spasi ekstra)")
        UI.menu_item("6", "Data Searcher", "Cari data spesifik (General / Per Kolom)")
        UI.menu_item("7", "Whitespace Sanitizer", "Deteksi & bersihkan spasi sampah kiri/kanan")

        print(f"\n  {UI.BOLD}{UI.CYAN}FIXED-WIDTH & KEAMANAN{UI.RESET}")
        UI.menu_item("8", "Advanced Splitter", "Pecah string panjang per kolom (Fixed-Width / MID)")
        UI.menu_item("9", "Advanced Builder", "Gabung & padding kolom menjadi Fixed-Width (CONCAT)")
        UI.menu_item("10", "File Locker (AES)", "Enkripsi / Dekripsi file apa saja secara aman")

        print()
        UI.menu_item("0", "Keluar", "Tutup aplikasi workstation", accent=UI.RED)
        UI.rule()

        pil = UI.ask("Pilih modul (0-10)")
        if pil == "0":
            print()
            UI.ok(f"Terima kasih telah menggunakan {APP_NAME}. Sampai jumpa!")
            sys.exit(0)

        handler = module_map.get(pil)
        if handler:
            try:
                handler()
            except KeyboardInterrupt:
                print()
                UI.warn("Proses dibatalkan oleh pengguna (Ctrl+C). Kembali ke Menu Utama.")
                time.sleep(0.8)
        else:
            UI.warn("Pilihan tidak valid. Masukkan angka 0-10.")
            time.sleep(0.8)


def _run_cli_flags(argv: List[str]) -> Optional[int]:
    """Handle lightweight CLI flags (--version, --check, --help) before entering interactive UI."""
    if not argv:
        return None
    flag = argv[0].strip().lower()
    if flag in ("-v", "--version"):
        print(f"{APP_NAME} {APP_VERSION} ({COPYRIGHT_TEXT})")
        return 0
    if flag == "--check":
        print(f"{APP_NAME} {APP_VERSION}")
        print(f"Python       : {sys.version.split()[0]}")
        print(f"openpyxl     : {'OK' if OPENPYXL_AVAILABLE else 'MISSING'}")
        print(f"cryptography : {'OK' if CRYPTO_AVAILABLE else 'MISSING'}")
        return 0 if (OPENPYXL_AVAILABLE and CRYPTO_AVAILABLE) else 1
    if flag in ("-h", "--help"):
        print(f"{APP_NAME} {APP_VERSION}")
        print("Penggunaan:")
        print("  python data_workstation.py            Jalankan menu interaktif")
        print("  python data_workstation.py --version  Tampilkan versi aplikasi")
        print("  python data_workstation.py --check    Cek kelengkapan dependensi")
        return 0
    return None


if __name__ == "__main__":
    exit_code = _run_cli_flags(sys.argv[1:])
    if exit_code is not None:
        sys.exit(exit_code)
    try:
        main()
    except (KeyboardInterrupt, EOFError):
        print("\n")
        UI.warn("Program dihentikan oleh pengguna. Sampai jumpa!")
        sys.exit(0)
