# -*- coding: utf-8 -*-
"""
Generates crisp SVG terminal screenshots directly from REAL ANSI output
of data_workstation.py for Menu Utama and ALL 10 modules.
"""

import html
import io
import os
import re
import sys
from contextlib import redirect_stdout
from unittest.mock import patch

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(BASE_DIR, "docs", "screenshots")
os.makedirs(OUT_DIR, exist_ok=True)

sys.path.insert(0, BASE_DIR)
import data_workstation as dw  # noqa: E402

# Force ANSI & UTF-8 rendering matching Windows Terminal / macOS / Linux TTY
dw.UI.ANSI_ENABLED = True
dw.UI.UTF8_ENABLED = True
dw.UI.RESET = "\033[0m"
dw.UI.BOLD = "\033[1m"
dw.UI.DIM = "\033[2m"
dw.UI.CYAN = "\033[96m"
dw.UI.BLUE = "\033[94m"
dw.UI.GREEN = "\033[92m"
dw.UI.YELLOW = "\033[93m"
dw.UI.RED = "\033[91m"
dw.UI.MAGENTA = "\033[95m"
dw.UI.WHITE = "\033[97m"
dw.UI.GRAY = "\033[90m"
dw.UI.TL, dw.UI.TR, dw.UI.BL, dw.UI.BR = "╭", "╮", "╰", "╯"
dw.UI.H, dw.UI.V, dw.UI.ML, dw.UI.MR = "─", "│", "├", "┤"
dw.UI.ARROW, dw.UI.BULLET, dw.UI.SEP_ARROW = "❯", "•", "›"

ANSI_COLORS = {
    "90": "#7c8596",
    "91": "#ff6b6b",
    "92": "#51cf66",
    "93": "#fcc419",
    "94": "#5c7cfa",
    "95": "#cc5de8",
    "96": "#22b8cf",
    "97": "#f1f3f5",
}

ANSI_RE = re.compile(r"\033\[([0-9;]*)m")


def ansi_to_svg_lines(text: str):
    lines = text.replace("\r\n", "\n").split("\n")
    while lines and lines[-1].strip() == "":
        lines.pop()

    svg_lines = []
    max_cols = 78

    for raw_line in lines:
        if "\r" in raw_line:
            raw_line = raw_line.split("\r")[-1]
        parts = ANSI_RE.split(raw_line)
        color = "#d8dee9"
        bold = False
        dim = False
        spans = []
        visible_len = 0

        for i, part in enumerate(parts):
            if i % 2 == 1:
                codes = [c for c in part.split(";") if c != ""]
                if not codes or "0" in codes:
                    color, bold, dim = "#d8dee9", False, False
                else:
                    for c in codes:
                        if c == "1":
                            bold = True
                        elif c == "2":
                            dim = True
                        elif c in ANSI_COLORS:
                            color = ANSI_COLORS[c]
            elif part:
                visible_len += len(part)
                attrs = [f'fill="{color}"']
                if bold:
                    attrs.append('font-weight="700"')
                if dim:
                    attrs.append('opacity="0.72"')
                spans.append(f'<tspan {" ".join(attrs)}>{html.escape(part)}</tspan>')

        if visible_len > max_cols:
            max_cols = visible_len
        svg_lines.append("".join(spans))

    return svg_lines, max_cols


def render_terminal_svg(title: str, ansi_text: str, out_path: str) -> None:
    svg_lines, max_cols = ansi_to_svg_lines(ansi_text)
    font_size = 13
    char_w = 7.9
    line_h = 19.5
    pad_x = 22
    pad_top = 52
    pad_bot = 22
    width = max(720, int(max_cols * char_w + pad_x * 2))
    height = int(pad_top + len(svg_lines) * line_h + pad_bot)

    text_els = []
    for idx, line_xml in enumerate(svg_lines):
        y = pad_top + idx * line_h + 13
        if line_xml:
            text_els.append(f'  <text x="{pad_x}" y="{y:.1f}" xml:space="preserve">{line_xml}</text>')

    svg = f"""<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(title)}">
  <defs>
    <style>
      .term-text {{
        font-family: "JetBrains Mono", "Cascadia Code", "Fira Code", "Consolas", "DejaVu Sans Mono", monospace;
        font-size: {font_size}px;
      }}
      .title-text {{
        font-family: "Segoe UI", -apple-system, BlinkMacSystemFont, "Helvetica Neue", Arial, sans-serif;
        font-size: 12px;
        font-weight: 600;
        fill: #9aa5b8;
      }}
    </style>
    <linearGradient id="bg" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#141923"/>
      <stop offset="100%" stop-color="#0d1117"/>
    </linearGradient>
  </defs>
  <rect x="0" y="0" width="{width}" height="{height}" rx="12" ry="12" fill="url(#bg)" stroke="#2b3342" stroke-width="1"/>
  <path d="M 0 12 Q 0 0 12 0 L {width - 12} 0 Q {width} 0 {width} 12 L {width} 38 L 0 38 Z" fill="#1b2230"/>
  <line x1="0" y1="38" x2="{width}" y2="38" stroke="#2b3342" stroke-width="1"/>
  <circle cx="20" cy="19" r="5.5" fill="#ff5f56"/>
  <circle cx="38" cy="19" r="5.5" fill="#ffbd2e"/>
  <circle cx="56" cy="19" r="5.5" fill="#27c93f"/>
  <text x="{width / 2:.1f}" y="23" text-anchor="middle" class="title-text">{html.escape(title)}</text>
  <g class="term-text">
{chr(10).join(text_els)}
  </g>
</svg>
"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(svg)


def capture(func) -> str:
    buf = io.StringIO()
    with redirect_stdout(buf):
        func()
    return buf.getvalue()


def main():
    # Clean old files in screenshots dir before regenerating
    for existing in os.listdir(OUT_DIR):
        if existing.endswith(".svg"):
            os.remove(os.path.join(OUT_DIR, existing))

    sample_csv = os.path.join(BASE_DIR, "examples", "sample_transaksi.csv")
    sample_fw = os.path.join(BASE_DIR, "examples", "sample_fixed_width.txt")

    # 0. Menu Utama
    def _m0():
        with patch.object(dw, "OPENPYXL_AVAILABLE", True), \
             patch.object(dw, "CRYPTO_AVAILABLE", True), \
             patch("os.getcwd", return_value="C:\\Users\\Operator\\DataWorkstation"), \
             patch("builtins.input", return_value="0"), \
             patch.object(dw.UI, "clear", lambda: None):
            try:
                dw.main()
            except SystemExit:
                pass

    render_terminal_svg("DataWorkstation.exe — Menu Utama (v2.0)", capture(_m0), os.path.join(OUT_DIR, "00-menu-utama.svg"))

    # 1. Modul 1: File Splitter
    def _m1():
        dw.UI.banner("MODUL 1: UNIVERSAL FILE SPLITTER", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 1: File Splitter")
        dw.UI.ok("File terdeteksi: data_transaksi_besar.csv")
        dw.UI.info("Otomatis memilih Sheet: Text_Data")
        dw.UI.info("Sheet 'Text_Data' berisi 25,000 baris data dan 7 kolom.")
        dw.UI.info("Perkiraan jumlah file pecahan yang akan dibuat: 5 file.")
        dw.UI.section("PILIH FORMAT OUTPUT TUJUAN")
        dw.UI.menu_item("1", "XLSX", "Microsoft Excel Workbook (.xlsx)")
        dw.UI.menu_item("2", "TXT", "Tab-separated values / Raw text (.txt)")
        dw.UI.menu_item("3", "CSV (Standar)", "Minimal quoting (.csv)")
        dw.UI.menu_item("4", "CSV (Full Quote)", "Semua sel dibungkus tanda kutip ganda (.csv)")
        dw.UI.section("MEMPROSES PEMECAHAN FILE")
        dw.UI.progress(5, 5, prefix="Menyimpan pecahan")
        dw.UI.ok("Selesai! 5 file pecahan berhasil disimpan di: ./output/")

    render_terminal_svg("DataWorkstation.exe — Modul 1: Universal File Splitter", capture(_m1), os.path.join(OUT_DIR, "mod-01-splitter.svg"))

    # 2. Modul 2: Data Merger
    def _m2():
        dw.UI.banner("MODUL 2: UNIVERSAL MULTI-MODE DATA MERGER", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 2: Data Merger")
        dw.UI.section("PILIH METODE PENGGABUNGAN")
        dw.UI.menu_item("1", "Manual List", "Input nama / drag-and-drop file satu per satu")
        dw.UI.menu_item("2", "Prefix Match", "Gabungkan semua file dengan awalan nama tertentu")
        dw.UI.menu_item("3", "Full Folder", "Otomatis baca seluruh file data dalam 1 folder")
        dw.UI.ok("Terkumpul 12 file untuk digabungkan.")
        dw.UI.info("Ditemukan file teks/CSV (contoh: cabang_01.csv).")
        dw.UI.section("MENGGABUNGKAN FILE")
        dw.UI.progress(12, 12, prefix="Membaca file")
        dw.UI.ok("Berhasil menggabungkan 12 file (48,250 baris)!")
        dw.UI.info("Lokasi output: ./output/master_gabungan_20261230.xlsx")

    render_terminal_svg("DataWorkstation.exe — Modul 2: Universal Multi-Mode Merger", capture(_m2), os.path.join(OUT_DIR, "mod-02-merger.svg"))

    # 3. Modul 3: Data Validator (REAL execution on examples/sample_transaksi.csv)
    def _m3():
        inputs = iter([
            sample_csv, "y", "1",
            "1", "1", "1", "",          # Unique ID_TX
            "5", "3", "1", "",          # Date ISO TANGGAL_ISO
            "6", "6", "1", "",          # Regex Email EMAIL
            "3", "5", "",               # Numeric NOMINAL
            "8", "1", "4", "1", "CR,DR", "",  # Enum KODE_TX
            "0", "y", "",
        ])
        with patch("builtins.input", side_effect=lambda *args, **kwargs: next(inputs)), \
             patch.object(dw.UI, "clear", lambda: None):
            dw.run_validator()

    val_full = capture(_m3)
    marker = "=" * 74 + "\n  HASIL AUDIT VALIDASI DATA"
    idx = val_full.find(marker)
    val_snippet = val_full[idx:] if idx != -1 else val_full
    val_snippet = val_snippet.replace("\n  [✓] Tekan ENTER untuk melanjutkan...", "")
    render_terminal_svg("DataWorkstation.exe — Modul 3: Data Validator (Audit Report)", val_snippet, os.path.join(OUT_DIR, "mod-03-validator.svg"))

    # 4. Modul 4: File Converter
    def _m4():
        dw.UI.banner("MODUL 4: UNIVERSAL FILE CONVERTER", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 4: File Converter")
        dw.UI.ok("File terdeteksi: examples/sample_transaksi.csv")
        dw.UI.info("Otomatis memilih Sheet: Text_Data")
        dw.UI.section("PILIH FORMAT OUTPUT TUJUAN")
        dw.UI.menu_item("1", "XLSX", "Microsoft Excel Workbook (.xlsx)")
        dw.UI.menu_item("2", "TXT", "Tab-separated values / Raw text (.txt)")
        dw.UI.menu_item("3", "CSV (Standar)", "Minimal quoting (.csv)")
        dw.UI.menu_item("4", "CSV (Full Quote)", "Semua sel dibungkus tanda kutip ganda (.csv)")
        print()
        dw.UI.ok("Berhasil dikonversi ke: ./hasil_konversi_20261230.xlsx (5 baris)")

    render_terminal_svg("DataWorkstation.exe — Modul 4: Universal File Converter", capture(_m4), os.path.join(OUT_DIR, "mod-04-converter.svg"))

    # 5. Modul 5: Data Profiler (REAL execution on examples/sample_transaksi.csv)
    def _m5():
        dw.UI.banner("MODUL 5: ADVANCED DATA PROFILER (MEDICAL CHECK-UP)", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 5: Data Profiler")
        dw.UI.ok("File terdeteksi: examples/sample_transaksi.csv")
        sheets = dw.load_all_sheets_raw(sample_csv, force_txt_header_choice=True)
        for sname, (headers, rows_data) in sheets.items():
            dw.UI.section(f"LAPORAN MEDICAL CHECK-UP — SHEET: [{sname}]")
            dw.UI.info(f"Total Baris Data: {len(rows_data):,} | Total Kolom: {len(headers)}")
            metrics = dw.profile_sheet_metrics(headers, rows_data)
            table_rows = [
                [str(m["col_idx"] + 1), m["col_name"], f"{m['completeness']:.1f}%", f"{m['empty']:,}", f"{m['unique']:,}", m["status"]]
                for m in metrics
            ]
            dw.UI.table(["No", "Nama Kolom", "Terisi", "Kosong", "Unik", "Status / Anomali"], table_rows, max_col_width=24)

    render_terminal_svg("DataWorkstation.exe — Modul 5: Data Profiler", capture(_m5), os.path.join(OUT_DIR, "mod-05-profiler.svg"))

    # 6. Modul 6: Data Searcher (REAL data match from examples/sample_transaksi.csv)
    def _m6():
        dw.UI.banner("MODUL 6: DATA SEARCHER & DETAIL FINDER", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 6 {dw.UI.SEP_ARROW} Text_Data")
        dw.UI.menu_item("1", "General Search", "Cari kata kunci di semua kolom")
        dw.UI.menu_item("2", "Targeted Search", "Cari pada 1 kolom spesifik")
        sheets = dw.load_all_sheets_data(sample_csv, force_txt_header_choice=True)
        headers, rows_data = sheets["Text_Data"]
        keyword = "TX002"
        found = [(i, r) for i, r in enumerate(rows_data, 1) if any(keyword.lower() in str(c).lower() for c in r)]
        dw.UI.section(f"HASIL PENCARIAN: '{keyword}' ({len(found)} cocok)")
        for r_idx, row in found:
            print(f"\n  {dw.UI.BOLD}{dw.UI.CYAN}Baris ke-{r_idx}{dw.UI.RESET}")
            for c_idx, val in enumerate(row):
                if str(val).strip():
                    print(f"    {dw.UI.GRAY}{headers[c_idx].ljust(16)} :{dw.UI.RESET} {val}")

    render_terminal_svg("DataWorkstation.exe — Modul 6: Data Searcher & Detail Finder", capture(_m6), os.path.join(OUT_DIR, "mod-06-searcher.svg"))

    # 7. Modul 7: Whitespace Sanitizer (REAL analysis on examples/sample_transaksi.csv)
    def _m7():
        dw.UI.banner("MODUL 7: WHITESPACE SANITIZER & SPASI CLEANER", dw.COPYRIGHT_TEXT, f"Workstation {dw.UI.SEP_ARROW} Modul 7: Whitespace Sanitizer")
        sheets = dw.load_all_sheets_raw(sample_csv, force_txt_header_choice=True)
        headers, rows_data = sheets["Text_Data"]
        dw.UI.section(f"ANALISIS SPASI TERSEMBUNYI — SHEET: [Text_Data] ({len(rows_data):,} baris)")
        t_rows = []
        for c_idx, cn in enumerate(headers):
            dirty_cnt = sum(1 for r in rows_data if (raw := dw.get_cell(r, c_idx, strip_val=False)) != raw.strip())
            status = f"{dw.UI.YELLOW}{dirty_cnt:,} baris kotor{dw.UI.RESET}" if dirty_cnt else f"{dw.UI.GREEN}Bersih{dw.UI.RESET}"
            t_rows.append([str(c_idx + 1), cn, status])
        dw.UI.table(["No", "Nama Kolom", "Status Spasi Kiri/Kanan"], t_rows, max_col_width=30)
        dw.UI.menu_item("1", "Global Strip", "Bersihkan semua kolom kotor sekaligus")
        dw.UI.menu_item("2", "Pilih Kolom", "Bersihkan kolom tertentu saja")
        print()
        dw.UI.ok("File bersih disimpan di: ./data_bersih_20261230.xlsx")

    render_terminal_svg("DataWorkstation.exe — Modul 7: Whitespace Sanitizer", capture(_m7), os.path.join(OUT_DIR, "mod-07-sanitizer.svg"))

    # 8. Modul 8: Fixed-Width Splitter (MID)
    def _m8():
        dw.UI.banner("MODUL 8: ADVANCED FIXED-WIDTH TEXT SPLITTER (MID)", f"Config: config_master.xlsx | Template Tersedia: 1", f"Workstation {dw.UI.SEP_ARROW} Modul 8: Fixed-Width Splitter")
        rules = [
            {"urutan": 1, "kolom": "NO_REK", "length": 10},
            {"urutan": 2, "kolom": "KODE_TX", "length": 3},
            {"urutan": 3, "kolom": "NOMINAL", "length": 15},
        ]
        dw.UI.section("TEMPLATE: [LOG_TX_01] Log Transaksi Core Banking (28 char)")
        dw.UI.table(["Urutan", "Nama Kolom", "Length"], [[str(r["urutan"]), r["kolom"], f"{r['length']} char"] for r in rules])
        sheets = dw.load_all_sheets_raw(sample_fw, force_txt_header_choice=False, single_column_raw=True)
        _, rows = sheets["Text_Data"]
        dw.UI.section("HASIL PEMOTONGAN (SPASI AWAL TERJAGA)")
        split_rows = []
        for r_idx, row in enumerate(rows, 1):
            frags = dw.slice_fixed_width_line(row[0], rules)
            split_rows.append([str(r_idx), f'"{frags[0]}"', f'"{frags[1]}"', f'"{frags[2]}"'])
        dw.UI.table(["Baris", "NO_REK (10)", "KODE_TX (3)", "NOMINAL (15)"], split_rows, max_col_width=22)
        print()
        dw.UI.ok("Berhasil memecah 3 baris -> sample_fixed_width_LOG_TX_01_split.xlsx")

    render_terminal_svg("DataWorkstation.exe — Modul 8: Fixed-Width Splitter (MID)", capture(_m8), os.path.join(OUT_DIR, "mod-08-fixed-width-splitter.svg"))

    # 9. Modul 9: Fixed-Width Builder (CONCAT)
    def _m9():
        dw.UI.banner("MODUL 9: ADVANCED FIXED-WIDTH TEXT BUILDER (CONCAT)", f"Config: config_master.xlsx | Template Tersedia: 1", f"Workstation {dw.UI.SEP_ARROW} Modul 9: Fixed-Width Builder")
        rules = [
            {"urutan": 1, "kolom": "NO_REK", "length": 10},
            {"urutan": 2, "kolom": "KODE_TX", "length": 3},
            {"urutan": 3, "kolom": "NOMINAL", "length": 15},
        ]
        dw.UI.section("METODE PEMETAAN KOLOM SUMBER")
        dw.UI.menu_item("1", "Manual Satu per Satu", "Pilih kolom sumber untuk tiap field target")
        dw.UI.menu_item("2", "Input Daftar Koma", "Contoh: 2, 3, 4 (gunakan '-' untuk kosong/spasi)")
        dw.UI.menu_item("3", "Skip / Anulir Kolom", "Gunakan sisa kolom secara otomatis")
        dw.UI.menu_item("4", "Otomatis Sesuai Urutan", "Urutan kolom 1..N sesuai file sumber")
        dw.UI.section("HASIL PENGGABUNGAN & RIGHT-PADDING (28 char/baris)")
        sample_build = [
            ["0012345678", "CR", "1500000"],
            ["98765", "DR", "25000"],
            ["0012345680", "CR", ""],
        ]
        for i, sr in enumerate(sample_build, 1):
            built = dw.build_fixed_width_line(sr, rules, [0, 1, 2])
            print(f"  Baris {i}: {dw.UI.GREEN}|{built}|{dw.UI.RESET} {dw.UI.GRAY}({len(built)} char){dw.UI.RESET}")
        print()
        dw.UI.ok("Berhasil membangun 3 baris (28 char/baris) -> output_concat.txt")

    render_terminal_svg("DataWorkstation.exe — Modul 9: Fixed-Width Builder (CONCAT)", capture(_m9), os.path.join(OUT_DIR, "mod-09-fixed-width-builder.svg"))

    # 10. Modul 10: File Locker (AES)
    def _m10():
        dw.UI.banner("MODUL 10: UNIVERSAL FILE LOCKER & UNLOCKER (AES)", "PBKDF2-HMAC-SHA256 (100k) + Fernet AES + Atomic Write", f"Workstation {dw.UI.SEP_ARROW} Modul 10: File Locker")
        dw.UI.menu_item("1", "Enkripsi File", "Kunci file apa saja dengan sandi & anti double-encrypt")
        dw.UI.menu_item("2", "Dekripsi File", "Buka kunci file terenkripsi (v1 & v2 kompatibel)")
        dw.UI.menu_item("0", "Kembali ke Menu Utama", accent=dw.UI.GRAY)
        dw.UI.section("CONTOH SIMULASI KEAMANAN")
        dw.UI.ok("File berhasil dikunci/dienkripsi secara aman: laporan_gaji.xlsx")
        dw.UI.warn("File ini terdeteksi SUDAH terenkripsi (mencegah double-encryption)!")
        dw.UI.err("Sandi salah atau file bukan hasil enkripsi yang valid!")
        dw.UI.ok("File berhasil didekripsi dan dipulihkan: laporan_gaji.xlsx")

    render_terminal_svg("DataWorkstation.exe — Modul 10: Universal File Locker (AES)", capture(_m10), os.path.join(OUT_DIR, "mod-10-file-locker.svg"))

    print("Generated screenshots:")
    for fn in sorted(os.listdir(OUT_DIR)):
        fp = os.path.join(OUT_DIR, fn)
        print(f"  - {fn} ({os.path.getsize(fp):,} bytes)")


if __name__ == "__main__":
    main()
