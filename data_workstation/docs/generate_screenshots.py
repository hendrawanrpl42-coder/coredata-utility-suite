# -*- coding: utf-8 -*-
"""
Generates crisp SVG terminal screenshots directly from REAL ANSI output
of data_workstation.py (using a pseudo-terminal / forced ANSI colors).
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

# Force ANSI & UTF-8 rendering just like Windows Terminal / macOS / Linux TTY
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
    # Remove trailing blank lines
    while lines and lines[-1].strip() == "":
        lines.pop()

    svg_lines = []
    max_cols = 78

    for raw_line in lines:
        # Handle carriage return progress bars by keeping last frame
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
                escaped = html.escape(part)
                spans.append(f'<tspan {" ".join(attrs)}>{escaped}</tspan>')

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
    sample_csv = os.path.join(BASE_DIR, "examples", "sample_transaksi.csv")
    sample_fw = os.path.join(BASE_DIR, "examples", "sample_fixed_width.txt")

    # 1. Menu Utama
    def _render_menu():
        with patch.object(dw, "OPENPYXL_AVAILABLE", True), \
             patch.object(dw, "CRYPTO_AVAILABLE", True), \
             patch("os.getcwd", return_value="C:\\Users\\Operator\\DataWorkstation"), \
             patch("builtins.input", return_value="0"), \
             patch.object(dw.UI, "clear", lambda: None):
            try:
                dw.main()
            except SystemExit:
                pass

    menu_out = capture(_render_menu)
    render_terminal_svg(
        "DataWorkstation.exe — Menu Utama (v2.0)",
        menu_out,
        os.path.join(OUT_DIR, "01-menu-utama.svg"),
    )

    # 2. Modul 5: Data Profiler pada sample_transaksi.csv
    def _render_profiler():
        dw.UI.banner(
            "MODUL 5: ADVANCED DATA PROFILER (MEDICAL CHECK-UP)",
            dw.COPYRIGHT_TEXT,
            f"Workstation {dw.UI.SEP_ARROW} Modul 5: Data Profiler",
        )
        dw.UI.ok(f"File terdeteksi: examples/sample_transaksi.csv")
        sheets = dw.load_all_sheets_raw(sample_csv, force_txt_header_choice=True)
        for sname, (headers, rows_data) in sheets.items():
            dw.UI.section(f"LAPORAN MEDICAL CHECK-UP — SHEET: [{sname}]")
            dw.UI.info(f"Total Baris Data: {len(rows_data):,} | Total Kolom: {len(headers)}")
            metrics = dw.profile_sheet_metrics(headers, rows_data)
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
            dw.UI.table(["No", "Nama Kolom", "Terisi", "Kosong", "Unik", "Status / Anomali"], table_rows, max_col_width=24)
        print()
        dw.UI.rule()
        print(f"  {dw.UI.GREEN}[✓]{dw.UI.RESET} Tekan ENTER untuk melanjutkan...")

    prof_out = capture(_render_profiler)
    render_terminal_svg(
        "DataWorkstation.exe — Modul 5: Data Profiler",
        prof_out,
        os.path.join(OUT_DIR, "02-data-profiler.svg"),
    )

    # 3. Modul 3: Data Validator Audit Report (sample_transaksi.csv)
    def _render_validator():
        inputs = iter([
            sample_csv,       # file input
            "y",              # baris 1 adalah header
            "1",              # mode output: Terminal Report Only
            "1", "1", "1",    # Unique -> Single -> Kolom 1 (ID_TX)
            "",               # pause
            "5", "3", "1",    # Date -> Kolom 3 (TANGGAL_ISO) -> ISO
            "",               # pause
            "6", "6", "1",    # Regex -> Kolom 6 (EMAIL) -> Email Valid
            "",               # pause
            "3", "5",         # Numeric -> Kolom 5 (NOMINAL)
            "",               # pause
            "8", "1", "4", "1", "CR,DR",  # Enum -> Single -> Kolom 4 (KODE_TX) -> Manual
            "",               # pause
            "0", "y",         # Jalankan pemindaian -> konfirmasi ya
            "",               # pause selesai
        ])
        with patch("builtins.input", side_effect=lambda *args, **kwargs: next(inputs)), \
             patch.object(dw.UI, "clear", lambda: None):
            dw.run_validator()

    val_full = capture(_render_validator)
    # Potong bagian konfigurasi awal tepat di garis pembatas laporan hasil audit
    marker = "=" * 74 + "\n  HASIL AUDIT VALIDASI DATA"
    idx = val_full.find(marker)
    val_snippet = val_full[idx:] if idx != -1 else val_full
    # Hapus baris prompt pause trailing di paling bawah agar capture fokus pada laporan
    val_snippet = val_snippet.replace("\n  [✓] Tekan ENTER untuk melanjutkan...", "")
    render_terminal_svg(
        "DataWorkstation.exe — Modul 3: Laporan Audit Validasi Data",
        val_snippet,
        os.path.join(OUT_DIR, "03-data-validator.svg"),
    )

    # 4. Modul 8: Fixed-Width Splitter (MID) + Modul 9: Builder (CONCAT)
    def _render_fixed_width():
        dw.UI.banner(
            "MODUL 8 & 9: FIXED-WIDTH SPLITTER (MID) & BUILDER (CONCAT)",
            dw.COPYRIGHT_TEXT,
            f"Workstation {dw.UI.SEP_ARROW} Fixed-Width Engine",
        )
        rules = [
            {"urutan": 1, "kolom": "NO_REK", "length": 10},
            {"urutan": 2, "kolom": "KODE_TX", "length": 3},
            {"urutan": 3, "kolom": "NOMINAL", "length": 15},
        ]
        dw.UI.section("TEMPLATE AKTIF: [LOG_TX_01] (3 kolom | Total: 28 char)")
        dw.UI.table(
            ["Urutan", "Nama Kolom", "Length"],
            [[str(r["urutan"]), r["kolom"], f"{r['length']} char"] for r in rules],
        )
        sheets = dw.load_all_sheets_raw(sample_fw, force_txt_header_choice=False, single_column_raw=True)
        _, rows = sheets["Text_Data"]
        dw.UI.section("HASIL MODUL 8 — MID SPLIT (Spasi Awal Terjaga!)")
        split_rows = []
        for r_idx, row in enumerate(rows, 1):
            raw = row[0]
            frags = dw.slice_fixed_width_line(raw, rules)
            split_rows.append([str(r_idx), f'"{frags[0]}"', f'"{frags[1]}"', f'"{frags[2]}"'])
        dw.UI.table(["Baris", "NO_REK (10)", "KODE_TX (3)", "NOMINAL (15)"], split_rows, max_col_width=22)

        dw.UI.section("HASIL MODUL 9 — CONCAT & RIGHT-PADDING (28 char/baris)")
        sample_build = [
            ["0012345678", "CR", "1500000"],
            ["98765", "DR", "25000"],
        ]
        for i, sr in enumerate(sample_build, 1):
            built = dw.build_fixed_width_line(sr, rules, [0, 1, 2])
            print(f"  Baris {i}: {dw.UI.GREEN}|{built}|{dw.UI.RESET} {dw.UI.GRAY}({len(built)} char){dw.UI.RESET}")
        print()
        dw.UI.ok("Selesai! Offset kolom 100% presisi tanpa pergeseran spasi.")

    fw_out = capture(_render_fixed_width)
    render_terminal_svg(
        "DataWorkstation.exe — Modul 8 & 9: Fixed-Width MID & CONCAT",
        fw_out,
        os.path.join(OUT_DIR, "04-fixed-width.svg"),
    )

    print("Generated screenshots:")
    for fn in sorted(os.listdir(OUT_DIR)):
        fp = os.path.join(OUT_DIR, fn)
        print(f"  - {fn} ({os.path.getsize(fp):,} bytes)")


if __name__ == "__main__":
    main()
