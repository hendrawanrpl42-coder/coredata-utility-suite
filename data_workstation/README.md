<div align="center">

# Data Processing Workstation

**Satu aplikasi ringan untuk beresin kerjaan Excel, CSV, TXT, *fixed-width*, sampai enkripsi file — tanpa rumus ribet, tanpa Excel hang.**

![Gratis Full Akses](https://img.shields.io/badge/Gratis%20100%25-Full%20Akses-2ea44f?style=for-the-badge)
![Windows EXE](https://img.shields.io/badge/Windows%20x64-Portable%20.exe-0969da?style=for-the-badge&logo=windows&logoColor=white)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776ab?style=for-the-badge&logo=python&logoColor=white)
![100% Offline](https://img.shields.io/badge/Privasi-100%25%20Offline-bf8700?style=for-the-badge)

**Gratis selamanya • Tanpa akun • Tanpa langganan • Tanpa batas baris • Data tetap 100% di komputer Anda**

</div>

---

## Download (Windows 10/11 64-bit)

1. Buka tab **Releases** di sisi kanan repositori GitHub.
2. Unduh **`DataWorkstation.exe`** di bagian **Assets** (plus opsional **`DataWorkstation.exe.sha256`**).
3. Jalankan langsung tanpa instal Python — semua 10 modul langsung terbuka penuh.

> Jika muncul *"Windows protected your PC"*, klik **More info → Run anyway**.

---

## Keunggulan Utama

- **100% Gratis & Full Akses** — tanpa versi Pro, tanpa trial, tanpa batas baris.
- **100% Offline & aman** — data sensitif tidak pernah dikirim ke internet.
- **10 tools dalam 1 aplikasi** — dari split/merge file besar hingga enkripsi AES.
- **Presisi *fixed-width*** — spasi awal tetap terjaga saat `MID` & `CONCAT`.
- **Anti gagal simpan** — menunggu hingga 60 detik bila file sedang dibuka di Excel.
- **UI CLI modern** — warna ANSI, tabel rapi, progress bar, & *drag-and-drop*.

---

## Capture & Contoh Kasus (Menu Utama + Modul 1–10)

### Menu Utama
![Menu Utama](docs/screenshots/00-menu-utama.svg)

### 1. File Splitter — Pecah file 25.000 baris jadi 5 file rapi
![Modul 1 File Splitter](docs/screenshots/mod-01-splitter.svg)

### 2. Data Merger — Gabung laporan 12 cabang dalam 1 folder
![Modul 2 Data Merger](docs/screenshots/mod-02-merger.svg)

### 3. Data Validator — Audit lintas sheet (8 jenis aturan)
![Modul 3 Data Validator](docs/screenshots/mod-03-validator.svg)

### 4. File Converter — Konversi silang XLSX / CSV / TXT
![Modul 4 File Converter](docs/screenshots/mod-04-converter.svg)

### 5. Data Profiler — Cek kelengkapan, unik, & spasi ekstra
![Modul 5 Data Profiler](docs/screenshots/mod-05-profiler.svg)

### 6. Data Searcher — Cari kode `TX002` tanpa buka Excel
![Modul 6 Data Searcher](docs/screenshots/mod-06-searcher.svg)

### 7. Whitespace Sanitizer — Bersihkan spasi penyebab `#N/A`
![Modul 7 Whitespace Sanitizer](docs/screenshots/mod-07-sanitizer.svg)

### 8. Fixed-Width Splitter (`MID`) — Potong log tanpa geser offset
![Modul 8 Fixed-Width Splitter](docs/screenshots/mod-08-fixed-width-splitter.svg)

### 9. Fixed-Width Builder (`CONCAT`) — Susun 28 karakter + padding spasi
![Modul 9 Fixed-Width Builder](docs/screenshots/mod-09-fixed-width-builder.svg)

### 10. File Locker (`AES`) — Kunci file sensitif secara *atomic*
![Modul 10 File Locker](docs/screenshots/mod-10-file-locker.svg)

---

## Instalasi Manual (Python)

```bash
pip install -r requirements.txt
python data_workstation.py --check
python data_workstation.py
```

*Instalasi offline:* `pip download -r requirements.txt -d packages_offline` lalu `pip install --no-index --find-links=packages_offline -r requirements.txt`.

*Library eksternal:* `openpyxl>=3.1.0` (Excel `.xlsx`/`.xlsm`) dan `cryptography>=41.0.0` (Fernet AES). Selebihnya menggunakan *Python Standard Library*.

*Build EXE lokal (Windows):* jalankan `build_exe.bat`.

*Data contoh:* tersedia di folder [`examples/`](examples/) (`sample_transaksi.csv` & `sample_fixed_width.txt`).

---

<div align="center">

**Gratis & Full Akses untuk digunakan**
Copyright (c) **Hendrawan 2026**. All rights reserved.

</div>
