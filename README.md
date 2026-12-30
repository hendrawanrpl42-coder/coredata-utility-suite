<div align="center">

# Data Processing Workstation (v2.0)

**Suite utilitas CLI & Windows `.exe` all-in-one untuk pecah, gabung, validasi lintas sheet, profiling, pembersihan spasi, konversi silang Excel/CSV/TXT, olah data *fixed-width* (`MID` / `CONCAT`), hingga enkripsi file AES.**

### **100% GRATIS • FULL AKSES • TANPA LANGGANAN • TANPA BATAS • 100% OFFLINE**

[![GRATIS Full Akses](https://img.shields.io/badge/Harga-GRATIS%20100%25%20%7C%20Full%20Akses-51cf66?style=for-the-badge)](https://github.com/USERNAME/REPO)
[![Download Windows EXE](https://img.shields.io/badge/Download-DataWorkstation.exe%20(Win%20x64)-22b8cf?style=for-the-badge&logo=windows)](https://github.com/USERNAME/REPO/releases/latest/download/DataWorkstation.exe)
[![Build Status](https://img.shields.io/github/actions/workflow/status/USERNAME/REPO/build-exe.yml?branch=main&style=for-the-badge&label=Build%20EXE)](https://github.com/USERNAME/REPO/actions/workflows/build-exe.yml)

[![Latest Release](https://img.shields.io/github/v/release/USERNAME/REPO?label=Release&color=339af0)](https://github.com/USERNAME/REPO/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Linux%20%7C%20macOS-845ef7)](#cara-pakai--instalasi)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776ab?logo=python&logoColor=white)](#opsi-2-instalasi-manual-lengkap-dengan-python)
[![Offline](https://img.shields.io/badge/Privasi-100%25%20Offline%20%26%20Lokal-fcc419)](#nilai-jual--keunggulan-produk)

> **Petunjuk singkat pemilik repo:** Setelah sync ke GitHub, ganti teks `USERNAME/REPO` pada file ini dengan username dan nama repositori GitHub Anda agar seluruh tombol download langsung aktif.

</div>

---

## Download Langsung (Gratis & Full Akses)

Tidak perlu instal Python, tidak perlu registrasi, dan **seluruh 10 modul langsung terbuka penuh tanpa batasan**:

| Pilihan Unduhan | Tautan Langsung | Keterangan |
| :--- | :--- | :--- |
| **Executable Windows (`.exe`)** | [**Download `DataWorkstation.exe`**](https://github.com/USERNAME/REPO/releases/latest/download/DataWorkstation.exe) | Siap pakai di Windows 10/11 64-bit, cukup klik dua kali. |
| **Checksum Verifikasi (SHA-256)** | [**Download `DataWorkstation.exe.sha256`**](https://github.com/USERNAME/REPO/releases/latest/download/DataWorkstation.exe.sha256) | Untuk memeriksa keaslian & integritas file `.exe`. |
| **Halaman Semua Rilis** | [**Lihat GitHub Releases**](https://github.com/USERNAME/REPO/releases/latest) | Riwayat versi, *release notes*, dan file rilis lengkap. |
| **Build Terbaru (Branch `main`)** | [**GitHub Actions → Artifacts**](https://github.com/USERNAME/REPO/actions/workflows/build-exe.yml) | Unduh **`DataWorkstation-Windows-x64`** dari run centang hijau terbaru. |

> **Catatan Windows SmartScreen:** Karena file `.exe` dikompilasi otomatis oleh GitHub Actions tanpa sertifikat *code-signing* komersial, Windows mungkin menampilkan *"Windows protected your PC"*. Klik **More info** → **Run anyway**. Verifikasi hash file (opsional) di PowerShell:
> ```powershell
> Get-FileHash .\DataWorkstation.exe -Algorithm SHA256
> ```

---

## Gratis 100% & Full Akses

Aplikasi ini dibagikan **100% GRATIS dengan FULL AKSES** ke seluruh 10 modul tanpa fitur terkunci (*no paywall*, *no trial*, *no watermark*, *no subscription*, *no telemetry*):
- Tidak ada batas jumlah baris atau ukuran file (dibatasi kapasitas PC Anda sendiri).
- Tidak memerlukan koneksi internet, akun, atau *API key*.
- Seluruh proses berjalan **100% lokal di komputer Anda** sehingga data sensitif/rahasia perusahaan tetap aman.

---

## Nilai Jual & Keunggulan Produk

| Keunggulan | Manfaat Nyata bagi Pengguna |
| :--- | :--- |
| **10 Tools dalam 1 Aplikasi** | Menggantikan kebutuhan skrip terpisah atau add-in Excel berbayar — dari split/merge hingga enkripsi AES. |
| **100% Offline & Privasi Terjamin** | Data nasabah, gaji, atau laporan internal **tidak pernah diunggah ke server mana pun**. |
| **Portabel Tanpa Instalasi (`.exe`)** | Tinggal unduh dan jalankan di PC operasional tanpa repot memasang Python atau library. |
| **Cepat & Anti-Hang untuk File Besar** | Memproses puluhan ribu baris CSV/TXT/XLSX jauh lebih ringan dibanding membuka manual di Excel. |
| **Presisi Fixed-Width (`MID` & `CONCAT`)** | Mempertahankan spasi awal/akhir sehingga offset pemotongan dan *right-padding* selalu akurat untuk sistem *legacy*/AS/400. |
| **Audit Kualitas Data Lintas Sheet** | 8 kategori validasi profesional (Unique, Composite Unique, Required, Numeric, Length, Date ISO/AS400, Regex, IF-THEN, Enum/LOV) dengan ekspor `_lolos.xlsx` & `_error_log.xlsx`. |
| **Proteksi Anti-Gagal (*Safe Save*)** | Jika file sedang dibuka di Excel, program otomatis menunggu hingga 60 detik alih-alih langsung crash. |
| **Enkripsi AES Aman (*Atomic Write*)** | Menggunakan PBKDF2-HMAC-SHA256 (100k iterasi) + Fernet AES + header anti double-encryption (`DPWLOCK1`) + penulisan atomic. |
| **UI CLI Modern & Ramah Pemula** | Tampilan warna ANSI berbingkai, tabel rapi, progress bar, breadcrumb navigasi, dan mendukung *drag-and-drop* file ke terminal. |

---

## Sasaran Pengguna

* **Tim Data Ops, Perbankan & Core Banking:** Mengolah log transaksi *fixed-width* (format AS/400, Finastra/core banking), validasi tanggal Julian `CYYMMDD`, dan *padding* otomatis.
* **Admin, Staf Keuangan & Operasional Excel/CSV:** Memecah file raksasa, menggabungkan puluhan laporan dalam 1 folder, menghapus spasi tersembunyi, dan konversi format silang.
* **QA & Tim Migrasi Data:** Memeriksa integritas data lintas sheet sebelum diimpor ke database/sistem inti dengan laporan error detail per baris.
* **Analis Data & IT Support:** *Medical check-up* cepat file mentah, pencarian data kilat di terminal tanpa membuka Excel, dan pengamanan file sensitif dengan enkripsi AES.

---

## Capture Tampilan Tiap Modul (Menu Utama + Modul 1–10)

Seluruh capture di bawah dirender langsung dari output ANSI asli **Data Processing Workstation v2.0**:

### Menu Utama (Status Dependensi & Navigasi)
![Menu Utama](data_workstation/docs/screenshots/00-menu-utama.svg)

<details open>
<summary><b>Modul 1 — Universal File Splitter</b></summary>

Memecah 1 file data besar menjadi beberapa file pecahan per `N` baris, mendukung pemilihan sheet, progress bar, dan 4 format output (`XLSX`, `TXT`, `CSV Minimal`, `CSV Full Quote`).

![Modul 1 File Splitter](data_workstation/docs/screenshots/mod-01-splitter.svg)
</details>

<details open>
<summary><b>Modul 2 — Universal Multi-Mode Data Merger</b></summary>

Menggabungkan banyak file sekaligus lewat 3 mode (**Manual List**, **Prefix Match**, **Full Folder**) dengan 1x konfirmasi header untuk file teks/CSV.

![Modul 2 Data Merger](data_workstation/docs/screenshots/mod-02-merger.svg)
</details>

<details open>
<summary><b>Modul 3 — Universal Interactive Data Validator (Lintas Sheet)</b></summary>

Audit kualitas data profesional dengan 8 jenis aturan (*Unique* single/composite, *Required*, *Numeric*, *Length* exact/max/min, *Date* ISO/AS400, *Regex*, *IF-THEN*, *Enum/LOV* manual/file referensi) dan 3 mode output (Terminal, Excel `_lolos.xlsx` + `_error_log.xlsx`, atau `.txt`).

![Modul 3 Data Validator](data_workstation/docs/screenshots/mod-03-validator.svg)
</details>

<details open>
<summary><b>Modul 4 — Universal File Converter</b></summary>

Konversi silang antar format `XLSX`, `TXT` (tab-separated), `CSV` standar (*minimal quoting*), dan `CSV` (*full quoting*) dengan pilihan sheet interaktif.

![Modul 4 File Converter](data_workstation/docs/screenshots/mod-04-converter.svg)
</details>

<details open>
<summary><b>Modul 5 — Advanced Data Profiler (Medical Check-Up)</b></summary>

Menganalisis persentase kelengkapan kolom, jumlah sel kosong, jumlah nilai unik, serta mendeteksi spasi ekstra di Excel **maupun** CSV/TXT secara akurat.

![Modul 5 Data Profiler](data_workstation/docs/screenshots/mod-05-profiler.svg)
</details>

<details open>
<summary><b>Modul 6 — Data Searcher & Detail Finder</b></summary>

Pencarian kata kunci *case-insensitive* di semua kolom atau 1 kolom spesifik dalam loop interaktif tanpa perlu membuka Microsoft Excel.

![Modul 6 Data Searcher](data_workstation/docs/screenshots/mod-06-searcher.svg)
</details>

<details open>
<summary><b>Modul 7 — Whitespace Sanitizer & Spasi Cleaner</b></summary>

Mendeteksi dan membersihkan spasi sampah kiri/kanan pada Excel **maupun** CSV/TXT (*Global Strip* atau kolom tertentu saja).

![Modul 7 Whitespace Sanitizer](data_workstation/docs/screenshots/mod-07-sanitizer.svg)
</details>

<details open>
<summary><b>Modul 8 — Advanced Fixed-Width Text Splitter (MID)</b></summary>

Memotong string teks panjang per kolom berdasarkan template `config_master.xlsx` (CRUD lengkap dari CLI/Excel) tanpa menggeser offset spasi awal.

![Modul 8 Fixed-Width Splitter](data_workstation/docs/screenshots/mod-08-fixed-width-splitter.svg)
</details>

<details open>
<summary><b>Modul 9 — Advanced Fixed-Width Text Builder (CONCAT)</b></summary>

Menggabungkan kolom menjadi 1 string *fixed-width* panjang dengan *right-padding* spasi atau *truncate*, lengkap dengan 4 metode pemetaan kolom (slot kosong diisi spasi).

![Modul 9 Fixed-Width Builder](data_workstation/docs/screenshots/mod-09-fixed-width-builder.svg)
</details>

<details open>
<summary><b>Modul 10 — Universal File Locker & Unlocker (AES)</b></summary>

Mengunci dan membuka file ekstensi apa saja menggunakan **PBKDF2-HMAC-SHA256 (100k iterasi)** + **Fernet AES**, penulisan *atomic*, proteksi header `DPWLOCK1` anti double-encryption, serta kompatibel dengan file terenkripsi v1.

![Modul 10 File Locker](data_workstation/docs/screenshots/mod-10-file-locker.svg)
</details>

---

## Ringkasan Cepat 10 Modul

| No | Modul | Input → Output | Highlight |
| :-: | :--- | :--- | :--- |
| **1** | File Splitter | File besar → `part_1..N` | Pilihan sheet, progress bar, 4 format output |
| **2** | Data Merger | Banyak file → 1 Master | Manual, Prefix Match, atau Full Folder |
| **3** | Data Validator | File utama (+ referensi) → Report / Excel | 8 jenis aturan lintas sheet, reset aturan (`[R]`) |
| **4** | File Converter | `.xlsx/.csv/.txt` → `XLSX`/`TXT`/`CSV` | Minimal/Full quoting, pilih sheet |
| **5** | Data Profiler | `.xlsx/.csv/.txt` → Tabel Diagnosa | `% Terisi`, unik, spasi ekstra akurat |
| **6** | Data Searcher | `.xlsx/.csv/.txt` → Detail Baris | General & Targeted search dalam loop |
| **7** | Whitespace Sanitizer | File kotor → File bersih | Global Strip & per kolom (Excel/CSV/TXT) |
| **8** | Advanced Splitter (`MID`) | Teks panjang → Multi-kolom | CRUD `config_master.xlsx`, offset presisi |
| **9** | Advanced Builder (`CONCAT`) | Multi-kolom → Fixed-width | 4 mode pemetaan, padding spasi / truncate |
| **10** | File Locker (`AES`) | File asli ⇄ Terenkripsi | PBKDF2 100k + Fernet + atomic write |

---

## Cara Pakai & Instalasi

### Opsi 1: Langsung Pakai File `.exe` (Windows — Paling Mudah)
1. Klik [**Download `DataWorkstation.exe`**](https://github.com/USERNAME/REPO/releases/latest/download/DataWorkstation.exe).
2. Jalankan file tersebut (klik dua kali atau lewat PowerShell/CMD).
3. Pilih modul **`1`–`10`**, lalu *drag-and-drop* file data langsung ke terminal.

Perintah tambahan lewat terminal:
```powershell
.\DataWorkstation.exe --version
.\DataWorkstation.exe --check
.\DataWorkstation.exe --help
```

### Opsi 2: Instalasi Manual Lengkap dengan Python

Cocok untuk **Windows, macOS, dan Linux**, atau jika ingin memodifikasi kode sumber.

1. **Pastikan Python 3.10+ terpasang** *(di Windows wajib centang `Add python.exe to PATH`)*:
   - Windows: [python.org/downloads](https://www.python.org/downloads/)
   - macOS: `brew install python@3.11`
   - Linux (Ubuntu/Debian): `sudo apt update && sudo apt install python3 python3-pip python3-venv`
2. **Clone repositori & masuk ke folder aplikasi:**
   ```bash
   git clone https://github.com/USERNAME/REPO.git
   cd REPO/data_workstation
   ```
3. **Buat & aktifkan virtual environment (opsional, disarankan):**
   ```bash
   # Windows
   python -m venv .venv
   .venv\Scripts\activate

   # macOS / Linux
   python3 -m venv .venv
   source .venv/bin/activate
   ```
4. **Instal dependensi dari `requirements.txt` (atau manual satu per satu):**
   ```bash
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   # atau manual:
   # pip install openpyxl>=3.1.0 cryptography>=41.0.0
   ```
   *Instalasi offline (PC kantor tanpa internet):*
   ```bash
   # Di PC dengan internet:
   pip download -r requirements.txt -d packages_offline
   # Di PC offline:
   pip install --no-index --find-links=packages_offline -r requirements.txt
   ```
5. **Verifikasi & jalankan:**
   ```bash
   python data_workstation.py --check
   python data_workstation.py
   ```

### Opsi 3: Build `.exe` Sendiri (GitHub Actions / Lokal)
* **Otomatis di GitHub:** Setiap push ke `main` menghasilkan *artifact* `DataWorkstation-Windows-x64`. Untuk membuat halaman **Releases** dengan tombol download permanen, push tag versi:
  ```bash
  git tag v2.0.0
  git push origin v2.0.0
  ```
* **Lokal di Windows:** Jalankan `data_workstation\build_exe.bat` (otomatis install dependensi, menjalankan unit test, build PyInstaller `.exe`, dan *smoke test*).

---

## Penjelasan Lengkap Modul & Library Python

| Kategori | Modul | Fungsi |
| :--- | :--- | :--- |
| **Eksternal** | `openpyxl>=3.1.0` | Membaca/menulis Excel `.xlsx`/`.xlsm`, multi-sheet, `config_master.xlsx`, dan file hasil validasi. |
| **Eksternal** | `cryptography>=41.0.0` | Enkripsi/dekripsi file berbasis Fernet (AES-128-CBC + HMAC-SHA256) di Modul 10. |
| **Standard Lib** | `os`, `sys`, `glob` | Manajemen path, *drag-and-drop*, deteksi OS/TTY, pencarian file prefix & folder. |
| **Standard Lib** | `csv`, `re` | Deteksi delimiter otomatis (`,`, `;`, `\t`, `\|`), ekspor quoting, validasi Regex. |
| **Standard Lib** | `datetime`, `time` | Validasi tanggal `ISO` & `AS/400`, timestamp unik, jeda *Safe Save* 60 detik. |
| **Standard Lib** | `hashlib`, `base64`, `getpass`, `tempfile` | PBKDF2-HMAC-SHA256 (100k iterasi), input sandi tersembunyi, *atomic write*. |
| **Standard Lib** | `ctypes`, `typing` | Aktivasi warna ANSI native di Windows 10/11 & anotasi tipe kode. |

*(Jika `openpyxl` atau `cryptography` belum terpasang, modul yang tidak membutuhkannya tetap berjalan normal dengan panduan install di layar.)*

---

## Contoh Data Uji

Tersedia di folder [`data_workstation/examples/`](data_workstation/examples/):
* **`sample_transaksi.csv`** — Berisi duplikasi `ID_TX`, tanggal non-kabisat `20260229`, enum invalid `XX`, nominal `ABC123`, email invalid, dan spasi ekstra untuk menguji Modul 3, 5, 6, & 7.
* **`sample_fixed_width.txt`** — Contoh 3 baris *fixed-width* (28 karakter) termasuk baris dengan spasi di awal untuk menguji Modul 8 & 9.

---

## Struktur Repositori

```text
.
├── .github/workflows/
│   └── build-exe.yml               # Auto test, build Windows EXE & GitHub Release
├── data_workstation/
│   ├── .github/workflows/
│   │   └── build-exe.yml           # Workflow jika folder ini dijadikan repo mandiri
│   ├── docs/
│   │   ├── generate_screenshots.py # Generator ulang 11 screenshot SVG asli
│   │   └── screenshots/            # Capture Menu Utama + Modul 1–10 (SVG)
│   ├── examples/
│   │   ├── sample_transaksi.csv
│   │   └── sample_fixed_width.txt
│   ├── build_exe.bat               # Build EXE lokal di Windows
│   ├── data_workstation.py         # Source code utama v2.0
│   ├── requirements.txt            # openpyxl & cryptography
│   ├── test_workstation.py         # 11 unit test otomatis
│   └── README.md                   # Dokumentasi versi folder mandiri
└── README.md                       # Halaman utama repositori GitHub
```

---

## Catatan & Troubleshooting

* **Format `.xls` lama (Excel 97–2003):** Tidak didukung langsung oleh `openpyxl`. Simpan ulang sebagai `.xlsx` atau `.csv` terlebih dahulu.
* **File sedang terbuka di Excel:** Program menunggu otomatis hingga 60 detik sebelum menyerah.
* **Lupa sandi Modul 10:** Tidak ada *backdoor* karena kunci diturunkan langsung dari sandi Anda. Selalu simpan cadangan file penting.
* **Unit Test:** Jalankan `python data_workstation/test_workstation.py` untuk memastikan seluruh fungsi berjalan benar.

---

## Lisensi & Hak Cipta

**Gratis & Full Akses untuk digunakan.**
Copyright (c) **Hendrawan 2026**. All rights reserved.
