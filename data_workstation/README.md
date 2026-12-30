# Data Processing Workstation (v2.0)

**Suite utilitas CLI all-in-one untuk mengolah, memvalidasi, membersihkan, mengonversi, memotong/menyusun data *fixed-width*, hingga mengenkripsi file (`.xlsx`, `.csv`, `.txt`, `.dat`, `.prn`) langsung dari terminal atau file `.exe` portabel.**

[![Build Windows EXE](https://img.shields.io/github/actions/workflow/status/USERNAME/REPO/build-exe.yml?branch=main&label=Build%20EXE)](../../actions/workflows/build-exe.yml)
[![Latest Release](https://img.shields.io/github/v/release/USERNAME/REPO?label=Download%20EXE&color=22b8cf)](../../releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Linux%20%7C%20macOS-51cf66)](#cara-pakai)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776ab)](#opsi-2-jalankan-dari-source-code-python)

> **Catatan pemilik repositori:** Ganti teks `USERNAME/REPO` pada badge di atas dengan username dan nama repositori GitHub Anda setelah diunggah.

---

## Download Langsung (Windows 64-bit)

Tidak perlu menginstal Python — cukup unduh file **`DataWorkstation.exe`** hasil kompilasi otomatis GitHub Actions:

1. **Via GitHub Releases (Direkomendasikan):**
   - [**Download `DataWorkstation.exe` (Versi Terbaru)**](../../releases/latest)
   - Atau langsung buka tab **Releases** di sisi kanan halaman repositori ini, lalu unduh `DataWorkstation.exe` dan opsional `DataWorkstation.exe.sha256` di bagian **Assets**.
2. **Via GitHub Actions Artifacts (Build terbaru dari branch `main`):**
   - Buka tab **Actions** → pilih workflow **Build Windows EXE** yang berhasil (centang hijau) → gulir ke **Artifacts** → unduh **`DataWorkstation-Windows-x64`**.

> **Catatan Windows SmartScreen:** Karena file `.exe` dibuat otomatis di GitHub tanpa sertifikat *code-signing* berbayar, Windows mungkin menampilkan *"Windows protected your PC"*. Klik **More info** → **Run anyway**. Anda juga dapat memverifikasi integritas file dengan PowerShell:
> ```powershell
> Get-FileHash .\DataWorkstation.exe -Algorithm SHA256
> ```

---

## Sasaran Pengguna

Aplikasi ini dirancang praktis untuk tim yang sering berhadapan dengan file data besar, log operasional, maupun format *fixed-width*:

| Peran / Tim | Kegunaan Utama |
| :--- | :--- |
| **Data Ops / Perbankan / Core Banking** | Memecah & menyusun log transaksi *fixed-width* (seperti format AS/400 & core banking), validasi tanggal Julian `CYYMMDD`, dan padding otomatis. |
| **Admin / Staf Operasional Excel & CSV** | Memecah file ratusan ribu baris, menggabungkan puluhan file dalam 1 folder, menghapus spasi sampah, dan konversi format silang. |
| **QA & Tim Migrasi Data** | Audit kualitas data lintas sheet (*Unique*, *Composite Unique*, *Required*, *Numeric*, *Length*, *Regex*, *IF-THEN*, *Enum/LOV*) lengkap dengan log error Excel. |
| **Analis & IT Support** | *Medical check-up* cepat (% kelengkapan, nilai unik, anomali spasi), pencarian kata kunci langsung di terminal, dan enkripsi file sensitif (AES). |

---

## Tangkapan Layar (Capture Hasil Layar)

Seluruh tampilan di bawah merupakan tangkapan langsung dari output asli **Data Processing Workstation v2.0**:

### 1. Menu Utama & Status Dependensi
![Menu Utama Data Processing Workstation v2.0](docs/screenshots/01-menu-utama.svg)

### 2. Modul 5 — Data Profiler (Medical Check-Up)
Mendeteksi kelengkapan kolom, jumlah data kosong, nilai unik, serta spasi tersembunyi di Excel **maupun** CSV/TXT:
![Laporan Data Profiler](docs/screenshots/02-data-profiler.svg)

### 3. Modul 3 — Laporan Audit Validasi Data
Menemukan duplikasi, format angka/tanggal salah, email tidak valid, dan kode transaksi di luar daftar referensi (*Enum/LOV*):
![Laporan Validasi Data](docs/screenshots/03-data-validator.svg)

### 4. Modul 8 & 9 — Fixed-Width Engine (`MID` & `CONCAT`)
Spasi awal pada file *fixed-width* tetap terjaga sehingga pemotongan (`MID`) dan penggabungan dengan *right-padding* (`CONCAT`) selalu presisi:
![Fixed-Width MID dan CONCAT](docs/screenshots/04-fixed-width.svg)

---

## Penjelasan Fitur Lengkap (10 Modul + Fondasi)

| No | Modul | Fungsi Utama | Input → Output |
| :-: | :--- | :--- | :--- |
| **1** | **Universal File Splitter** | Memecah 1 file besar menjadi beberapa file kecil per `N` baris (mendukung pilihan sheet). | `.xlsx/.xlsm/.csv/.txt` → `part_1..N` |
| **2** | **Universal Multi-Mode Merger** | Menggabungkan banyak file (Mode Manual, Prefix Match, atau seluruh isi folder) dengan 1x konfirmasi header teks. | Banyak file → 1 file Master |
| **3** | **Interactive Data Validator** | Audit kualitas data lintas sheet: **Unique** (single/composite), **Required**, **Numeric**, **Length** (`exact`/`max`/`min`), **Date** (`ISO`/`AS400`), **Regex** (preset + custom tervalidasi), **IF-THEN**, **Enum/LOV** (manual atau referensi file eksternal). | File utama (+ referensi) → Report Terminal / `.txt` / `_lolos.xlsx` + `_error_log.xlsx` |
| **4** | **Universal File Converter** | Konversi format silang dengan pilihan sheet interaktif dan mode *quoting* CSV. | `.xlsx/.csv/.txt` → `XLSX`/`TXT`/`CSV` |
| **5** | **Advanced Data Profiler** | Statistik per kolom: `% Terisi`, jumlah kosong, nilai unik, dan deteksi spasi ekstra akurat. | `.xlsx/.csv/.txt` → Tabel Diagnosa CLI |
| **6** | **Data Searcher & Detail Finder** | Pencarian *case-insensitive* di semua kolom atau 1 kolom spesifik dalam loop interaktif. | `.xlsx/.csv/.txt` → Detail baris cocok |
| **7** | **Whitespace Sanitizer** | Mendeteksi dan membersihkan *leading/trailing whitespace* pada Excel maupun CSV/TXT (*Global Strip* atau per kolom). | File kotor → File bersih |
| **8** | **Advanced Fixed-Width Splitter (`MID`)** | Memotong string panjang per kolom berdasarkan template `config_master.xlsx` (CRUD lengkap langsung dari CLI/Excel) tanpa menggeser offset spasi. | File teks panjang → Multi-kolom |
| **9** | **Advanced Fixed-Width Builder (`CONCAT`)** | Menggabungkan beberapa kolom menjadi 1 string *fixed-width* dengan *right-padding* spasi/truncate (4 mode pemetaan kolom; slot kosong diisi spasi). | Data tabular → String *fixed-width* |
| **10** | **Universal File Locker (`AES`)** | Enkripsi/dekripsi file ekstensi apa saja menggunakan **PBKDF2-HMAC-SHA256 (100k iterasi)** + **Fernet (AES-128-CBC + HMAC-SHA256)**, *atomic write*, serta proteksi *magic header* `DPWLOCK1` anti double-encryption (tetap kompatibel mendekripsi file v1). | File asli ⇄ File terenkripsi |

### Fungsi Utilitas Inti
* **Drag-and-Drop Friendly:** Otomatis membersihkan tanda kutip dan prefix `&` PowerShell saat file diseret ke terminal.
* **Safe Save (`save_file_safely`):** Jika file target sedang dibuka/terkunci di Excel, program menunggu hingga 60 detik sambil mengecek berkala agar hasil kerja tidak gagal disimpan.
* **Output Anti-Timpa:** Setiap file hasil diberi stempel waktu unik (`YYYYMMDD_HHMMSS`).
* **Kontrol Navigasi Nyaman:** `Ctrl+C` di dalam modul mengembalikan Anda ke Menu Utama; tersedia pula flag CLI `--version`, `--check`, dan `--help`.

---

## Cara Pakai

### Opsi 1: Jalankan Langsung via `.exe` (Windows)
1. Unduh `DataWorkstation.exe` dari halaman [Releases](../../releases/latest).
2. Klik dua kali `DataWorkstation.exe` (atau jalankan di PowerShell/CMD).
3. Pilih nomor modul **`1`–`10`**, lalu *drag-and-drop* file data Anda ke jendela terminal.

Cek versi & kelengkapan dependensi lewat terminal:
```powershell
.\DataWorkstation.exe --version
.\DataWorkstation.exe --check
```

### Opsi 2: Instalasi Manual Lengkap dengan Python

Cocok jika Anda menggunakan **Linux/macOS**, ingin menjalankan dari *source code*, atau ingin mengembangkan fitur sendiri.

#### 1. Pastikan Python 3.10+ Sudah Terpasang
* **Windows:** Unduh dari [python.org/downloads](https://www.python.org/downloads/) — **wajib centang `Add python.exe to PATH`** saat instalasi.
* **macOS:** `brew install python@3.11`
* **Linux (Ubuntu/Debian):** `sudo apt update && sudo apt install python3 python3-pip python3-venv`

Cek versi di terminal:
```bash
python --version   # atau: python3 --version
```

#### 2. Unduh / Clone Repositori
```bash
git clone https://github.com/USERNAME/REPO.git
cd REPO
```
*(Jika menyalin langsung dari hasil sync penuh workspace, masuk ke folder `cd data_workstation`.)*

#### 3. Buat Virtual Environment (*Opsional, Direkomendasikan*)
```bash
# Windows (PowerShell / CMD)
python -m venv .venv
.venv\Scripts\activate

# macOS / Linux
python3 -m venv .venv
source .venv/bin/activate
```

#### 4. Instalasi Modul / Dependensi
**Cara cepat (via `requirements.txt`):**
```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

**Cara manual satu per satu:**
```bash
pip install openpyxl>=3.1.0
pip install cryptography>=41.0.0
```

**Cara instalasi offline (PC kantor / server tanpa internet):**
1. Di komputer yang terhubung internet, unduh paket `.whl`:
   ```bash
   pip download -r requirements.txt -d packages_offline
   ```
2. Salin folder `packages_offline` ke komputer tujuan, lalu jalankan:
   ```bash
   pip install --no-index --find-links=packages_offline -r requirements.txt
   ```

#### 5. Verifikasi & Jalankan Aplikasi
```bash
python data_workstation.py --check
python data_workstation.py
```
Pastikan `--check` menampilkan `openpyxl : OK` dan `cryptography : OK` sebelum menggunakan seluruh modul Excel dan enkripsi.

### Opsi 3: Build `.exe` Sendiri
* **Otomatis di GitHub (Tanpa gagal & teruji):**
  - Push ke branch `main` → file `.exe` otomatis tersedia di tab **Actions → Artifacts**.
  - Buat & push tag versi baru → otomatis membuat **GitHub Release** berisi `DataWorkstation.exe` + checksum SHA-256:
    ```bash
    git tag v2.0.0
    git push origin v2.0.0
    ```
  - Atau jalankan manual via tab **Actions → Build Windows EXE → Run workflow** (bisa centang *create_release*).
* **Lokal di Windows:** Klik dua kali atau jalankan `build_exe.bat` — script otomatis memasang dependensi, menjalankan unit test, mengompilasi `dist\DataWorkstation.exe`, dan melakukan *smoke test*.

---

## Penjelasan Lengkap Modul & Library Python

Aplikasi ini dirancang ringan dengan hanya **2 library eksternal** (selebihnya memakai *Python Standard Library* bawaan):

### A. Library Eksternal (`requirements.txt`)
| Modul | Versi Minimum | Fungsi di Dalam Aplikasi | Jika Belum Terpasang |
| :--- | :--- | :--- | :--- |
| **`openpyxl`** | `>=3.1.0` | Membaca & menulis file Excel `.xlsx` / `.xlsm`, multi-sheet, `config_master.xlsx` (Modul 8 & 9), dan laporan `_lolos.xlsx` / `_error_log.xlsx` (Modul 3). | Modul CSV/TXT tetap berjalan; menu Excel menampilkan pesan panduan `pip install openpyxl`. |
| **`cryptography`** | `>=41.0.0` | Menyediakan `Fernet` (AES-128-CBC + HMAC-SHA256) dan `InvalidToken` untuk enkripsi/dekripsi file aman di Modul 10. | Modul 1–9 tetap berjalan; Modul 10 menampilkan panduan `pip install cryptography`. |

### B. Python Standard Library (Tidak Perlu Diinstal)
| Modul | Peran & Kegunaan |
| :--- | :--- |
| `os`, `sys`, `glob` | Operasi file/folder, *drag-and-drop path*, pencarian file *prefix/folder* (Modul 2), dan deteksi OS/TTY. |
| `csv` | Parsing otomatis delimiter (`,`, `;`, `\t`, `\|`) serta ekspor CSV *minimal/full quoting* dan TXT tab-separated. |
| `re` | Mesin validasi pola *Regex* (Email, Telepon, Huruf, Alphanumeric, Custom Regex) di Modul 3 dan pembersihan kode ANSI tabel UI. |
| `datetime`, `time` | Validasi tanggal kalender nyata (`ISO` & `AS/400`), stempel waktu output unik, dan jeda polling *Safe Save* 60 detik. |
| `hashlib`, `base64`, `getpass` | Penurunan kunci **PBKDF2-HMAC-SHA256 (100.000 iterasi)**, encoding kunci URL-safe Base64, dan input sandi tersembunyi di Modul 10. |
| `tempfile` | Penulisan file secara *atomic* (`.dpw_tmp_*` lalu `os.replace()`) agar file asli tidak rusak saat enkripsi/dekripsi. |
| `ctypes` *(Windows)* | Mengaktifkan dukungan warna ANSI VT100 secara native di terminal Windows 10/11 tanpa library eksternal. |
| `typing` | Anotasi tipe Python agar kode mudah dibaca, dirawat, dan diuji. |

---

## Rincian Mendalam Setiap Modul Aplikasi (1–10)

* **Modul 1 — Universal File Splitter:** Memecah file besar berdasarkan `chunk_size` baris per file, otomatis menyertakan header di tiap pecahan, mendukung pilihan sheet, progress bar, dan 4 format output (`XLSX`, `TXT`, `CSV Minimal`, `CSV Full Quote`).
* **Modul 2 — Universal Multi-Mode Data Merger:** Menyediakan 3 cara pilih file (**Manual List**, **Prefix Match**, **Full Folder**), menanyakan konfirmasi header file teks cukup 1x untuk batch, lalu menggabungkan seluruh baris ke 1 file master.
* **Modul 3 — Interactive Data Validator (Lintas Sheet):** Mendukung **8 kategori aturan validasi** yang bisa dikombinasikan antar sheet:
  1. **Unique** (*Single Column* & *Composite Multi-Kolom*)
  2. **Required** (wajib terisi, aman untuk baris CSV pendek)
  3. **Numeric** (validasi angka `float`)
  4. **Length** (mode `exact`, `max`, dan `min`)
  5. **Date** (`ISO: YYYYMMDD` & `AS/400 Julian: CYYMMDD`, `0=19xx`, `1=20xx`)
  6. **Regex Pattern** (5 preset + Custom Regex yang langsung dikompilasi/divalidasi)
  7. **IF-THEN** (syarat `equals`/`not_empty`/`empty` → aksi `wajib_terisi`/`harus_angka`/`harus_sama_dengan`)
  8. **Enum / LOV** (1 kolom atau multi-kolom; input manual atau mengambil referensi dari file eksternal)
  * Dilengkapi menu **Lihat Ringkasan (`[9]`)**, **Reset Aturan (`[R]`)**, dan 3 mode output (Terminal Only, Export `_lolos.xlsx` + `_error_log.xlsx` dengan sheet terpisah bila multi-sheet, atau Terminal + `.txt`).
* **Modul 4 — Universal File Converter:** Mengonversi sheet pilihan dari Excel/CSV/TXT ke `XLSX`, `TXT` (tab-separated), `CSV` standar, atau `CSV` *full quoting*.
* **Modul 5 — Advanced Data Profiler:** Membaca file secara *raw* sehingga akurat menghitung `% Terisi`, jumlah kosong, jumlah unik, serta mendeteksi jumlah baris yang mengandung spasi ekstra di awal/akhir maupun sel berisi spasi saja.
* **Modul 6 — Data Searcher & Detail Finder:** Mencari kata kunci (*case-insensitive*) pada seluruh kolom atau 1 kolom spesifik dalam loop berulang (`back` untuk ganti mode), menampilkan seluruh pasangan `Nama Kolom : Nilai` yang terisi (hingga 50 hasil pertama per pencarian).
* **Modul 7 — Whitespace Sanitizer:** Mendeteksi & membersihkan spasi sampah di kiri/kanan pada Excel **maupun** CSV/TXT (opsi *Global Strip* semua kolom kotor atau pilih kolom tertentu).
* **Modul 8 — Advanced Fixed-Width Splitter (`MID`):** Memecah teks panjang menggunakan definisi panjang karakter di `config_master.xlsx` (CRUD lengkap: Jalankan, Cari, Lihat Semua, Tambah, Edit CLI, Hapus, Buka di Excel). Mendukung mode baca 1-kolom utuh tanpa memotong spasi awal agar posisi pemotongan selalu presisi.
* **Modul 9 — Advanced Fixed-Width Builder (`CONCAT`):** Menyusun beberapa kolom menjadi 1 string *fixed-width* sesuai template `config_master.xlsx` dengan **4 metode pemetaan kolom** (Manual, Daftar Koma, Skip Kolom, Otomatis). Nilai kurang panjang di-*right-padding* dengan spasi; nilai berlebih dipotong (`truncate`); slot kolom kosong diisi spasi.
* **Modul 10 — Universal File Locker (`AES`):** Mengenkripsi/dekripsi file ekstensi apa saja menggunakan *random salt* 16-byte + PBKDF2-HMAC-SHA256 (100k iterasi) + Fernet AES, penulisan *atomic*, proteksi header `DPWLOCK1` agar tidak terenkripsi dua kali, dan kompatibel membuka file terenkripsi format v1.

---

## Contoh Penggunaan & Data Uji

Folder [`examples/`](examples/) sudah menyediakan file contoh untuk mencoba langsung seluruh modul:

1. **`examples/sample_transaksi.csv`** — Berisi contoh kasus nyata untuk menguji Modul 3, 5, dan 7:
   - `ID_TX` duplikat (`TX002` di baris 2 & 3)
   - `TANGGAL_ISO` tidak valid (`20260229`, bukan tahun kabisat)
   - `KODE_TX` di luar Enum `CR,DR` (`XX`)
   - `NOMINAL` bukan angka (`ABC123`) & kosong
   - `EMAIL` format tidak valid (`budi-invalid-email`)
   - Spasi ekstra pada `NO_REK` (`"  0012345680 "`) dan `STATUS` (`"   "`)

2. **`examples/sample_fixed_width.txt`** — Contoh 3 baris *fixed-width* (28 karakter/baris) dengan spasi di awal baris ke-3 untuk menguji Modul 8:
   ```text
   0012345678CR 000000001500000
   0012345679DR 000000000250000
      1234560CR 000000000750000
   ```
   Format template di `config_master.xlsx` (otomatis dibuat oleh program saat Modul 8/9 pertama kali dibuka):

   | Group_ID | Nama_Group | Keterangan_Dokumen | Urutan | Nama_Kolom_Baru | Length |
   | :--- | :--- | :--- | :-: | :--- | :-: |
   | `LOG_TX_01` | Log Transaksi Core Banking | Contoh template fixed-width | 1 | `NO_REK` | 10 |
   | `LOG_TX_01` | Log Transaksi Core Banking | Contoh template fixed-width | 2 | `KODE_TX` | 3 |
   | `LOG_TX_01` | Log Transaksi Core Banking | Contoh template fixed-width | 3 | `NOMINAL` | 15 |

---

## Struktur Repositori

```text
.
├── .github/workflows/
│   └── build-exe.yml          # Pipeline CI: test, compile PyInstaller EXE, smoke test & Release
├── docs/
│   ├── generate_screenshots.py # Script pembuat ulang screenshot SVG dari output asli
│   └── screenshots/           # Capture layar SVG untuk dokumentasi README
├── examples/
│   ├── sample_transaksi.csv   # Data contoh Validator, Profiler, Sanitizer
│   └── sample_fixed_width.txt # Data contoh Fixed-Width Splitter/Builder
├── build_exe.bat              # Script build EXE lokal untuk Windows
├── data_workstation.py        # Source code utama (all-in-one suite v2.0)
├── requirements.txt           # Dependensi runtime (openpyxl, cryptography)
├── test_workstation.py        # Unit test otomatis
└── README.md
```

---

## Catatan & Troubleshooting

* **File `.xls` (Excel 97–2003):** Library `openpyxl` hanya mendukung `.xlsx` / `.xlsm`. Simpan ulang file `.xls` lama ke `.xlsx` atau `.csv` terlebih dahulu.
* **File sedang dibuka di Excel:** Program akan otomatis menunggu maksimal 60 detik saat menyimpan agar tidak langsung gagal (`PermissionError`).
* **Lupa sandi Modul 10 (File Locker):** Enkripsi menggunakan AES-Fernet berbasis sandi (*password-derived key*) tanpa *backdoor*, sehingga file tidak dapat dipulihkan jika sandi hilang. Selalu simpan cadangan file penting Anda.
* **Menjalankan Unit Test:**
  ```bash
  python test_workstation.py
  ```

---

## Lisensi & Hak Cipta

Copyright (c) **Hendrawan CBS 2026**. All rights reserved.
