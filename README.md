<div align="center">

![Data Processing Workstation Banner](docs/linkedin-showcase.jpg)

# Data Processing Workstation (v2.5 Turbo)

**Olah, audit, bandingkan, bersihkan, pecah, gabung, konversi, dan enkripsi file Excel (`.xlsx`/`.xls`/`.xlsb`/`.ods`), CSV, TXT, JSON & *fixed-width* TANPA perlu membuka dokumennya — bertenaga Rust Calamine Engine, anti-lag, tanpa Excel hang.**

![Gratis Full Akses](https://img.shields.io/badge/Gratis%20100%25-Full%20Akses-2ea44f?style=for-the-badge)
![Windows EXE](https://img.shields.io/badge/Windows%20x64-Portable%20.exe-0969da?style=for-the-badge&logo=windows&logoColor=white)
![Rust Calamine Engine](https://img.shields.io/badge/Engine-Rust%20Calamine%20%2B%20XlsxWriter-f74c00?style=for-the-badge)
![100% Offline](https://img.shields.io/badge/Privasi-100%25%20Offline-bf8700?style=for-the-badge)

**Gratis selamanya • Tanpa akun • Tanpa langganan • Tanpa batas baris • Data tetap 100% di komputer Anda**

[Download EXE Terbaru](#download-2-pilihan-aplikasi) · [Kenapa Pakai Ini?](#kenapa-pakai-ini) · [Unggulan: Modul 3 Validator](#3-data-validator-unggulan--kasus-audit-data-lintas-sheet-tanpa-buka-excel) · [12 Modul & Kasus Nyata](#12-modul--contoh-kasus-nyata) · [Install Python](#instalasi-manual-python)

</div>

---

## Download (2 Pilihan Aplikasi)

**Untuk Windows 10/11 (64-bit) — tinggal unduh, klik dua kali, langsung jalan tanpa instal Python:**

| Aplikasi | File (Selalu Versi Terbaru) | Cocok Untuk |
| :--- | :--- | :--- |
| **Versi GUI Desktop (v2.5 Turbo — Rekomendasi)** | [**`DataWorkstationGUI.exe`**](https://github.com/hendrawanrpl42-coder/coredata-utility-suite/releases/latest/download/DataWorkstationGUI.exe) | 12 modul lengkap, tampilan modern klik-klik, **Rust Calamine Engine** (10–40x lebih cepat + support `.xls`/`.xlsb`/`.ods`), **100% Async Anti-Lag**, Enum multi-kolom presisi, plus **Modul 11 Data Comparator (Diff)** & **Modul 12 Deduplicator & Filter**. |
| **Versi CLI Stabil (Klasik)** | [**`DataWorkstation.exe`**](https://github.com/hendrawanrpl42-coder/coredata-utility-suite/releases/latest/download/DataWorkstation.exe) | Operator yang suka kecepatan terminal & drag-and-drop. Tetap terpisah & tidak diubah. |

- [**Lihat Semua Rilis & Checksum SHA-256 (Latest)**](https://github.com/hendrawanrpl42-coder/coredata-utility-suite/releases/latest)
- [**Build Otomatis Terbaru (Actions → Artifacts)**](https://github.com/hendrawanrpl42-coder/coredata-utility-suite/actions/workflows/build-exe.yml)

Atau buka menu **Releases** di sisi kanan halaman repositori ini, lalu klik **`DataWorkstationGUI.exe`** atau **`DataWorkstation.exe`** di bagian **Assets**.
>
> **Muncul *"Windows protected your PC"*?** Itu wajar untuk file `.exe` gratis tanpa sertifikat *code-signing* komersial. Klik **More info → Run anyway**. Anda juga bisa memverifikasi keaslian file dengan file `.sha256` masing-masing:
> ```powershell
> Get-FileHash .\DataWorkstationGUI.exe -Algorithm SHA256
> Get-FileHash .\DataWorkstation.exe -Algorithm SHA256
> ```

---

## Gratis 100% & Full Akses

Tidak ada versi Pro, tidak ada masa *trial*, tidak ada *watermark*, dan tidak ada batasan jumlah baris. Semua fitur langsung terbuka penuh untuk siapa saja — pribadi, tim operasional, maupun kantor.

---

## Kenapa Pakai Ini?

- **Olah file TANPA perlu membuka dokumennya** — cukup *drag-and-drop* file `.xlsx`, `.csv`, `.txt`, `.dat`, atau `.prn` ke terminal, lalu proses langsung berjalan di belakang layar.
  - Tidak perlu menunggu Excel loading berlama-lama atau mengalami *Not Responding* saat file berukuran puluhan/ratusan MB.
  - **Bebas drama auto-format Excel** — angka panjang seperti NIK/no. rekening (`0012345678`) tidak terpotong angka nol di depannya dan tidak berubah jadi `1.23E+15`, yang sering terjadi jika file CSV/TXT dibuka langsung di Excel.
  - **File asli selalu aman** — hasil olahan otomatis disimpan ke file baru bertimestamp, tidak merusak dokumen sumber Anda.
- **Kerja 10x lebih cepat** — pecah file 25.000+ baris, gabungkan puluhan laporan 1 folder, audit ribuan baris lintas sheet, atau cari 1 kode transaksi dalam hitungan detik.
- **100% Offline & aman** — tidak ada upload ke internet atau cloud. Cocok buat data keuangan, penggajian, nasabah, dan dokumen internal.
- **Serba bisa dalam 1 jendela** — 10 utilitas praktis (split, merge, audit validasi, convert, profiling, search, clean spasi, *fixed-width* `MID`/`CONCAT`, dan enkripsi AES).
- **Presisi untuk data *legacy* & perbankan** — spasi awal pada log *fixed-width* tidak terpotong, plus validasi tanggal `ISO (YYYYMMDD)` dan `AS/400 Julian (CYYMMDD)`.
- **Anti gagal simpan** — kalau file target kebetulan masih kebuka di Excel, program otomatis menunggu sampai 60 detik alih-alih langsung error.
- **Ramah pemula** — tampilan bersih, berwarna, dilengkapi tabel, progress bar, dan tidak perlu menulis rumus Excel atau script sendiri.

---

## Tampilan Menu Utama

![Menu Utama Data Processing Workstation](docs/screenshots/00-menu-utama.svg)

---

## 12 Modul & Contoh Kasus Nyata

Semua tampilan di bawah ini adalah hasil jalan asli dari **Data Processing Workstation (v2.5 Turbo)**.

### 1. File Splitter — *Kasus: file export transaksi terlalu besar*
> **Skenario:** Anda punya `data_transaksi_besar.csv` berisi **25.000 baris** yang bikin Excel lambat atau ditolak sistem upload (batas maks. 5.000 baris/file).
>
> **Hasil:** Dipecah otomatis jadi 5 file rapi (`part_1` s/d `part_5`), header tetap ikut di tiap file, tersedia dalam `XLSX`, `TXT`, `CSV Standar`, atau `CSV Full Quote`.

![Modul 1 File Splitter](docs/screenshots/mod-01-splitter.svg)

---

### 2. Data Merger — *Kasus: gabungkan laporan dari 12 cabang*
> **Skenario:** Setiap akhir bulan ada 12 file laporan cabang (`cabang_01.csv` s/d `cabang_12.csv`) dalam satu folder yang biasanya di-*copy-paste* manual.
>
> **Hasil:** Pilih mode **Full Folder**, **Prefix Match**, atau **Manual List** — seluruh 48.250 baris langsung tergabung rapi ke 1 file master.

![Modul 2 Data Merger](docs/screenshots/mod-02-merger.svg)

---

### 3. Data Validator (Unggulan) — *Kasus: audit data lintas sheet tanpa buka Excel*

Modul 3 adalah **fitur paling kuat** di workstation ini — menggantikan puluhan rumus `COUNTIF`, `VLOOKUP`, `IF`, `LEN`, `ISNUMBER`, dan filter manual hanya lewat menu interaktif **tanpa perlu membuka dokumen Excel/CSV-nya**.

> **Skenario:** File `sample_transaksi.csv` (atau workbook Excel berisi banyak sheet) mau diimpor ke database/sistem inti, tetapi dicurigai ada `ID_TX` dobel, tanggal kabisat palsu (`20260229`), nominal berisi huruf (`ABC123`), email salah format, dan kode transaksi `XX` di luar `CR`/`DR`.

#### Kenapa Modul 3 Sangat Berguna?
- **Audit Lintas Sheet Sekaligus:** Atur aturan berbeda untuk Sheet 1, Sheet 2, dst., lalu pindai semuanya sekaligus dalam sekali jalan.
- **Review & Reset Sebelum Eksekusi:** Cek ringkasan seluruh aturan aktif (`[9]`) atau reset aturan per sheet (`[R]`) sebelum mulai scan.
- **3 Mode Output Fleksibel:**
  1. **Terminal Report Only** — cek cepat langsung di layar.
  2. **Terminal + File `.txt`** — simpan ringkasan audit siap lampirkan ke email atau laporan QA.
  3. **Pisah Otomatis ke 2 File Excel (`_lolos.xlsx` & `_error_log.xlsx`)** — data bersih langsung siap dipakai, sementara semua baris bermasalah dipisahkan lengkap dengan **nomor baris & alasan error per kolom** (otomatis dibuatkan sheet error terpisah jika multi-sheet!).

#### 8 Mesin Validasi di Modul 3
| No | Aturan | Kegunaan & Contoh Kasus Nyata |
| :-: | :--- | :--- |
| **1** | **Unique (Single & Multi-Kolom)** | Cek duplikasi pada 1 kolom (`ID_TX`, `NO_REK`) **atau kombinasi beberapa kolom sekaligus** (`KODE_CABANG + NO_REF`). Otomatis melacak seluruh nomor baris yang kembar. |
| **2** | **Required** | Pastikan kolom wajib tidak boleh kosong — termasuk mendeteksi baris CSV yang terpotong/pendek. |
| **3** | **Numeric** | Tangkap huruf/simbol yang menyelinap di kolom angka atau nominal (misal `"ABC123"`). |
| **4** | **Length (`Exact` / `Max` / `Min`)** | Cek jumlah digit pas — misal NIK harus tepat `16` digit, No. Rekening tepat `10` digit, atau batas maksimal/minimal karakter. |
| **5** | **Date (`ISO` & `AS/400 Julian`)** | Validasi **tanggal kalender asli** untuk `YYYYMMDD` dan `CYYMMDD` (`0`=19xx, `1`=20xx). Tanggal mustahil seperti `20260229` langsung tertangkap. |
| **6** | **Regex Pattern (Preset + Custom)** | 5 preset siap pakai (**Email**, **No. Telepon 10–14 digit**, **Alphanumeric Kapital**, **Huruf a-z / A-Z / campuran**, **Nama/Spasi**) plus **Custom Regex** dengan pengecekan sintaks otomatis. |
| **7** | **Aturan Bersyarat (`IF-THEN`)** | Cek logika bisnis antar kolom — contoh: *"JIKA `STATUS = OPEN`, MAKA `NOMINAL` harus angka"*, atau *"JIKA `KODE_CABANG` terisi, MAKA `NO_REF` wajib terisi"*, atau *"harus sama dengan nilai tertentu"*. |
| **8** | **Enum / LOV (Single & Multi-Kolom)** | Pengganti `VLOOKUP` otomatis! Cocokkan 1 kolom (`KODE_TX` harus `CR`/`DR`) **atau kombinasi beberapa kolom** terhadap daftar ketik manual maupun langsung mengambil referensi dari file Excel/CSV/TXT eksternal. |

![Modul 3 Data Validator](docs/screenshots/mod-03-validator.svg)

---

### 4. File Converter — *Kasus: ubah format antar sistem*
> **Skenario:** Sistem A mengeluarkan file `.xlsx`, sedangkan sistem B hanya menerima `.csv` *full-quote* atau `.txt` *tab-separated*.
>
> **Hasil:** Konversi silang instan sambil memilih sheet yang diinginkan dan aturan tanda kutip CSV.

![Modul 4 File Converter](docs/screenshots/mod-04-converter.svg)

---

### 5. Data Profiler — *Kasus: cek kondisi file mentah dalam 2 detik*
> **Skenario:** Baru terima file dari tim lain dan belum tahu apakah ada kolom kosong, nilai dobel, atau spasi nyempil yang bikin `VLOOKUP` gagal.
>
> **Hasil:** Langsung keluar tabel ringkas `% Terisi`, jumlah kosong, nilai unik, dan peringatan **Spasi Ekstra** — akurat untuk Excel maupun CSV/TXT.

![Modul 5 Data Profiler](docs/screenshots/mod-05-profiler.svg)

---

### 6. Data Searcher — *Kasus: cari 1 transaksi tanpa buka Excel*
> **Skenario:** Cuma ingin mengecek semua baris yang mengandung kode `TX002` di file besar tanpa menunggu Excel terbuka.
>
> **Hasil:** Cari di semua kolom (*General Search*) atau 1 kolom tertentu (*Targeted Search*), detail barisnya langsung tampil rapi di terminal.

![Modul 6 Data Searcher](docs/screenshots/mod-06-searcher.svg)

---

### 7. Whitespace Sanitizer — *Kasus: `VLOOKUP` / `JOIN` selalu `#N/A`*
> **Skenario:** Nomor rekening `"  0012345680 "` terlihat normal di layar, padahal ada spasi di kiri dan kanan.
>
> **Hasil:** Mendeteksi persis kolom mana saja yang kotor (Excel maupun CSV/TXT), lalu bersihkan sekaligus (**Global Strip**) atau pilih kolom tertentu saja.

![Modul 7 Whitespace Sanitizer](docs/screenshots/mod-07-sanitizer.svg)

---

### 8. Fixed-Width Splitter (`MID`) — *Kasus: pecah log teks 28 karakter ke kolom*
> **Skenario:** Anda dapat file log mentah seperti `sample_fixed_width.txt`:
> ```text
> 0012345678CR 000000001500000
> 0012345679DR 000000000250000
>    1234560CR 000000000750000
> ```
> Biasanya spasi di awal baris ke-3 ikut terhapus sehingga kolom setelahnya geser semua.
>
> **Hasil:** Modul 8 menjaga spasi awal tetap utuh dan memotong tepat sesuai template `config_master.xlsx` (tambah/edit/hapus template bisa langsung dari CLI atau Excel).

![Modul 8 Fixed-Width Splitter](docs/screenshots/mod-08-fixed-width-splitter.svg)

---

### 9. Fixed-Width Builder (`CONCAT`) — *Kasus: susun file siap upload ke sistem legacy*
> **Skenario:** Punya tabel Excel biasa (`NO_REK`, `KODE_TX`, `NOMINAL`), lalu harus dijadikan 1 baris teks sepanjang tepat **28 karakter** lengkap dengan *right-padding* spasi.
>
> **Hasil:** Pilih 1 dari 4 metode pemetaan kolom (Manual, Daftar Koma, Skip Kolom, atau Otomatis) — nilai kurang panjang otomatis ditambah spasi, nilai kepanjangan otomatis dipotong presisi.

![Modul 9 Fixed-Width Builder](docs/screenshots/mod-09-fixed-width-builder.svg)

---

### 10. File Locker (`AES`) — *Kasus: kunci laporan rahasia sebelum dikirim*
> **Skenario:** Perlu mengamankan `laporan_gaji.xlsx` atau file apa saja dengan sandi kuat sebelum disimpan di flashdisk/shared folder.
>
> **Hasil:** File dienkripsi dengan **PBKDF2-HMAC-SHA256 (100.000 iterasi)** + **Fernet (AES-128-CBC + HMAC-SHA256)**. Penulisan dilakukan secara *atomic* agar file tidak rusak jika terputus, dan dilindungi header `DPWLOCK1` agar tidak terenkripsi dua kali (tetap bisa membuka file terenkripsi versi lama).

![Modul 10 File Locker](docs/screenshots/mod-10-file-locker.svg)

---

### 11. Data Comparator / Diff *(BARU di v2.5 Turbo)* — *Kasus: bandingkan laporan bulan lalu vs bulan ini*
> **Skenario:** Ada dua versi file transaksi atau master data (`lama.xlsx` vs `baru.xlsx`) berisi puluhan ribu baris, dan Anda perlu tahu persis baris mana yang **ditambahkan**, **dihapus**, atau **berubah nilainya** (kolom per kolom).
>
> **Hasil:** Pilih 1+ **Kolom Kunci** (*Key-Based Diff*) atau kosongkan untuk *Positional Diff*, lalu ekspor otomatis ke laporan Excel multi-sheet (`Ringkasan_Diff`, `Berubah_Changed`, `Ditambahkan_Added`, `Dihapus_Removed`).

---

### 12. Quick Deduplicator & Filter *(BARU di v2.5 Turbo)* — *Kasus: hapus duplikat & saring baris tanpa buka Excel*
> **Skenario:** File export berisi ratusan ribu baris dengan data ganda dan status campuran (`OPEN`/`CLOSED`), sementara Anda hanya butuh baris `OPEN` yang unik (*Keep First* atau *Keep Last*).
>
> **Hasil:** Filter super cepat (11 operator termasuk `equals`, `contains`, `>`, `<`, `regex`) + hapus duplikat 1/multi-kolom sekaligus, lengkap dengan opsi ekspor log `_duplikat_dibuang.xlsx` serta output `XLSX`, `CSV`, `TXT`, atau `JSON`.

---

## Instalasi Manual (Python)

Kalau pakai **macOS / Linux**, atau ingin menjalankan dari *source code* Python:

1. **Install Python 3.10+** *(di Windows pastikan centang `Add python.exe to PATH`)*.
2. **Clone & masuk folder repositori:**
   ```bash
   git clone https://github.com/hendrawanrpl42-coder/coredata-utility-suite.git
   cd coredata-utility-suite
   ```
3. **Install library yang dipakai** (sisanya bawaan Python):
   ```bash
   pip install -r requirements.txt
   ```
   *Untuk PC kantor tanpa internet:*
   ```bash
   # Di PC online:
   pip download -r requirements.txt -d packages_offline
   # Di PC offline:
   pip install --no-index --find-links=packages_offline -r requirements.txt
   ```
4. **Cek & jalankan (pilih salah satu):**
   ```bash
   # Versi GUI Desktop (v2.5 Turbo — Rust Calamine + 12 Modul):
   python data_workstation_gui.py

   # Versi CLI Stabil (terminal klasik):
   python data_workstation.py --check
   python data_workstation.py
   ```

| Library | Fungsi |
| :--- | :--- |
| **`python-calamine`** | Pembaca spreadsheet **berbasis Rust** berkecepatan tinggi (10–40x lebih cepat) — mendukung `.xlsx`, `.xlsm`, `.xlsb`, `.xls` (97–2003), dan `.ods`! |
| **`xlsxwriter`** | Penulis Excel `.xlsx` berkecepatan tinggi (`constant_memory=True`) yang menjaga angka nol di depan (*leading zero*) & bebas auto-formula. |
| **`openpyxl`** | Fallback Excel & manajemen `config_master.xlsx` (juga dipakai versi CLI stabil). |
| **`cryptography`** | Enkripsi & dekripsi AES-Fernet di Modul 10. |
| *Standard Library* | `os`, `sys`, `glob`, `csv`, `json`, `re`, `datetime`, `time`, `hashlib`, `base64`, `getpass`, `tempfile`, `threading`, `queue`, `tkinter`, `ctypes`, `typing` (bawaan Python). |

### Build `.exe` Sendiri
- **Otomatis lewat GitHub Actions:** Setiap push ke `main` langsung menguji kedua versi, membangun **`DataWorkstation.exe`** (CLI stabil) & **`DataWorkstationGUI.exe`** (v2.5 Turbo GUI), melakukan *smoke test*, dan menerbitkan keduanya otomatis ke tab **Releases (`latest`)**.
- **Lokal di Windows:**
  ```powershell
  pip install -r requirements.txt pyinstaller
  # Build Versi CLI Stabil:
  pyinstaller --onefile --console --name DataWorkstation --collect-all cryptography --collect-submodules openpyxl --hidden-import openpyxl.cell._writer --hidden-import _cffi_backend data_workstation.py
  # Build Versi GUI Desktop (v2.5 Turbo):
  pyinstaller --onefile --windowed --name DataWorkstationGUI --hidden-import workstation_engine --collect-all python_calamine --collect-submodules xlsxwriter --collect-all cryptography --collect-submodules openpyxl --hidden-import openpyxl.cell._writer --hidden-import _cffi_backend --hidden-import tkinter --hidden-import tkinter.ttk --hidden-import tkinter.filedialog --hidden-import tkinter.messagebox data_workstation_gui.py
  ```

---

## Info Tambahan

- **Format Spreadsheet Didukung (GUI v2.5 Turbo):** `.xlsx`, `.xlsm`, `.xlsb` (Excel Binary), `.xls` (Excel 97–2003), `.ods` (LibreOffice Calc), `.csv`, `.txt`, `.dat`, `.prn`, serta ekspor `.json`.
- **Lupa sandi Modul 10:** Tidak ada *backdoor* karena kunci dibuat langsung dari sandi Anda — simpan cadangan file penting.
- **Uji otomatis:** Jalankan `python test_workstation.py` (CLI stabil) dan `python test_workstation_engine.py` (engine cepat GUI).

---

<div align="center">

**Gratis & Full Akses untuk digunakan**
Copyright (c) **Hendrawan 2026**. All rights reserved.

</div>
