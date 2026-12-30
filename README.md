<div align="center">

# Data Processing Workstation

**Satu aplikasi ringan untuk beresin kerjaan Excel, CSV, TXT, *fixed-width*, sampai enkripsi file — tanpa rumus ribet, tanpa Excel hang.**

![Gratis Full Akses](https://img.shields.io/badge/Gratis%20100%25-Full%20Akses-2ea44f?style=for-the-badge)
![Windows EXE](https://img.shields.io/badge/Windows%20x64-Portable%20.exe-0969da?style=for-the-badge&logo=windows&logoColor=white)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776ab?style=for-the-badge&logo=python&logoColor=white)
![100% Offline](https://img.shields.io/badge/Privasi-100%25%20Offline-bf8700?style=for-the-badge)

**Gratis selamanya • Tanpa akun • Tanpa langganan • Tanpa batas baris • Data tetap 100% di komputer Anda**

[Download EXE](#download) · [Kenapa Pakai Ini?](#kenapa-pakai-ini) · [10 Modul & Contoh Kasus](#10-modul--contoh-kasus-nyata) · [Install Python](#instalasi-manual-python)

</div>

---

## Download

**Untuk Windows 10/11 (64-bit) — tinggal unduh, klik dua kali, langsung jalan tanpa instal Python:**

1. Buka menu **Releases** di sisi kanan halaman repositori ini (rilis terbaru **`v2.0.0`**).
2. Di bagian **Assets**, klik **`DataWorkstation.exe`** untuk mengunduh langsung.
3. Jalankan file-nya — semua 10 modul langsung terbuka penuh.

> **Tips:** Jika ingin mengecek build otomatis paling baru dari branch utama, buka tab **Actions → Build Windows EXE → Artifacts → `DataWorkstation-Windows-x64`**.
>
> **Muncul *"Windows protected your PC"*?** Itu wajar untuk file `.exe` gratis tanpa sertifikat *code-signing* komersial. Klik **More info → Run anyway**. Anda juga bisa memverifikasi keaslian file dengan checksum **`DataWorkstation.exe.sha256`**:
> ```powershell
> Get-FileHash .\DataWorkstation.exe -Algorithm SHA256
> ```

---

## Gratis 100% & Full Akses

Tidak ada versi Pro, tidak ada masa *trial*, tidak ada *watermark*, dan tidak ada batasan jumlah baris. Semua fitur langsung terbuka penuh untuk siapa saja — pribadi, tim operasional, maupun kantor.

---

## Kenapa Pakai Ini?

- **Kerja 10x lebih cepat** — pecah file 25.000+ baris, gabungkan puluhan laporan 1 folder, atau cari 1 kode transaksi dalam hitungan detik tanpa menunggu Excel loading.
- **100% Offline & aman** — tidak ada upload ke internet atau cloud. Cocok buat data keuangan, penggajian, nasabah, dan dokumen internal.
- **Serba bisa dalam 1 jendela** — 10 utilitas praktis (split, merge, audit validasi, convert, profiling, search, clean spasi, *fixed-width* `MID`/`CONCAT`, dan enkripsi AES).
- **Presisi untuk data *legacy* & perbankan** — spasi awal pada log *fixed-width* tidak terpotong, plus validasi tanggal `ISO (YYYYMMDD)` dan `AS/400 Julian (CYYMMDD)`.
- **Anti gagal simpan** — kalau file target kebetulan masih kebuka di Excel, program otomatis menunggu sampai 60 detik alih-alih langsung error.
- **Ramah pemula** — cukup seret (*drag-and-drop*) file langsung ke terminal, tampilannya bersih, berwarna, dan dilengkapi tabel serta progress bar.

---

## Tampilan Menu Utama

![Menu Utama Data Processing Workstation](data_workstation/docs/screenshots/00-menu-utama.svg)

---

## 10 Modul & Contoh Kasus Nyata

Semua tampilan di bawah ini adalah hasil jalan asli dari **Data Processing Workstation v2.0**.

### 1. File Splitter — *Kasus: file export transaksi terlalu besar*
> **Skenario:** Anda punya `data_transaksi_besar.csv` berisi **25.000 baris** yang bikin Excel lambat atau ditolak sistem upload (batas maks. 5.000 baris/file).
>
> **Hasil:** Dipecah otomatis jadi 5 file rapi (`part_1` s/d `part_5`), header tetap ikut di tiap file, tersedia dalam `XLSX`, `TXT`, `CSV Standar`, atau `CSV Full Quote`.

![Modul 1 File Splitter](data_workstation/docs/screenshots/mod-01-splitter.svg)

---

### 2. Data Merger — *Kasus: gabungkan laporan dari 12 cabang*
> **Skenario:** Setiap akhir bulan ada 12 file laporan cabang (`cabang_01.csv` s/d `cabang_12.csv`) dalam satu folder yang biasanya di-*copy-paste* manual.
>
> **Hasil:** Pilih mode **Full Folder**, **Prefix Match**, atau **Manual List** — seluruh 48.250 baris langsung tergabung rapi ke 1 file master.

![Modul 2 Data Merger](data_workstation/docs/screenshots/mod-02-merger.svg)

---

### 3. Data Validator — *Kasus: audit data sebelum masuk database*
> **Skenario:** File `sample_transaksi.csv` mau diimpor ke sistem, tetapi dicurigai ada `ID_TX` dobel, tanggal kabisat palsu (`20260229`), nominal berisi huruf (`ABC123`), email salah format, dan kode transaksi `XX` di luar `CR`/`DR`.
>
> **Hasil:** Modul 3 mengecek lintas sheet dengan **8 jenis aturan** (*Unique* single/multi-kolom, *Required*, *Numeric*, *Length* exact/max/min, *Date* ISO/AS400, *Regex*, *IF-THEN*, dan *Enum/LOV* dari input manual atau file referensi). Bisa langsung tampil di layar, disimpan ke `.txt`, atau dipisah otomatis menjadi `_lolos.xlsx` dan `_error_log.xlsx`.

![Modul 3 Data Validator](data_workstation/docs/screenshots/mod-03-validator.svg)

---

### 4. File Converter — *Kasus: ubah format antar sistem*
> **Skenario:** Sistem A mengeluarkan file `.xlsx`, sedangkan sistem B hanya menerima `.csv` *full-quote* atau `.txt` *tab-separated*.
>
> **Hasil:** Konversi silang instan sambil memilih sheet yang diinginkan dan aturan tanda kutip CSV.

![Modul 4 File Converter](data_workstation/docs/screenshots/mod-04-converter.svg)

---

### 5. Data Profiler — *Kasus: cek kondisi file mentah dalam 2 detik*
> **Skenario:** Baru terima file dari tim lain dan belum tahu apakah ada kolom kosong, nilai dobel, atau spasi nyempil yang bikin `VLOOKUP` gagal.
>
> **Hasil:** Langsung keluar tabel ringkas `% Terisi`, jumlah kosong, nilai unik, dan peringatan **Spasi Ekstra** — akurat untuk Excel maupun CSV/TXT.

![Modul 5 Data Profiler](data_workstation/docs/screenshots/mod-05-profiler.svg)

---

### 6. Data Searcher — *Kasus: cari 1 transaksi tanpa buka Excel*
> **Skenario:** Cuma ingin mengecek semua baris yang mengandung kode `TX002` di file besar tanpa menunggu Excel terbuka.
>
> **Hasil:** Cari di semua kolom (*General Search*) atau 1 kolom tertentu (*Targeted Search*), detail barisnya langsung tampil rapi di terminal.

![Modul 6 Data Searcher](data_workstation/docs/screenshots/mod-06-searcher.svg)

---

### 7. Whitespace Sanitizer — *Kasus: `VLOOKUP` / `JOIN` selalu `#N/A`*
> **Skenario:** Nomor rekening `"  0012345680 "` terlihat normal di layar, padahal ada spasi di kiri dan kanan.
>
> **Hasil:** Mendeteksi persis kolom mana saja yang kotor (Excel maupun CSV/TXT), lalu bersihkan sekaligus (**Global Strip**) atau pilih kolom tertentu saja.

![Modul 7 Whitespace Sanitizer](data_workstation/docs/screenshots/mod-07-sanitizer.svg)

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

![Modul 8 Fixed-Width Splitter](data_workstation/docs/screenshots/mod-08-fixed-width-splitter.svg)

---

### 9. Fixed-Width Builder (`CONCAT`) — *Kasus: susun file siap upload ke sistem legacy*
> **Skenario:** Punya tabel Excel biasa (`NO_REK`, `KODE_TX`, `NOMINAL`), lalu harus dijadikan 1 baris teks sepanjang tepat **28 karakter** lengkap dengan *right-padding* spasi.
>
> **Hasil:** Pilih 1 dari 4 metode pemetaan kolom (Manual, Daftar Koma, Skip Kolom, atau Otomatis) — nilai kurang panjang otomatis ditambah spasi, nilai kepanjangan otomatis dipotong presisi.

![Modul 9 Fixed-Width Builder](data_workstation/docs/screenshots/mod-09-fixed-width-builder.svg)

---

### 10. File Locker (`AES`) — *Kasus: kunci laporan rahasia sebelum dikirim*
> **Skenario:** Perlu mengamankan `laporan_gaji.xlsx` atau file apa saja dengan sandi kuat sebelum disimpan di flashdisk/shared folder.
>
> **Hasil:** File dienkripsi dengan **PBKDF2-HMAC-SHA256 (100.000 iterasi)** + **Fernet (AES-128-CBC + HMAC-SHA256)**. Penulisan dilakukan secara *atomic* agar file tidak rusak jika terputus, dan dilindungi header `DPWLOCK1` agar tidak terenkripsi dua kali (tetap bisa membuka file terenkripsi versi lama).

![Modul 10 File Locker](data_workstation/docs/screenshots/mod-10-file-locker.svg)

---

## Instalasi Manual (Python)

Kalau pakai **macOS / Linux**, atau ingin menjalankan dari *source code* Python:

1. **Install Python 3.10+** *(di Windows pastikan centang `Add python.exe to PATH`)*.
2. **Clone & masuk folder aplikasi:**
   ```bash
   git clone <URL_REPO_INI>
   cd <NAMA_FOLDER_REPO>/data_workstation
   ```
3. **Install 2 library yang dipakai** (sisanya bawaan Python):
   ```bash
   pip install -r requirements.txt
   # atau manual:
   # pip install openpyxl>=3.1.0 cryptography>=41.0.0
   ```
   *Untuk PC kantor tanpa internet:*
   ```bash
   # Di PC online:
   pip download -r requirements.txt -d packages_offline
   # Di PC offline:
   pip install --no-index --find-links=packages_offline -r requirements.txt
   ```
4. **Cek & jalankan:**
   ```bash
   python data_workstation.py --check
   python data_workstation.py
   ```

| Library | Fungsi |
| :--- | :--- |
| **`openpyxl`** | Baca & tulis Excel `.xlsx` / `.xlsm`, `config_master.xlsx`, dan file hasil validasi. |
| **`cryptography`** | Enkripsi & dekripsi AES-Fernet di Modul 10. |
| *Standard Library* | `os`, `sys`, `glob`, `csv`, `re`, `datetime`, `time`, `hashlib`, `base64`, `getpass`, `tempfile`, `ctypes`, `typing` (bawaan Python). |

### Build `.exe` Sendiri
- **Otomatis lewat GitHub Actions:** Setiap push ke `main` langsung menguji kode, membangun `DataWorkstation.exe`, melakukan *smoke test*, dan menerbitkannya ke tab **Releases**.
- **Lokal di Windows:** Jalankan `data_workstation\build_exe.bat`.

---

## File Contoh Siap Coba

Di folder [`data_workstation/examples/`](data_workstation/examples/) tersedia:
- `sample_transaksi.csv` — data uji Modul 3, 5, 6, & 7 (berisi duplikat, tanggal invalid, nominal huruf, email salah, dan spasi ekstra).
- `sample_fixed_width.txt` — data uji Modul 8 & 9 (termasuk baris dengan spasi awal).

## Info Tambahan

- **File `.xls` lama (Excel 97–2003):** Simpan ulang sebagai `.xlsx` atau `.csv` terlebih dahulu karena `openpyxl` hanya mendukung `.xlsx`/`.xlsm`.
- **Lupa sandi Modul 10:** Tidak ada *backdoor* karena kunci dibuat langsung dari sandi Anda — simpan cadangan file penting.
- **Uji otomatis:** Jalankan `python data_workstation/test_workstation.py`.

---

<div align="center">

**Gratis & Full Akses untuk digunakan**
Copyright (c) **Hendrawan 2026**. All rights reserved.

</div>
