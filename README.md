<div align="center">

![Data Processing Workstation Banner](docs/linkedin-showcase.jpg)

# Data Processing Workstation (v2.5 Turbo)

**Olah, audit, bandingkan, bersihkan, pecah, gabung, konversi, dan enkripsi file Excel (`.xlsx`/`.xls`/`.xlsb`/`.ods`), CSV, TXT, JSON & *fixed-width* TANPA perlu membuka dokumennya — bertenaga Rust Calamine Engine, anti-lag, tanpa Excel hang.**

![Gratis Full Akses](https://img.shields.io/badge/Gratis%20100%25-Full%20Akses-2ea44f?style=for-the-badge)
![Windows EXE](https://img.shields.io/badge/Windows%20x64-Portable%20.exe-0969da?style=for-the-badge&logo=windows&logoColor=white)
![Rust Calamine Engine](https://img.shields.io/badge/Engine-Rust%20Calamine%20%2B%20XlsxWriter-f74c00?style=for-the-badge)
![100% Offline](https://img.shields.io/badge/Privasi-100%25%20Offline-bf8700?style=for-the-badge)

**Gratis selamanya • Tanpa akun • Tanpa langganan • Tanpa batas baris • Data tetap 100% di komputer Anda**

[Download EXE Terbaru](#download-2-pilihan-aplikasi) · [Target Pengguna](#siapa-yang-cocok-memakai-ini-target-pengguna) · [Kelebihan GUI v2.5 Turbo](#kenapa-pakai-ini-kelebihan-utama) · [Cara Pakai GUI](#cara-pakai-versi-gui-4-langkah-mudah) · [12 Modul & Kasus Nyata](#12-modul--contoh-kasus-nyata) · [Install Python](#instalasi-manual-python)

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

## Siapa yang Cocok Memakai Ini? (Target Pengguna)

Aplikasi ini dibuat agar **siapa pun yang sering berkutat dengan file Excel, CSV, atau TXT besar** bisa bekerja jauh lebih cepat tanpa perlu jago coding atau rumus Excel rumit:

| Target Pengguna | Masalah yang Sering Dialami | Modul Andalan |
| :--- | :--- | :--- |
| **Admin & Tim Operasional** | Gabung laporan banyak cabang, pecah file kebesaran agar lolos batas upload, hapus spasi nyempil & baris ganda. | Modul **1, 2, 7, 12** |
| **Keuangan, Akuntansi & Perbankan** | Rekonsiliasi saldo bulan lalu vs bulan ini, olah log *fixed-width* legacy/AS400, jaga *leading zero* no. rekening (`0012345678`). | Modul **3, 8, 9, 11** |
| **QA, Auditor & Data Analyst** | Validasi data lintas sheet sebelum masuk database (unik, NIK 16 digit, tanggal kabisat palsu, regex, IF-THEN, lookup master/Enum). | Modul **3, 5, 6, 11** |
| **HR & Payroll** | Mengamankan file gaji/data karyawan dengan sandi kuat sebelum disimpan di flashdisk atau shared folder kantor. | Modul **10, 3, 12** |
| **IT Support & Developer** | Konversi cepat antar format (`.xls`, `.xlsb`, `.ods`, `.xlsx`, `.csv`, `.txt`, `.json`) & cari 1 transaksi di file ratusan MB. | Modul **4, 6, 8, 9, 11** |

---

## Kenapa Pakai Ini? (Kelebihan Utama)

- **Jauh Lebih Cepat & Anti *Not Responding*:** Versi GUI v2.5 Turbo memakai **Rust Calamine Engine** + **XlsxWriter (`constant_memory=True`)** yang membaca & menulis Excel **10–40x lebih cepat**. Benchmark **50.000 baris `.xlsx`**: baca header **~354 ms**, validasi penuh + ekspor 2 file Excel selesai **~3,6 detik**.
- **Semua Proses di *Background Thread*:** Jendela aplikasi tetap halus & bisa diklik bahkan saat mengolah file berat — lengkap dengan **progress bar**, **timer waktu proses**, dan tombol **Batal**.
- **Olah File TANPA Membuka Excel:** Cukup pilih file `.xlsx`, `.xlsm`, `.xlsb`, `.xls` (Excel 97–2003), `.ods`, `.csv`, `.txt`, `.dat`, atau `.prn`. Tidak perlu menunggu Excel loading atau *freeze*.
- **Bebas Drama Auto-Format Excel:** Angka panjang seperti NIK / No. Rekening (`0012345678`) tidak kehilangan angka nol di depan dan tidak berubah menjadi `1.23E+15`.
- **100% Offline & Privasi Aman:** Tidak ada upload ke internet/cloud. Semua data keuangan, gaji, dan nasabah tetap 100% di komputer Anda.
- **File Asli Selalu Aman:** Hasil olahan otomatis disimpan sebagai file baru bertimestamp — dokumen sumber tidak pernah tertimpa.
- **12 Utilitas Lengkap dalam 1 Jendela:** Mulai dari pecah, gabung, audit validasi 8 mesin, konversi (termasuk JSON), profiling, pencarian, pembersih spasi, *fixed-width* (`MID`/`CONCAT`), enkripsi AES, **bandingkan 2 file (Diff)**, hingga **hapus duplikat & filter cepat**.
- **Template Bisa Disimpan & Dibagikan:** Aturan validasi Modul 3 bisa disimpan ke file `.json` (sekali atur, tinggal klik **Muat** besoknya), dan aturan *fixed-width* tersimpan rapi di `config_master.xlsx`.
- **Anti Gagal Simpan:** Jika file target kebetulan masih terbuka di Excel, aplikasi otomatis menunggu sampai 60 detik alih-alih langsung error.

### Perbandingan Singkat: Excel Manual vs Data Workstation GUI v2.5 Turbo
| Pekerjaan | Excel Manual | Data Workstation GUI v2.5 Turbo |
| :--- | :--- | :--- |
| Buka file 50.000–200.000 baris | Sering lambat / *Not Responding* | **Hitungan milidetik – detik** (tanpa buka file) |
| Audit 8 aturan lintas sheet | Puluhan rumus `COUNTIF`, `VLOOKUP`, `IF`, `LEN` | **Klik-klik di Modul 3**, simpan template `.json` |
| Angka nol di depan (`0012345678`) | Sering terpotong jadi `12345678` | **Utuh 100%** (auto-safe text writer) |
| Bandingkan 2 file (Diff) | Rumus `VLOOKUP` berlapis & rawan salah | **Modul 11**: otomatis pisah *Changed / Added / Removed* |
| Format `.xls`, `.xlsb`, `.ods` | Perlu konversi manual satu per satu | **Didukung langsung** oleh Rust Calamine |

---

## Tampilan Aplikasi (GUI Desktop & CLI Stabil)

| Tampilan GUI (`DataWorkstationGUI.exe`) | Tampilan CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Dashboard GUI v2.5 Turbo](docs/screenshots/gui-00-dashboard.svg) | ![Menu Utama CLI Stabil](docs/screenshots/00-menu-utama.svg) |

---

## Cara Pakai Versi GUI (4 Langkah Mudah)

Tidak perlu instal Python atau mengetik perintah apa pun — cukup gunakan **`DataWorkstationGUI.exe`**:

1. **Download & Jalankan**
   - Unduh [**`DataWorkstationGUI.exe`**](https://github.com/hendrawanrpl42-coder/coredata-utility-suite/releases/latest/download/DataWorkstationGUI.exe), lalu klik dua kali.
   - Jika muncul peringatan *"Windows protected your PC"*, klik **More info → Run anyway**.
2. **Pilih Modul di Sidebar Kiri**
   - Klik salah satu dari **12 modul** di sisi kiri (atau kartu cepat di halaman **Dashboard**).
   - Pastikan indikator di kiri bawah menampilkan `calamine (Rust): OK`, `xlsxwriter: OK`, dan `cryptography: OK`.
3. **Pilih File & Atur Opsi**
   - Klik tombol **Pilih...** untuk memilih file `.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv`, atau `.txt`.
   - Aplikasi memindai daftar sheet & kolom secara otomatis di latar belakang (**tanpa hang**).
   - Centang **Ada Header** jika baris pertama berisi nama kolom.
4. **Klik Jalankan & Buka Hasilnya**
   - Pantau proses lewat **progress bar** dan **timer** di bagian bawah layar (tersedia tombol **Batal** kapan saja).
   - Setelah selesai, klik **Buka Folder Output** di pojok kanan bawah untuk langsung mengambil file hasilnya.

> **Tips Hemat Waktu:**
> - Di **Modul 3 (Data Validator)**, setelah selesai menyusun aturan validasi, klik **Simpan** di bagian *Template Konfigurasi Validasi*. Besok saat menerima file baru dengan format sama, cukup pilih file → klik **Muat** → **Jalankan Audit Validasi**!
> - Di **Modul 8 & 9 (Fixed-Width)**, template panjang karakter kolom tersimpan di `config_master.xlsx` dan bisa diedit langsung lewat tombol **Kelola Template** di dalam GUI.

---

## 12 Modul & Contoh Kasus Nyata

Semua tampilan & panduan di bawah ini berlaku untuk **Data Processing Workstation (v2.5 Turbo)**.

> **Catatan Capture:** Setiap modul di bawah ini menampilkan **keduanya sekaligus** — tampilan **GUI Desktop (`DataWorkstationGUI.exe`)** di sebelah kiri dan **CLI (`DataWorkstation.exe` / Engine Preview)** di sebelah kanan.

### 1. File Splitter — *Kasus: file export transaksi terlalu besar*
> **Skenario:** Anda punya `data_transaksi_besar.csv` berisi **25.000 baris** yang bikin Excel lambat atau ditolak sistem upload (batas maks. 5.000 baris/file).
>
> **Hasil:** Dipecah otomatis jadi 5 file rapi (`part_1` s/d `part_5`), header tetap ikut di tiap file, tersedia dalam `XLSX`, `TXT`, `CSV Standar`, atau `CSV Full Quote`.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 1 File Splitter GUI](docs/screenshots/gui-01-splitter.svg) | ![Modul 1 File Splitter CLI](docs/screenshots/mod-01-splitter.svg) |

---

### 2. Data Merger — *Kasus: gabungkan laporan dari 12 cabang*
> **Skenario:** Setiap akhir bulan ada 12 file laporan cabang (`cabang_01.csv` s/d `cabang_12.csv`) dalam satu folder yang biasanya di-*copy-paste* manual.
>
> **Hasil:** Pilih mode **Full Folder**, **Prefix Match**, atau **Manual List** — seluruh 48.250 baris langsung tergabung rapi ke 1 file master.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 2 Data Merger GUI](docs/screenshots/gui-02-merger.svg) | ![Modul 2 Data Merger CLI](docs/screenshots/mod-02-merger.svg) |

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
| **8** | **Enum / LOV (Single & Multi-Kolom)** | Pengganti `VLOOKUP` otomatis! Cocokkan 1 kolom (`KODE_TX` harus `CR`/`DR`) **atau kombinasi beberapa kolom** (walau nama kolom target & file referensi berbeda!) terhadap daftar manual maupun file Excel/CSV/TXT eksternal. Mendukung opsi **Case-Insensitive (`[CI]`)** & loading *async* anti-lag. |

> **Cara Pakai di GUI (Modul 3):**
> 1. Pilih **File Sumber** & **Sheet Aktif** (header dipindai otomatis di *background*).
> 2. Tambah aturan lewat 5 tab: *Unique/Wajib/Angka*, *Panjang & Tanggal*, *Regex Pattern*, *IF-THEN*, dan **Enum / LOV**.
> 3. Untuk **Enum / LOV dari File Referensi**, pilih pasangan **Kolom Target** (kiri) dan **Kolom Referensi** (kanan) dengan urutan yang sama — centang **Abaikan huruf besar/kecil** bila perlu.
> 4. Klik **Simpan** template `.json` agar tidak perlu mengatur ulang besok, lalu klik **Jalankan Audit Validasi**.
> 5. Cek ringkasan atau cari cepat baris bermasalah di kotak **Filter cepat error** pada tab *Tabel Baris Error*.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 3 Data Validator GUI Tab Enum/LOV](docs/screenshots/gui-03-validator-enum.svg) | ![Modul 3 Data Validator CLI](docs/screenshots/mod-03-validator.svg) |

---

### 4. File Converter — *Kasus: ubah format antar sistem*
> **Skenario:** Sistem A mengeluarkan file `.xlsx`, sedangkan sistem B hanya menerima `.csv` *full-quote* atau `.txt` *tab-separated*.
>
> **Hasil:** Konversi silang instan sambil memilih sheet yang diinginkan dan aturan tanda kutip CSV.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 4 File Converter GUI](docs/screenshots/gui-04-converter.svg) | ![Modul 4 File Converter CLI](docs/screenshots/mod-04-converter.svg) |

---

### 5. Data Profiler — *Kasus: cek kondisi file mentah dalam 2 detik*
> **Skenario:** Baru terima file dari tim lain dan belum tahu apakah ada kolom kosong, nilai dobel, atau spasi nyempil yang bikin `VLOOKUP` gagal.
>
> **Hasil:** Langsung keluar tabel ringkas `% Terisi`, jumlah kosong, nilai unik, dan peringatan **Spasi Ekstra** — akurat untuk Excel maupun CSV/TXT.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 5 Data Profiler GUI](docs/screenshots/gui-05-profiler.svg) | ![Modul 5 Data Profiler CLI](docs/screenshots/mod-05-profiler.svg) |

---

### 6. Data Searcher — *Kasus: cari 1 transaksi tanpa buka Excel*
> **Skenario:** Cuma ingin mengecek semua baris yang mengandung kode `TX002` di file besar tanpa menunggu Excel terbuka.
>
> **Hasil:** Cari di semua kolom (*General Search*) atau 1 kolom tertentu (*Targeted Search*), detail barisnya langsung tampil rapi di terminal.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 6 Data Searcher GUI](docs/screenshots/gui-06-searcher.svg) | ![Modul 6 Data Searcher CLI](docs/screenshots/mod-06-searcher.svg) |

---

### 7. Whitespace Sanitizer — *Kasus: `VLOOKUP` / `JOIN` selalu `#N/A`*
> **Skenario:** Nomor rekening `"  0012345680 "` terlihat normal di layar, padahal ada spasi di kiri dan kanan.
>
> **Hasil:** Mendeteksi persis kolom mana saja yang kotor (Excel maupun CSV/TXT), lalu bersihkan sekaligus (**Global Strip**) atau pilih kolom tertentu saja.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 7 Whitespace Sanitizer GUI](docs/screenshots/gui-07-sanitizer.svg) | ![Modul 7 Whitespace Sanitizer CLI](docs/screenshots/mod-07-sanitizer.svg) |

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

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 8 Fixed-Width Splitter GUI](docs/screenshots/gui-08-fixed-width-splitter.svg) | ![Modul 8 Fixed-Width Splitter CLI](docs/screenshots/mod-08-fixed-width-splitter.svg) |

---

### 9. Fixed-Width Builder (`CONCAT`) — *Kasus: susun file siap upload ke sistem legacy*
> **Skenario:** Punya tabel Excel biasa (`NO_REK`, `KODE_TX`, `NOMINAL`), lalu harus dijadikan 1 baris teks sepanjang tepat **28 karakter** lengkap dengan *right-padding* spasi.
>
> **Hasil:** Pilih 1 dari 4 metode pemetaan kolom (Manual, Daftar Koma, Skip Kolom, atau Otomatis) — nilai kurang panjang otomatis ditambah spasi, nilai kepanjangan otomatis dipotong presisi.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 9 Fixed-Width Builder GUI](docs/screenshots/gui-09-fixed-width-builder.svg) | ![Modul 9 Fixed-Width Builder CLI](docs/screenshots/mod-09-fixed-width-builder.svg) |

---

### 10. File Locker (`AES`) — *Kasus: kunci laporan rahasia sebelum dikirim*
> **Skenario:** Perlu mengamankan `laporan_gaji.xlsx` atau file apa saja dengan sandi kuat sebelum disimpan di flashdisk/shared folder.
>
> **Hasil:** File dienkripsi dengan **PBKDF2-HMAC-SHA256 (100.000 iterasi)** + **Fernet (AES-128-CBC + HMAC-SHA256)**. Penulisan dilakukan secara *atomic* agar file tidak rusak jika terputus, dan dilindungi header `DPWLOCK1` agar tidak terenkripsi dua kali (tetap bisa membuka file terenkripsi versi lama).

| Tampilan GUI (`DataWorkstationGUI.exe`) | Versi CLI (`DataWorkstation.exe`) |
| :---: | :---: |
| ![Modul 10 File Locker GUI](docs/screenshots/gui-10-file-locker.svg) | ![Modul 10 File Locker CLI](docs/screenshots/mod-10-file-locker.svg) |

---

### 11. Data Comparator / Diff *(BARU di v2.5 Turbo)* — *Kasus: bandingkan laporan bulan lalu vs bulan ini*
> **Skenario:** Ada dua versi file transaksi atau master data (`laporan_saldo_nov_2026.xlsx` vs `laporan_saldo_des_2026.xlsx`) berisi puluhan ribu baris, dan Anda perlu tahu persis baris mana yang **ditambahkan**, **dihapus**, atau **berubah nilainya** (kolom per kolom).
>
> **Cara Pakai di GUI:**
> 1. Pilih **File A (Lama / Baseline)** dan **File B (Baru / Pembanding)** beserta sheet masing-masing.
> 2. Pilih 1 atau lebih **Kolom Kunci** (misal `NO_REK`) untuk *Key-Based Diff*, atau kosongkan untuk membandingkan baris per baris (*Positional Diff*).
> 3. Centang opsi **Abaikan Spasi**, **Abaikan Huruf Besar/Kecil**, dan **Ekspor Laporan Multi-Sheet .XLSX**.
> 4. Klik **Bandingkan Sekarang** — hasil ringkasan & detail perubahan (`lama -> baru`) langsung tampil dan tersimpan ke 4 sheet Excel (`Ringkasan_Diff`, `Berubah_Changed`, `Ditambahkan_Added`, `Dihapus_Removed`).

| Tampilan GUI (`DataWorkstationGUI.exe`) | Preview Output CLI Engine (`workstation_engine.py`) |
| :---: | :---: |
| ![Modul 11 Data Comparator Diff GUI](docs/screenshots/gui-11-comparator.svg) | ![Modul 11 Data Comparator CLI Preview](docs/screenshots/mod-11-comparator.svg) |

---

### 12. Quick Deduplicator & Filter *(BARU di v2.5 Turbo)* — *Kasus: hapus duplikat & saring baris tanpa buka Excel*
> **Skenario:** File export berisi 100.000+ baris dengan data ganda dan status campuran (`OPEN`/`CLOSED`), sementara Anda hanya butuh baris `STATUS = OPEN` yang unik (*Keep First* atau *Keep Last*).
>
> **Cara Pakai di GUI:**
> 1. Pilih **File Sumber** & **Sheet**, lalu aktifkan **Hapus Duplikat** (*Keep First* atau *Keep Last*).
> 2. Pilih kolom kunci duplikat (atau kosongkan untuk mengecek seluruh kolom). Centang **Ekspor Log Duplikat Dibuang (.XLSX)** bila ingin mengaudit baris yang dihapus.
> 3. *(Opsional)* Atur **Filter Baris Cepat** (11 operator: `=`, `!=`, `contains`, `not_contains`, `starts_with`, `ends_with`, `empty`, `not_empty`, `>`, `<`, `regex`).
> 4. Pilih format output (`XLSX`, `CSV`, `TXT`, atau `JSON`) lalu klik **Jalankan Deduplikasi & Filter**.

| Tampilan GUI (`DataWorkstationGUI.exe`) | Preview Output CLI Engine (`workstation_engine.py`) |
| :---: | :---: |
| ![Modul 12 Quick Deduplicator & Filter GUI](docs/screenshots/gui-12-dedupe-filter.svg) | ![Modul 12 Quick Deduplicator & Filter CLI Preview](docs/screenshots/mod-12-dedupe-filter.svg) |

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
