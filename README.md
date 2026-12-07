# 🧾 Auto-Input GUNGGUNG Pajak Coretax

> **Otomasi pengolahan data penjualan Accurate → Template Coretax DJP siap upload**

Skrip Python berbasis pipeline yang membaca ekspor akuntansi dari Accurate (`ExAcc.xls` atau `ExAcc new.xls`) dan data nota dari Google Sheets, melakukan validasi, pencocokan, perhitungan pajak (PPN 12%), audit anomali input admin, lalu menghasilkan file Excel berformat **GUNGGUNG** yang siap diinput ke sistem Coretax DJP — semuanya cukup dengan satu klik.

---

## 📋 Daftar Isi

- [Fitur Utama](#-fitur-utama)
- [Prasyarat](#-prasyarat)
- [Struktur Folder](#-struktur-folder)
- [Cara Penggunaan](#-cara-penggunaan)
- [Alur Pipeline (Step-by-Step)](#-alur-pipeline-step-by-step)
- [Konfigurasi (config.conf)](#-konfigurasi-configconf)
- [Output](#-output)
- [Troubleshooting](#-troubleshooting)
- [Catatan Penting](#-catatan-penting)

---

## ✨ Fitur Utama

- **Deteksi kolom otomatis** — Tidak perlu mengatur mapping kolom manual. Skrip mendeteksi posisi kolom tanggal, nomor nota, nama pelanggan, dan nilai pajak secara dinamis berdasarkan baris header data.
- **Normalisasi tanggal bilingual** — Menangani nama bulan Indonesia (Peb, Mei, Agu/Ags, Okt, Nop, Des) dan mengkonversinya ke format standar ISO `YYYY-MM-DD`.
- **Pencocokan & validasi pajak** — Mencocokkan nilai `Jumlah Pajak` antara data Accurate dan data nota Google Sheets dengan tiga mode fleksibilitas (Match / Toleransi / Losdol).
- **Audit & Analisis Anomali Input (Script 7)** — Membandingkan nilai pajak sistem dengan rumus PPN OTB dan mengekspor laporan anomali berwarna khusus (`Laporan_Anomali_Pajak.xlsx`) jika ada salah input admin.
- **Kalkulasi PPN 12% otomatis** — Menghitung `Tax Base`, `OTB` (Other Tax Base), dan `VAT` sesuai formula Coretax DJP.
- **Filter data lintas masa** — Opsional menghapus baris yang "nyasar" (tanggal berbeda bulan dari mayoritas data).
- **Output siap pakai** — Menghasilkan file `GUNGGUNG-MMM-YY.xlsx` berformat template resmi yang langsung bisa diupload ke Coretax.
- **Auto-cleanup** — Semua file sementara (`*temp.xlsx`, salinan `ExAcc.xls` di folder Dapur) dibersihkan otomatis setelah proses selesai.

---

## 🔧 Prasyarat

### Python
Python **3.8+** disarankan.

### Library yang dibutuhkan
Install semua dependensi dengan:

```bash
pip install pandas openpyxl xlsxwriter xlrd xlwings python-calamine
```

| Library | Kegunaan |
|---|---|
| `pandas` | Baca, transformasi, dan simpan data Excel |
| `openpyxl` | Baca/tulis `.xlsx` dan penataan styling laporan |
| `xlsxwriter` | Buat `.xlsx` baru dengan auto-fit dan format angka |
| `python-calamine` | Engine pembacaan Excel berkecepatan tinggi (fallback otomatis ke `openpyxl`) |
| `xlrd` | Baca file legacy `.xls` dari Accurate |
| `xlwings` | Buka, insert baris, dan isi template Excel dengan memanfaatkan Excel/LibreOffice |

### Aplikasi tambahan
- **Microsoft Excel** atau **LibreOffice Calc** — Dibutuhkan oleh `xlwings` untuk memanipulasi template `TEMPLATE-GUNG.xlsx`.

---

## 📁 Struktur Folder

```
📦 Auto-Input-GUNGGUNG-Pajak-Coretax/
│
├── 📄 Jalankan Gunggung.py       ← File utama. Jalankan ini untuk memulai
├── 📄 ExAcc.xls                  ← [INPUT] Ekspor data Accurate bulanan (atau ExAcc new.xls)
│
└── 📁 Dapur/                     ← Folder kerja internal (jangan diubah strukturnya)
    ├── 📄 __init__.py
    ├── 📄 1_FetchFileSS.py       ← Unduh data nota dari Google Sheets via link
    ├── 📄 2_Acc_Cleaner.py       ← Bersihkan & normalisasi ExAcc.xls
    ├── 📄 2_Acc_CleanerDel.py    ← Filter baris berdasarkan masa pajak
    ├── 📄 3_MovDt2MtchFrFetch.py ← Normalisasi tanggal data nota
    ├── 📄 4_Merged_all.py        ← Gabungkan kedua sumber data
    ├── 📄 5_Processing.py        ← Validasi, pencocokan, dan hitung pajak
    ├── 📄 6_Premov2template.py   ← Susun kolom sesuai format Coretax
    ├── 📄 7_ValidationDataCtx.py ← Validasi anomali rumus pajak vs input admin
    ├── 📄 TEMPLATE-GUNG.xlsx     ← Template resmi Coretax DJP (jangan dihapus)
    └── 📄 config.conf            ← File konfigurasi terpusat (SS, FILTER, SETTINGS)
```

---

## 🚀 Cara Penggunaan

### Langkah 1 — Siapkan file input

1. Export data bulan berjalan dari **Accurate** ke format `.xls`.
2. Simpan file tersebut dengan nama **`ExAcc.xls`** di folder utama proyek (sejajar dengan `Jalankan Gunggung.py`).

### Langkah 2 — Konfigurasi config.conf

Buka file `Dapur/config.conf`, lalu pastikan URL Google Sheets dan mode yang diinginkan sudah diatur:

```ini
[SS]
ss_url_disc = URL_EKSPOR_EXCEL_GOOGLE_SHEETS_ANDA

[FILTER]
mode = lengkap

[SETTINGS]
mode = Match
```

> **Catatan URL Google Sheets:** Pastikan link yang dicantumkan merupakan tautan unduh/ekspor format spreadsheet atau file yang dapat diakses secara publik minimal *view only*.

### Langkah 3 — Jalankan Program

```bash
python "Jalankan Gunggung.py"
```

atau klik dua kali file `Jalankan Gunggung.py` jika sistem Anda sudah terasosiasi dengan Python.

### Langkah 4 — Pilih sheet Google Sheets

Ketika script `1_FetchFileSS.py` berjalan, program akan menampilkan daftar sheet yang tersedia dan meminta input nomor:

```
--> Ditemukan 3 sheet dalam file ini:
--> 1. Januari 2025
--> 2. Februari 2025
--> 3. Maret 2025

--> Masukkan NOMOR sheet yang ingin diunduh: 
```

Ketik nomor yang sesuai lalu tekan **Enter**.

### Langkah 5 — Ambil hasil

Setelah proses selesai, file hasil utama dan laporan validasi akan otomatis dipindahkan ke folder utama:

- `GUNGGUNG-MMM-YY.xlsx` — File final siap upload ke Coretax.
- `Laporan_Anomali_Pajak.xlsx` — *(Opsional/Jika ditemukan)* Laporan baris selisih/anomali input admin dengan styling warna peringatan.
- `Pre-moving_Valid_Only.xlsx` — *(Opsional/Jika ditemukan anomali)* Salinan data yang hanya berstatus valid.

---

## 🔄 Alur Pipeline (Step-by-Step)

Pipeline ini dijalankan secara berurutan oleh `Jalankan Gunggung.py`:

```
[Mulai]
   │
   ├─── initial_cleanup()
   │       Hapus sisa file *temp.xlsx dan ExAcc.xls lama dari folder Dapur
   │
   ├─── check_requirements()
   │       Verifikasi ExAcc.xls ada di folder utama
   │       Verifikasi semua file script & template di folder Dapur lengkap
   │
   ├─── run_scripts()
   │       │
   │       ├─ Salin ExAcc.xls → Dapur/
   │       │
   │       ├─ [1] 1_FetchFileSS.py
   │       │       Unduh data nota dari URL di config.conf [SS]
   │       │       Simpan sebagai: Nota_terbaru_temp.xlsx
   │       │
   │       ├─ [2] 2_Acc_Cleaner.py
   │       │       Baca ExAcc.xls (deteksi kolom otomatis)
   │       │       Normalisasi tanggal (nama bulan Indo → Eng)
   │       │       Simpan sebagai: ExAcc_clean_a_temp.xlsx
   │       │
   │       ├─ [3] 2_Acc_CleanerDel.py
   │       │       Filter baris berdasarkan Tax Date (lihat config.conf [FILTER])
   │       │       Simpan sebagai: ExAcc_clean_temp.xlsx
   │       │
   │       ├─ [4] 3_MovDt2MtchFrFetch.py
   │       │       Normalisasi kolom Tanggal di data nota
   │       │       Simpan sebagai: Nota_terbaru_up_temp.xlsx
   │       │
   │       ├─ [5] 4_Merged_all.py
   │       │       Gabungkan ExAcc_clean_temp + Nota_terbaru_up_temp
   │       │       Simpan sebagai: Merged_all_temp.xlsx (2 sheet)
   │       │
   │       ├─ [6] 5_Processing.py
   │       │       Cocokkan Jumlah Pajak dari kedua sumber (lihat config.conf [SETTINGS])
   │       │       Jika tidak cocok → simpan Hasil_Matching_Tidak_Cocok_temp.xlsx & stop
   │       │       Jika cocok → hitung Tax Base, OTB, VAT
   │       │       Simpan sebagai: Pre-moving_temp.xlsx
   │       │
   │       ├─ [7] 6_Premov2template.py
   │               Susun ulang kolom ke format Coretax DJP
   │               Tambahkan kolom tetap (TrxCode, BuyerName, dll.)
   │               Simpan sebagai: Pre_template_temp.xlsx
   │       │
   │       └─ [8] 7_ValidationDataCtx.py
   │               Audit selisih pajak admin vs rumus PPN OTB Coretax
   │               Hasilkan Laporan_Anomali_Pajak.xlsx jika terdapat selisih
   │
   ├─── process_excel_template()
   │       Buka TEMPLATE-GUNG.xlsx via xlwings
   │       Insert baris sesuai jumlah data Pre_template_temp.xlsx
   │       Tempel data mulai dari cell B5
   │       Isi bulan (B2) dan tahun (B3) otomatis
   │       Simpan sebagai: TEMPLATE-GUNG-NEW.xlsx
   │
   ├─── finalize_and_cleanup()
   │       Rename TEMPLATE-GUNG-NEW.xlsx ke GUNGGUNG-MMM-YY.xlsx
   │       Pindahkan ke folder utama
   │       Pindahkan file laporan anomali (jika ada) ke folder utama
   │       Hapus semua file *temp.xlsx di folder Dapur
   │       Hapus ExAcc.xls dari folder Dapur
   │
[Selesai] ✅
```

---

## ⚙️ Konfigurasi (`config.conf`)

Seluruh pengaturan tersentralisasi di dalam file `Dapur/config.conf`:

```ini
[SS]
ss_url_disc = https://docs.google.com/spreadsheets/d/e/.../pub?output=xlsx

[FILTER]
mode = lengkap

[SETTINGS]
mode = Match
```

### 1. `[SS]` — Sumber Data Google Sheets
- `ss_url_disc`: Tautan langsung file spreadsheet yang berisi data nota pembanding.

### 2. `[FILTER]` — Mode Filter Masa Pajak
Mengatur penanganan baris yang memiliki `Tax Date` berbeda dari bulan mayoritas.
- `hapus`: Baris dengan `Tax Date` berbeda bulan dari mayoritas data **dihapus** secara otomatis.
- `lengkap`: Semua baris dipertahankan apa adanya (default).

### 3. `[SETTINGS]` — Mode Validasi Pencocokan Pajak
Mengatur tingkat toleransi pencocokan nilai `Jumlah Pajak` Accurate dengan nota pembanding.
- `Match`: Nilai pajak harus **sama persis** (selisih = 0). Paling ketat (default).
- `Toleransi`: Selisih hingga **±1** masih dianggap cocok (mengakomodasi selisih pembulatan).
- `Losdol`: **Semua data dianggap cocok** tanpa memandang selisih nominal. Program menampilkan daftar ketidakcocokan di terminal namun proses tetap dilanjutkan.

---

## 📤 Output

### 1. File Utama Siap Upload Coretax
```
GUNGGUNG-MAR-25.xlsx
```
Nama file dibentuk otomatis dari nama bulan dan tahun **mayoritas** kolom `TransactionDate`.

#### Struktur Kolom Template Gunggung:
| Kolom | Deskripsi |
|---|---|
| `TrxCode` | Kode transaksi (default: `Normal`) |
| `BuyerName` | Nama pembeli (default: `-` untuk transaksi B2C) |
| `BuyerIdOpt` | Opsi identitas pembeli (`NIK`) |
| `BuyerIdNumber` | Nomor identitas pembeli (`0000000000000000`) |
| `GoodServiceOpt` | Jenis barang/jasa (`A`) |
| `SerialNo` | Nomor nota / faktur |
| `TransactionDate` | Tanggal transaksi (format `YYYY-MM-DD`) |
| `TaxBaseSellingPrice` | Dasar Pengenaan Pajak (`DPP` = Nilai Faktur / 1.11) |
| `OtherTaxBaseSellingPrice` | Nilai lain DPP (`OTB` = Tax Base × 11/12) |
| `VAT` | PPN terutang (`VAT` = OTB × 12%) |
| `STLG` | Pajak Penjualan atas Barang Mewah (default: `0`) |
| `Info` | Keterangan tambahan (default: `ok`) |

### 2. Laporan Anomali & Rekonsiliasi (Jika Ditemukan Selisih)
- **`Laporan_Anomali_Pajak.xlsx`**: Berisi detail nota, nama pelanggan, nominal faktur, selisih pajak admin vs rumus, serta keterangan dan rekomendasi tindakan koreksi.
- **`Pre-moving_Valid_Only.xlsx`**: Kumpulan baris yang sudah lolos validasi tanpa anomali.

### Formula Perhitungan Pajak

```
Tax Base = CEILING(Nilai Faktur / 1.11)
OTB      = CEILING(Tax Base × (11 / 12))
VAT      = CEILING(OTB × 0.12)
```

> Semua nilai dibulatkan ke atas (`CEILING`) sesuai ketentuan perhitungan PPN 12% Coretax DJP.

---

## 🛠️ Troubleshooting

### ❌ `File tidak ditemukan: ExAcc.xls`
Pastikan file ekspor Accurate sudah diletakkan di folder utama (sejajar dengan `Jalankan Gunggung.py`) dan bernama `ExAcc.xls` atau `ExAcc new.xls`.

### ❌ `Header judul tidak ditemukan!`
Skrip mendeteksi baris judul secara otomatis dengan mencari teks `NO FAKTUR` atau `TGL FAKTUR`. Pastikan format ekspor dari Accurate memuat kolom tersebut dan tidak dimodifikasi secara drastis.

### ❌ `Ditemukan X data tidak cocok (Mode: Match)`
Nilai `Jumlah Pajak` di Accurate tidak cocok dengan data nota di Google Sheets:
1. Buka file `Hasil_Matching_Tidak_Cocok_temp.xlsx` di folder `Dapur/` untuk melihat baris nomor nota yang tidak cocok.
2. Jika selisih hanya karena pembulatan sistem (±1 rupiah), ganti opsi pada `config.conf` di bagian `[SETTINGS]` menjadi `mode = Toleransi`.

### ❌ `xlwings Error` saat proses template
Pastikan Microsoft Excel (atau LibreOffice Calc) terpasang di sistem komputer Anda dan tidak ada jendela pop-up dialog sistem yang sedang menahan eksekusi.

### ❌ Error pada `1_FetchFileSS.py`
- Pastikan konfigurasi `[SS]` di `config.conf` terisi dengan benar.
- Pastikan Google Sheets memiliki izin akses publik (minimal "Anyone with the link can view").
- Periksa sambungan internet Anda.

---

## 📌 Catatan Penting

- **Jangan mengubah struktur folder `Dapur/`** — seluruh skrip dieksekusi secara otomatis oleh pipeline dengan asumsi struktur folder ini tetap rapi dan konsisten.
- **File `TEMPLATE-GUNG.xlsx` wajib ada** di dalam folder `Dapur/` dan tidak boleh diubah namanya.
- **Jalankan dari folder utama** — cukup jalankan `Jalankan Gunggung.py` sebagai skrip eksekusi satu pintu.
- Seluruh file temporer dengan akhiran `*temp.xlsx` akan dibersihkan secara otomatis di akhir proses.

---

## 📜 Lisensi

Proyek ini dikembangkan untuk keperluan internal perpajakan. Silakan sesuaikan dengan kebutuhan organisasi Anda.

---

*Dikembangkan oleh [ACC-TAX-REIGHTEEN](https://github.com/ACC-TAX-REIGHTEEN)*