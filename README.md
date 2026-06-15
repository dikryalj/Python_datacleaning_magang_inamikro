# 🧹 SQL Business Data Cleaner — UMKM Data Quality Engine

> Pipeline data cleaning otomatis untuk database merchant UMKM Indonesia (Inamikro)  
> Dibangun dengan Python · MySQL/MariaDB · Rich CLI · Rule-Based Classification Engine

---

## 📁 Struktur Repository

```
Python_datacleaning_magang_inamikro/
├── M-datacleaning01/
│   └── sql_cleaner.py          # Pipeline v2.0 — 3-stage cleaning
├── M-datacleaning02/
│   └── sql_cleaner.py          # Pipeline v2.0 — revisi iteratif
├── M-datacleaning03/
│   └── sql_merchant_cleaner.py # Engine v3.0 — Rule-Based Classifier
└── M-datacleaning04/
    └── sql_merchant_cleaner.py # Engine v4.0 — Versi terbaru & terlengkap
```

---

## 🗂️ Penjelasan Versi

### 🔵 M-datacleaning01 & M-datacleaning02 — `sql_cleaner.py` (v2.0)

Pipeline tiga tahap untuk membersihkan database merchant secara menyeluruh:

| Stage | File SQL Input              | Tabel                    | Proses                                               |
|-------|-----------------------------|--------------------------|------------------------------------------------------|
| 1     | `core_business_type.sql`    | `core_business_type`     | Deteksi duplikat exact & fuzzy, canonical ID         |
| 2     | `core_business_category.sql`| `core_business_category` | Dedup + cross-reference ke Stage 1                  |
| 3     | `data_sales_merchant.sql`   | `query_merchant`         | Normalisasi nama, FK resolving, auto-kategorisasi    |

**Output:**
- `SQL` → File `.sql` dengan `ALTER TABLE` + `UPDATE` (non-destructive, kolom baru)
- `Excel` → File `.xlsx` dengan 5 sheet: Data Merchant, Business Type, Business Category, Ringkasan, Cleaning Log

---

### 🟢 M-datacleaning03 & M-datacleaning04 — `sql_merchant_cleaner.py` (v3.0 / v4.0)

Tool standalone berbasis **Rule-Based Classification Engine** (`BUSINESS_RULES`) dengan 2 mode operasi:

| Opsi | Mode                              | Deskripsi                                                          |
|------|-----------------------------------|--------------------------------------------------------------------|
| 1    | Standard SQL Database Cleaning    | Hapus NULL, junk, duplikat, koreksi ejaan — 1 file SQL             |
| 2    | Kategorisasi Merchant + SQL Export| Klasifikasi merchant Uncategorized secara otomatis — Zero Data Loss |

**Peningkatan di v4.0 dibanding v3.0:**
- Penambahan kategori BUSINESS_RULES (Warmindo, Kosmetik, Peternakan detail, dll.)
- `_detect_name_col()` mendukung kolom `merchant_name` & `merchant_leads_name`
- Keyword lebih granular dengan ejaan lokal Indonesia

---

## ⚙️ Fitur Utama

- ✅ **Auto-install dependencies** — library yang belum ada diinstall otomatis saat pertama dijalankan
- ✅ **Interactive CLI** — banner berwarna, menu navigasi, progress bar & spinner animasi
- ✅ **Duplikat detection** — exact match + fuzzy matching (RapidFuzz, threshold 85%)
- ✅ **Transitive duplicate resolution** — jika A→B dan B→C, maka A→C
- ✅ **Rule-Based Classification Engine** — Longest-Match-First dengan word-boundary regex
- ✅ **Koreksi ejaan otomatis** — kamus ejaan Indonesia untuk kata-kata umum yang salah ketik
- ✅ **FK Resolving** — business_type_id dan business_category_id disesuaikan ke canonical ID
- ✅ **Non-destructive output** — kolom asli tidak diubah, hanya kolom baru yang ditambahkan
- ✅ **Backup otomatis** — file SQL asli di-backup ke folder `backup/` sebelum diproses
- ✅ **Logging terstruktur** — log aktivitas dan error tersimpan di folder `logs/`

---

## 🏷️ Kategori Merchant

### v2.0 (`sql_cleaner.py`) — 5 Kategori Umum

| Kategori          | Contoh Keyword                          |
|-------------------|-----------------------------------------|
| Makanan & Minuman | warung, bakso, nasi, kopi, catering     |
| Jasa              | salon, bengkel, laundry, percetakan     |
| Pertanian         | tani, sawah, pupuk, bibit, organik      |
| Peternakan        | ternak, sapi, ikan lele, tambak         |
| Kerajinan & Retail| batik, toko, souvenir, fashion, grosir  |

### v3.0 / v4.0 (`sql_merchant_cleaner.py`) — 13+ Sektor Industri

| Sektor              | Sektor              |
|---------------------|---------------------|
| Makanan & Minuman   | Peternakan          |
| Jasa                | Perikanan           |
| Fashion & Pakaian   | Perdagangan         |
| Kecantikan          | Properti            |
| Kerajinan           | Industri            |
| Pertanian           | Transaksi Online    |
| Kehutanan           | Lainnya             |

---

## 🚀 Cara Penggunaan

### Persyaratan

- Python 3.8+
- File SQL dalam format MySQL dump (dari Navicat, mysqldump, HeidiSQL, dll.)

### Instalasi

```bash
git clone https://github.com/dikryalj/Python_datacleaning_magang_inamikro.git
cd Python_datacleaning_magang_inamikro
```

> **Tidak perlu instalasi manual.** Library yang dibutuhkan akan diinstall otomatis saat skrip pertama dijalankan.

### Menjalankan Pipeline v2.0

```bash
cd M-datacleaning01  # atau M-datacleaning02
python sql_cleaner.py
```

Ikuti prompt interaktif:
1. Pilih mode: **[1] Data Cleaning** atau **[2] Pengkategorian**
2. Masukkan path ketiga file SQL (atau tekan Enter untuk pakai default)
3. Pilih format output: **[1] SQL** atau **[2] Excel**

### Menjalankan Engine v3.0 / v4.0

```bash
cd M-datacleaning03  # atau M-datacleaning04
python sql_merchant_cleaner.py
```

Ikuti prompt interaktif:
1. Pilih operasi: **[1] Cleaning** atau **[2] Kategorisasi Merchant**
2. Masukkan path file SQL target
3. Pilih format output: **[1] Excel** atau **[2] SQL**

---

## 📦 Dependencies

| Library      | Kegunaan                               |
|--------------|----------------------------------------|
| `pandas`     | Manipulasi data (DataFrame)            |
| `sqlparse`   | Validasi dan parsing syntax SQL        |
| `rapidfuzz`  | Fuzzy string matching (v2.0)           |
| `rich`       | CLI UI: panel, tabel, progress bar     |
| `colorama`   | Warna ANSI untuk terminal              |
| `tqdm`       | Progress bar batch processing          |
| `openpyxl`   | Generate file Excel (.xlsx)            |

---

## 📤 Struktur Output

### Output SQL (v2.0)

```
sql/
├── cleaned_core_business_type.sql      # ALTER TABLE + UPDATE Stage 1
├── cleaned_core_business_category.sql  # ALTER TABLE + UPDATE Stage 2
└── cleaned_data_sales_merchant.sql     # ALTER TABLE + UPDATE Stage 3
```

Urutan eksekusi yang disarankan:
```sql
-- 1. Jalankan Stage 1 dulu
source cleaned_core_business_type.sql;
-- 2. Kemudian Stage 2
source cleaned_core_business_category.sql;
-- 3. Terakhir Stage 3
source cleaned_data_sales_merchant.sql;
```

### Output Excel (v2.0)

```
data cleaning/
└── hasil_cleaning_merchant.xlsx
    ├── Sheet 1: Data Merchant Cleaned   ← hasil utama Stage 3
    ├── Sheet 2: Business Type Cleaned   ← hasil Stage 1
    ├── Sheet 3: Business Category Cleaned ← hasil Stage 2
    ├── Sheet 4: Ringkasan & Statistik   ← metrik & distribusi kategori
    └── Sheet 5: Cleaning Log            ← log semua perubahan field
```

### Output v3.0 / v4.0

```
xcle/                         # Output Excel (Opsi 1)
└── <nama_file>_<timestamp>.xlsx

output/                       # Output SQL Kategorisasi Merchant (Opsi 2)
└── data_sales_merchant.sql

SQL/                          # Output SQL Cleaning (Opsi 2, mode 1)
└── <nama_file>_clean_<timestamp>.sql
```

---

## 📊 Contoh Statistik Output (v2.0)

```
╔══════════════════════════════════════════════════════════╗
║         LAPORAN FINAL DATA CLEANING — MERCHANT DB        ║
╠══════════════════════════════════════════════════════════╣
║ STAGE 1 — core_business_type.sql                         ║
║   Total record dibaca                          52         ║
║   Duplikat exact ditemukan                      3         ║
║   Duplikat fuzzy ditemukan                      1         ║
║   Canonical ID unik                            48         ║
╠══════════════════════════════════════════════════════════╣
║ STAGE 2 — core_business_category.sql                     ║
║   Total record dibaca                 423 entri           ║
║   Cross-link ke Stage 1           127 relasi             ║
╠══════════════════════════════════════════════════════════╣
║ STAGE 3 — data_sales_merchant.sql                        ║
║   Total record dibaca                      17,000+        ║
║   Merchant dikategorikan                   17,000+        ║
╚══════════════════════════════════════════════════════════╝
```

---

## 🗂️ Folder Otomatis yang Dibuat

| Folder       | Isi                                         |
|--------------|---------------------------------------------|
| `backup/`    | File SQL asli sebelum diproses              |
| `logs/`      | Log aktivitas `cleaning_*.log` & `error_*.log` dan laporan final `.txt` |
| `sql/`       | Output file SQL bersih (v2.0)               |
| `xcle/`      | Output file Excel (v3.0 / v4.0)            |
| `output/`    | Output SQL kategorisasi merchant (v3.0 / v4.0) |

---

## 🔧 Format File SQL yang Didukung

Script mendukung format MySQL dump standar:

```sql
-- Dengan nama kolom eksplisit
INSERT INTO `core_business_type` (`business_type_id`, `business_type_name`, ...)
VALUES (1, 'Makanan', ...);

-- Tanpa nama kolom (kolom diinfer dari CREATE TABLE)
INSERT INTO `query_merchant` VALUES (101, 'Warung Bu Sari', ...);
```

Kompatibel dengan: **Navicat**, **mysqldump**, **HeidiSQL**, **phpMyAdmin**

---

## 📝 Catatan Teknis

- **Zero Data Loss** — pipeline tidak pernah menghapus kolom atau baris asli; semua perubahan ditulis ke kolom baru
- **Transitive Dedup** — duplikat berantai (A→B→C) diselesaikan sampai root canonical
- **Word-Boundary Guard** — keyword pendek (≤4 karakter) menggunakan regex `\b` untuk mencegah false positive (`cell` ≠ `excellent`)
- **Batch Processing** — Stage 3 memproses 17.000+ record dalam batch 500 baris untuk efisiensi memori
- **Junk Detection** — deteksi nama merchant yang mengandung pola keyboard-mash, karakter tunggal, atau kata-kata dummy (`test`, `aaa`, `xxx`)

---

## 👥 Tim Pengembang

Dikembangkan oleh tim magang Data Engineering — **Inamikro**  
Versi: v2.0 → v4.0 | Bahasa: Python 3 | Target DB: MySQL 8.x / MariaDB

---

## 📄 Lisensi

Repositori ini dibuat untuk keperluan internal magang di Inamikro.  
Tidak untuk didistribusikan tanpa izin.
