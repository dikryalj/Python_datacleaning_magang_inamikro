# 🧹 SQL Business Data Cleaner — UMKM Data Quality Engine

> Pipeline data cleaning & kategorisasi otomatis untuk database merchant UMKM Indonesia (**Inamikro**).  
> Dibangun dengan **Python 3** · **MySQL/MariaDB** · **Rich CLI UI** · **Rule-Based Classification Engine**  
> 📌 *Dokumentasi Gabungan Resmi dari 5 Folder (`M-datacleaning01` s/d `M-datacleaning05`)*

---

## 📌 Ringkasan Project & Evolusi Versi

Proyek ini bertujuan untuk membersihkan, menormalisasi, dan mengkategorikan puluhan ribu data merchant UMKM Indonesia secara otomatis, akurat, dan berprinsip **Zero Data Loss** (tidak menghapus data asli, melainkan menambahkan kolom hasil sanitasi).

Evolusi pengembangannya terbagi ke dalam 5 folder utama:

```mermaid
graph LR
    A["M-datacleaning01 / 02<br/>(v2.0 Baseline)<br/>3-Stage SQL Cleaner"] --> B["M-datacleaning03<br/>(v3.0 Engine)<br/>Rule-Based Classifier (201 KW)"]
    B --> C["M-datacleaning04<br/>(v4.0 Enhanced)<br/>Expanded Niche (714 KW)"]
    C --> D["M-datacleaning05<br/>(v5.0 Ultimate)<br/>Macro Categorization (919 KW)"]
```

---

## 📊 Matrix Perbandingan Komprehensif (5 Folder)

Berikut adalah perbandingan lengkap seluruh versi yang tersedia dalam repositori:

| Parameter / Fitur | `M-datacleaning01` | `M-datacleaning02` | `M-datacleaning03` | `M-datacleaning04` | `M-datacleaning05` *(Terbaru)* |
| :--- | :---: | :---: | :---: | :---: | :---: |
| **Versi Engine** | v2.0 Baseline | v2.0 Revisi | v3.0 | v4.0 | **v5.0 (Latest Edition)** |
| **Nama Skrip Utama** | `sql_cleaner.py` | `sql_cleaner.py` | `sql_merchant_cleaner.py` | `sql_merchant_cleaner.py` | `sql_merchant_cleaner.py` |
| **Ukuran File Skrip** | 98.1 KB | 98.1 KB | 79.6 KB | 110.7 KB | **124.5 KB** |
| **Arsitektur Pipeline** | Multi-File 3-Stage | Multi-File 3-Stage | Standalone CLI | Standalone CLI | **Multi-Level Standalone CLI** |
| **Mode Operasi CLI** | 2 Mode | 2 Mode | 2 Mode | 2 Mode | **3 Mode (Termasuk Makro)** |
| **Deteksi Duplikat** | Exact & RapidFuzz | Exact & RapidFuzz | Exact Match | Exact Match | **Exact Match + Smart Cleaning** |
| **Pembersihan Junk/Mash** | Dasar | Dasar | `_is_keyboard_mash` | `_is_keyboard_mash` | **Advanced Junk & Regex Pattern** |
| **Kamus Typo (`EJAAN_KAMUS`)** | 50+ Kata | 50+ Kata | 100+ Kata | 200+ Kata | **300+ Kata Extended** |
| **Jumlah Keyword Rules** | ~50 Keyword | ~50 Keyword | 201 Keyword | 714 Keyword | **919 Keyword** *(Top Coverage)* |
| **Deteksi Kolom Nama** | Fixed Column | Fixed Column | Basic Auto-Detect | Multi-Column Auto-Detect | **Smart Multi-Column Auto-Detect** |
| **Kategorisasi Makro** | ❌ Tidak Ada | ❌ Tidak Ada | ❌ Tidak Ada | ❌ Tidak Ada | **✅ Ada (`get_makro_kategori`)** |
| **Format Output** | SQL ALTER & Excel | SQL ALTER & Excel | SQL / Excel | SQL / Excel / SQL Dump | **SQL / Excel Extended / SQL Dump** |
| **Styling Excel** | Basic OpenPyXL | Basic OpenPyXL | Standard Tables | Custom `_ws2_cell` Formatting | **Full Custom OpenPyXL Formatting** |
| **Terminal Analytics** | Text Summary | Text Summary | Rich Panels | Rich Panels + Tables | **Rich Panels + Distribusi Sektor** |

---

## 📁 Detail Isi Dokumentasi & Tampilan Interface Tiap Folder

### 📁 1. `M-datacleaning01` — *Pipeline v2.0 (Baseline Multi-Stage Cleaner)*
> **Skrip Utama:** `sql_cleaner.py` (98.1 KB)

![Tampilan Interface M-datacleaning01](img/M-datacleaning01.png)

* **Tipe Engine:** RapidFuzz (Similarity Threshold 85%) + Exact Match Deduplication.
* **Skema Input:** 3 File SQL Relasional:
  1. `core_business_type.sql` → Tabel `core_business_type`
  2. `core_business_category.sql` → Tabel `core_business_category`
  3. `data_sales_merchant.sql` → Tabel `query_merchant`
* **Proses 3 Stage:**
  * **Stage 1 (`core_business_type`):** Deduplikasi tipe bisnis dengan RapidFuzz & penetapan *Canonical ID*.
  * **Stage 2 (`core_business_category`):** Deduplikasi kategori bisnis & resolving FK ke Stage 1.
  * **Stage 3 (`data_sales_merchant`):** Normalisasi nama merchant, resolving FK, auto-kategorisasi ke 5 sektor umum.
* **Transitive Deduplication:** Resolving duplikat berantai (jika A → B dan B → C, otomatis disatukan A → C).
* **Format Output:**
  * **SQL:** File `.sql` berisi perintah `ALTER TABLE` + `UPDATE` non-destructive (menambahkan kolom baru).
  * **Excel:** File `.xlsx` dengan 5 sheet (Data Merchant Cleaned, Business Type, Business Category, Ringkasan Statistik, dan Log Perubahan).

---

### 📁 2. `M-datacleaning02` — *Pipeline v2.0 (Revisi & Snapshot Review)*
> **Skrip Utama:** `sql_cleaner.py` (98.1 KB)

![Tampilan Interface M-datacleaning02](img/M-datacleaning02.png)

* **Tipe Engine:** RapidFuzz (Similarity 85%) + Exact Match Deduplication.
* **Skema Input:** 3 File SQL (`core_business_type.sql`, `core_business_category.sql`, `data_sales_merchant.sql`).
* **Keterangan:** Merupakan folder snapshot / isolasi pengujian dari versi 2.0 untuk keperluan revisi iteratif dan validasi ulang hasil cleaning baseline tanpa mengubah direktori utama `M-datacleaning01`. Fitur dan algoritmanya identik dengan `M-datacleaning01`.

---

### 📁 3. `M-datacleaning03` — *Engine v3.0 (Standalone Rule-Based Classifier)*
> **Skrip Utama:** `sql_merchant_cleaner.py` (79.6 KB)

![Tampilan Interface M-datacleaning03](img/M-datacleaning03.png)

* **Tipe Engine:** Standalone Rule-Based Classification Engine (`BUSINESS_RULES`).
* **Jumlah Keyword:** **201 Keywords** mencakup 13+ Sektor Industri.
* **Tampilan Terminal:** Rich CLI interaktif dengan Banner ANSI berwarna, Animated Spinner, dan Progress Bar.
* **2 Mode Operasi Interaktif:**
  1. **Standard SQL Database Cleaning:** Pembersihan nilai NULL, karakter aneh, duplikat nama, dan koreksi ejaan otomatis.
  2. **Kategorisasi Merchant + SQL Export:** Auto-assign kategori untuk baris `Uncategorized` tanpa menghilangkan data asli (Zero Data Loss).
* **Fitur Pembersihan Nama Sampah:**
  * `_is_keyboard_mash()`: Mendeteksi input acak keyboard (seperti `asdfgh`, `qwerty`, `qqqqq`).
  * `_is_junk()`: Menyaring nama dummy/test (seperti `test123`, `trial`, `aaa`).
* **Kamus Typo (`EJAAN_KAMUS`):** Pembetulan otomatis singkatan & salah ketik umum UMKM (contoh: `wrg` → `warung`, `bks` → `bakso`, `lndry` → `laundry`).

---

### 📁 4. `M-datacleaning04` — *Engine v4.0 (Enhanced Niche & Multi-Column Classifier)*
> **Skrip Utama:** `sql_merchant_cleaner.py` (110.7 KB)

![Tampilan Interface M-datacleaning04](img/M-datacleaning04.png)

* **Tipe Engine:** Standalone Multi-Column Rule-Based Classification Engine.
* **Jumlah Keyword:** **714 Keywords** (+255% dibanding v3.0).
* **Peningkatan Fitur:**
  * **Ekspansi Niche Subcategories:** Penambahan kategori sangat spesifik untuk UMKM Indonesia seperti:
    * *Kuliner Spesifik:* Warmindo, Mie Ayam, Seblak, Martabak, Warung Madura, Angkringan.
    * *Retail & Kecantikan:* Toko Kosmetik, Skincare, Barber, Salon Kecantikan.
    * *Peternakan & Pertanian Detail:* Peternakan Ayam Broiler/Bertelur, Budidaya Lele/Nila/Gabus, Toko Pupuk.
  * **Multi-Column Auto-Detection (`_detect_name_col`):** Otomatis mendeteksi variasi nama kolom seperti `merchant_name`, `merchant_leads_name`, `nama_merchant`, `business_name`.
  * **Formatting Excel Tingkat Lanjut (`_ws2_cell`):** Penataan header, border, dan auto-column width pada file `.xlsx`.
  * **Ekspor SQL Dump Utuh (`save_to_sql_dump`):** Memproduksi file SQL dump utuh yang mempertahankan struktur tabel asli dan siap di-restore ke database MySQL/MariaDB.

---

### 📁 5. `M-datacleaning05` — *Engine v5.0 (Ultimate Macro & Micro Classifier — Versi Terbaru)*
> **Skrip Utama:** `sql_merchant_cleaner.py` (124.5 KB — *Versi Terlengkap*)

![Tampilan Interface M-datacleaning05](img/M-datacleaning05.png)

* **Tipe Engine:** Multi-Level Macro & Micro Classification Engine.
* **Jumlah Keyword:** **919 Keywords** (+28.7% dibanding v4.0, +357% dibanding v3.0).
* **Peningkatan Fitur:**
  * **[FITUR BARU] Opsi Menu Ke-3 — Kategorisasi Makro (`get_makro_kategori`):**
    * Fungsi `get_makro_kategori()` dan `macro_categorization_pipeline()` untuk mengelompokkan jenis bisnis spesifik (`business_type_name`) secara langsung ke dalam **6 Sektor Makro Ekonomi Utama**:
      1. 🍲 **Kuliner / F&B** (Warung, Resto, Cafe, Jajanan)
      2. 🛒 **Perdagangan & Retail** (Toko, Sembako, Minimarket, Fashion)
      3. 🛠️ **Jasa & Pelayanan** (Bengkel, Laundry, Salon, Percetakan)
      4. 🏭 **Industri & Produksi** (Konveksi, Kerajinan, Manufaktur)
      5. 🌾 **Pertanian & Peternakan** (Tani, Ternak, Perikanan, Kehutanan)
      6. 🌐 **Transaksi Online / Digital** (E-commerce, PPOB, Pulsa)
  * **Ultra Keyword Coverage (919 Keywords):** Mengcover istilah brand modern, warung kelontong lokal, e-commerce, dan istilah gaul daerah.
  * **Normalisasi Unicode Presisi (`_normalize_unicode`):** Penanganan emoji, simbol aksen, karakter non-standard, serta spasi berlebih pada nama merchant.
  * **Visual Sector Distribution Analytics:** Tampilan visual panel laporan ringkasan distribusi sektor (`_print_distribusi_sektor`) yang menyajikan statistik persentase dan jumlah merchant per kategori di terminal.

---

## 🚀 Detail Penambahan Fitur dari Versi Lama ke Versi Baru

```mermaid
timeline
    title Evolusi Fitur Data Cleaning Engine
    section v2.0 (Folder 01 & 02)
        RapidFuzz Deduplication : 85% similarity matching
        Multi-Stage SQL : 3 file relasional (Type, Category, Sales)
        Excel Exporter : 5 Sheet laporan
    section v3.0 (Folder 03)
        Standalone CLI : Rich UI dengan animasi & banner
        Rule-Based Classifier : Initial 201 keywords
        Filtering Sampah : Keyboard mash & junk detector
        Kamus Typo : Auto correct ejaan Indonesia
    section v4.0 (Folder 04)
        Ekspansi Keyword : 714 keywords (Mikro-niche subcategories)
        Multi-Column Detect : merchant_name, merchant_leads_name, etc.
        SQL Dump Generator : Export dump file SQL utuh
        Excel Styling : Custom styling via _ws2_cell
    section v5.0 (Folder 05)
        Menu 3 Makro : Macro Sector Mapping (get_makro_kategori)
        919 Keywords : Coverage tertinggi UMKM Indonesia
        Unicode Normalizer : Pembersihan emoji & simbol aksen
        Terminal Dashboard : Distribution analytics per kategori
```

---

## 📁 Struktur Folder Repository

```
Python_datacleaning_magang_inamikro/
├── README.md                      # Dokumentasi Master Gabungan (File ini)
├── img/                           # Folder Screenshot Tampilan Interface Tiap Versi
│   ├── M-datacleaning01.png
│   ├── M-datacleaning02.png
│   ├── M-datacleaning03.png
│   ├── M-datacleaning04.png
│   └── M-datacleaning05.png
├── M-datacleaning01/              # Pipeline v2.0 — Multi-stage cleaning (Baseline)
│   ├── sql_cleaner.py
│   └── README.md
├── M-datacleaning02/              # Pipeline v2.0 — Snapshot revisi iteratif
│   ├── sql_cleaner.py
│   └── README.md
├── M-datacleaning03/              # Engine v3.0 — Standalone Rule-Based Classifier (201 KW)
│   ├── sql_merchant_cleaner.py
│   └── README.md
├── M-datacleaning04/              # Engine v4.0 — Expanded Niche & Multi-Column (714 KW)
│   ├── sql_merchant_cleaner.py
│   └── README.md
└── M-datacleaning05/              # Engine v5.0 — Ultimate Macro & Micro Classifier (919 KW)
    ├── sql_merchant_cleaner.py
    └── README.md
```

---

## 🛠️ Panduan Penggunaan & Cara Menjalankan

### 1. Persyaratan Sistem
* **Python 3.8** atau versi yang lebih baru.
* File database SQL format MySQL dump (Navicat, HeidiSQL, mysqldump, phpMyAdmin).

### 2. Auto-Installation Dependencies
Skrip ini dilengkapi fitur **Auto-Install**. Semua pustaka Python yang dibutuhkan (`pandas`, `rich`, `sqlparse`, `openpyxl`, `rapidfuzz`, `colorama`, `tqdm`) akan diinstall otomatis jika belum tersedia di lingkungan Python Anda.

### 3. Panduan Eksekusi per Versi

#### 🔹 Menjalankan Pipeline v2.0 (`M-datacleaning01` / `M-datacleaning02`)
```bash
cd M-datacleaning01  # atau M-datacleaning02
python sql_cleaner.py
```
* **Langkah Interaktif:**
  1. Pilih mode: `[1] Data Cleaning` atau `[2] Pengkategorian`.
  2. Masukkan path 3 file SQL (`core_business_type.sql`, `core_business_category.sql`, `data_sales_merchant.sql`).
  3. Pilih format output: `[1] SQL` atau `[2] Excel`.

#### 🔹 Menjalankan Engine v3.0 / v4.0 (`M-datacleaning03` / `M-datacleaning04`)
```bash
cd M-datacleaning03  # atau M-datacleaning04
python sql_merchant_cleaner.py
```
* **Langkah Interaktif:**
  1. Pilih operasi: `[1] Cleaning` atau `[2] Kategorisasi Merchant`.
  2. Masukkan path file SQL target.
  3. Pilih format output: `[1] Excel` atau `[2] SQL`.

#### 🔹 Menjalankan Engine v5.0 Versi Terbaru (`M-datacleaning05`)
```bash
cd M-datacleaning05
python sql_merchant_cleaner.py
```
* **Menu Interaktif Terbaru v5.0:**
  ```text
  [ 1 ]  Cleaning Database SQL
         ▸ Hapus NULL, junk, duplikat, koreksi ejaan otomatis

  [ 2 ]  Kategorisasi Merchant + SQL Export
         ▸ Input 3 file SQL (business_type + business_category + merchant)
         ▸ Smart matching pada baris Uncategorized — Zero Data Loss

  [ 3 ]  Kategorisasi Makro (business_type_name)  [NEW in v5.0]
         ▸ Kelompokkan tipe bisnis spesifik ke kategori makro (F&B, Jasa, Sembako, dll.)
  ```

---

## ⚙️ Spesifikasi Algoritma & Keunggulan Teknis

* **Zero Data Loss Policy:** Skrip tidak pernah menghapus record atau merusak kolom bawaan SQL asli. Seluruh hasil sanitasi dimasukkan ke kolom baru (`clean_name`, `cat_id_clean`, `makro_kategori`).
* **Longest-Match-First Regex Guard:** Menghindari false positive matching dengan memprioritaskan frasa panjang terlebih dahulu dan menyertakan `\b` (word boundary regex guard). Contoh: kata `cell` tidak akan keliru mencocokkan `excellent`.
* **Word Boundary Guard & Typos Dictionary:** Memperbaiki ratusan kata yang sering salah ketik dalam pendaftaran UMKM secara instan sebelum proses pengelompokkan dilakukan.
* **Auto Backup & Logging System:** Secara otomatis membuat salinan file asli di folder `backup/` dan mencatat log detail di folder `logs/`.

---

## 👥 Informasi Pengembang & Lisensi

* **Pengembang:** **Dikry AlJanata** (Data Engineering Intern — Inamikro)
* **Project:** Magang Data Engineering — Inamikro Data Quality Engine
* **Bahasa:** Python 3.8+
* **Target Database:** MySQL 8.x / MariaDB 10.x
* **Hak Cipta / Lisensi:** © 2026 **Dikry AlJanata**. Dibuat untuk keperluan magang Data Engineering di Inamikro.

