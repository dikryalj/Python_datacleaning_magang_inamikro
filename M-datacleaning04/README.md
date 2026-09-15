# 📁 M-datacleaning04 — Engine v4.0 (Enhanced Niche & Multi-Column Classifier)

> Folder ini berisi skrip **`sql_merchant_cleaner.py`** versi 4.0 dengan ekspansi kata kunci masif dan fleksibilitas skema database.

---

## 📌 Ringkasan Versi
- **Nama File:** `sql_merchant_cleaner.py`
- **Versi:** v4.0
- **Jumlah Keyword:** **714 Keywords** (+255% dibanding v3.0)
- **Tipe Engine:** Standalone Multi-Column Rule-Based Classification Engine
- **Output:** SQL Cleaned, SQL Dump, dan Excel formatted via `_ws2_cell`

---

## ⚙️ Peningkatan Utama dibanding v3.0
- **Ekspansi Niche Keyword:** Penambahan subkategori spesifik (Warmindo, Warung Madura, Toko Kosmetik, Skincare, Peternakan Ayam/Lele detail, dll).
- **Auto-Detect Multi-Column (`_detect_name_col`):** Mendukung variasi kolom `merchant_name`, `merchant_leads_name`, `nama_merchant`, dll.
- **Formating Excel Tingkat Lanjut (`_ws2_cell`):** Penataan header, border, dan lebar kolom otomatis pada file output Excel `.xlsx`.
- **Ekspor SQL Dump Utuh:** Menambahkan fitur `save_to_sql_dump` yang menghasilkan file `.sql` siap restore.

---

## 🚀 Cara Menjalankan
```bash
cd M-datacleaning04
python sql_merchant_cleaner.py
```

*Lihat [README utama](../README.md) di direktori root untuk tabel perbandingan lengkap seluruh versi.*
