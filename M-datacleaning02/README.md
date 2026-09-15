# 📁 M-datacleaning02 — Pipeline v2.0 (Revisi & Snapshot Review)

> Folder ini berisi skrip **`sql_cleaner.py`** versi 2.0 yang merupakan snapshot revisi/backup dari versi `M-datacleaning01`.

---

## 📌 Ringkasan Versi
- **Nama File:** `sql_cleaner.py`
- **Versi:** v2.0 (Revisi Snapshot)
- **Tipe Engine:** RapidFuzz (Similarity 85%) + Exact Match Deduplication
- **Skema Input:** 3 File SQL (`core_business_type.sql`, `core_business_category.sql`, `data_sales_merchant.sql`)

---

## ⚙️ Fitur Utama
- Fungsi dan struktur algoritma identik dengan `M-datacleaning01`.
- Digunakan sebagai direktori pemisah untuk eksperimen dan validasi ulang hasil cleaning baseline.

---

## 🚀 Cara Menjalankan
```bash
cd M-datacleaning02
python sql_cleaner.py
```

*Lihat [README utama](../README.md) di direktori root untuk tabel perbandingan lengkap seluruh versi.*
