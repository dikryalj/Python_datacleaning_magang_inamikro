# 📁 M-datacleaning01 — Pipeline v2.0 (Baseline Multi-Stage Cleaner)

> Folder ini berisi skrip **`sql_cleaner.py`** versi 2.0 yang dirancang untuk me-clean 3 file SQL terkait (relasional database merchant).

---

## 📌 Ringkasan Versi
- **Nama File:** `sql_cleaner.py`
- **Versi:** v2.0 (Baseline Multi-Stage)
- **Tipe Engine:** RapidFuzz (Similarity 85%) + Exact Match Deduplication
- **Skema Input:** 3 File SQL (`core_business_type.sql`, `core_business_category.sql`, `data_sales_merchant.sql`)

---

## ⚙️ Fitur Utama
- **Stage 1 (`core_business_type`):** Deduplikasi tipe bisnis dengan RapidFuzz & penetapan *Canonical ID*.
- **Stage 2 (`core_business_category`):** Deduplikasi kategori bisnis & resolving FK ke Stage 1.
- **Stage 3 (`data_sales_merchant`):** Normalisasi nama merchant, resolving FK, auto-kategorisasi ke 5 sektor umum.
- **Transitive Dedup:** Resolving duplikat berantai (A → B → C disatukan ke C).
- **Output:** Menghasilkan file SQL `ALTER/UPDATE` serta file Excel 5 Sheet.

---

## 🚀 Cara Menjalankan
```bash
cd M-datacleaning01
python sql_cleaner.py
```

*Lihat [README utama](../README.md) di direktori root untuk tabel perbandingan lengkap seluruh versi.*
