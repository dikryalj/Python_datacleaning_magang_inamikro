# 📁 M-datacleaning03 — Engine v3.0 (Standalone Rule-Based Classifier)

> Folder ini berisi skrip **`sql_merchant_cleaner.py`** versi 3.0 yang menandai transisi ke **Interactive Rich CLI Tool** berbasis **Rule-Based Engine**.

---

## 📌 Ringkasan Versi
- **Nama File:** `sql_merchant_cleaner.py`
- **Versi:** v3.0
- **Jumlah Keyword:** **201 Keywords** (13+ Sektor Industri)
- **Tipe Engine:** Standalone Rule-Based Classification Engine (`BUSINESS_RULES`)
- **Tampilan UI:** Rich CLI dengan Banner ANSI, Animated Spinner, dan Progress Bar

---

## ⚙️ Peningkatan Utama dibanding v2.0
- **Menggantikan Fuzzy Matching:** Menggunakan algoritma *Longest-Match-First* dengan regex guard (`\b`) untuk akurasi tinggi tanpa error *false positive*.
- **2 Mode Operasi CLI:**
  1. *Standard SQL Database Cleaning*
  2. *Kategorisasi Merchant + SQL Export*
- **Pembersihan Nama Sampah:** Fungsi `_is_keyboard_mash()` & `_is_junk()` untuk menyaring nama dummy seperti `asdfgh`, `qqq`, `test`.
- **Kamus Typo:** Fungsi `koreksi_ejaan()` dengan `EJAAN_KAMUS` untuk membetulkan singkatan/salah ketik umum UMKM Indonesia.

---

## 🚀 Cara Menjalankan
```bash
cd M-datacleaning03
python sql_merchant_cleaner.py
```

*Lihat [README utama](../README.md) di direktori root untuk tabel perbandingan lengkap seluruh versi.*
