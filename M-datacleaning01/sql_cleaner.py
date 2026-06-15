#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
╔══════════════════════════════════════════════════════╗
║         SQL DATA CLEANING SYSTEM — MERCHANT DB       ║
║         Versi: 2.0 | Pembuat: Senior Data Engineer   ║
╚══════════════════════════════════════════════════════╝
Sistem pipeline data cleaning otomatis untuk database merchant Indonesia.
"""

# ─────────────────────────────────────────────────────
# BAGIAN 0 — CEK DAN INSTALL LIBRARY YANG DIBUTUHKAN
# ─────────────────────────────────────────────────────

import sys
import subprocess

def check_and_install_libraries():
    """Cek semua library yang dibutuhkan, install otomatis jika belum ada."""
    required = {
        "rich": "rich",
        "colorama": "colorama",
        "rapidfuzz": "rapidfuzz",
        "pandas": "pandas",
        "sqlparse": "sqlparse",
        "openpyxl": "openpyxl",
        "tqdm": "tqdm",
    }
    missing = []
    for module, package in required.items():
        try:
            __import__(module)
        except ImportError:
            missing.append(package)

    if missing:
        print(f"[INFO] Menginstall library yang belum ada: {', '.join(missing)}")
        for pkg in missing:
            try:
                subprocess.check_call(
                    [sys.executable, "-m", "pip", "install", pkg,
                     "--break-system-packages", "-q"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL
                )
                print(f"  ✅ {pkg} berhasil diinstall.")
            except subprocess.CalledProcessError:
                try:
                    subprocess.check_call(
                        [sys.executable, "-m", "pip", "install", pkg, "-q"],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL
                    )
                    print(f"  ✅ {pkg} berhasil diinstall.")
                except Exception as e:
                    print(f"  ❌ Gagal install {pkg}: {e}")
                    print(f"     Jalankan manual: pip install {pkg}")
                    sys.exit(1)
        print("[INFO] Semua library siap. Memulai ulang import...\n")

# Jalankan pengecekan sebelum import utama
check_and_install_libraries()

# ─────────────────────────────────────────────────────
# IMPORT SEMUA LIBRARY
# ─────────────────────────────────────────────────────

import re
import os
import json
import logging
import shutil
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import sqlparse
from colorama import init as colorama_init, Fore, Back, Style
from rapidfuzz import fuzz, process
from rich import print as rprint
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich.progress import Progress, SpinnerColumn, BarColumn, TextColumn, TimeElapsedColumn
from rich.text import Text
from rich.columns import Columns
from rich.rule import Rule
from tqdm import tqdm

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# Inisialisasi colorama dan console Rich
colorama_init(autoreset=True)
console = Console()

# ─────────────────────────────────────────────────────
# SETUP LOGGING GLOBAL
# ─────────────────────────────────────────────────────

def setup_logging() -> logging.Logger:
    """Setup sistem logging ke file dan console."""
    logs_dir = Path("logs")
    logs_dir.mkdir(exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file = logs_dir / f"cleaning_{timestamp}.log"
    error_file = logs_dir / f"error_{timestamp}.log"

    logger = logging.getLogger("SQLCleaner")
    logger.setLevel(logging.DEBUG)

    # Handler untuk file utama
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)

    # Handler untuk error file
    eh = logging.FileHandler(error_file, encoding="utf-8")
    eh.setLevel(logging.ERROR)

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s",
                            datefmt="%Y-%m-%d %H:%M:%S")
    fh.setFormatter(fmt)
    eh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(eh)

    return logger, log_file, error_file

logger, LOG_FILE, ERROR_FILE = setup_logging()

# ─────────────────────────────────────────────────────
# TAMPILAN: BANNER DAN MENU
# ─────────────────────────────────────────────────────

BANNER = r"""
 ____  ___  _       ____    _  _____  _    
/ ___||/ _ \| |     |  _ \  / \|_   _|/ \   
\___ \| | | | |     | | | |/ _ \ | | / _ \  
 ___) | |_| | |___  | |_| / ___ \| |/ ___ \ 
|____/ \__\_\_____|  |____/_/   \_\_/_/   \_\

  ____  _     _____    _    _   _ ___ _   _  ____ 
 / ___|| |   | ____|  / \  | \ | |_ _| \ | |/ ___|
| |    | |   |  _|   / _ \ |  \| || ||  \| | |  _ 
| |___ | |___| |___ / ___ \| |\  || || |\  | |_| |
 \____||_____|_____/_/   \_\_| \_|___|_| \_|\____|

  ____  _  _  ____ _____ _____  __  __ 
 / ___|| || |/ ___|_   _| ____||  \/  |
 \___ \| \/ |\___ \ | | |  _|  | |\/| |
  ___) |_/\_| ___) || | | |___ | |  | |
 |____/     |____/ |_| |_____||_|  |_|
"""

def show_banner():
    """Tampilkan banner ASCII art dengan warna gradient."""
    now = datetime.now().strftime("%A, %d %B %Y — %H:%M:%S")
    colors = [Fore.CYAN, Fore.BLUE, Fore.MAGENTA, Fore.CYAN, Fore.BLUE]
    lines = BANNER.strip().split("\n")
    print()
    for i, line in enumerate(lines):
        color = colors[i % len(colors)]
        print(color + line)
    print(Style.RESET_ALL)

    console.print(Rule(style="cyan"))
    console.print(Panel(
        f"[bold cyan]SQL DATA CLEANING SYSTEM[/bold cyan]  [dim]v2.0[/dim]\n"
        f"[dim]Tanggal  :[/dim] [yellow]{now}[/yellow]\n"
        f"[dim]Pembuat  :[/dim] [green]Senior Data Engineer — Merchant DB Indonesia[/green]\n"
        f"[dim]Log File :[/dim] [blue]{LOG_FILE}[/blue]",
        border_style="cyan",
        title="[bold]ℹ️  INFORMASI SISTEM[/bold]",
        padding=(0, 2),
    ))
    console.print(Rule(style="cyan"))
    print()


def main_menu() -> int:
    """Tampilkan menu utama dan minta input mode operasi."""
    while True:
        console.print(Panel(
            "[bold white]PILIH MODE OPERASI SISTEM[/bold white]\n\n"
            "  [cyan bold][1][/cyan bold]  Data Cleaning\n"
            "  [cyan bold][2][/cyan bold]  Pengkategorian Cleaning",
            border_style="cyan",
            title="[bold cyan]🔧 MENU UTAMA[/bold cyan]",
            padding=(1, 4),
        ))
        choice = console.input("[bold yellow]Masukkan pilihan (1/2): [/bold yellow]").strip()
        if choice in ("1", "2"):
            return int(choice)
        console.print("[bold red]❌ Input tidak valid! Hanya terima angka 1 atau 2.[/bold red]\n")


def output_format_menu() -> int:
    """Tampilkan menu format output dan minta pilihan."""
    while True:
        console.print(Panel(
            "[bold white]PILIH FORMAT OUTPUT[/bold white]\n\n"
            "  [cyan bold][1][/cyan bold]  SQL (.sql) — Cleaned SQL Files\n"
            "  [cyan bold][2][/cyan bold]  Excel/CSV (.xlsx)",
            border_style="cyan",
            title="[bold cyan]📤 FORMAT OUTPUT[/bold cyan]",
            padding=(1, 4),
        ))
        choice = console.input("[bold yellow]Masukkan pilihan (1/2): [/bold yellow]").strip()
        if choice in ("1", "2"):
            return int(choice)
        console.print("[bold red]❌ Input tidak valid! Hanya terima angka 1 atau 2.[/bold red]\n")


def validate_sql_file(path: Path) -> bool:
    """Validasi file SQL: cek ekstensi, keberadaan, dan sintaks dasar."""
    if not path.exists():
        return False
    if path.suffix.lower() != ".sql":
        return False
    try:
        content = path.read_text(encoding="utf-8", errors="replace")
        # Validasi dasar: cek apakah ada pernyataan SQL yang bisa di-parse
        parsed = sqlparse.parse(content)
        return len(parsed) > 0
    except Exception:
        return False


def input_sql_files() -> list:
    """Minta input path untuk 3 file SQL secara berurutan."""
    file_specs = [
        ("Stage 1", "core_business_type.sql"),
        ("Stage 2", "core_business_category.sql"),
        ("Stage 3", "data_sales_merchant.sql"),
    ]
    paths = []
    console.print(Rule("[bold cyan]📂 INPUT FILE SQL[/bold cyan]", style="cyan"))
    print()

    for stage, default_name in file_specs:
        while True:
            console.print(
                f"[bold white]→ {stage}[/bold white] [dim]({default_name})[/dim]"
            )
            user_input = console.input(
                f"  [yellow]Masukkan path file SQL[/yellow] "
                f"[dim](Enter = pakai default: {default_name})[/dim]: "
            ).strip()

            # Gunakan nama default jika input kosong
            if not user_input:
                user_input = default_name

            file_path = Path(user_input)

            if validate_sql_file(file_path):
                console.print(f"  [bold green]✅ File ditemukan: {file_path.resolve()}[/bold green]\n")
                logger.info(f"File valid diterima: {file_path.resolve()}")
                paths.append(file_path)
                break
            else:
                if not file_path.exists():
                    console.print(f"  [bold red]❌ File tidak ditemukan: {file_path}[/bold red]")
                elif file_path.suffix.lower() != ".sql":
                    console.print(f"  [bold red]❌ File bukan .sql: {file_path}[/bold red]")
                else:
                    console.print(f"  [bold red]❌ File tidak valid atau corrupt: {file_path}[/bold red]")
                logger.warning(f"File tidak valid: {file_path}")
                retry = console.input(
                    "  [dim]Coba lagi? (y/n): [/dim]"
                ).strip().lower()
                if retry != "y":
                    console.print(
                        f"  [bold yellow]⚠️  Menggunakan file default: {default_name}[/bold yellow]\n"
                    )
                    paths.append(Path(default_name))
                    break
                print()

    return paths


def backup_files(file_paths: list):
    """Backup file SQL asli ke folder backup/ sebelum diproses."""
    backup_dir = Path("backup")
    backup_dir.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    for fp in file_paths:
        fp = Path(fp)
        if fp.exists():
            dest = backup_dir / f"{ts}_{fp.name}"
            shutil.copy2(fp, dest)
            logger.info(f"Backup dibuat: {dest}")
    console.print(f"  [dim]💾 Backup tersimpan di folder: backup/[/dim]")


# ─────────────────────────────────────────────────────
# PARSER SQL — EKSTRAK DATA INSERT INTO
# ─────────────────────────────────────────────────────

def parse_insert_statements(sql_content: str, table_name_hint: str = "") -> pd.DataFrame:
    """
    Parse pernyataan INSERT INTO dari konten SQL dan kembalikan sebagai DataFrame.
    Mendukung format: INSERT INTO `table` (col1, col2, ...) VALUES (v1, v2, ...);
    Juga mendukung format tanpa nama kolom eksplisit.
    """
    # Normalisasi line endings
    sql_content = sql_content.replace("\r\n", "\n").replace("\r", "\n")

    # Cari semua INSERT statements dengan regex yang lebih fleksibel
    pattern_with_cols = re.compile(
        r"INSERT\s+INTO\s+[`'\"]?(\w+)[`'\"]?\s*\(([^)]+)\)\s*VALUES\s*\((.+?)\)\s*;",
        re.IGNORECASE | re.DOTALL
    )
    pattern_without_cols = re.compile(
        r"INSERT\s+INTO\s+[`'\"]?(\w+)[`'\"]?\s*VALUES\s*\((.+?)\)\s*;",
        re.IGNORECASE | re.DOTALL
    )

    rows = []
    columns = []
    table_name = table_name_hint

    # Coba parse dengan kolom eksplisit terlebih dahulu
    matches_with_cols = pattern_with_cols.findall(sql_content)

    if matches_with_cols:
        for match in matches_with_cols:
            tbl, cols_str, vals_str = match
            if not table_name:
                table_name = tbl

            if not columns:
                columns = [c.strip().strip("`'\"") for c in cols_str.split(",")]

            values = parse_sql_values(vals_str)
            if values:
                rows.append(values)
    else:
        # Coba tanpa kolom eksplisit — inferensikan kolom dari CREATE TABLE
        matches_no_cols = pattern_without_cols.findall(sql_content)
        columns = infer_columns_from_ddl(sql_content, table_name_hint)
        for match in matches_no_cols:
            tbl, vals_str = match
            if not table_name:
                table_name = tbl
            values = parse_sql_values(vals_str)
            if values:
                rows.append(values)

    if not rows:
        logger.warning(f"Tidak ada data INSERT ditemukan untuk tabel: {table_name}")
        return pd.DataFrame()

    # Sesuaikan jumlah kolom dengan jumlah nilai
    if columns and rows:
        max_cols = max(len(r) for r in rows)
        if len(columns) < max_cols:
            columns += [f"col_{i}" for i in range(len(columns), max_cols)]
        df = pd.DataFrame(rows, columns=columns[:max_cols])
    else:
        df = pd.DataFrame(rows)

    logger.info(f"Parsed {len(df)} baris dari tabel '{table_name}'")
    return df


def parse_sql_values(vals_str: str) -> list:
    """
    Parse string nilai SQL menjadi list Python.
    Menangani NULL, string dengan koma, dan angka.
    """
    values = []
    vals_str = vals_str.strip()

    # Tokenisasi manual yang menghormati tanda kutip
    tokens = []
    current = ""
    in_string = False
    string_char = None
    escape_next = False

    i = 0
    while i < len(vals_str):
        ch = vals_str[i]

        if escape_next:
            current += ch
            escape_next = False
            i += 1
            continue

        if ch == "\\" and in_string:
            escape_next = True
            current += ch
            i += 1
            continue

        if not in_string:
            if ch in ("'", '"'):
                in_string = True
                string_char = ch
                current += ch
            elif ch == ",":
                tokens.append(current.strip())
                current = ""
            else:
                current += ch
        else:
            current += ch
            if ch == string_char:
                in_string = False
                string_char = None

        i += 1

    if current.strip():
        tokens.append(current.strip())

    # Konversi token ke nilai Python
    for token in tokens:
        token = token.strip()
        if token.upper() == "NULL":
            values.append(None)
        elif token.startswith("'") and token.endswith("'"):
            # String value — unescape
            val = token[1:-1]
            val = val.replace("\\'", "'").replace("\\\\", "\\")
            val = val.replace("\\n", "\n").replace("\\r", "\r")
            val = val.replace("\\t", "\t")
            values.append(val)
        elif token.startswith('"') and token.endswith('"'):
            val = token[1:-1]
            values.append(val)
        else:
            # Coba konversi ke angka
            try:
                if "." in token:
                    values.append(float(token))
                else:
                    values.append(int(token))
            except ValueError:
                values.append(token)

    return values


def infer_columns_from_ddl(sql_content: str, table_hint: str = "") -> list:
    """Inferensikan nama kolom dari pernyataan CREATE TABLE dalam file SQL."""
    # Cari CREATE TABLE statement
    create_pattern = re.compile(
        r"CREATE\s+TABLE\s+[`'\"]?(\w+)[`'\"]?\s*\((.+?)\)\s*ENGINE",
        re.IGNORECASE | re.DOTALL
    )
    match = create_pattern.search(sql_content)
    if not match:
        return []

    col_section = match.group(2)
    # Cari definisi kolom (bukan PRIMARY KEY, INDEX, CONSTRAINT, dll.)
    col_def_pattern = re.compile(
        r"^\s*[`'\"]?(\w+)[`'\"]?\s+\w+",
        re.MULTILINE
    )
    columns = []
    for line in col_section.split("\n"):
        line = line.strip()
        # Skip baris yang bukan definisi kolom
        if any(line.upper().startswith(kw) for kw in
               ["PRIMARY", "INDEX", "UNIQUE", "KEY", "CONSTRAINT", ")"]):
            continue
        col_match = re.match(r"[`'\"]?(\w+)[`'\"]?\s+", line)
        if col_match:
            col_name = col_match.group(1)
            if col_name.upper() not in ("NULL", "NOT", "DEFAULT", "AUTO_INCREMENT"):
                columns.append(col_name)

    return columns


# ─────────────────────────────────────────────────────
# KELAS UTAMA: DataCleaner
# ─────────────────────────────────────────────────────

class DataCleaner:
    """
    Kelas utama yang mengatur seluruh pipeline data cleaning tiga tahap.
    Stage 1: core_business_type
    Stage 2: core_business_category
    Stage 3: data_sales_merchant (query_merchant)
    """

    def __init__(self):
        self.stage1_buffer: Optional[pd.DataFrame] = None
        self.stage2_buffer: Optional[pd.DataFrame] = None
        self.stage3_buffer: Optional[pd.DataFrame] = None
        self.cleaning_log: list = []  # Log semua perubahan
        self.stats: dict = {
            "stage1": {},
            "stage2": {},
            "stage3": {},
        }

    # ─────────────────────────────────────────────────
    # NORMALISASI STRING
    # ─────────────────────────────────────────────────

    def normalize_string(self, text: str, title_case: bool = False) -> str:
        """
        Normalisasi string: strip whitespace, hapus karakter aneh,
        normalisasi spasi ganda. Opsional: Title Case.
        """
        if not isinstance(text, str) or not text.strip():
            return text if isinstance(text, str) else ""

        # Strip whitespace depan/belakang
        result = text.strip()

        # Normalisasi unicode NFC
        result = unicodedata.normalize("NFC", result)

        # Hapus karakter kontrol
        result = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", result)

        # Normalisasi spasi ganda
        result = re.sub(r"\s+", " ", result)

        # Title Case jika diminta
        if title_case:
            result = result.title()

        return result

    def normalize_for_comparison(self, text: str) -> str:
        """Normalisasi string khusus untuk perbandingan (lowercase, strip)."""
        if not isinstance(text, str):
            return ""
        return re.sub(r"\s+", " ", text.strip().lower())

    # ─────────────────────────────────────────────────
    # DETEKSI DUPLIKAT
    # ─────────────────────────────────────────────────

    def detect_duplicates(
        self,
        df: pd.DataFrame,
        col: str,
        id_col: str,
        threshold: int = 85
    ) -> pd.DataFrame:
        """
        Deteksi duplikat exact dan fuzzy pada kolom tertentu.
        Menambahkan kolom: canonical_id, is_exact_duplicate, is_fuzzy_duplicate,
        duplicate_of, similarity_score.
        """
        df = df.copy()
        df["_norm_name"] = df[col].apply(self.normalize_for_comparison)
        df["canonical_id"] = df[id_col]
        df["is_exact_duplicate"] = False
        df["is_fuzzy_duplicate"] = False
        df["duplicate_of"] = None
        df["similarity_score"] = 100.0

        # --- Exact duplicate detection ---
        exact_groups = {}
        for idx, row in df.iterrows():
            norm = row["_norm_name"]
            if norm == "":
                continue
            found = False
            for key in exact_groups:
                if key == norm:
                    # Duplikat exact ditemukan
                    canonical_idx = exact_groups[key]
                    canonical_id = df.loc[canonical_idx, id_col]
                    df.at[idx, "canonical_id"] = canonical_id
                    df.at[idx, "is_exact_duplicate"] = True
                    df.at[idx, "duplicate_of"] = canonical_id
                    df.at[idx, "similarity_score"] = 100.0
                    found = True
                    break
            if not found:
                exact_groups[norm] = idx

        # --- Fuzzy duplicate detection (hanya untuk yang belum exact duplicate) ---
        non_dup_indices = df[~df["is_exact_duplicate"]].index.tolist()
        processed_groups = {}  # norm_name -> canonical_idx

        # Isi processed_groups dari exact results dulu
        for idx in non_dup_indices:
            norm = df.at[idx, "_norm_name"]
            if norm:
                processed_groups[norm] = idx

        checked_pairs = set()

        for i, idx_a in enumerate(non_dup_indices):
            norm_a = df.at[idx_a, "_norm_name"]
            if not norm_a or df.at[idx_a, "is_fuzzy_duplicate"]:
                continue

            for idx_b in non_dup_indices[i + 1:]:
                if (idx_a, idx_b) in checked_pairs:
                    continue
                checked_pairs.add((idx_a, idx_b))

                norm_b = df.at[idx_b, "_norm_name"]
                if not norm_b or df.at[idx_b, "is_fuzzy_duplicate"]:
                    continue

                score = fuzz.ratio(norm_a, norm_b)
                if score >= threshold:
                    # idx_a adalah canonical (ID lebih rendah)
                    id_a = df.at[idx_a, id_col]
                    id_b = df.at[idx_b, id_col]

                    try:
                        id_a_num = int(id_a) if id_a is not None else float("inf")
                        id_b_num = int(id_b) if id_b is not None else float("inf")
                    except (ValueError, TypeError):
                        id_a_num = 0
                        id_b_num = 1

                    if id_a_num <= id_b_num:
                        canonical_id = id_a
                        dup_idx = idx_b
                    else:
                        canonical_id = id_b
                        dup_idx = idx_a

                    df.at[dup_idx, "canonical_id"] = canonical_id
                    df.at[dup_idx, "is_fuzzy_duplicate"] = True
                    df.at[dup_idx, "duplicate_of"] = canonical_id
                    df.at[dup_idx, "similarity_score"] = score

        # Update canonical_id untuk yang sudah exact dup — pastikan mengacu ke ID terendah
        # Resolusi transitive: jika A→B dan B→C, maka A→C
        max_iter = 10
        for _ in range(max_iter):
            changed = False
            for idx in df.index:
                dup_of = df.at[idx, "duplicate_of"]
                if dup_of is not None:
                    # Cari apakah canonical itu sendiri punya canonical
                    canon_rows = df[df[id_col] == dup_of]
                    if not canon_rows.empty:
                        canon_idx = canon_rows.index[0]
                        ultimate = df.at[canon_idx, "canonical_id"]
                        if ultimate != df.at[idx, "canonical_id"]:
                            df.at[idx, "canonical_id"] = ultimate
                            changed = True
            if not changed:
                break

        df.drop(columns=["_norm_name"], inplace=True)
        return df

    # ─────────────────────────────────────────────────
    # CROSS REFERENCE
    # ─────────────────────────────────────────────────

    def cross_reference(self, df_cat: pd.DataFrame, df_type: pd.DataFrame) -> pd.DataFrame:
        """
        Cross-reference category dengan type berdasarkan kesamaan nama.
        Tambahkan kolom linked_type_id ke df_cat.
        """
        df_cat = df_cat.copy()
        df_cat["linked_type_id"] = None

        if "business_type_name" not in df_type.columns:
            return df_cat

        type_names = {}
        for _, row in df_type.iterrows():
            name = self.normalize_for_comparison(str(row.get("business_type_name", "")))
            if name:
                type_names[name] = row.get("business_type_id", row.get("canonical_id", None))

        cat_name_col = None
        for c in ["business_category_name", "name", df_cat.columns[2] if len(df_cat.columns) > 2 else None]:
            if c and c in df_cat.columns:
                cat_name_col = c
                break

        if not cat_name_col:
            return df_cat

        links_found = 0
        for idx, row in df_cat.iterrows():
            cat_name = self.normalize_for_comparison(str(row.get(cat_name_col, "")))
            if not cat_name:
                continue

            # Exact match dulu
            if cat_name in type_names:
                df_cat.at[idx, "linked_type_id"] = type_names[cat_name]
                links_found += 1
                continue

            # Fuzzy match
            best = process.extractOne(
                cat_name,
                list(type_names.keys()),
                scorer=fuzz.ratio,
                score_cutoff=85
            )
            if best:
                matched_key = best[0]
                df_cat.at[idx, "linked_type_id"] = type_names[matched_key]
                links_found += 1

        logger.info(f"Cross-reference: {links_found} relasi ditemukan antara category dan type")
        return df_cat, links_found

    # ─────────────────────────────────────────────────
    # KATEGORISASI MERCHANT
    # ─────────────────────────────────────────────────

    CATEGORY_KEYWORDS = {
        "Makanan & Minuman": [
            # Warung & Tempat Makan
            "warung", "warteg", "warkop", "warmindo", "kedai", "resto", "restoran",
            "rumah makan", "cafe", "kafetaria", "kantin",
            # Jenis Makanan
            "makan", "makanan", "nasi", "mie", "bakmi", "soto", "bakso",
            "ayam", "bebek", "rendang", "sate", "sop", "sup", "rawon",
            "semur", "gulai", "opor", "pecel", "gado", "lalapan", "padang",
            "pempek", "siomay", "batagor", "cireng", "gorengan", "jajanan",
            "martabak", "tahu", "tempe", "lontong", "ketupat", "pepes",
            "tongkol", "telur", "beras", "sembako", "lauk", "bumbu",
            "masakan", "olahan", "pangan", "sarapan", "roti", "kue", "donat",
            "bolu", "opak", "dapur", "mochi", "klepon", "cakwe",
            "daging", "sayur", "buah", "ikan", "seafood",
            # Minuman
            "minum", "minuman", "kopi", "teh", "jus", "es", "es krim",
            "boba", "cincau", "wedang", "bajigur", "bandrek", "kolak",
            "bir pletok", "smoothie", "gelato",
            # Kategori Umum
            "snack", "catering", "burger", "pizza", "sambal", "pudding", "puding",
        ],
        "Jasa": [
            # Kecantikan & Perawatan
            "salon", "barbershop", "pangkas", "potong", "kecantikan",
            "spa", "refleksi", "pijat", "perawatan",
            # Bengkel & Teknisi
            "bengkel", "servis", "reparasi", "tambal", "instalasi",
            "elektronik", "kompor", "komputer", "laptop",
            # Laundry & Kebersihan
            "laundry", "binatu", "cuci", "setrika", "cleaning service",
            # Percetakan & Foto
            "percetakan", "printing", "fotokopi", "laminating", "jilid",
            "foto", "fotografi", "video",
            # Kesehatan
            "klinik", "apotek", "dokter", "bidan", "perawat", "kesehatan",
            # Transportasi & Ekspedisi
            "ojek", "travel", "ekspedisi", "pengiriman", "kirim", "titipan", "jastip",
            # Konveksi & Jahit
            "jahit", "jahitan", "penjahit", "konveksi",
            # Profesional
            "notaris", "akuntan", "pengacara", "konsultan",
            # Digital & Kreatif
            "sablon", "desain", "advertising", "kreatif", "digital",
            # Rental & Jasa Umum
            "rental", "service", "jasa",
            # Bangunan & Cat
            "bangunan", "pengecatan",
        ],
        "Pertanian": [
            "tani", "petani", "pertanian", "sawah", "kebun", "ladang", "panen",
            "benih", "bibit", "pupuk", "tanaman", "agro", "agrokultur",
            "hortikultura", "palawija", "organik", "hidroponik",
            "sayuran", "buah-buahan", "rempah", "herbal", "toga",
            "pestisida", "hasil bumi", "kacang", "singkong", "ubi",
            "jagung", "ketela", "kangkung", "bayam", "cabai", "cabe",
            "tomat", "bawang", "wortel", "terong", "padi", "gabah",
            "kopra", "kelapa", "teh kebun", "kopi kebun", "cokelat",
        ],
        "Peternakan": [
            "ternak", "peternak", "peternakan",
            "ayam potong", "sapi", "kambing", "domba", "babi", "kelinci",
            "unggas", "puyuh", "burung",
            "tambak", "perikanan", "budidaya",
            "ikan hias", "ikan lele", "ikan nila", "ikan mas",
            "lele", "nila", "gurame", "patin", "bawal",
            "udang", "bandeng",
            "susu sapi", "hewan", "kandang",
            "air laut", "air tawar", "air payau",
        ],
        "Kerajinan & Retail": [
            # Kerajinan
            "kerajinan", "kerajinan tangan", "souvenir", "oleh-oleh",
            "batik", "tenun", "ukir", "anyam", "gerabah", "tembikar",
            "bambu", "rotan", "kayu",
            # Toko & Perdagangan
            "toko", "kios", "dagang", "pasar", "grosir", "agen", "distributor",
            # Fashion & Pakaian
            "fashion", "baju", "pakaian", "busana", "sepatu", "sandal",
            "celana", "kemeja", "daster", "mukena", "jilbab", "hijab", "kain",
            "tas", "aksesoris", "perhiasan", "emas", "perak",
            # Elektronik & Pulsa
            "gadget", "pulsa", "token",
            # Alat Tulis
            "atk", "alat tulis",
            # Mainan & Hobi
            "mainan",
            # Perabot & Furnitur
            "plastik", "perabot", "perabotan", "furnitur", "mebel",
            "kursi", "meja", "lemari", "kasur", "bantal", "guling",
            "perkakas", "besi", "logam",
            # Kosmetik
            "kosmetik", "parfum", "wangi", "kacamata", "jam tangan",
        ],
    }

    # Pola regex word-boundary untuk setiap kategori (dikompilasi sekali)
    _CATEGORY_PATTERNS = None

    def _build_category_patterns(self):
        """Kompilasi pola regex word-boundary dari keyword list."""
        if self._CATEGORY_PATTERNS is not None:
            return
        patterns = {}
        for category, keywords in self.CATEGORY_KEYWORDS.items():
            # Urutkan keyword dari terpanjang ke terpendek agar lebih spesifik dulu
            sorted_kws = sorted(keywords, key=len, reverse=True)
            # Buat pattern: cocokkan kata utuh atau substring bermakna
            escaped = [re.escape(kw) for kw in sorted_kws]
            pattern = re.compile(
                r"(?<![a-z])(" + "|".join(escaped) + r")(?![a-z])",
                re.IGNORECASE
            )
            patterns[category] = (pattern, sorted_kws)
        DataCleaner._CATEGORY_PATTERNS = patterns

    # Urutan prioritas pengecekan kategori (dari paling spesifik)
    CATEGORY_PRIORITY = [
        "Peternakan",       # paling spesifik (ternak, tambak, dll)
        "Pertanian",        # pertanian, tani, sawah
        "Jasa",             # salon, bengkel, laundry
        "Kerajinan & Retail",  # toko, batik, souvenir
        "Makanan & Minuman",   # warung, makan, kopi
    ]

    # Kata-kata sampah / dummy yang langsung dikategorikan sebagai "Lainnya"
    JUNK_WORDS = {
        "coba", "test", "testing", "tes", "dummy", "aaa", "bbb", "xxx",
        "sample", "contoh", "percobaan", "latihan", "untitled", "noname",
        "asdf", "qwerty", "zzzz", "null", "kosong", "none", "na",
        "abc", "123", "0", "1", "2", "tester",
    }

    def kategorize_merchant(self, name: str) -> str:
        """
        Kategorisasi merchant berdasarkan nama menggunakan keyword matching
        dengan word-boundary regex, lalu fallback ke fuzzy matching.
        Urutan pengecekan dari kategori paling spesifik.
        Input: merchant_name (str)
        Output: salah satu kategori string
        """
        if not isinstance(name, str) or not name.strip():
            return "Lainnya"

        # Cek apakah nama adalah kata dummy/sampah → langsung "Lainnya"
        name_stripped = name.strip().lower()
        if name_stripped in self.JUNK_WORDS:
            return "Lainnya"
        # Cek jika semua token adalah kata dummy
        name_tokens = set(re.split(r"[\s\-&/,\.]+", name_stripped))
        if name_tokens and name_tokens.issubset(self.JUNK_WORDS):
            return "Lainnya"

        # Pastikan patterns sudah dikompilasi
        self._build_category_patterns()

        name_lower = name.lower().strip()
        tokens = set(re.split(r"[\s\-&/,\.]+", name_lower))

        # Step 1: Cek token/kata exact dari nama merchant ke keyword list
        # Urutan sesuai CATEGORY_PRIORITY
        for category in self.CATEGORY_PRIORITY:
            keywords = self.CATEGORY_KEYWORDS.get(category, [])
            for kw in keywords:
                kw_lower = kw.lower()
                # Cek exact token match (kata penuh)
                if kw_lower in tokens:
                    return category
                # Cek multi-word keyword (frasa)
                if " " in kw_lower and kw_lower in name_lower:
                    return category

        # Step 2: Substring matching dengan word-boundary regex
        for category in self.CATEGORY_PRIORITY:
            pattern, _ = self._CATEGORY_PATTERNS[category]
            if pattern.search(name_lower):
                return category

        # Step 3: Fuzzy matching (fallback terakhir)
        best_score = 0
        best_cat = "Lainnya"
        for category in self.CATEGORY_PRIORITY:
            keywords = self.CATEGORY_KEYWORDS.get(category, [])
            for kw in keywords:
                if len(kw) < 4:  # Skip keyword terlalu pendek untuk fuzzy
                    continue
                score = fuzz.partial_ratio(name_lower, kw.lower())
                if score > best_score and score >= 82:
                    best_score = score
                    best_cat = category

        return best_cat

    # ─────────────────────────────────────────────────
    # STAGE 1: core_business_type
    # ─────────────────────────────────────────────────

    def run_stage1(self, file_path: Path) -> pd.DataFrame:
        """
        Stage 1: Proses core_business_type.sql
        - Parse file SQL
        - Ekstrak data business_type
        - Deteksi duplikat exact + fuzzy
        - Tambah kolom business_type_id_new dan cleaning_note_type
        """
        console.print(Rule("[bold cyan]🔵 STAGE 1 — core_business_type.sql[/bold cyan]", style="cyan"))
        logger.info("=== STAGE 1 DIMULAI ===")

        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TimeElapsedColumn(),
            console=console,
        ) as progress:
            # a) Baca file
            task = progress.add_task("[cyan]Membaca file SQL...", total=5)
            try:
                content = file_path.read_text(encoding="utf-8", errors="replace")
                logger.info(f"File dibaca: {file_path} ({len(content)} karakter)")
            except Exception as e:
                console.print(f"[bold red]❌ Gagal membaca file: {e}[/bold red]")
                logger.error(f"Gagal membaca {file_path}: {e}")
                raise
            progress.advance(task)

            # b) Parse INSERT statements
            progress.update(task, description="[cyan]Parsing INSERT statements...")
            df = parse_insert_statements(content, "core_business_type")
            if df.empty:
                console.print("[bold red]❌ Tidak ada data yang berhasil diparse![/bold red]")
                raise ValueError("Tidak ada data di Stage 1")

            total_raw = len(df)
            progress.advance(task)
            logger.info(f"Stage 1: {total_raw} baris berhasil diparse")

            # Pastikan kolom ID dan name ada
            id_col = self._find_id_column(df, ["business_type_id"])
            name_col = self._find_name_column(df, ["business_type_name", "name"])
            if not id_col or not name_col:
                # Fallback ke kolom pertama dan kedua
                id_col = df.columns[0]
                name_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]

            # c) Normalisasi nama untuk perbandingan
            progress.update(task, description="[cyan]Normalisasi dan deteksi duplikat...")
            df[name_col] = df[name_col].apply(lambda x: str(x).strip() if x is not None else "")

            # d) Deteksi duplikat
            df = self.detect_duplicates(df, name_col, id_col, threshold=85)
            progress.advance(task)

            n_exact = df["is_exact_duplicate"].sum()
            n_fuzzy = df["is_fuzzy_duplicate"].sum()
            n_canonical = df["canonical_id"].nunique()

            # e) Tambah kolom business_type_id_new
            progress.update(task, description="[cyan]Menambah kolom baru...")
            df["business_type_id_new"] = df["canonical_id"]

            # f) Tambah kolom cleaning_note_type
            def get_cleaning_note_type(row):
                if row["is_exact_duplicate"]:
                    return f"Duplikat exact dari ID {row['duplicate_of']} — '{row[name_col]}'"
                elif row["is_fuzzy_duplicate"]:
                    return (f"Duplikat fuzzy dari ID {row['duplicate_of']} "
                            f"(skor: {row['similarity_score']:.0f}%) — '{row[name_col]}'")
                else:
                    return "Canonical — data utama"

            df["cleaning_note_type"] = df.apply(get_cleaning_note_type, axis=1)
            progress.advance(task)

            # g) Log perubahan ke cleaning_log
            for _, row in df[df["is_exact_duplicate"] | df["is_fuzzy_duplicate"]].iterrows():
                self.cleaning_log.append({
                    "stage": "Stage 1",
                    "record_id": row.get(id_col, ""),
                    "field_name": id_col,
                    "nilai_lama": row.get(id_col, ""),
                    "nilai_baru": row.get("business_type_id_new", ""),
                    "alasan": row.get("cleaning_note_type", ""),
                })

            # h) Statistik
            self.stats["stage1"] = {
                "total_record": total_raw,
                "exact_duplicates": int(n_exact),
                "fuzzy_duplicates": int(n_fuzzy),
                "canonical_unique": int(n_canonical),
                "file": str(file_path),
            }
            progress.advance(task)

        # Tampilkan ringkasan
        self._print_stage_summary(1, self.stats["stage1"])

        self.stage1_buffer = df
        logger.info(f"Stage 1 selesai. Buffer: {len(df)} baris, {n_canonical} canonical ID unik")
        return df

    # ─────────────────────────────────────────────────
    # STAGE 2: core_business_category
    # ─────────────────────────────────────────────────

    def run_stage2(self, file_path: Path, stage1_buffer: pd.DataFrame) -> pd.DataFrame:
        """
        Stage 2: Proses core_business_category.sql
        - Parse, normalisasi, deteksi duplikat
        - Cross-reference dengan Stage 1
        - Tambah kolom business_category_id_new, linked_type_id, cleaning_note_category
        """
        console.print(Rule("[bold blue]🔵 STAGE 2 — core_business_category.sql[/bold blue]", style="blue"))
        logger.info("=== STAGE 2 DIMULAI ===")

        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TimeElapsedColumn(),
            console=console,
        ) as progress:
            task = progress.add_task("[blue]Membaca file SQL...", total=6)

            # a) Baca file
            content = file_path.read_text(encoding="utf-8", errors="replace")
            progress.advance(task)

            # b) Parse INSERT statements
            progress.update(task, description="[blue]Parsing ~423 entri kategori...")
            df = parse_insert_statements(content, "core_business_category")
            if df.empty:
                console.print("[bold red]❌ Tidak ada data yang berhasil diparse![/bold red]")
                raise ValueError("Tidak ada data di Stage 2")

            total_raw = len(df)
            logger.info(f"Stage 2: {total_raw} baris diparse")
            progress.advance(task)

            id_col = self._find_id_column(df, ["business_category_id"])
            name_col = self._find_name_column(df, ["business_category_name", "name"])
            if not id_col:
                id_col = df.columns[0]
            if not name_col:
                name_col = df.columns[2] if len(df.columns) > 2 else df.columns[1]

            # c) Normalisasi string
            progress.update(task, description="[blue]Normalisasi string...")
            df[name_col] = df[name_col].apply(
                lambda x: re.sub(r"\s+", " ", str(x).strip()) if x is not None else ""
            )
            progress.advance(task)

            # d) Deteksi duplikat
            progress.update(task, description="[blue]Deteksi duplikat exact + fuzzy...")
            df = self.detect_duplicates(df, name_col, id_col, threshold=85)
            n_exact = df["is_exact_duplicate"].sum()
            n_fuzzy = df["is_fuzzy_duplicate"].sum()
            n_canonical = df["canonical_id"].nunique()
            progress.advance(task)

            # e) Tambah kolom business_category_id_new
            df["business_category_id_new"] = df["canonical_id"]

            # f) Cross-reference dengan Stage 1
            progress.update(task, description="[blue]Cross-reference dengan Stage 1...")
            links_found = 0
            if stage1_buffer is not None and not stage1_buffer.empty:
                result = self.cross_reference(df, stage1_buffer)
                if isinstance(result, tuple):
                    df, links_found = result
                else:
                    df = result
            progress.advance(task)

            # g) Tambah cleaning_note_category
            def get_cleaning_note_cat(row):
                if row["is_exact_duplicate"]:
                    return f"Duplikat exact dari ID {row['duplicate_of']}"
                elif row["is_fuzzy_duplicate"]:
                    return f"Duplikat fuzzy dari ID {row['duplicate_of']} ({row['similarity_score']:.0f}%)"
                elif row.get("linked_type_id") is not None:
                    return f"Terhubung ke business_type_id: {row['linked_type_id']}"
                else:
                    return "Canonical — data utama"

            df["cleaning_note_category"] = df.apply(get_cleaning_note_cat, axis=1)

            # Log perubahan
            for _, row in df[df["is_exact_duplicate"] | df["is_fuzzy_duplicate"]].iterrows():
                self.cleaning_log.append({
                    "stage": "Stage 2",
                    "record_id": row.get(id_col, ""),
                    "field_name": id_col,
                    "nilai_lama": row.get(id_col, ""),
                    "nilai_baru": row.get("business_category_id_new", ""),
                    "alasan": row.get("cleaning_note_category", ""),
                })

        self.stats["stage2"] = {
            "total_record": total_raw,
            "exact_duplicates": int(n_exact),
            "fuzzy_duplicates": int(n_fuzzy),
            "canonical_unique": int(n_canonical),
            "cross_links": links_found,
            "file": str(file_path),
        }
        self._print_stage_summary(2, self.stats["stage2"])

        self.stage2_buffer = df
        logger.info(f"Stage 2 selesai. {n_canonical} canonical, {links_found} cross-links")
        return df

    # ─────────────────────────────────────────────────
    # STAGE 3: data_sales_merchant (query_merchant)
    # ─────────────────────────────────────────────────

    def run_stage3(
        self,
        file_path: Path,
        stage1_buffer: pd.DataFrame,
        stage2_buffer: pd.DataFrame,
    ) -> pd.DataFrame:
        """
        Stage 3: Proses data_sales_merchant.sql (berisi query_merchant)
        - Normalisasi merchant_name dan merchant_owner_name
        - FK resolving ke Stage 1 dan Stage 2
        - Auto-kategorisasi merchant
        - Deteksi duplikat antar merchant
        """
        console.print(Rule("[bold magenta]🔵 STAGE 3 — data_sales_merchant.sql[/bold magenta]", style="magenta"))
        logger.info("=== STAGE 3 DIMULAI ===")

        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TimeElapsedColumn(),
            console=console,
        ) as progress:
            task = progress.add_task("[magenta]Membaca file SQL (17K+ record)...", total=8)

            # a) Baca file
            content = file_path.read_text(encoding="utf-8", errors="replace")
            progress.advance(task)

            # b) Parse INSERT statements
            progress.update(task, description="[magenta]Parsing 17.000+ record merchant...")
            df = parse_insert_statements(content, "query_merchant")
            if df.empty:
                console.print("[bold red]❌ Tidak ada data merchant yang berhasil diparse![/bold red]")
                raise ValueError("Tidak ada data di Stage 3")

            total_raw = len(df)
            logger.info(f"Stage 3: {total_raw} merchant diparse")
            progress.advance(task)

            # Identifikasi kolom-kolom penting
            id_col = self._find_id_column(df, ["merchant_id", "id"])
            type_col = self._find_id_column(df, ["business_type_id"])
            cat_col = self._find_id_column(df, ["business_category_id"])
            name_col = self._find_name_column(df, ["merchant_name", "merchant_leads_name"])
            owner_col = self._find_name_column(df, ["merchant_owner_name", "merchant_leads_owner_name"])

            if not id_col:
                id_col = df.columns[0]
            if not name_col:
                name_col = df.columns[7] if len(df.columns) > 7 else df.columns[-1]

            # c) String normalization
            progress.update(task, description="[magenta]Normalisasi nama merchant & pemilik...")
            normalized_count = 0

            original_names = df[name_col].copy() if name_col in df.columns else pd.Series()

            if name_col in df.columns:
                new_names = df[name_col].apply(
                    lambda x: self.normalize_string(str(x) if x else "", title_case=True)
                )
                # Hitung yang berubah
                for idx in df.index:
                    orig = str(df.at[idx, name_col]) if df.at[idx, name_col] else ""
                    cleaned = new_names.iloc[idx] if hasattr(new_names, 'iloc') else new_names[idx]
                    if orig != cleaned and orig.strip():
                        normalized_count += 1
                        self.cleaning_log.append({
                            "stage": "Stage 3",
                            "record_id": df.at[idx, id_col] if id_col in df.columns else idx,
                            "field_name": name_col,
                            "nilai_lama": orig,
                            "nilai_baru": cleaned,
                            "alasan": "Normalisasi Title Case + whitespace",
                        })
                df[name_col] = new_names

            if owner_col and owner_col in df.columns:
                df[owner_col] = df[owner_col].apply(
                    lambda x: self.normalize_string(str(x) if x else "", title_case=True)
                )
            progress.advance(task)

            # d) FK Resolving — Stage 1
            progress.update(task, description="[magenta]FK resolving → Stage 1 (business_type)...")
            fk1_count = 0
            if type_col and type_col in df.columns and stage1_buffer is not None:
                # Buat mapping: old_id → canonical_id dari Stage 1
                type_id_col_s1 = self._find_id_column(stage1_buffer, ["business_type_id"])
                if type_id_col_s1 and "canonical_id" in stage1_buffer.columns:
                    mapping_s1 = dict(zip(
                        stage1_buffer[type_id_col_s1].astype(str),
                        stage1_buffer["canonical_id"].astype(str)
                    ))
                    df["business_type_id_new"] = df[type_col].apply(
                        lambda x: mapping_s1.get(str(x), x)
                    )
                    fk1_count = (df["business_type_id_new"].astype(str) != df[type_col].astype(str)).sum()
                else:
                    df["business_type_id_new"] = df[type_col]
            else:
                if type_col and type_col in df.columns:
                    df["business_type_id_new"] = df[type_col]
                else:
                    df["business_type_id_new"] = None
            progress.advance(task)

            # e) FK Resolving — Stage 2
            progress.update(task, description="[magenta]FK resolving → Stage 2 (business_category)...")
            fk2_count = 0
            if cat_col and cat_col in df.columns and stage2_buffer is not None:
                cat_id_col_s2 = self._find_id_column(stage2_buffer, ["business_category_id"])
                if cat_id_col_s2 and "canonical_id" in stage2_buffer.columns:
                    mapping_s2 = dict(zip(
                        stage2_buffer[cat_id_col_s2].astype(str),
                        stage2_buffer["canonical_id"].astype(str)
                    ))
                    df["business_category_id_new"] = df[cat_col].apply(
                        lambda x: mapping_s2.get(str(x), x)
                    )
                    fk2_count = (df["business_category_id_new"].astype(str) != df[cat_col].astype(str)).sum()
                else:
                    df["business_category_id_new"] = df[cat_col]
            else:
                if cat_col and cat_col in df.columns:
                    df["business_category_id_new"] = df[cat_col]
                else:
                    df["business_category_id_new"] = None
            progress.advance(task)

            # f) Auto-kategorisasi merchant
            progress.update(task, description="[magenta]Auto-kategorisasi merchant...")
            console.print("  [dim]Mengkategorikan merchant, harap tunggu...[/dim]")

            categories = []
            batch_size = 500
            total_batches = (total_raw + batch_size - 1) // batch_size

            for batch_num in tqdm(range(total_batches), desc="  Kategorisasi", unit="batch",
                                  ncols=60, leave=False):
                start = batch_num * batch_size
                end = min(start + batch_size, total_raw)
                batch = df[name_col].iloc[start:end] if name_col in df.columns else pd.Series([""] * (end - start))
                batch_cats = [self.kategorize_merchant(str(n)) for n in batch]
                categories.extend(batch_cats)

            df["merchant_category_auto"] = categories
            progress.advance(task)

            # g) Deteksi duplikat merchant_name
            progress.update(task, description="[magenta]Deteksi duplikat merchant...")
            if name_col in df.columns:
                name_counts = df[name_col].str.strip().str.lower().value_counts()
                df["is_duplicate_flag"] = df[name_col].str.strip().str.lower().map(
                    lambda x: name_counts.get(x, 1) > 1
                )
                # linked_merchant_id: ID pertama dari setiap nama duplikat
                first_occurrence = {}
                linked_ids = []
                if id_col in df.columns:
                    for _, row in df.iterrows():
                        norm_name = str(row[name_col]).strip().lower()
                        if norm_name not in first_occurrence:
                            first_occurrence[norm_name] = row[id_col]
                            linked_ids.append(None)
                        else:
                            linked_ids.append(first_occurrence[norm_name])
                    df["linked_merchant_id"] = linked_ids
                else:
                    df["linked_merchant_id"] = None
            else:
                df["is_duplicate_flag"] = False
                df["linked_merchant_id"] = None

            n_dup_merchants = df["is_duplicate_flag"].sum() if "is_duplicate_flag" in df.columns else 0
            progress.advance(task)

        # Hitung distribusi kategori
        cat_distribution = {}
        if "merchant_category_auto" in df.columns:
            cat_dist = df["merchant_category_auto"].value_counts()
            for cat, count in cat_dist.items():
                cat_distribution[cat] = {
                    "count": int(count),
                    "pct": round(count / total_raw * 100, 2)
                }

        self.stats["stage3"] = {
            "total_record": total_raw,
            "normalized": int(normalized_count),
            "fk_resolved_type": int(fk1_count),
            "fk_resolved_category": int(fk2_count),
            "categorized": total_raw,
            "duplicate_merchants": int(n_dup_merchants),
            "category_distribution": cat_distribution,
            "file": str(file_path),
        }
        self._print_stage_summary(3, self.stats["stage3"])

        self.stage3_buffer = df
        logger.info(f"Stage 3 selesai. {total_raw} merchant diproses.")
        return df

    # ─────────────────────────────────────────────────
    # HELPER METHODS
    # ─────────────────────────────────────────────────

    def _find_id_column(self, df: pd.DataFrame, candidates: list) -> Optional[str]:
        """Temukan kolom ID yang cocok dari daftar kandidat."""
        for c in candidates:
            if c in df.columns:
                return c
        # Cari dengan partial match
        for c in candidates:
            for col in df.columns:
                if c.lower() in col.lower():
                    return col
        return None

    def _find_name_column(self, df: pd.DataFrame, candidates: list) -> Optional[str]:
        """Temukan kolom name yang cocok dari daftar kandidat."""
        for c in candidates:
            if c in df.columns:
                return c
        for c in candidates:
            for col in df.columns:
                if "name" in col.lower():
                    return col
        return None

    def _print_stage_summary(self, stage_num: int, stats: dict):
        """Tampilkan tabel ringkasan untuk setiap stage."""
        table = Table(
            title=f"[bold]📊 Ringkasan Stage {stage_num}[/bold]",
            border_style="cyan" if stage_num == 1 else ("blue" if stage_num == 2 else "magenta"),
            show_header=True,
            header_style="bold white on dark_blue",
        )
        table.add_column("Metrik", style="bold cyan", min_width=30)
        table.add_column("Nilai", style="bold yellow", justify="right", min_width=15)

        if stage_num == 1:
            table.add_row("Total entri dibaca", str(stats.get("total_record", 0)))
            table.add_row("Duplikat exact ditemukan", str(stats.get("exact_duplicates", 0)))
            table.add_row("Duplikat fuzzy ditemukan", str(stats.get("fuzzy_duplicates", 0)))
            table.add_row("Total canonical ID unik", str(stats.get("canonical_unique", 0)))
        elif stage_num == 2:
            table.add_row("Total entri dibaca", f"{stats.get('total_record', 0)} (~423 entri)")
            table.add_row("Duplikat exact ditemukan", str(stats.get("exact_duplicates", 0)))
            table.add_row("Duplikat fuzzy ditemukan", str(stats.get("fuzzy_duplicates", 0)))
            table.add_row("Canonical ID unik", str(stats.get("canonical_unique", 0)))
            table.add_row("Cross-link ke Stage 1", f"{stats.get('cross_links', 0)} relasi ditemukan")
        elif stage_num == 3:
            table.add_row("Total merchant dibaca", f"{stats.get('total_record', 0):,} (17K+)")
            table.add_row("Record dinormalisasi", str(stats.get("normalized", 0)))
            table.add_row("FK di-resolve ke Stage 1", str(stats.get("fk_resolved_type", 0)))
            table.add_row("FK di-resolve ke Stage 2", str(stats.get("fk_resolved_category", 0)))
            table.add_row("Merchant dikategorikan", str(stats.get("categorized", 0)))
            table.add_row("Merchant duplikat flag", str(stats.get("duplicate_merchants", 0)))

            cat_dist = stats.get("category_distribution", {})
            if cat_dist:
                table.add_section()
                table.add_row("[bold]Distribusi Kategori[/bold]", "")
                for cat, info in cat_dist.items():
                    table.add_row(
                        f"  {cat}",
                        f"{info['count']:,} ({info['pct']:.2f}%)"
                    )

        console.print(table)
        print()


# ─────────────────────────────────────────────────────
# KELAS: OutputGenerator
# ─────────────────────────────────────────────────────

class OutputGenerator:
    """Kelas untuk generate output SQL dan Excel dari hasil cleaning."""

    def __init__(self, cleaner: DataCleaner):
        self.cleaner = cleaner

    # ─────────────────────────────────────────────────
    # OUTPUT SQL
    # ─────────────────────────────────────────────────

    def generate_sql_output(self, output_dir: Path):
        """Generate 3 file SQL bersih dengan ALTER TABLE dan UPDATE statements."""
        output_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        console.print(Rule("[bold green]💾 GENERATE OUTPUT SQL[/bold green]", style="green"))

        # ── SQL 1: cleaned_core_business_type.sql ──
        file1 = output_dir / "cleaned_core_business_type.sql"
        self._write_sql_business_type(file1, ts)
        console.print(f"  [green]✅ {file1}[/green]")

        # ── SQL 2: cleaned_core_business_category.sql ──
        file2 = output_dir / "cleaned_core_business_category.sql"
        self._write_sql_business_category(file2, ts)
        console.print(f"  [green]✅ {file2}[/green]")

        # ── SQL 3: cleaned_data_sales_merchant.sql ──
        file3 = output_dir / "cleaned_data_sales_merchant.sql"
        self._write_sql_merchant(file3, ts)
        console.print(f"  [green]✅ {file3}[/green]")

        return [file1, file2, file3]

    def _sql_header(self, stage: str, table: str, records: int, source: str, ts: str) -> str:
        return f"""-- ============================================================
-- SQL DATA CLEANING SYSTEM — MERCHANT DATABASE
-- ============================================================
-- Tanggal    : {ts}
-- Stage      : {stage}
-- Tabel      : {table}
-- Jumlah     : {records:,} record
-- File Asli  : {source}
-- ============================================================
--
-- URUTAN EKSEKUSI YANG DISARANKAN:
--   1. Jalankan cleaned_core_business_type.sql   (Stage 1)
--   2. Jalankan cleaned_core_business_category.sql (Stage 2)
--   3. Jalankan cleaned_data_sales_merchant.sql  (Stage 3)
--
-- CATATAN: Semua perubahan menggunakan kolom BARU.
--          Kolom dan data asli tidak dihapus/diubah.
-- ============================================================

SET NAMES utf8mb4;
SET FOREIGN_KEY_CHECKS = 0;

BEGIN;

"""

    def _sql_footer(self, summary: dict) -> str:
        lines = ["\nCOMMIT;\n\nSET FOREIGN_KEY_CHECKS = 1;\n\n"]
        lines.append("-- ============================================================\n")
        lines.append("-- RINGKASAN PERUBAHAN:\n")
        for k, v in summary.items():
            lines.append(f"--   {k:<35}: {v}\n")
        lines.append("-- ============================================================\n")
        return "".join(lines)

    def _write_sql_business_type(self, file_path: Path, ts: str):
        """Tulis SQL untuk business_type yang sudah dibersihkan."""
        df = self.cleaner.stage1_buffer
        if df is None or df.empty:
            file_path.write_text("-- Tidak ada data Stage 1\n", encoding="utf-8")
            return

        stats = self.cleaner.stats["stage1"]
        lines = [self._sql_header("Stage 1", "core_business_type",
                                  stats.get("total_record", 0),
                                  stats.get("file", "core_business_type.sql"), ts)]

        id_col = self.cleaner._find_id_column(df, ["business_type_id"]) or df.columns[0]

        # CREATE tabel cleaning buffer
        lines.append("-- Tambah kolom baru ke tabel existing\n")
        lines.append("ALTER TABLE `core_business_type`\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `business_type_id_canonical` INT DEFAULT NULL\n")
        lines.append("    COMMENT 'Canonical ID setelah deduplication',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `cleaning_note_type` VARCHAR(500) DEFAULT NULL\n")
        lines.append("    COMMENT 'Catatan hasil cleaning Stage 1';\n\n")

        # UPDATE statements
        lines.append("-- UPDATE nilai kolom baru berdasarkan hasil cleaning\n")
        for _, row in df.iterrows():
            old_id = row.get(id_col, "NULL")
            new_id = row.get("business_type_id_new", row.get("canonical_id", old_id))
            note = str(row.get("cleaning_note_type", "")).replace("'", "\\'")[:490]
            old_id_sql = "NULL" if pd.isna(old_id) else int(old_id)
            new_id_sql = "NULL" if pd.isna(new_id) else int(new_id)
            lines.append(
                f"UPDATE `core_business_type` "
                f"SET `business_type_id_canonical` = {new_id_sql}, "
                f"`cleaning_note_type` = '{note}' "
                f"WHERE `business_type_id` = {old_id_sql};\n"
            )

        summary = {
            "Total record diproses": stats.get("total_record", 0),
            "Duplikat exact ditemukan": stats.get("exact_duplicates", 0),
            "Duplikat fuzzy ditemukan": stats.get("fuzzy_duplicates", 0),
            "Canonical ID unik": stats.get("canonical_unique", 0),
        }
        lines.append(self._sql_footer(summary))
        file_path.write_text("".join(lines), encoding="utf-8")

    def _write_sql_business_category(self, file_path: Path, ts: str):
        """Tulis SQL untuk business_category yang sudah dibersihkan."""
        df = self.cleaner.stage2_buffer
        if df is None or df.empty:
            file_path.write_text("-- Tidak ada data Stage 2\n", encoding="utf-8")
            return

        stats = self.cleaner.stats["stage2"]
        lines = [self._sql_header("Stage 2", "core_business_category",
                                  stats.get("total_record", 0),
                                  stats.get("file", "core_business_category.sql"), ts)]

        id_col = self.cleaner._find_id_column(df, ["business_category_id"]) or df.columns[0]

        lines.append("-- Tambah kolom baru ke tabel existing\n")
        lines.append("ALTER TABLE `core_business_category`\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `business_category_id_canonical` INT DEFAULT NULL\n")
        lines.append("    COMMENT 'Canonical ID setelah deduplication',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `linked_type_id` INT DEFAULT NULL\n")
        lines.append("    COMMENT 'Referensi ke business_type canonical (Stage 1)',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `cleaning_note_category` VARCHAR(500) DEFAULT NULL\n")
        lines.append("    COMMENT 'Catatan hasil cleaning Stage 2';\n\n")

        lines.append("-- UPDATE nilai kolom baru\n")
        for _, row in df.iterrows():
            old_id = row.get(id_col, "NULL")
            new_id = row.get("business_category_id_new", row.get("canonical_id", old_id))
            linked = row.get("linked_type_id", None)
            note = str(row.get("cleaning_note_category", "")).replace("'", "\\'")[:490]

            old_id_sql = "NULL" if pd.isna(old_id) else int(old_id)
            new_id_sql = "NULL" if pd.isna(new_id) else int(new_id)
            linked_sql = "NULL" if pd.isna(linked) or linked is None else int(linked)

            lines.append(
                f"UPDATE `core_business_category` "
                f"SET `business_category_id_canonical` = {new_id_sql}, "
                f"`linked_type_id` = {linked_sql}, "
                f"`cleaning_note_category` = '{note}' "
                f"WHERE `business_category_id` = {old_id_sql};\n"
            )

        summary = {
            "Total record diproses": stats.get("total_record", 0),
            "Duplikat exact": stats.get("exact_duplicates", 0),
            "Duplikat fuzzy": stats.get("fuzzy_duplicates", 0),
            "Canonical ID unik": stats.get("canonical_unique", 0),
            "Cross-link ke Stage 1": stats.get("cross_links", 0),
        }
        lines.append(self._sql_footer(summary))
        file_path.write_text("".join(lines), encoding="utf-8")

    def _write_sql_merchant(self, file_path: Path, ts: str):
        """Tulis SQL untuk merchant yang sudah dibersihkan."""
        df = self.cleaner.stage3_buffer
        if df is None or df.empty:
            file_path.write_text("-- Tidak ada data Stage 3\n", encoding="utf-8")
            return

        stats = self.cleaner.stats["stage3"]
        lines = [self._sql_header("Stage 3", "query_merchant / data_sales_merchant",
                                  stats.get("total_record", 0),
                                  stats.get("file", "data_sales_merchant.sql"), ts)]

        id_col = self.cleaner._find_id_column(df, ["merchant_id"]) or df.columns[0]
        name_col = self.cleaner._find_name_column(df, ["merchant_name"]) or "merchant_name"

        lines.append("-- Tambah kolom baru ke tabel query_merchant / data_sales_merchant\n")
        lines.append("-- (Sesuaikan nama tabel dengan database Anda)\n")
        lines.append("ALTER TABLE `query_merchant`\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `merchant_name_clean` VARCHAR(255) DEFAULT NULL\n")
        lines.append("    COMMENT 'Nama merchant setelah normalisasi Title Case',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `business_type_id_new` INT DEFAULT NULL\n")
        lines.append("    COMMENT 'Canonical business_type_id dari Stage 1',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `business_category_id_new` INT DEFAULT NULL\n")
        lines.append("    COMMENT 'Canonical business_category_id dari Stage 2',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `merchant_category_auto` VARCHAR(100) DEFAULT NULL\n")
        lines.append("    COMMENT 'Kategori otomatis berdasarkan nama merchant',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `is_duplicate_flag` TINYINT(1) DEFAULT 0\n")
        lines.append("    COMMENT 'Flag duplikat merchant (1=duplikat)',\n")
        lines.append("  ADD COLUMN IF NOT EXISTS `linked_merchant_id` BIGINT DEFAULT NULL\n")
        lines.append("    COMMENT 'ID merchant asli jika ini duplikat';\n\n")

        lines.append("-- UPDATE per-record (dibagi dalam batch)\n")
        batch_size = 500
        for batch_start in range(0, len(df), batch_size):
            batch = df.iloc[batch_start:batch_start + batch_size]
            for _, row in batch.iterrows():
                mid = row.get(id_col, "NULL")
                name_clean = str(row.get(name_col, "")).replace("'", "\\'")[:250]
                bt_new = row.get("business_type_id_new", "NULL")
                bc_new = row.get("business_category_id_new", "NULL")
                cat_auto = str(row.get("merchant_category_auto", "Lainnya")).replace("'", "\\'")
                is_dup = 1 if row.get("is_duplicate_flag", False) else 0
                linked = row.get("linked_merchant_id", None)

                mid_sql = "NULL" if pd.isna(mid) else int(mid)
                bt_sql = "NULL" if pd.isna(bt_new) else bt_new
                bc_sql = "NULL" if pd.isna(bc_new) else bc_new
                linked_sql = "NULL" if (linked is None or pd.isna(linked)) else int(linked)

                lines.append(
                    f"UPDATE `query_merchant` "
                    f"SET `merchant_name_clean` = '{name_clean}', "
                    f"`business_type_id_new` = {bt_sql}, "
                    f"`business_category_id_new` = {bc_sql}, "
                    f"`merchant_category_auto` = '{cat_auto}', "
                    f"`is_duplicate_flag` = {is_dup}, "
                    f"`linked_merchant_id` = {linked_sql} "
                    f"WHERE `merchant_id` = {mid_sql};\n"
                )

        cat_dist = stats.get("category_distribution", {})
        summary = {
            "Total merchant diproses": f"{stats.get('total_record', 0):,}",
            "Record dinormalisasi": stats.get("normalized", 0),
            "FK resolve ke Stage 1": stats.get("fk_resolved_type", 0),
            "FK resolve ke Stage 2": stats.get("fk_resolved_category", 0),
        }
        for cat, info in cat_dist.items():
            summary[f"  Kategori {cat}"] = f"{info['count']:,} ({info['pct']:.2f}%)"

        lines.append(self._sql_footer(summary))
        file_path.write_text("".join(lines), encoding="utf-8")
        logger.info(f"SQL Stage 3 ditulis: {file_path}")

    # ─────────────────────────────────────────────────
    # OUTPUT EXCEL
    # ─────────────────────────────────────────────────

    def generate_excel_output(self, output_dir: Path) -> Path:
        """Generate file Excel dengan 5 sheet."""
        if not OPENPYXL_AVAILABLE:
            console.print("[bold red]❌ openpyxl tidak tersedia! Output Excel tidak dapat dibuat.[/bold red]")
            return None

        output_dir.mkdir(parents=True, exist_ok=True)
        excel_path = output_dir / "hasil_cleaning_merchant.xlsx"

        console.print(Rule("[bold green]📊 GENERATE OUTPUT EXCEL[/bold green]", style="green"))

        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        wb = Workbook()

        # Definisi warna header
        HEADER_FILLS = {
            "merchant": PatternFill("solid", fgColor="1E3A5F"),
            "type": PatternFill("solid", fgColor="1A5276"),
            "category": PatternFill("solid", fgColor="117A65"),
            "summary": PatternFill("solid", fgColor="6E2F9E"),
            "log": PatternFill("solid", fgColor="784212"),
        }
        HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
        ALT_FILL = PatternFill("solid", fgColor="EBF5FB")
        CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
        LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

        def style_header_row(ws, fill, row=1):
            for cell in ws[row]:
                cell.font = HEADER_FONT
                cell.fill = fill
                cell.alignment = CENTER

        def auto_column_width(ws, max_width=50):
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    try:
                        if cell.value:
                            max_len = max(max_len, len(str(cell.value)))
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max_len + 4, max_width)

        # ── Sheet 1: Data Merchant Cleaned ──
        with console.status("[green]Menulis Sheet 1: Data Merchant...[/green]"):
            ws1 = wb.active
            ws1.title = "Data Merchant Cleaned"
            df3 = self.cleaner.stage3_buffer
            if df3 is not None and not df3.empty:
                headers = list(df3.columns)
                ws1.append(headers)
                style_header_row(ws1, HEADER_FILLS["merchant"])

                for i, (_, row) in enumerate(df3.iterrows()):
                    ws1.append([str(v) if v is not None else "" for v in row])
                    if i % 2 == 0:
                        for cell in ws1[ws1.max_row]:
                            cell.fill = ALT_FILL
                    if i % 2000 == 0 and i > 0:
                        console.print(f"  [dim]Sheet 1: {i:,}/{len(df3):,} baris...[/dim]")

                ws1.freeze_panes = "A2"
                ws1.auto_filter.ref = ws1.dimensions
                auto_column_width(ws1)
        console.print(f"  [green]✅ Sheet 1: Data Merchant Cleaned ({len(df3):,} baris)[/green]")

        # ── Sheet 2: Business Type Cleaned ──
        with console.status("[green]Menulis Sheet 2: Business Type...[/green]"):
            ws2 = wb.create_sheet("Business Type Cleaned")
            df1 = self.cleaner.stage1_buffer
            if df1 is not None and not df1.empty:
                ws2.append(list(df1.columns))
                style_header_row(ws2, HEADER_FILLS["type"])
                for i, (_, row) in enumerate(df1.iterrows()):
                    ws2.append([str(v) if v is not None else "" for v in row])
                    if i % 2 == 0:
                        for cell in ws2[ws2.max_row]:
                            cell.fill = ALT_FILL
                ws2.freeze_panes = "A2"
                ws2.auto_filter.ref = ws2.dimensions
                auto_column_width(ws2)
        console.print(f"  [green]✅ Sheet 2: Business Type Cleaned ({len(df1):,} baris)[/green]")

        # ── Sheet 3: Business Category Cleaned ──
        with console.status("[green]Menulis Sheet 3: Business Category...[/green]"):
            ws3 = wb.create_sheet("Business Category Cleaned")
            df2 = self.cleaner.stage2_buffer
            if df2 is not None and not df2.empty:
                ws3.append(list(df2.columns))
                style_header_row(ws3, HEADER_FILLS["category"])
                for i, (_, row) in enumerate(df2.iterrows()):
                    ws3.append([str(v) if v is not None else "" for v in row])
                    if i % 2 == 0:
                        for cell in ws3[ws3.max_row]:
                            cell.fill = ALT_FILL
                ws3.freeze_panes = "A2"
                ws3.auto_filter.ref = ws3.dimensions
                auto_column_width(ws3)
        console.print(f"  [green]✅ Sheet 3: Business Category Cleaned ({len(df2):,} baris)[/green]")

        # ── Sheet 4: Ringkasan & Statistik ──
        with console.status("[green]Menulis Sheet 4: Ringkasan Statistik...[/green]"):
            ws4 = wb.create_sheet("Ringkasan & Statistik")
            ws4.append(["RINGKASAN DATA CLEANING — MERCHANT DATABASE"])
            ws4["A1"].font = Font(bold=True, size=14, color="1E3A5F")
            ws4.append([])

            # Statistik per stage
            ws4.append(["STAGE 1 — core_business_type"])
            ws4[f"A{ws4.max_row}"].font = Font(bold=True, size=12)
            s1 = self.cleaner.stats["stage1"]
            ws4.append(["Total record", s1.get("total_record", 0)])
            ws4.append(["Duplikat exact", s1.get("exact_duplicates", 0)])
            ws4.append(["Duplikat fuzzy", s1.get("fuzzy_duplicates", 0)])
            ws4.append(["Canonical ID unik", s1.get("canonical_unique", 0)])
            ws4.append([])

            ws4.append(["STAGE 2 — core_business_category"])
            ws4[f"A{ws4.max_row}"].font = Font(bold=True, size=12)
            s2 = self.cleaner.stats["stage2"]
            ws4.append(["Total record", s2.get("total_record", 0)])
            ws4.append(["Duplikat exact", s2.get("exact_duplicates", 0)])
            ws4.append(["Duplikat fuzzy", s2.get("fuzzy_duplicates", 0)])
            ws4.append(["Cross-link ke Stage 1", s2.get("cross_links", 0)])
            ws4.append([])

            ws4.append(["STAGE 3 — data_sales_merchant"])
            ws4[f"A{ws4.max_row}"].font = Font(bold=True, size=12)
            s3 = self.cleaner.stats["stage3"]
            ws4.append(["Total merchant", s3.get("total_record", 0)])
            ws4.append(["Record dinormalisasi", s3.get("normalized", 0)])
            ws4.append(["FK resolve Stage 1", s3.get("fk_resolved_type", 0)])
            ws4.append(["FK resolve Stage 2", s3.get("fk_resolved_category", 0)])
            ws4.append([])

            # Distribusi kategori
            ws4.append(["DISTRIBUSI KATEGORI MERCHANT"])
            ws4[f"A{ws4.max_row}"].font = Font(bold=True, size=12)
            ws4.append(["Kategori", "Jumlah Merchant", "Persentase"])
            header_row = ws4.max_row
            for cell in ws4[header_row]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = HEADER_FILLS["summary"]

            cat_dist = s3.get("category_distribution", {})
            for cat, info in cat_dist.items():
                ws4.append([cat, info["count"], f"{info['pct']:.2f}%"])
            ws4.append([])

            # Top 10 merchant
            ws4.append(["TOP 10 MERCHANT (NAMA TERBANYAK)"])
            ws4[f"A{ws4.max_row}"].font = Font(bold=True, size=12)
            ws4.append(["Nama Merchant", "Jumlah"])
            top_row = ws4.max_row
            for cell in ws4[top_row]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = HEADER_FILLS["summary"]

            df3 = self.cleaner.stage3_buffer
            if df3 is not None:
                name_col = self.cleaner._find_name_column(df3, ["merchant_name"])
                if name_col and name_col in df3.columns:
                    top10 = df3[name_col].value_counts().head(10)
                    for name, count in top10.items():
                        ws4.append([name, int(count)])

            auto_column_width(ws4, max_width=60)
        console.print("  [green]✅ Sheet 4: Ringkasan & Statistik[/green]")

        # ── Sheet 5: Cleaning Log ──
        with console.status("[green]Menulis Sheet 5: Cleaning Log...[/green]"):
            ws5 = wb.create_sheet("Cleaning Log")
            log_headers = ["stage", "record_id", "field_name", "nilai_lama", "nilai_baru", "alasan"]
            ws5.append(log_headers)
            style_header_row(ws5, HEADER_FILLS["log"])

            log_data = self.cleaner.cleaning_log
            for i, entry in enumerate(log_data):
                ws5.append([
                    entry.get("stage", ""),
                    str(entry.get("record_id", "")),
                    entry.get("field_name", ""),
                    str(entry.get("nilai_lama", "")),
                    str(entry.get("nilai_baru", "")),
                    entry.get("alasan", ""),
                ])
                if i % 2 == 0:
                    for cell in ws5[ws5.max_row]:
                        cell.fill = ALT_FILL

            ws5.freeze_panes = "A2"
            ws5.auto_filter.ref = ws5.dimensions
            auto_column_width(ws5)
        console.print(f"  [green]✅ Sheet 5: Cleaning Log ({len(log_data):,} entri)[/green]")

        # Simpan workbook
        with console.status("[green]Menyimpan file Excel...[/green]"):
            wb.save(excel_path)

        console.print(f"\n  [bold green]📊 File Excel tersimpan: {excel_path.resolve()}[/bold green]")
        logger.info(f"Excel tersimpan: {excel_path.resolve()}")
        return excel_path


# ─────────────────────────────────────────────────────
# KELAS: ReportGenerator
# ─────────────────────────────────────────────────────

class ReportGenerator:
    """Kelas untuk generate laporan akhir di terminal dan ke file log."""

    def __init__(self, cleaner: DataCleaner):
        self.cleaner = cleaner

    def print_final_report(self, output_paths: list):
        """Tampilkan laporan final lengkap di terminal dan simpan ke file."""
        s1 = self.cleaner.stats.get("stage1", {})
        s2 = self.cleaner.stats.get("stage2", {})
        s3 = self.cleaner.stats.get("stage3", {})
        cat_dist = s3.get("category_distribution", {})

        # Buat teks laporan
        divider = "╠" + "═" * 58 + "╣"
        top = "╔" + "═" * 58 + "╗"
        bottom = "╚" + "═" * 58 + "╝"

        def row(left, right="", width=58):
            content = f" {left}"
            if right:
                content = f" {left:<38}{right:>18}"
            padding = width - len(content)
            return f"║{content}{' ' * max(0, padding)}║"

        lines = [
            "",
            top,
            row("     LAPORAN FINAL DATA CLEANING — MERCHANT DB"),
            divider,
            row("STAGE 1 — core_business_type.sql"),
            row("  Total record dibaca", str(s1.get("total_record", 0))),
            row("  Duplikat exact ditemukan", str(s1.get("exact_duplicates", 0))),
            row("  Duplikat fuzzy ditemukan", str(s1.get("fuzzy_duplicates", 0))),
            row("  Canonical ID unik", str(s1.get("canonical_unique", 0))),
            divider,
            row("STAGE 2 — core_business_category.sql"),
            row(f"  Total record dibaca", f"{s2.get('total_record', 0)} (~423 entri)"),
            row("  Duplikat exact ditemukan", str(s2.get("exact_duplicates", 0))),
            row("  Duplikat fuzzy ditemukan", str(s2.get("fuzzy_duplicates", 0))),
            row("  Cross-link ke Stage 1", f"{s2.get('cross_links', 0)} relasi"),
            divider,
            row("STAGE 3 — data_sales_merchant.sql"),
            row(f"  Total record dibaca", f"{s3.get('total_record', 0):,}"),
            row("  Record dinormalisasi", str(s3.get("normalized", 0))),
            row("  FK di-resolve ke Stage 1", str(s3.get("fk_resolved_type", 0))),
            row("  FK di-resolve ke Stage 2", str(s3.get("fk_resolved_category", 0))),
            row("  Merchant dikategorikan", str(s3.get("categorized", 0))),
            divider,
            row("DISTRIBUSI KATEGORI MERCHANT"),
        ]

        kategori_list = [
            "Makanan & Minuman", "Jasa", "Pertanian",
            "Peternakan", "Kerajinan & Retail", "Lainnya"
        ]
        total_merchants = s3.get("total_record", 1) or 1
        for cat in kategori_list:
            info = cat_dist.get(cat, {"count": 0, "pct": 0.0})
            lines.append(row(
                f"  {cat}",
                f"{info['count']:,} ({info['pct']:.2f}%)"
            ))

        lines += [
            divider,
            row("OUTPUT FILES"),
        ]
        for path in output_paths:
            if path:
                path = Path(path)
                icon = "📁" if path.is_dir() else "📄"
                lines.append(row(f"  {icon} {path.name}"))
        lines += [
            row("  ✅ Status", "SELESAI — Data siap digunakan"),
            bottom,
            "",
        ]

        report_text = "\n".join(lines)

        # Tampilkan di terminal dengan warna
        print()
        for line in lines:
            if line.startswith("╔") or line.startswith("╚"):
                print(Fore.CYAN + line + Style.RESET_ALL)
            elif line.startswith("╠"):
                print(Fore.BLUE + line + Style.RESET_ALL)
            elif "STAGE" in line and "╠" not in line:
                print(Fore.CYAN + line + Style.RESET_ALL)
            elif "DISTRIBUSI" in line or "OUTPUT" in line:
                print(Fore.MAGENTA + line + Style.RESET_ALL)
            elif "✅" in line:
                print(Fore.GREEN + line + Style.RESET_ALL)
            elif "📄" in line or "📁" in line:
                print(Fore.YELLOW + line + Style.RESET_ALL)
            else:
                print(Fore.WHITE + line + Style.RESET_ALL)

        # Simpan laporan ke file log
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        report_path = Path("logs") / f"laporan_{ts}.txt"
        report_path.parent.mkdir(exist_ok=True)
        report_path.write_text(report_text, encoding="utf-8")
        print(Fore.CYAN + f"\n📋 Laporan tersimpan di: {report_path.resolve()}" + Style.RESET_ALL)
        logger.info(f"Laporan final tersimpan: {report_path.resolve()}")


# ─────────────────────────────────────────────────────
# FUNGSI UTAMA
# ─────────────────────────────────────────────────────

def run_categorization_mode(cleaner: DataCleaner):
    """
    Mode 2: Pengkategorian Cleaning
    Minta merchant_name dari user dan tampilkan kategorinya.
    """
    console.print(Panel(
        "[bold white]MODE PENGKATEGORIAN MERCHANT[/bold white]\n\n"
        "Masukkan nama merchant untuk mendapatkan kategorinya.\n"
        "[dim]Ketik 'exit' atau 'q' untuk keluar.[/dim]",
        border_style="cyan",
        title="[bold cyan]🏷️  MODE 2: KATEGORISASI[/bold cyan]",
        padding=(1, 4),
    ))

    table = Table(
        title="Daftar Kategori yang Tersedia",
        border_style="blue",
        show_header=True,
        header_style="bold white on dark_blue",
    )
    table.add_column("No", style="cyan", width=4)
    table.add_column("Kategori", style="bold white")
    table.add_column("Contoh Keyword", style="dim")

    kategoris = [
        ("1", "Makanan & Minuman", "warung, makan, bakso, kopi, nasi, ayam"),
        ("2", "Jasa", "salon, bengkel, laundry, service, foto"),
        ("3", "Pertanian", "tani, sawah, kebun, pupuk, bibit"),
        ("4", "Peternakan", "ternak, ayam potong, sapi, ikan lele"),
        ("5", "Kerajinan & Retail", "toko, batik, souvenir, fashion, grosir"),
        ("6", "Lainnya", "(tidak cocok dengan kategori di atas)"),
    ]
    for no, cat, keywords in kategoris:
        table.add_row(no, cat, keywords)
    console.print(table)
    print()

    hasil = []
    while True:
        nama = console.input(
            "[bold yellow]Masukkan nama merchant[/bold yellow] [dim](atau 'exit'/'batch' untuk input CSV)[/dim]: "
        ).strip()

        if nama.lower() in ("exit", "q", "quit"):
            break
        elif nama.lower() == "batch":
            # Mode batch: input dari CSV/text
            csv_path = console.input(
                "[yellow]Path file teks/CSV (satu nama per baris): [/yellow]"
            ).strip()
            try:
                csv_file = Path(csv_path)
                names = csv_file.read_text(encoding="utf-8").strip().split("\n")
                console.print(f"\n[bold]Mengkategorikan {len(names)} merchant...[/bold]")
                batch_table = Table(border_style="cyan", show_header=True,
                                    header_style="bold white on dark_blue")
                batch_table.add_column("Nama Merchant", style="white")
                batch_table.add_column("Kategori", style="bold yellow")
                for n in names:
                    n = n.strip()
                    if n:
                        cat = cleaner.kategorize_merchant(n)
                        batch_table.add_row(n, cat)
                        hasil.append({"merchant_name": n, "kategori": cat})
                console.print(batch_table)
            except Exception as e:
                console.print(f"[red]❌ Error: {e}[/red]")
        elif nama:
            kategori = cleaner.kategorize_merchant(nama)
            hasil.append({"merchant_name": nama, "kategori": kategori})
            color_map = {
                "Makanan & Minuman": "green",
                "Jasa": "blue",
                "Pertanian": "yellow",
                "Peternakan": "cyan",
                "Kerajinan & Retail": "magenta",
                "Lainnya": "dim",
            }
            color = color_map.get(kategori, "white")
            console.print(
                f"  [white]{nama}[/white]  →  [{color}][bold]{kategori}[/bold][/{color}]"
            )

    if hasil:
        console.print(f"\n[bold]Total dikategorikan: {len(hasil)} merchant[/bold]")
        save = console.input("[yellow]Simpan hasil ke CSV? (y/n): [/yellow]").strip().lower()
        if save == "y":
            out_path = Path("hasil_kategorisasi.csv")
            pd.DataFrame(hasil).to_csv(out_path, index=False, encoding="utf-8-sig")
            console.print(f"[green]✅ Tersimpan: {out_path.resolve()}[/green]")


def main():
    """Fungsi utama — entry point script."""
    try:
        # Tampilkan banner
        show_banner()

        # Menu utama
        mode = main_menu()
        print()

        # Inisialisasi cleaner
        cleaner = DataCleaner()

        if mode == 2:
            # Mode kategorisasi saja
            run_categorization_mode(cleaner)
            return

        # Mode 1: Data Cleaning Pipeline
        # Input file SQL
        file_paths = input_sql_files()
        print()

        # Pilih format output
        output_format = output_format_menu()
        print()

        # Backup file asli
        console.print("[dim]🗂️  Membuat backup file asli...[/dim]")
        backup_files(file_paths)
        print()

        # ── Jalankan Pipeline ──
        console.print(Panel(
            "[bold white]MEMULAI PIPELINE DATA CLEANING[/bold white]\n"
            "[dim]Filter air bertahap: Data kotor masuk → Data bersih keluar[/dim]",
            border_style="cyan",
            title="[bold cyan]🔄 PIPELINE AKTIF[/bold cyan]",
            padding=(0, 4),
        ))
        print()

        # Stage 1
        try:
            df1 = cleaner.run_stage1(file_paths[0])
        except Exception as e:
            console.print(f"[bold red]❌ Stage 1 gagal: {e}[/bold red]")
            logger.error(f"Stage 1 error: {e}", exc_info=True)
            raise

        # Stage 2
        try:
            df2 = cleaner.run_stage2(file_paths[1], df1)
        except Exception as e:
            console.print(f"[bold red]❌ Stage 2 gagal: {e}[/bold red]")
            logger.error(f"Stage 2 error: {e}", exc_info=True)
            raise

        # Stage 3
        try:
            df3 = cleaner.run_stage3(file_paths[2], df1, df2)
        except Exception as e:
            console.print(f"[bold red]❌ Stage 3 gagal: {e}[/bold red]")
            logger.error(f"Stage 3 error: {e}", exc_info=True)
            raise

        # Generate output
        output_gen = OutputGenerator(cleaner)
        output_paths = []

        if output_format == 1:
            # Output SQL
            sql_dir = Path("sql")
            sql_files = output_gen.generate_sql_output(sql_dir)
            output_paths.extend(sql_files)
            output_paths.append(sql_dir)
        else:
            # Output Excel
            data_clean_dir = Path("data cleaning")
            excel_file = output_gen.generate_excel_output(data_clean_dir)
            if excel_file:
                output_paths.append(excel_file)
            output_paths.append(data_clean_dir)

        # Laporan final
        print()
        report_gen = ReportGenerator(cleaner)
        report_gen.print_final_report(output_paths)

        logger.info("Pipeline selesai dengan sukses.")

    except KeyboardInterrupt:
        print()
        console.print("[bold yellow]⚠️  Pipeline dihentikan oleh user (Ctrl+C)[/bold yellow]")
        logger.warning("Pipeline dihentikan oleh user")
        sys.exit(0)
    except Exception as e:
        console.print(f"\n[bold red]💥 ERROR FATAL: {e}[/bold red]")
        logger.error(f"Fatal error: {e}", exc_info=True)
        console.print(f"[dim]Detail error tersimpan di: {ERROR_FILE}[/dim]")
        sys.exit(1)


# ─────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────

if __name__ == "__main__":
    main()