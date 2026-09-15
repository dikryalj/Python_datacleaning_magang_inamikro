"""
╔══════════════════════════════════════════════════════════════════╗
║          SQL Business Data Cleaner  ·  V4.0                     ║
║          UMKM Data Quality Engine  ·  by Data Team              ║
╚══════════════════════════════════════════════════════════════════╝

PENGGUNAAN:
  python sql_merchant_cleaner.py

Ikuti prompt interaktif — masuk file SQL lalu pilih operasi.
"""

import sys
import os
import re
import time
import threading
import unicodedata
import pandas as pd
from datetime import datetime

# ── Enable Virtual Terminal (ANSI) di Windows CMD/PowerShell ──────────────────
if sys.platform == "win32":
    import ctypes
    kernel32 = ctypes.windll.kernel32
    # ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
    kernel32.SetConsoleMode(kernel32.GetStdHandle(-11), 7)

# ── Fix encoding Windows CMD ───────────────────────────────────────────────────
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass


# ==============================================================================
# ANSI COLORS  (selalu aktif — Windows VT sudah diaktifkan di atas)
# ==============================================================================

def _ansi(code: str, text: str) -> str:
    """Wrap teks dengan kode ANSI."""
    return f"\033[{code}m{text}\033[0m"

# ── Base colors ────────────────────────────────────────────────────────────────
def clr_title(t):    return _ansi("1;96", t)      # Bold Cyan
def clr_ok(t):       return _ansi("1;92", t)      # Bold Green
def clr_warn(t):     return _ansi("1;93", t)      # Bold Yellow
def clr_err(t):      return _ansi("1;91", t)      # Bold Red
def clr_info(t):     return _ansi("0;94", t)      # Blue
def clr_dim(t):      return _ansi("0;90", t)      # Dark Gray
def clr_bold(t):     return _ansi("1;97", t)      # Bold White
def clr_accent(t):   return _ansi("0;95", t)      # Magenta
# ── Extended palette ──────────────────────────────────────────────────────────
def clr_cyan(t):     return _ansi("0;96", t)      # Cyan
def clr_green(t):    return _ansi("0;32", t)      # Green
def clr_yellow(t):   return _ansi("0;33", t)      # Yellow
def clr_blue(t):     return _ansi("0;34", t)      # Blue
def clr_magenta(t):  return _ansi("1;35", t)      # Bold Magenta
def clr_white(t):    return _ansi("0;97", t)      # White
def clr_orange(t):   return _ansi("38;5;214", t)  # Orange (256-color)
def clr_teal(t):     return _ansi("38;5;45", t)   # Teal (256-color)
def clr_lime(t):     return _ansi("38;5;82", t)   # Lime Green (256-color)
def clr_violet(t):   return _ansi("38;5;135", t)  # Violet (256-color)
def clr_gold(t):     return _ansi("38;5;220", t)  # Gold (256-color)
def clr_sky(t):      return _ansi("38;5;117", t)  # Sky Blue (256-color)
def clr_pink(t):     return _ansi("38;5;213", t)  # Pink (256-color)
def clr_coral(t):    return _ansi("38;5;203", t)  # Coral (256-color)
def clr_mint(t):     return _ansi("38;5;121", t)  # Mint (256-color)
# ── Background highlights ─────────────────────────────────────────────────────
def bg_blue(t):      return _ansi("44;1;97", t)   # BG Blue, Bold White text
def bg_green(t):     return _ansi("42;1;30", t)   # BG Green, Bold Black text
def bg_red(t):       return _ansi("41;1;97", t)   # BG Red, Bold White text
def bg_yellow(t):    return _ansi("43;1;30", t)   # BG Yellow, Bold Black text
def bg_cyan(t):      return _ansi("46;1;30", t)   # BG Cyan, Bold Black text
def bg_magenta(t):   return _ansi("45;1;97", t)   # BG Magenta, Bold White text
def bg_dark(t):      return _ansi("100;1;97", t)  # BG Dark Gray, Bold White


# ==============================================================================
# SPINNER ANIMASI (thread-safe)
# ==============================================================================

class Spinner:
    """Spinner animasi berwarna untuk menunjukkan proses sedang berjalan."""
    FRAMES = ["⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏"]
    COLORS = [clr_teal, clr_sky, clr_cyan, clr_lime, clr_teal, clr_sky]

    def __init__(self, label: str = "Memproses..."):
        self.label    = label
        self._stop    = threading.Event()
        self._thread  = None
        self._idx     = 0
        self._col_idx = 0

    def _spin(self):
        while not self._stop.is_set():
            frame = self.FRAMES[self._idx % len(self.FRAMES)]
            color = self.COLORS[self._col_idx % len(self.COLORS)]
            sys.stdout.write(f"\r  {color(frame)}  {clr_dim(self.label)}")
            sys.stdout.flush()
            self._idx    += 1
            self._col_idx += 1
            time.sleep(0.08)

    def start(self):
        self._stop.clear()
        self._thread = threading.Thread(target=self._spin, daemon=True)
        self._thread.start()

    def stop(self, success: bool = True):
        self._stop.set()
        if self._thread:
            self._thread.join()
        icon = clr_lime("✔") if success else clr_err("✗")
        sys.stdout.write(f"\r  {icon}  {clr_white(self.label)}\n")
        sys.stdout.flush()


def progress_bar(current: int, total: int, width: int = 30,
                 color_fn=None, label: str = "") -> str:
    """Render progress bar sebagai string berwarna."""
    if color_fn is None:
        color_fn = clr_lime
    pct   = current / max(total, 1)
    filled = int(pct * width)
    bar   = color_fn("█" * filled) + clr_dim("░" * (width - filled))
    pct_s = clr_bold(f"{pct * 100:5.1f}%")
    tail  = f"  {clr_dim(label)}" if label else ""
    return f"  [{bar}] {pct_s}{tail}"


# ==============================================================================
# KONFIGURASI SEKTOR INDUSTRI
# ==============================================================================

SEKTOR_KEYWORD_MAP = [
    ("Makanan & Minuman", [
        "makanan", "minuman", "makan", "minum", "kue", "roti", "snack",
        "jajanan", "catering", "restoran", "warung makan", "kantin", "cafe",
        "frozen", "bumbu", "kuliner", "food", "bakeri", "bakery", "warung",
        "angkringan", "warmindo", "kedai", "masakan", "jus", "teh", "kopi",
        "pastry", "bolu", "martabak", "bakso", "soto", "nasi", "mie", "sate",
        "ayam goreng", "steak", "pizza", "burger", "kebab", "sushi", "sehat",
        "berat", "cepat saji", "beku", "ringan", "minuman keras", "minuman segar",
    ]),
    ("Jasa", [
        "jasa", "service", "servis", "laundry", "sablon", "printing",
        "digital", "foto", "desain", "arsitek", "konsultan", "logistik",
        "pengiriman", "transportasi", "angkutan", "travel", "pariwisata",
        "keamanan", "event", "penyewaan", "persewaan", "kebersihan",
        "perawatan", "bengkel", "sedot", "reparasi", "kreasi",
        "penggilingan", "inseminasi", "pijat", "studio", "teknologi",
        "pendidikan", "organizer", "las", "tukang", "servis elektronik",
    ]),
    ("Fashion & Pakaian", [
        "fashion", "pakaian", "baju", "tekstil", "garmen", "konveksi",
        "alas kaki", "busana", "seragam", "hijab", "kerudung", "jaket",
        "kaos", "celana", "tas", "sepatu", "sandal",
    ]),
    ("Kecantikan", [
        "kecantikan", "salon", "kosmetik", "spa", "make up", "beauty",
        "barbershop", "hairdo", "nail", "skincare", "bodycare", "haircare",
        "parfum", "tata rias", "perawatan kecantikan",
    ]),
    ("Kerajinan", [
        "kerajinan", "kriya", "rajut", "sulam", "batik", "anyaman",
        "ukir", "gerabah", "perhiasan", "bordir", "mosaik", "makrame",
        "daur ulang", "bahan alami",
    ]),
    ("Pertanian", [
        "pertanian", "tanaman", "pupuk", "agro", "kebun", "sawah",
        "tani", "bibit", "agroforesti", "reboisasi", "sayur", "buah",
    ]),
    ("Kehutanan", [
        "hutan", "kayu", "penebangan", "hasil hutan", "ekowisata hutan",
        "restorasi hutan", "konservasi hutan", "sumber daya alam",
        "pengelolaan hutan", "sertifikasi hutan", "karbon",
    ]),
    ("Peternakan", [
        "peternakan", "peternak", "ternak", "unggas", "ayam",
        "kambing", "domba", "kuda", "kelinci", "lebah", "jangkrik", "cacing",
        "sapi",
    ]),
    ("Perikanan", [
        "perikanan", "budidaya", "nelayan", "udang", "laut", "tambak",
        "keramba", "ikan", "bawal", "lobster", "kerang", "rumput laut",
        "air tawar", "air payau",
    ]),
    ("Perdagangan", [
        "perdagangan", "retail", "grosir", "kelontong", "mart",
        "sembako", "distributor", "agen", "eceran", "toko", "kios",
        "usaha jual beli", "oleh-oleh", "souvenir", "barang konsumsi",
        "barang modal", "obat", "obat generik",
    ]),
    ("Properti", [
        "properti", "real estat", "real estate", "apartemen",
        "kos", "vila", "hotel", "ruko", "lahan", "gudang", "kontrakan",
        "homestay", "coworking", "manajemen properti", "investasi properti",
        "flipping", "reit",
    ]),
    ("Industri", [
        "industri", "manufaktur", "pabrik", "pengolahan", "biomassa",
        "logam", "kimia", "plastik", "elektronika", "semen", "otomotif",
        "pulp", "kertas", "limbah", "pertambangan", "karbon", "baja",
        "aromaterapi", "mineral", "karet",
    ]),
    ("Transaksi Online", [
        "transaksi", "tagihan", "pulsa", "token", "voucher",
        "listrik", "bpjs", "pdam", "samsat", "asuransi", "reksa dana",
        "e-money", "uang elektronik", "tiket", "online",
    ]),
]

SEKTOR_FALLBACK = "Lainnya"


# ==============================================================================
# KOREKSI EJAAN OTOMATIS
# ==============================================================================

EJAAN_MAP = {
    # ── Barbershop ─────────────────────────────────────────────
    "babershope"         : "Barbershop",
    "baber shop"         : "Barbershop",
    "barber shop"        : "Barbershop",
    "barbershope"        : "Barbershop",
    "babershop"          : "Barbershop",
    # ── Peternakan ─────────────────────────────────────────────
    "perternakan"        : "Peternakan",
    "peterakan"          : "Peternakan",
    "peternaan"          : "Peternakan",
    # ── Perdagangan ────────────────────────────────────────────
    "perdangangan"       : "Perdagangan",
    "perdagangn"         : "Perdagangan",
    "perdangan"          : "Perdagangan",
    "pedangan"           : "Pedagang",
    # ── Makanan & Minuman ──────────────────────────────────────
    "makananan"          : "Makanan",
    "makanna"            : "Makanan",
    "minunman"           : "Minuman",
    "minnuman"           : "Minuman",
    "minumam"            : "Minuman",
    # ── Pertanian ──────────────────────────────────────────────
    "pertaniam"          : "Pertanian",
    "pertanain"          : "Pertanian",
    # ── Kerajinan (terpanjang dulu agar tidak overlap) ─────────
    "kerajianan"         : "Kerajinan",
    "kerajiaan"          : "Kerajinan",
    "kerajnan"           : "Kerajinan",
    "kerajian"           : "Kerajinan",
    # ── Perikanan ──────────────────────────────────────────────
    "perikann"           : "Perikanan",
    # ── Kreatif ────────────────────────────────────────────────
    "kreaif"             : "Kreatif",
    "kreatf"             : "Kreatif",
    # ── Jasa spesifik ──────────────────────────────────────────
    "lgistik"            : "Logistik",
    # ── Perdagangan spesifik ───────────────────────────────────
    "basar"              : "Besar",
    # ── Lain-lain ──────────────────────────────────────────────
    "warunk"             : "Warung",
    "apotik"             : "Apotek",
    "photo"              : "Foto",
    "photografer"        : "Fotografer",
    "uncategorized"      : "Belum Dikategorikan",
    "nelayan secara umum": "Nelayan",
}


# ==============================================================================
# PARSER SQL DUMP (MySQL / Navicat Format)
# ==============================================================================

def _split_sql_values(s: str) -> list:
    """Parse satu tuple SQL VALUES (...) menjadi list nilai."""
    values, current, in_string, escape, quote_char = [], "", False, False, None
    for ch in s:
        if escape:
            current += ch; escape = False
        elif ch == "\\":
            current += ch; escape = True
        elif in_string:
            if ch == quote_char:
                in_string = False
            current += ch
        elif ch in ("'", '"'):
            in_string = True; quote_char = ch; current += ch
        elif ch == ",":
            values.append(current.strip().strip("'\""))
            current = ""
        else:
            current += ch
    if current.strip():
        values.append(current.strip().strip("'\""))
    return values


def _extract_row_strings(block: str) -> list:
    """Ekstrak setiap tuple (...) dari blok VALUES."""
    results, i, n = [], 0, len(block)
    while i < n:
        if block[i] == "(":
            depth, in_str, esc, quote, start = 0, False, False, None, i
            while i < n:
                ch = block[i]
                if esc:
                    esc = False
                elif ch == "\\":
                    esc = True
                elif in_str:
                    if ch == quote:
                        in_str = False
                elif ch in ("'", '"'):
                    in_str = True; quote = ch
                elif ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        results.append(block[start + 1 : i])
                        i += 1
                        break
                i += 1
        else:
            i += 1
    return results


def parse_sql_file(path: str):
    """
    Parse file .sql menjadi (DataFrame, nama_tabel, raw_content).
    Mendukung MySQL dump format (Navicat, mysqldump, HeidiSQL, dll.).
    """
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()

    # Nama tabel
    tbl_match = re.search(r"CREATE\s+TABLE\s+`?(\w+)`?", content, re.IGNORECASE)
    tabel = tbl_match.group(1) if tbl_match else os.path.splitext(os.path.basename(path))[0]

    # Kolom dari CREATE TABLE
    col_match = re.search(
        r"CREATE\s+TABLE\s+`?\w+`?\s*\((.+?)\)\s*ENGINE",
        content, re.IGNORECASE | re.DOTALL
    )
    columns = None
    if col_match:
        cols = []
        for line in col_match.group(1).strip().split("\n"):
            line = line.strip().rstrip(",")
            if re.match(r"(PRIMARY|UNIQUE|INDEX|KEY|CONSTRAINT|FOREIGN)", line, re.IGNORECASE):
                continue
            m = re.match(r"`([^`]+)`", line)
            if m:
                cols.append(m.group(1))
        if cols:
            columns = cols

    # Ambil semua blok VALUES
    insert_blocks = re.findall(
        r"(?:INSERT(?:\s+IGNORE)?|REPLACE)\s+INTO\s+`?\w+`?(?:\s*\(([^)]+)\))?\s+VALUES\s*(.+?);",
        content, re.IGNORECASE | re.DOTALL
    )
    if not insert_blocks:
        raise ValueError(
            f"Tidak ada INSERT INTO ... VALUES di '{path}'.\n"
            "Pastikan file berisi: INSERT INTO `tabel` VALUES (...);"
        )

    rows = []
    for col_str, block in insert_blocks:
        if not columns and col_str and col_str.strip():
            columns = [c.strip().strip("`'\" ") for c in col_str.split(",")]
        for row_str in _extract_row_strings(block):
            rows.append(_split_sql_values(row_str))

    df = pd.DataFrame(rows, columns=columns)
    df = df.replace({"NULL": None})
    return df, tabel, content


# ==============================================================================
# PARSER MASTER DATA — BUSINESS TYPE & CATEGORY
# ==============================================================================

def parse_business_type_simple(path: str) -> dict:
    """
    Parse core_business_type.sql secara ringan (tanpa Pandas).
    Return: {business_type_id (int): business_type_name (str)}
    Mengabaikan ID 0 (Uncategorized).
    """
    result = {}
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()
    # Match: VALUES (id, 'name', ...)
    pattern = re.compile(
        r"VALUES\s*\(\s*(\d+)\s*,\s*'((?:[^'\\]|\\.)*)'\s*,",
        re.IGNORECASE
    )
    for m in pattern.finditer(content):
        tid  = int(m.group(1))
        name = m.group(2).replace("\\'", "'")
        if tid == 0:
            continue
        result[tid] = name
    return result


def parse_business_category_simple(path: str) -> list:
    """
    Parse core_business_category.sql secara ringan (tanpa Pandas).
    Return: list of (business_type_id: int, category_name: str)
    """
    result = []
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()
    # VALUES (cat_id, type_id, 'cat_name', ...)
    pattern = re.compile(
        r"VALUES\s*\(\s*\d+\s*,\s*(\d+|NULL)\s*,\s*'((?:[^'\\]|\\.)*)'\s*,",
        re.IGNORECASE
    )
    for m in pattern.finditer(content):
        type_id_str = m.group(1)
        if type_id_str.upper() == "NULL":
            continue
        tid  = int(type_id_str)
        if tid == 0:
            continue
        name = m.group(2).replace("\\'", "'").strip()
        if name:
            result.append((tid, name))
    return result


def build_keyword_dict(type_dict: dict, cat_list: list) -> list:
    """
    Bangun keyword list dari master business_type dan business_category.
    Strategy: Longest-Match-First — keyword terpanjang diuji lebih dulu.
    Return: list of (keyword_lower, type_id, type_name), sorted desc by length.
    """
    entries = {}  # keyword_lower -> (type_id, type_name)

    # 1) Dari business_type_name langsung
    for tid, tname in type_dict.items():
        kw = tname.lower().strip()
        if kw and kw not in entries:
            entries[kw] = (tid, tname)

    # 2) Dari business_category_name (linked ke type_id-nya)
    for tid, cname in cat_list:
        if tid not in type_dict:
            continue
        kw = cname.lower().strip()
        if kw and kw not in entries:
            entries[kw] = (tid, type_dict[tid])

    # Sort longest-first untuk Longest-Match-First strategy
    sorted_entries = sorted(entries.items(), key=lambda x: len(x[0]), reverse=True)
    return [(kw, tid, tname) for kw, (tid, tname) in sorted_entries]


# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

def _detect_id_col(columns):
    col_list = list(columns)
    for c in col_list:
        if str(c).lower().endswith("_id"):
            return c
    for c in ["id", "category_id", "type_id"]:
        if c in col_list:
            return c
    return col_list[0] if col_list else None


def _detect_name_col(columns):
    priority = [
        "merchant_name", "merchant_leads_name",
        "business_category_name", "business_type_name",
        "name", "category_name", "type_name", "nama", "title",
    ]
    for c in priority:
        if c in columns:
            return c
    for c in columns:
        if "_name" in str(c).lower() or str(c).lower() in ("nama", "judul"):
            return c
    return None


def _safe_int(v):
    try:
        return int(float(str(v)))
    except Exception:
        return None


def _normalize_unicode(text: str) -> str:
    """Normalisasi karakter Unicode (misal: é → e, ñ → n)."""
    if not isinstance(text, str):
        return text
    return unicodedata.normalize("NFC", text)


# ==============================================================================
# NORMALISASI & MATCHING ENGINE (MERCHANT CATEGORIZATION)
# ==============================================================================

# ── Fallback: kata 'toko' tanpa match spesifik → Perdagangan Kecil (Retail) ──
TOKO_FALLBACK_ID   = 114
TOKO_FALLBACK_NAME = "Perdagangan Kecil (Retail)"


# ==============================================================================
# BUSINESS RULES — RULE-BASED CLASSIFICATION ENGINE
# ==============================================================================

BUSINESS_RULES: dict = {
    0: {
        "name": "Belum Dikategorikan",
        "keywords": ["uncategorized", "no name", "tidak ada nama", "tanpa nama", "dummy", "test"]
    },
    1: {
        "name": "Kelontong/Toko",
        "keywords": ["warung sembako", "toko sembako", "kios sembako", "agen sembako", "grosir sembako", "Toko", "TOKO BERAS", "TOKO", "kelontong", "toko madura", "warung madura", "kelontongan", "sembako bu", "sembako buk", "PLASTIK", "minyak goreng"]
    },
    2: {
        "name": "Snack Ringan",
        "keywords": ["snack", "camilan", "cemilan", "keripik", "kripik", "kerupuk", "krupuk", "makaroni", "basreng", "jajanan", "risol mayo", "risol", "kerak", "peyek", "Snack Ringan", "makanan ringan"]
    },
    3: {
        "name": "Toko Besi",
        "keywords": ["toko besi", "tb ", "tb.", "material", "toko bangunan", "baut", "paku", "baja", "pipa"]
    },
    5: {
        "name": "Warung Makan",
        "keywords": ["warung makan", "warteg", "rm ", "rm.", "rumah makan", "prasmanan", "lesehan", "waroeng", "kedai ibu", "kedai pak", "depot", "ampera", "dapur", "dapoer", "kantin", "masakan padang", "warung nasi", "Warkop"]
    },
    6: {
        "name": "Warmindo",
        "keywords": ["Warmindo"]
    },
    7: {
        "name": "Fashion",
        "keywords": ["collection", "fashion", "AKSESORIS", "aksesoris", "baju", "pakaian", "butik", "boutique", "clothing", "distro", "hijab", "gamis", "kerudung", "jilbab", "kaos", "kemeja", "dompet", "KOSMETIK", "Pakaian Pria & Wanita", "Pakaian Anak", "Pakaian Tidur", "Pakaian Dalam", "Seragam", "Perlengkapan Seragam", "Pakaian Muslim", "Laundry Kiloan", "Pewangi Pakaian Literan", "Pakaian Olahraga", "Boneka", "Tas"]
    },
    9: {
        "name": "Kosmetik",
        "keywords": ["Kosmetik"]
    },
    11: {
        "name": "Kerajinan Tangan",
        "keywords": ["Kerajinan Tangan"]
    },
    12: {
        "name": "Real Estat",
        "keywords": ["Real Estat"]
    },
    13: {
        "name": "Minuman",
        "keywords": ["cafe", "coffee", "MINUMAN", "coffe", "ES JERUK", "Es Jeruk", "ES BUAH", "Es Buah", "ES BUAH AND SUP BUAH", "Es degan", "Es Campur", "Es Teler", "Es Kelapa", "kopi", "kedai kopi", "es teh", "teh poci", "juice", "jus", "boba", "thaitea", "thai tea", "cendol", "Jus Buah"]
    },
    14: {
        "name": "Jasa",
        "keywords": ["course", "kursus", "bimbel", "bimbingan belajar", "hotel", "penginapan", "toket", "tiket", "STORE", "tiket liburan", "tiket liburan dan wisata", "Cell", "CELL", "internet", "jasa", "servis", "service", "rental", "sewa", "Jasa Pijat", "Jasa Paket", "JASA KREATIF DAN DESAIN"]
    },
    15: {
        "name": "Makanan",
        "keywords": ["makanan keliling", "TEMPE", "BIHUN", "Cilor", "Nasi Goreng", "BAKSO", "Nasi Campur", "nasgor", "kwetiau", "leker", "nasduk", "nasi uduk", "nasi uduk", "gorengan", "tahu", "sate", "AYAM GEPREK", "Geprek", "mie ayam", "Mie", "Soto", "Mie Becek", "SERABUTAN", "kuliner", "catering", "katering", "bolu bakar", "bolu", "bakso kojek", "bakso", "mie gomak", "mie ayam", "seblak", "MAKANAN", "soto", "sate", "Makanan", "KETOPRAK", "Karak", "Dimsum", "dimsum", "Ayam", "Ayam Geprek", "CHICKEN", "Kue Basah", "Kue", "Cimol", "cimol", "MArtabak", "MARTABAK", "KUE BASAH", "DONAT", "Donat", "Lumpia", "Kerak telor"]
    },
    17: {
        "name": "Peternakan",
        "keywords": ["Peternakan", "Peternakan Ayam", "Toko/Kios Burung", "Ternak Babi", "Ternak Sapi", "Ternak Kerbau", "Peternakan Kambing", "Peternak Ayam", "Ternak Bebek", "Ternak Ikan", "Peternak Ayam Potong", "Peternak Ayam Kampung", "Peternak Sapi Potong", "Peternak Sapi Perah", "Peternak Kuda", "Peternak Domba", "Peternak Kelinci", "Peternak Lebah Lilin", "Peternak Ulat Sutra", "Peternak Ikan Lele", "Peternak Ikan Nila", "Peternak Ikan Patin", "Peternak Ikan Hias", "Peternak Ikan Gurame", "Peternak Angsa", "Peternak Burung Puyuh", "Peternak Telur Burung Puyuh", "Peternak Telur Bebek", "Peternak Lebah Madu", "Peternak Jangkrik", "Peternak Cacing", "Konsultan Peternakan", "Jasa Inseminasi buatan hewan ternak", "Jasa pengolahan hasil ternak", "Perternakan Tikus"]
    },
    18: {
        "name": "Pupuk",
        "keywords": ["Pupuk", "Pupuk Pertanian", "Pupuk Organik", "Pupuk Cair", "Pupuk Kompos", "Pupuk Kandang", "Pupuk Urea", "Pupuk NPK", "Pupuk Fosfat", "Pupuk Kalium", "Pupuk Mikroba", "Pupuk Hayati", "Pupuk Tanaman", "Pupuk Sayuran", "Pupuk Buah", "Pupuk Bunga", "Pupuk Jahe", "Pupuk Cabe", "Pupuk Padi", "Pupuk Jagung", "Pupuk Sawit", "Pupuk Kelapa", "Pupuk Kopi", "Pupuk Kakao", "Pupuk Lada", "Pupuk Vanili", "Pupuk Tebu", "Pupuk Singkong", "Pupuk Ubi Jalar", "Pupuk Talas", "Pupuk Kentang", "Pupuk Tomat", "Pupuk Terong", "Pupuk Timun", "Pupuk Labu", "Pupuk Bayam", "Pupuk Kangkung", "Pupuk Sawi", "Pupuk Brokoli", "Pupuk Kembang Kol", "Pupuk Kubis", "Pupuk Petsai", "Pupuk Bok Choy", "Pupuk Seledri", "Pupuk Daun Bawang", "Pupuk Bawang Merah", "Pupuk Bawang Putih", "Pupuk Jahe Merah", "Pupuk Kunyit", "Pupuk Lengkuas", "Pupuk Sereh", "Pupuk Temulawak", "Pupuk Jahe Emprit", "Pupuk Jahe Gajah", "Pupuk Jahe Merah Super", "Pupukorganik", "pupukorganik"]
    },
    19: {
        "name": "Jasa Digital Printing",
        "keywords": ["printing", "cetak", "digital printing", "spanduk", "banner", "fotocopy", "fotokopi", "sablon", "stiker", "sticker", "print", "Jasa Digital Printing", "Selempang Wisuda"]
    },
    20: {
        "name": "Souvenir",
        "keywords": ["Souvenir"]
    },
    21: {
        "name": "Minuman",
        "keywords": ["Minuman", "Minuman Dingin Kekinian", "Warung Kopi", "Air Mineral", "Minuman Segar", "Cafe", "minuman instan", "Jamu", "Minuman sehat"]
    },
    22: {
        "name": "Kerajinan tangan",
        "keywords": ["Kerajinan tangan", "Jahit", "Keranjang", "Topi", "Tas", "Aksesoris (Topi, Tas, Gelang, Kalung, dll)"]
    },
    24: {
        "name": "Industri Rumah Tangga",
        "keywords": ["Industri Rumah Tangga"]
    },
    25: {
        "name": "Telekomunikasi",
        "keywords": ["Telekomunikasi"]
    },
    26: {
        "name": "Jasa",
        "keywords": ["Jasa", "Sewa Alat Permainan Laut", "Bimbingan Belajar", "Jasa Sedot WC", "Jasa Penggilingan", "Jasa Service dan Reparasi Elektronik", "Service Elektronik", "Orkes Musik/Seni Pertunjukan", "Photographer", "Pengeboran sumur", "Sablon", "PERALATAN", "JASA KREATIF DAN DESAIN"]
    },
    27: {
        "name": "Perikanan",
        "keywords": ["Perikanan", "Nelayan", "ikan"]
    },
    28: {
        "name": "Perabot Rumah Tangga",
        "keywords": ["Perabot Rumah Tangga"]
    },
    29: {
        "name": "Jasa Servis Elektronik",
        "keywords": ["Jasa Servis Elektronik"]
    },
    30: {
        "name": "Salon Kecantikan",
        "keywords": ["salon", "barber", "barbershop", "potong rambut", "pangkas rambut", "cukur", "spa", "Salon Kecantikan", "makeup wedding"]
    },
    31: {
        "name": "Pertanian",
        "keywords": ["Pertanian", "Petani", "Pertanian Jagung", "Pertanian Gandum", "Pertanian Kacang Tanah", "Pertanian Kacang Hijau", "Pertanian Biji-bijian Penghasil Minyak Makan", "Bibit Tanaman", "Tanaman Organik", "Pupuk Tanaman", "Hidroponik", "Pertanian Teh", "Pertanian Sayuran", "Pertanian Buah-buahan", "Distributor dan Penyewaan Alat Pertanian", "Toko Pertanian"]
    },
    32: {
        "name": "Makanan & Minuman",
        "keywords": ["warung sembako", "kedai", "warung bu", "warung pak", "warung buk", "makanan & minuman", "kulineran", "cafe & resto", "Warmindo", "Warung Sate", "Cafe", "Catering", "Restoran", "Rumah Makan", "Street Food", "Warung Makan", "Warung Makan Kaki Lima", "Parcel", "Angkringan", "Olahan ayam", "Ayam Geprek", "Fast Food", "Kantin", "Makanan Tradisional", "Makanan Sehat", "Makanan Hasil Laut", "Food Online", "Japanese Food", "Korean Food"]
    },
    34: {
        "name": "Tagihan",
        "keywords": ["Tagihan", "Pulsa", "Tiket"]
    },
    35: {
        "name": "Tanaman",
        "keywords": ["Tanaman", "Tanaman Hias", "Pot Tanaman", "Pupuk"]
    },
    36: {
        "name": "Ternak",
        "keywords": ["Ternak", "Petelur Ayam", "Ternak Ayam", "Ternak Lele", "Ternak Nila", "Pakan  Hewan Ternak", "Pakan Burung", "Pakan hewan Peliharaan", "Kios Burung"]
    },
    38: {
        "name": "Jasa Otomotif",
        "keywords": ["Jasa Otomotif", "Bengkel", "Tambal Ban & Isi Angin", "SPBU Mini", "Ketok Magic", "Oli Motor / Mobil", "Cuci Mobil dan Motor", "Jual Beli Motor Bekas", "Sparepart", "Jual Oli", "Tukang Las"]
    },
    39: {
        "name": "Kecantikan",
        "keywords": ["Kecantikan", "Salon", "Jasa Tata Rias", "Skincare", "Klinik Kecantikan", "Spa Kecantikan", "Barbershop", "Toko Kosmetik", "Make Up", "Parfum", "Haircare", "Bodycare"]
    },
    47: {
        "name": "Persewaan",
        "keywords": ["Persewaan", "Rental PS", "Sewa Alat / Transportasi Wisata", "Sewa Alat Komunikasi"]
    },
    50: {
        "name": "Usaha Jual Beli",
        "keywords": ["Usaha Jual Beli"]
    },
    51: {
        "name": "Sayur & Buah buahan",
        "keywords": [
            "sayuran pak", "sayuran online", "sayur mayur", "kios sayur", "toko sayur", "warung sayur", "tukang sayur",
            "sayuran segar", "buah segar", "pasar sayur", "penjual sayur", "kios buah", "toko buah", "warung buah",
            "kacang panjang", "bawang merah", "bawang putih", "bawang bombay", "cabai merah", "cabe rawit",
            "kacang buncis", "kelapa muda", "hasil bumi", "kacang tanah", "sayuran", "sayur", "buah", "buah-buahan",
            "tomat", "cabe", "cabai", "bawang", "kentang", "wortel", "bayam", "kangkung", "sawi", "kol", "brokoli",
            "labu", "timun", "terong", "singkong", "ubi", "pisang", "mangga", "jeruk", "apel", "semangka", "melon",
            "pepaya", "nanas", "alpukat", "durian", "rambutan", "kelapa", "kacang", "degan"
        ]
    },
    52: {
        "name": "Oleh-oleh",
        "keywords": ["Oleh-oleh"]
    },
    53: {
        "name": "Warung Kelontong",
        "keywords": ["Warung Kelontong", "Kelontong/Sembako"]
    },
    54: {
        "name": "Pertanian",
        "keywords": ["Pertanian", "Alat Usaha Pertanian", "Pertanian Kedelai", "Pertanian Aneka Kacang Hortikultural", "Pertanian Kemiri"]
    },
    55: {
        "name": "Industri Pengolahan Biomassa",
        "keywords": ["Industri Pengolahan Biomassa", "Pembuatan Briket"]
    },
    56: {
        "name": "Industri Pengolahan Kayu",
        "keywords": ["Industri Pengolahan Kayu", "Pemahat", "Pembuat Mebel", "Pembuat Bingkai", "Design Kayu Dinding"]
    },
    57: {
        "name": "Jasa Kreatif dan Desain",
        "keywords": ["Jasa Kreatif dan Desain", "Jasa Penyewaan Kostum", "Manufaktur Jeans", "Penjahit Pakaian Anak", "Jasa Print dan Bordir", "Arsitek"]
    },
    58: {
        "name": "Perikanan",
        "keywords": ["Perikanan"]
    },
    59: {
        "name": "Industri Logam dan Baja",
        "keywords": ["Industri Logam dan Baja", "Toko bahan bangunan"]
    },
    60: {
        "name": "Makanan Ringan (Snacks)",
        "keywords": ["Makanan Ringan (Snacks)", "Toko Snack", "Jajanan dan makanan ringan", "Gorengan", "Keripik", "Kacang-kacangan", "Cokelat", "Permen", "Popcorn", "Kerupuk", "Bawang Goreng", "Rengginang", "Getuk", "Makaroni", "Peyek", "Pastel", "Leker", "Emping"]
    },
    61: {
        "name": "Kue dan Roti",
        "keywords": ["Kue dan Roti", "Toko Roti", "Kue Basah", "Kue Kering", "Roti & Kue", "pastry", "Muffin", "Kue Tart", "Brownies", "Bolu", "Chiffon Cake", "Sandwich"]
    },
    63: {
        "name": "Makanan Cepat Saji (Fast Food)",
        "keywords": ["Makanan Cepat Saji (Fast Food)", "Gorengan", "Homemade Burger", "Bakso Bakar", "Pempek", "Siomay", "Martabak", "Telur Gulung", "Mochi", "Pizza", "Kentang Goreng", "Pasta", "Kebab", "Taco", "Sushi", "Ayam Goreng", "Seblak", "Cilok", "Steak"]
    },
    64: {
        "name": "Makanan Beku (Frozen food)",
        "keywords": ["Makanan Beku (Frozen food)", "Frozen Food", "Nugget", "Bakso", "Sosis"]
    },
    65: {
        "name": "Jasa Kesenian dan Hiburan",
        "keywords": ["Jasa Kesenian dan Hiburan", "Tenda Acara", "Jual Beli Musik Tradisional atau Modern", "Kesenian dan Hiburan"]
    },
    66: {
        "name": "Usaha Budidaya Air Laut",
        "keywords": ["Usaha Budidaya Air Laut", "Budidaya jaring apung", "Budidaya karamba", "Budidaya pagar", "Budidaya rakit", "Budidaya garam", "Budidaya rumput laut", "Budidaya ikan kerapu", "Budidaya udang vaname", "Budidaya teripang", "Budidaya Kerang Hijau", "Budidaya Lobster", "Budidaya ikan kakap", "budidaya ikan tuna", "budidaya ikan bawal laut", "budidaya ikan baronang", "budidaya ikan cobia", "budidaya ikan tengiri", "budidaya ikan buntal", "budidaya ikan hiu", "budidaya ikan pari", "budidaya ikan sarden", "budidaya ikan kuwe"]
    },
    67: {
        "name": "Usaha Budidaya Ikan Air Tawar",
        "keywords": ["Usaha Budidaya Ikan Air Tawar", "budidaya ikan lele", "budidaya ikan nila", "budidaya ikan gurame", "budidaya ikan patin", "budidaya ikan mas", "budidaya belut", "budidaya udang galah", "budidaya ikan sidat", "budidaya lobster air tawar", "budidaya ikan betok/gabus", "budidaya ikan hias", "budidaya keong mas", "budidaya kutu air (daphina)"]
    },
    68: {
        "name": "Usaha Budidaya Ikan Air Payau",
        "keywords": ["Usaha Budidaya Ikan Air Payau", "budidaya ikan bandeng", "budidaya udang windu", "budidaya udang vaname", "budidaya ikan kakap merah", "budidaya ikan kerapu", "budidaya ikan bawal air payau", "budidaya ikan mujair", "budidaya ikan nila salin", "budidaya kepiting bakau", "budidaya teripang (timun laut)", "budidaya ikan siganus (baronang)", "budidaya lobster air payau"]
    },
    69: {
        "name": "Nelayan secara umum",
        "keywords": ["Nelayan secara umum"]
    },
    70: {
        "name": "Pertambangan Mineral",
        "keywords": ["Pertambangan Mineral"]
    },
    71: {
        "name": "Pengembangan Properti (Property Development)",
        "keywords": ["Pengembangan Properti (Property Development)"]
    },
    72: {
        "name": "Agen Real Estat",
        "keywords": ["Agen Real Estat"]
    },
    73: {
        "name": "Investasi Properti",
        "keywords": ["Investasi Properti"]
    },
    74: {
        "name": "Manajemen Properti",
        "keywords": ["Manajemen Properti"]
    },
    75: {
        "name": "Jasa Penyewaan Properti",
        "keywords": ["Jasa Penyewaan Properti"]
    },
    76: {
        "name": "Real Estat Syariah",
        "keywords": ["Real Estat Syariah"]
    },
    77: {
        "name": "Konsultasi Properti",
        "keywords": ["Konsultasi Properti"]
    },
    78: {
        "name": "Flipping Properti",
        "keywords": ["Flipping Properti"]
    },
    79: {
        "name": "Jasa Penilaian Properti",
        "keywords": ["Jasa Penilaian Properti"]
    },
    80: {
        "name": "Properti Industri",
        "keywords": ["Properti Industri"]
    },
    81: {
        "name": "Real Estate Investment Trust (REIT)",
        "keywords": ["Real Estate Investment Trust (REIT)"]
    },
    82: {
        "name": "Properti Pariwisata",
        "keywords": ["Properti Pariwisata"]
    },
    83: {
        "name": "Coworking Space",
        "keywords": ["Coworking Space"]
    },
    84: {
        "name": "Jasa Konsultan",
        "keywords": ["Jasa Konsultan"]
    },
    85: {
        "name": "Jasa Pendidikan",
        "keywords": ["Jasa Pendidikan"]
    },
    86: {
        "name": "Jasa Teknologi Informasi",
        "keywords": ["Jasa Teknologi Informasi"]
    },
    87: {
        "name": "Jasa Perawatan dan Kecantikan",
        "keywords": ["Jasa Perawatan dan Kecantikan", "Nail Art", "Babershop", "Hairdo"]
    },
    88: {
        "name": "Jasa Lgistik dan Pengiriman",
        "keywords": ["Jasa Lgistik dan Pengiriman", "Pengangkutan Barang"]
    },
    89: {
        "name": "Jasa Event Organizer (EO)",
        "keywords": ["Jasa Event Organizer (EO)"]
    },
    90: {
        "name": "Jasa Pariwisata dan Travel",
        "keywords": ["Jasa Pariwisata dan Travel"]
    },
    91: {
        "name": "Jasa Transportasi",
        "keywords": ["Jasa Transportasi", "Jasa Angkutan Barang"]
    },
    92: {
        "name": "Jasa Keamanan",
        "keywords": ["Jasa Keamanan"]
    },
    93: {
        "name": "Usaha Penebangan dan Pengolahan Kayu",
        "keywords": ["Usaha Penebangan dan Pengolahan Kayu"]
    },
    94: {
        "name": "Usaha Hasil Hutan Bukan Kayu",
        "keywords": ["Usaha Hasil Hutan Bukan Kayu"]
    },
    95: {
        "name": "Agroforesti",
        "keywords": ["Agroforesti"]
    },
    96: {
        "name": "Usaha Ekowisata Hutan",
        "keywords": ["Usaha Ekowisata Hutan"]
    },
    97: {
        "name": "Reboisasi dan Restorasi Hutan",
        "keywords": ["Reboisasi dan Restorasi Hutan"]
    },
    98: {
        "name": "Usaha Konservasi Hutan dan Pengelolaan Sumber Daya Alam",
        "keywords": ["Usaha Konservasi Hutan dan Pengelolaan Sumber Daya Alam"]
    },
    99: {
        "name": "Usaha Pengelolaan Hutan Tanaman Industri (HTI)",
        "keywords": ["Usaha Pengelolaan Hutan Tanaman Industri (HTI)"]
    },
    100: {
        "name": "Usaha Sertifikasi Hutan",
        "keywords": ["Usaha Sertifikasi Hutan"]
    },
    101: {
        "name": "Usaha Pengelolaan Karbon",
        "keywords": ["Usaha Pengelolaan Karbon"]
    },
    102: {
        "name": "Perusahaan Jasa Lingkungan",
        "keywords": ["Perusahaan Jasa Lingkungan"]
    },
    103: {
        "name": "Industri Pengolahan Makanan dan Minuman",
        "keywords": ["Industri Pengolahan Makanan dan Minuman"]
    },
    104: {
        "name": "Industri Tekstil dan Garmen",
        "keywords": ["Industri Tekstil dan Garmen"]
    },
    105: {
        "name": "Industri Kimia",
        "keywords": ["Industri Kimia"]
    },
    106: {
        "name": "Industri Pulp dan Kertas",
        "keywords": ["Industri Pulp dan Kertas"]
    },
    107: {
        "name": "Industri Karet dan Plastik",
        "keywords": ["Industri Karet dan Plastik"]
    },
    108: {
        "name": "Industri Elektronika dan Peralatan Listrik",
        "keywords": ["Industri Elektronika dan Peralatan Listrik"]
    },
    109: {
        "name": "Industri Otomotif",
        "keywords": ["Industri Otomotif"]
    },
    110: {
        "name": "Industri Semen dan Bahan Bangunan",
        "keywords": ["Industri Semen dan Bahan Bangunan"]
    },
    111: {
        "name": "Industri Pakaian dan Alas Kaki",
        "keywords": ["Industri Pakaian dan Alas Kaki"]
    },
    112: {
        "name": "Industri Pengolahan Limbah",
        "keywords": ["Industri Pengolahan Limbah"]
    },
    113: {
        "name": "Perdagangan Basar (Grosir)",
        "keywords": ["Perdagangan Basar (Grosir)", "Toko Kelontong Grosir"]
    },
    114: {
        "name": "Perdagangan Kecil (Retail)",
        "keywords": ["Perdagangan Kecil (Retail)", "Toko Obat / Apotek", "Toko oleh-oleh", "Gas Elpiji", "Toko Souvenir", "Vape Store", "Toko Handphone Kecil (Counter HP)", "Toko Perlengkapan Bayi", "Toko Peralatan Olahraga", "Toko Elektronik", "Toko Handphone Besar", "Toko Laptop", "Supermarket", "Minimarket", "Toko Furnitur", "Toko Peralatan Dapur", "Department Store", "Toko Online", "Warehouse Club (Gudang Retail)", "Pop-up Store", "Vending Machine Retail", "Factory Outlet (produk cacat)", "Kelontong/Sembako", "Toko Alat Tulis Kertas (ATK)", "Toko Mainan", "Air isi ulang"]
    },
    115: {
        "name": "Perdagangan Barang Konsumsi",
        "keywords": ["Perdagangan Barang Konsumsi"]
    },
    116: {
        "name": "Perdagangan Barang Modal",
        "keywords": ["Perdagangan Barang Modal"]
    },
    117: {
        "name": "Perdagangan Barang Jasa",
        "keywords": ["Perdagangan Barang Jasa", "Mabel"]
    },
    118: {
        "name": "Perdagangan Obat tradisional & obat generik",
        "keywords": ["Perdagangan Obat tradisional & obat generik"]
    },
    119: {
        "name": "Kerajianan Bahan Alami",
        "keywords": ["Kerajianan Bahan Alami", "Kerajinan Kayu", "Kerajinan Bambu", "Kerajinan Rotan", "Kerajinan Tanah Liat", "Kerajinan Kertas", "Kerajinan Biji-bijian"]
    },
    120: {
        "name": "Kerajinan Bahan Daur Ulang",
        "keywords": ["Kerajinan Bahan Daur Ulang", "Kerajinan Kain Perca", "Kerajinan Botol plastik", "Kerajinan kardus", "Kerajinan ban bekas", "Kerajinan kaleng bekas"]
    },
    121: {
        "name": "Kerajinan Tekstil",
        "keywords": ["Kerajinan Tekstil", "Kerajinan Batik", "Kerajinan rajutan", "Kerajinan sulam"]
    },
    122: {
        "name": "Kerajinan Perhiasan",
        "keywords": ["Kerajinan Perhiasan", "Kerajinan kain", "Kerajinan Logam", "Kerajinan manik-manik", "Kerajinan keramik"]
    },
    123: {
        "name": "Kerajinan Lainnya",
        "keywords": ["Kerajinan Lainnya", "Kerajinan makrame", "Kerajinan mosaik", "Kerajinan ukiran", "Kerajinan pembatikan", "Kerajinan bunga hias"]
    },
    124: {
        "name": "Makanan Utama / Makanan Berat",
        "keywords": ["Makanan Utama / Makanan Berat", "Mie ayam", "Sate", "Nasi Goreng", "Nasi Uduk", "Nasi Liwet", "Nasi Biryani", "Mie Goreng", "Mie Rebus", "Bakso", "Pecel", "Lontong", "GUDHEG", "Nasi Kunimg", "Gado-gado", "Ayam Bakar"]
    },
    125: {
        "name": "Persewaan Transportasi",
        "keywords": ["Persewaan Transportasi", "Sewa Mobil", "Sewa Motor", "Sewa Truk", "Sewa Bus", "Sewa Travel", "Alat Berat"]
    },
    126: {
        "name": "Persewaan Properti",
        "keywords": ["Persewaan Properti", "Rumah", "Apartemen", "Kamar Kos", "Vila", "Kantor", "Ruko", "Gudang", "Lahan", "Hotel", "Kontrakan", "Homestay"]
    },
    127: {
        "name": "Persewaan Barang",
        "keywords": ["Persewaan Barang", "Peralatan Rumah Tangga", "Gadget", "Peralatan Kantor", "Kamera"]
    },
    128: {
        "name": "Industri Aromaterapi",
        "keywords": ["Industri Aromaterapi", "Lilin Aromaterapi"]
    },
    129: {
        "name": "Kerajinan Kriya",
        "keywords": ["Kerajinan Kriya", "Ukiran Kayu", "Gelang", "Kain Tradisional", "Keranjang anyaman", "Topi anyaman", "Tas anyaman", "Gerabah"]
    },
    130: {
        "name": "Makanan Sehat",
        "keywords": ["Makanan Sehat", "Salad", "Makanan Organik", "Bubur", "Rujak"]
    },
    131: {
        "name": "Transaksi Online",
        "keywords": ["Transaksi Online", "Paket Internet", "Token Listrik", "Uang Elektronik", "BPJS", "Pulsa", "Tiket transportasi", "Listrik", "PDAM", "Kartu Kredit", "Samsat", "E-Tilang", "Paspor", "Asuransi", "Voucher Game", "Top Up Ecommerce", "E-Voucher", "Reksa dana"]
    },
    132: {
        "name": "Jasa Pijat",
        "keywords": ["Jasa Pijat"]
    },
    133: {
        "name": "Jasa Kebersihan dan Perawatan Properti",
        "keywords": ["Jasa Kebersihan dan Perawatan Properti", "Jasa Laundry"]
    },
    134: {
        "name": "Laundry",
        "keywords": ["laundry", "londri", "landri", "cuci kiloan", "setrika", "cuci karpet", "clean"]
    },
    135: {
        "name": "Bumbu Dapur",
        "keywords": ["Bumbu Dapur", "Bumbu Dapur Instan Basah", "Bumbu Dapur Kering/Bubuk(Remah & Bubuk)"]
    },
    136: {
        "name": "Bumbu Dapur Instan Basah",
        "keywords": ["Bumbu Dapur Instan Basah"]
    },
    137: {
        "name": "Bumbu Kering/Bubuk (Remah & Bubuk)",
        "keywords": ["Bumbu Kering/Bubuk (Remah & Bubuk)"]
    },
    138: {
        "name": "Bahan Pangan Segar / Daging & Ikan",
        "keywords": [
            "ayam potong", "daging ayam", "potong ayam", "ayam segar", "kios ayam", "toko ayam", "warung ayam", "penjual ayam", "distributor ayam", "supplier ayam",
            "ikan segar", "ikan basah", "ikan laut", "ikan tawar", "ikan gurame", "ikan nila", "ikan mas", "ikan lele", "ikan patin", "ikan mujair", "ikan bandeng", "ikan bawal", "ikan tongkol", "ikan kembung", "ikan asin", "warung ikan", "kios ikan", "toko ikan", "penjual ikan", "tukang ikan", "pasar ikan",
            "daging sapi", "daging kambing", "daging segar", "daging potong", "daging domba", "daging babi", "daging kerbau", "kios daging", "toko daging", "penjual daging", "supplier daging",
            "seafood", "udang segar", "cumi-cumi", "cumi segar", "kepiting", "lobster", "kerang", "kerang hijau", "gurita",
            "ikan", "daging", "ayam", "bebek", "bebek potong", "daging bebek"
        ]
    },
    139: {
        "name": "Elektronik / Gadget",
        "keywords": [
            "hp", "handphone", "laptop", "komputer", "pc", "gadget", "smartphone", "telepon", "tablet", "notebook",
            "casing hp", "charger", "headset", "earphone", "powerbank", "aksesoris hp", "aksesoris handphone", "temper glass", "kabel data",
            "servis hp", "service hp", "servis handphone", "service handphone", "reparasi hp",
            "jual beli hp", "jual beli handphone", "hp bekas", "handphone bekas", "konter hp", "counter hp",
            "elektronik", "toko elektronik", "kios elektronik", "peralatan elektronik", "barang elektronik"
        ]
    }
}


def _build_rules_sorted_list(rules: dict) -> list:
    """
    Flatten BUSINESS_RULES ke list (keyword, type_id, type_name)
    sorted Longest-Match-First (descending by stripped keyword length).
    Di-cache sekali saat load modul. Keyword kosong dan ID 0 delewati.
    Semua keyword dipaksa menjadi lowercase.
    """
    entries = []
    for tid, cfg in rules.items():
        if tid == 0:
            continue  # skip Uncategorized
        tname = cfg["name"]
        for kw in cfg["keywords"]:
            if kw and kw.strip():
                entries.append((kw.strip().lower(), tid, tname))
    # Sort by stripped length descending (longest-match-first)
    return sorted(entries, key=lambda x: len(x[0]), reverse=True)


# Pre-compile satu kali saat load modul
_RULES_KW_LIST: list = _build_rules_sorted_list(BUSINESS_RULES)

def normalize_merchant_name(name: str) -> str:
    """
    Normalisasi nama merchant: expand singkatan Indonesia, bersihkan stop-words
    komersial & sapaan lokal, lalu kembalikan string lowercase.
    """
    if not isinstance(name, str):
        return ""
    s = _normalize_unicode(name)
    s = s.lower().strip()
    
    # Ekspansi singkatan umum Indonesia
    s = re.sub(r'\btk\.\s*',  'toko ',        s)
    s = re.sub(r'\btk\b',     'toko',          s)
    s = re.sub(r'\bwm\.\s*',  'warung makan ', s)
    s = re.sub(r'\bwm\b',     'warung makan',  s)
    s = re.sub(r'\brm\.\s*',  'rumah makan ',  s)
    s = re.sub(r'\brm\b',     'rumah makan',   s)
    
    # Bersihkan stop-words komersial & sapaan lokal (agar fokus ke inti usaha)
    stopwords_pattern = r'\b(jual|beli|sedia|menerima|menyediakan|melayani|pesan|pesanan|delivery|order|leads|leads_name|pak|bu|ibu|mang|cak|mas|mbak|ceu|abah|hj|haji|buk|bude|pakde|om|tante|kak|adek|neng|akang|kang|bunda|ayah|bi|bibi|paman)\b'
    s = re.sub(stopwords_pattern, '', s)
    
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def match_merchant_category(name_norm: str, keyword_list: list) -> tuple:
    """
    Cocokkan nama merchant (normalized) ke keyword_list (longest-first)
    menggunakan Regex Word Boundary kustom yang aman.
    Return: (business_type_id, business_type_name)
            → (0, 'Uncategorized') jika tidak ada match sama sekali.
    """
    if not name_norm:
        return (0, "Uncategorized")

    for kw, tid, tname in keyword_list:
        kw_clean = kw.strip()
        if not kw_clean:
            continue
        
        # Regex word boundary kustom:
        # Mencocokkan kw_clean jika diawali awal baris atau non-word,
        # dan diakhiri akhir baris atau non-word.
        pattern = r'(?:^|(?<=\W))' + re.escape(kw_clean) + r'(?:(?=\W)|$)'
        if re.search(pattern, name_norm, re.IGNORECASE):
            return (tid, tname)

    # Fallback: ada kata 'toko' tapi tidak ada match spesifik
    if re.search(r'(?:^|(?<=\W))toko(?:(?=\W)|$)', name_norm, re.IGNORECASE):
        return (TOKO_FALLBACK_ID, TOKO_FALLBACK_NAME)

    return (0, "Uncategorized")


# ==============================================================================
# RULE-BASED CLASSIFIER — classify_merchant_row
# ==============================================================================

def classify_merchant_row(row: pd.Series) -> pd.Series:
    """
    Rule-based classifier untuk satu baris merchant (query_merchant).
    Digunakan via: df.apply(classify_merchant_row, axis=1)

    Spesifikasi:
    - Skip baris yang sudah terkategori (business_type_id != 0)
    - Normalize merchant_name via normalize_merchant_name()
    - Pencocokan Regex Word Boundary kustom via match_merchant_category()
    - Zero Data Loss: hanya business_type_id + business_type_name diubah
    """
    # ── Guard: skip baris yang sudah terkategori ──────────────────────────────
    bt_id   = str(row.get("business_type_id",   "0")).strip()
    bt_name = str(row.get("business_type_name", "Uncategorized")).strip().lower()

    already_classified = (
        bt_id   not in ("0", "nan", "", "none") and
        bt_name not in ("uncategorized", "", "nan", "none")
    )
    if already_classified:
        return row

    # ── Normalize merchant_name untuk matching ────────────────────────────────
    raw_name  = row.get("merchant_name", "")
    raw_name  = str(raw_name) if pd.notna(raw_name) else ""
    name_norm = normalize_merchant_name(raw_name)

    if not name_norm:
        return row

    # ── Matching: Delegasikan ke match_merchant_category ──
    tid, tname = match_merchant_category(name_norm, _RULES_KW_LIST)
    if tid != 0:
        row = row.copy()
        row["business_type_id"]   = tid
        row["business_type_name"] = tname
        return row

    # ── Tidak ada match: preserve original ───────────────────────────────────
    return row


# ==============================================================================
# KOREKSI EJAAN + CASING
# ==============================================================================


_EJAAN_SORTED = sorted(EJAAN_MAP.items(), key=lambda kv: len(kv[0]), reverse=True)


def koreksi_ejaan(name: str) -> str:
    """Koreksi ejaan umum. Menggunakan longest-match-first + word boundary."""
    if not isinstance(name, str):
        return name
    name_stripped = name.strip()
    name_lower    = name_stripped.lower()

    if name_lower in EJAAN_MAP:
        return EJAAN_MAP[name_lower]

    result = name_stripped
    for salah, benar in _EJAAN_SORTED:
        pattern = r"\b" + re.escape(salah) + r"\b"
        if re.search(pattern, result, flags=re.IGNORECASE):
            result = re.sub(pattern, benar, result, flags=re.IGNORECASE)
    return result


LOWER_WORDS = {
    "dan", "atau", "di", "ke", "dari", "untuk", "dengan",
    "pada", "yang", "oleh", "an", "el", "the", "a", "of",
    "and", "or", "in", "&",
}


def proper_case_smart(name: str) -> str:
    """
    Proper Case cerdas:
    - Singkatan ALL CAPS >= 2 huruf dipertahankan (BPJS, ATK, SPBU)
    - Kata sambung kecil (dan, atau, di, ke, dll.)
    - Tanda kurung & karakter khusus dijaga
    """
    if not isinstance(name, str):
        return name
    words = name.strip().split()
    result = []
    for i, w in enumerate(words):
        clean_w = re.sub(r"[^a-zA-Z]", "", w)
        if clean_w.isupper() and len(clean_w) >= 2:
            result.append(w)
        elif w.lower() in LOWER_WORDS and i != 0:
            result.append(w.lower())
        else:
            result.append(w.capitalize())
    return " ".join(result)


# ==============================================================================
# STANDAR GLOBAL DATA CLEANING SQL
# ==============================================================================

JUNK_PATTERNS = [
    r"^(test|tes|testing|coba|dummy|sample|contoh|xxx|aaa|bbb|null|none|n/a|na|-)$",
    r"^[\.\-\_\s]+$",
    r"^[0-9]+$",
    r"^.{1}$",
    r"^(asd|qwe|zxc|asdf|qwer|zxcv|hjkl|jkl|sdf|fgh|ghj|lkj){2,}.*$",
]

_VOWELS = set("aiueo")


def _is_keyboard_mash(s: str) -> bool:
    letters = re.sub(r"[^a-z]", "", s.lower())
    n = len(letters)
    if n < 6:
        return False

    for period in range(1, 7):
        if period * 3 > n:
            break
        chunk = letters[:period]
        full_reps = n // period
        reconstructed = chunk * full_reps + chunk[:n % period]
        match_count = sum(1 for a, b in zip(letters, reconstructed) if a == b)
        if full_reps >= 3 and match_count / n >= 0.85:
            return True

    KB_BIGRAMS = {
        "qw","we","er","rt","ty","yu","ui","io","op",
        "ew","re","tr","yt","uy","iu","oi","po",
        "as","sd","df","fg","gh","hj","jk","kl",
        "sa","ds","fd","gf","hg","jh","kj","lk",
        "zx","xc","cv","vb","bn","nm",
        "xz","cx","vc","bv","nb","mn",
    }
    if n >= 8:
        bigrams_in_str = {letters[i:i+2] for i in range(n - 1)}
        kb_overlap = len(bigrams_in_str & KB_BIGRAMS)
        if kb_overlap / max(len(bigrams_in_str), 1) > 0.60:
            return True

    vowel_count = sum(1 for c in letters if c in _VOWELS)
    if n >= 8 and vowel_count / n < 0.10:
        return True

    if n >= 10 and len(set(letters)) / n < 0.25:
        return True

    return False


def _is_junk(val: str) -> bool:
    if not isinstance(val, str):
        return True
    s = val.strip().lower()
    if len(s) < 2:
        return True
    if s in ("null", "none", "nan", "n/a", "na", "-", "0"):
        return True
    for pat in JUNK_PATTERNS:
        if re.fullmatch(pat, s, flags=re.IGNORECASE):
            return True
    clean_no_space = s.replace(" ", "")
    if len(clean_no_space) >= 5 and len(set(clean_no_space)) <= 2:
        return True
    if _is_keyboard_mash(s):
        return True
    return False


def _clean_text_value(val, apply_casing=True) -> str:
    if val is None or str(val).strip() in ("", "None", "nan", "NaT", "NULL"):
        return None
    s = str(val)
    s = _normalize_unicode(s)
    s = re.sub(r"\s+", " ", s).strip()
    s = koreksi_ejaan(s)
    if apply_casing:
        s = proper_case_smart(s)
    return s if s else None


def _normalize_integer_col(df: pd.DataFrame, col: str) -> pd.DataFrame:
    df[col] = df[col].apply(lambda v: _safe_int(v) if pd.notna(v) else None)
    return df


def _remove_duplicate_names(df: pd.DataFrame, name_col: str) -> tuple:
    before = len(df)
    df["_name_lower"] = df[name_col].str.lower().str.strip()
    df = df.drop_duplicates(subset=["_name_lower"], keep="first")
    df = df.drop(columns=["_name_lower"])
    return df, before - len(df)


def standard_sql_cleaning(df: pd.DataFrame, tabel: str) -> pd.DataFrame:
    """
    STANDAR GLOBAL DATA CLEANING SQL — mencakup:
     1. Normalisasi Unicode
     2. Hapus baris NULL / kosong pada kolom nama utama
     3. Hapus data junk/test/noise
     4. Koreksi ejaan otomatis pada kolom nama
     5. Hapus duplikat berdasarkan Primary Key
     6. Hapus duplikat berdasarkan nama (case-insensitive)
    """
    W = 60

    # ── Info tabel ───────────────────────────────────────────────────────────
    _print_panel_header("🗄  INFO TABEL", color_fn=clr_teal, width=W)
    _print_panel_row(f"  {clr_sky('Tabel     :')} {clr_bold(tabel)}", width=W, color_fn=clr_teal)
    col_preview = str(list(df.columns))
    col_preview = col_preview[:W-5] + "..." if len(col_preview) > W-5 else col_preview
    _print_panel_row(f"  {clr_sky('Kolom     :')} {clr_dim(col_preview)}", width=W, color_fn=clr_teal)
    _print_panel_row(f"  {clr_sky('Baris awal:')} {clr_bold(str(len(df)))}", width=W, color_fn=clr_teal)
    _print_panel_footer(color_fn=clr_teal, width=W)

    original_len = len(df)
    id_col   = _detect_id_col(df.columns)
    name_col = _detect_name_col(df.columns)

    stats = {}

    # ── 1. Hapus baris NULL pada kolom nama ──────────────────────────────────
    if name_col:
        before = len(df)
        df = df[df[name_col].notna()]
        df = df[df[name_col].apply(lambda x: str(x).strip() if pd.notna(x) else "") != ""]
        df = df[df[name_col].apply(lambda x: str(x).lower().strip() if pd.notna(x) else "") != "null"]
        df = df[df[name_col].apply(lambda x: str(x).lower().strip() if pd.notna(x) else "") != "none"]
        stats["Baris nama kosong / NULL dihapus"] = before - len(df)

    # ── 2. Hapus data junk/test ───────────────────────────────────────────────
    if name_col:
        before = len(df)
        df = df[~df[name_col].apply(lambda v: _is_junk(str(v)) if pd.notna(v) else True)]
        stats["Data junk / test / noise dihapus"] = before - len(df)

    # ── 3. Koreksi ejaan otomatis ────────────────────────────────────
    if name_col:
        df[name_col] = df[name_col].apply(
            lambda v: _clean_text_value(v, apply_casing=False) if pd.notna(v) else None
        )
        stats["Koreksi ejaan otomatis"] = "✓ diterapkan"

    # ── 4. Hapus duplikat berdasarkan Primary Key ─────────────────────────────
    if id_col:
        before = len(df)
        df["_id_int"] = df[id_col].apply(_safe_int)
        df = df.drop_duplicates(subset=["_id_int"], keep="first")
        df = df.drop(columns=["_id_int"])
        stats["Duplikat Primary Key dihapus"] = before - len(df)

    # ── 5. Hapus duplikat nama (case-insensitive) ─────────────────────────────
    if name_col:
        df, dup_name_count = _remove_duplicate_names(df, name_col)
        stats["Duplikat nama dihapus"] = dup_name_count

    # ── Tabel ringkasan cleaning ───────────────────────────────────────────────
    removed_total = original_len - len(df)
    print()
    _print_table_cleaning(stats, original_len, removed_total, len(df))

    return df


# ==============================================================================
# OPERASI 2: PENGKATEGORIAN BUSINESS (butuh 2 file)
# ==============================================================================

def get_sektor_from_type_name(type_name: str) -> str:
    if not isinstance(type_name, str) or not type_name.strip():
        return SEKTOR_FALLBACK
    name_lower = type_name.lower()
    for sektor, keywords in SEKTOR_KEYWORD_MAP:
        for kw in keywords:
            if kw in name_lower:
                return sektor
    return SEKTOR_FALLBACK


def business_categorization(df_cat: pd.DataFrame, df_type: pd.DataFrame) -> pd.DataFrame:
    W = 58

    # ── Header sumber data ────────────────────────────────────────────────────
    _print_panel_header("🔗  SUMBER DATA KATEGORISASI", color_fn=clr_violet, width=W)
    _print_panel_row(f"  {clr_sky('Business Category :')} {clr_bold(str(len(df_cat)) + ' baris')}", width=W, color_fn=clr_violet)
    _print_panel_row(f"  {clr_sky('Business Type     :')} {clr_bold(str(len(df_type)) + ' baris')}", width=W, color_fn=clr_violet)
    _print_panel_footer(color_fn=clr_violet, width=W)

    print(f"\n  {clr_violet('◆')} {clr_bold('Cleaning file Business Category...')}")
    df_cat = standard_sql_cleaning(df_cat.copy(), "core_business_category")

    # ── Bangun lookup dari business_type ──────────────────────────────────────
    TYPE_ID_COL   = "business_type_id"
    TYPE_NAME_COL = "business_type_name"

    if TYPE_ID_COL not in df_type.columns or TYPE_NAME_COL not in df_type.columns:
        type_id_col   = _detect_id_col(df_type.columns)
        type_name_col = _detect_name_col(df_type.columns)
        print(f"\n  {clr_warn('⚠ ')} {clr_warn('Fallback deteksi kolom:')} ID='{type_id_col}', nama='{type_name_col}'")
    else:
        type_id_col   = TYPE_ID_COL
        type_name_col = TYPE_NAME_COL

    type_lookup: dict[int, str] = {}
    for _, row in df_type.iterrows():
        tid   = _safe_int(row.get(type_id_col))
        tname = str(row.get(type_name_col, "")).strip()
        if tid is not None and tname and tname.lower() not in ("none", "nan", ""):
            tname = koreksi_ejaan(tname)
            tname = proper_case_smart(tname)
            type_lookup[tid] = tname

    status_badge("OK", f"Lookup business_type : {clr_lime(str(len(type_lookup)))} entri")

    # ── Join: Tambahkan kolom jenis_usaha ─────────────────────────────────────
    cat_type_col = None
    for candidate in ["business_type_id", "type_id", "category_type_id"]:
        if candidate in df_cat.columns:
            cat_type_col = candidate
            break

    if cat_type_col:
        df_cat["jenis_usaha"] = df_cat[cat_type_col].apply(
            lambda v: type_lookup.get(_safe_int(v), "Tidak Terdaftar")
        )
        status_badge("OK", f"Kolom 'jenis_usaha' ditambahkan {clr_dim('(via business_type lookup)')}")

        df_cat["sektor_industri"] = df_cat["jenis_usaha"].apply(get_sektor_from_type_name)
        status_badge("OK", "Kolom 'sektor_industri' diklasifikasi")

        tdk_terdaftar = (df_cat["jenis_usaha"] == "Tidak Terdaftar").sum()
        if tdk_terdaftar > 0:
            status_badge("WARN", f"Tidak Terdaftar di type table : {clr_orange(str(tdk_terdaftar))} baris")
        else:
            status_badge("OK", "Semua baris berhasil dipetakan ke business_type")

        # ── Distribusi sektor ─────────────────────────────────────────────────
        _print_distribusi_sektor(df_cat, color_fn=clr_violet)
    else:
        status_badge("ERR", "Kolom business_type_id tidak ditemukan di file kategori.")

    return df_cat


# ==============================================================================
# PIPELINE OPSI 3 — MACRO CATEGORIZATION (business_type_name → kategori makro)
# ==============================================================================

# Peta kategori makro: (nama_makro, [keyword_lowercase])
MAKRO_KEYWORD_MAP = [
    ("Makanan & Minuman (F&B)", [
        "makanan", "minuman", "warung makan", "snack", "kopi", "cafe", "coffee",
        "bakery", "bakeri", "catering", "katering", "restoran", "rumah makan",
        "kedai", "kantin", "warmindo", "angkringan", "kuliner", "food", "mie",
        "bakso", "soto", "nasi", "sate", "ayam", "burger", "pizza", "kebab",
        "kue", "roti", "jajanan", "camilan", "cemilan", "keripik", "minuman segar",
        "minuman dingin", "jus", "boba", "frozen food", "makanan beku", "pastry",
        "seblak", "martabak", "dimsum", "street food", "fast food", "bumbu",
        "teh", "jamu", "gorengan", "steak", "sushi", "mochi", "sayur & buah",
    ]),
    ("Jasa & Layanan", [
        "jasa", "service", "servis", "laundry", "salon", "barbershop",
        "printing", "digital printing", "fotocopy", "sablon", "bengkel",
        "hotel", "penginapan", "homestay", "kos", "travel", "pariwisata",
        "transportasi", "logistik", "pengiriman", "event", "organizer",
        "pijat", "spa", "kecantikan", "skincare", "bodycare", "haircare",
        "reparasi", "elektronik", "teknologi", "pendidikan", "bimbel",
        "konsultan", "arsitek", "desain", "kebersihan", "perawatan",
        "persewaan", "rental", "sewa", "security", "keamanan", "tukang las",
    ]),
    ("Sembako & Agribisnis", [
        "sembako", "kelontong", "sayur", "buah", "hasil bumi", "pertanian",
        "peternakan", "perikanan", "pupuk", "bibit", "agro", "tanaman",
        "nelayan", "budidaya", "ternak", "unggas", "ikan", "udang",
        "kehutanan", "kayu", "sawah", "kebun", "tani",
    ]),
    ("Fashion & Lifestyle", [
        "fashion", "pakaian", "baju", "busana", "hijab", "gamis", "kerudung",
        "kaos", "kemeja", "celana", "seragam", "konveksi", "garmen", "tekstil",
        "dompet", "tas", "sepatu", "sandal", "alas kaki", "aksesoris",
        "kosmetik", "parfum", "make up", "nail", "perhiasan", "gelang", "kalung",
        "olahraga", "distro", "clothing", "boutique",
    ]),
    ("Perdagangan & Retail", [
        "perdagangan", "retail", "grosir", "toko", "kios", "mart",
        "minimarket", "supermarket", "distributor", "agen", "eceran",
        "oleh-oleh", "souvenir", "obat", "apotek", "elektronik",
        "handphone", "laptop", "furnitur", "perabot", "alat tulis",
        "mainan", "barang konsumsi", "barang modal", "barang jasa",
    ]),
    ("Industri & Manufaktur", [
        "industri", "manufaktur", "pabrik", "pengolahan", "logam", "baja",
        "kimia", "plastik", "karet", "semen", "bangunan", "otomotif",
        "elektronika", "pulp", "kertas", "limbah", "pertambangan",
        "mineral", "biomassa", "briket", "aromaterapi",
    ]),
    ("Properti & Investasi", [
        "properti", "real estat", "real estate", "apartemen",
        "ruko", "lahan", "gudang", "kontrakan", "coworking", "vila",
        "investasi", "reit", "flipping", "manajemen properti",
    ]),
    ("Kerajinan & Seni", [
        "kerajinan", "kriya", "batik", "rajut", "sulam", "anyaman",
        "ukir", "gerabah", "mosaik", "makrame", "daur ulang",
        "seni", "hiburan", "musik", "studio", "fotografi",
    ]),
    ("Transaksi & Keuangan", [
        "transaksi", "tagihan", "pulsa", "token", "voucher", "listrik",
        "bpjs", "pdam", "samsat", "asuransi", "reksa dana",
        "e-money", "uang elektronik", "tiket", "online", "paket internet",
    ]),
]

MAKRO_FALLBACK = "Lainnya / Belum Dikategorikan"


def get_makro_kategori(type_name) -> str:
    """
    Petakan satu nilai business_type_name ke kategori makro.
    Menggunakan keyword matching aman (lowercase + strip).
    """
    if type_name is None:
        return MAKRO_FALLBACK
    s = str(type_name).strip()
    if not s or s.lower() in ("", "nan", "none", "null", "uncategorized",
                               "belum dikategorikan", "tidak dikategorikan"):
        return MAKRO_FALLBACK
    s_lower = s.lower()
    for makro, keywords in MAKRO_KEYWORD_MAP:
        for kw in keywords:
            if kw in s_lower:
                return makro
    return MAKRO_FALLBACK


def macro_categorization_pipeline(f_merchant: str):
    """
    Pipeline Opsi 3 — Pengkategorian Makro berbasis business_type_name:
     1. Load merchant DataFrame via parse_sql_file
     2. Petakan kolom business_type_name ke kategori makro baru (makro_kategori)
     3. Tampilkan distribusi hasil di terminal
     4. Return (df, tabel, stats)
    """
    TYPE_NAME_COL = "business_type_name"
    MAKRO_COL     = "makro_kategori"

    # ── 1. Info engine ────────────────────────────────────────────────────────
    status_badge("INFO", (
        f"{clr_dim('Makro engine  :')} "
        f"{clr_lime(str(len(MAKRO_KEYWORD_MAP)))} kategori makro  |  "
        f"keyword matching (lowercase)"
    ))

    # ── 2. Load data merchant ─────────────────────────────────────────────────
    sp1 = Spinner("Membaca data merchant...")
    sp1.start()
    try:
        df, tabel, _ = parse_sql_file(f_merchant)
        sp1.stop(success=True)
    except ValueError as e:
        sp1.stop(success=False)
        raise e

    total_rows = len(df)
    status_badge("OK", (
        f"{clr_dim('Data merchant dimuat   :')} "
        f"{clr_gold(str(total_rows))} baris  |  tabel: {clr_bold(tabel)}"
    ))

    # ── Validasi keberadaan kolom business_type_name ──────────────────────────
    if TYPE_NAME_COL not in df.columns:
        raise ValueError(
            f"Kolom '{TYPE_NAME_COL}' tidak ditemukan di file merchant.\n"
            "Pastikan file mengandung kolom 'business_type_name'."
        )

    # ── 3. Terapkan pemetaan makro ────────────────────────────────────────────
    print()
    print(f"  {clr_accent('◆')} {clr_bold('Menjalankan Pengkategorian Makro...')}")
    print(f"  {clr_dim(f'  Total baris          : {total_rows}')}")

    sp2 = Spinner("Memetakan business_type_name → makro_kategori...")
    sp2.start()
    df[MAKRO_COL] = df[TYPE_NAME_COL].apply(get_makro_kategori)
    sp2.stop(success=True)

    # ── 4. Statistik hasil ────────────────────────────────────────────────────
    counts      = df[MAKRO_COL].value_counts()
    lainnya_cnt = int((df[MAKRO_COL] == MAKRO_FALLBACK).sum())
    mapped_cnt  = total_rows - lainnya_cnt

    stats_display = {
        "Berhasil dipetakan ke kategori makro" : mapped_cnt,
        "Lainnya / Belum Dikategorikan"         : lainnya_cnt,
    }
    print()
    _print_table_cleaning(stats_display, total_rows, 0, total_rows)

    return df, tabel, {
        "total"   : total_rows,
        "mapped"  : mapped_cnt,
        "lainnya" : lainnya_cnt,
    }


# ==============================================================================
# PIPELINE OPSI 2 — MERCHANT CATEGORIZATION (SQL EXPORT)
# ==============================================================================

def merchant_categorization_pipeline(f_merchant: str):
    """
    Pipeline Opsi 2 SQL Export — Rule-Based Merchant Categorization:
     1. Load merchant DataFrame via parse_sql_file
     2. Hitung pre-stats (baris Uncategorized)
     3. df.apply(classify_merchant_row, axis=1) — BUSINESS_RULES engine
     4. Hitung post-stats & tampilkan ringkasan
     5. Return (df, tabel, stats)

    Engine: BUSINESS_RULES ({len(BUSINESS_RULES)} kategori, _RULES_KW_LIST pre-sorted)
    Zero Data Loss: hanya business_type_id + business_type_name diubah.
    Baris yang sudah terkategori (tid != 0) dilewati tanpa perubahan.
    """
    TYPE_ID_COL   = "business_type_id"
    TYPE_NAME_COL = "business_type_name"

    # ── 1. Info BUSINESS_RULES engine ────────────────────────────────────────
    status_badge("INFO", (
        f"{clr_dim('BUSINESS_RULES engine  :')} "
        f"{clr_lime(str(len(BUSINESS_RULES)))} kategori  |  "
        f"{clr_lime(str(len(_RULES_KW_LIST)))} keyword (longest-first)"
    ))

    # ── 2. Load merchant data ─────────────────────────────────────────────────
    sp1 = Spinner("Membaca data merchant...")
    sp1.start()
    try:
        df, tabel, _ = parse_sql_file(f_merchant)
        sp1.stop(success=True)
    except ValueError as e:
        sp1.stop(success=False)
        raise e

    # Re-derive nama tabel dari INSERT jika parse_sql_file fallback ke filename
    if tabel == os.path.splitext(os.path.basename(f_merchant))[0]:
        with open(f_merchant, "r", encoding="utf-8", errors="replace") as _fh:
            _first = _fh.readline(600)
        _tm = re.search(r"INSERT\s+INTO\s+`?(\w+)`?", _first, re.IGNORECASE)
        if _tm:
            tabel = _tm.group(1)

    total_rows = len(df)
    status_badge("OK", (
        f"{clr_dim('Data merchant dimuat   :')} "
        f"{clr_gold(str(total_rows))} baris  |  tabel: {clr_bold(tabel)}"
    ))

    # ── Validasi kolom wajib ──────────────────────────────────────────────────
    for col in ["merchant_name", TYPE_ID_COL, TYPE_NAME_COL]:
        if col not in df.columns:
            raise ValueError(f"Kolom '{col}' tidak ditemukan di file merchant.")

    # ── 3. Pre-stats: hitung baris Uncategorized sebelum klasifikasi ──────────
    def _is_uncat(row):
        bt_id   = str(row[TYPE_ID_COL]).strip()
        bt_name = str(row[TYPE_NAME_COL]).strip().lower()
        return (
            bt_id   in ("0", "nan", "", "none") or
            bt_name in ("uncategorized", "", "nan", "none")
        )

    mask_uncat        = df.apply(_is_uncat, axis=1)
    uncategorized_cnt = int(mask_uncat.sum())
    skipped_count     = total_rows - uncategorized_cnt

    print()
    print(f"  {clr_sky('◆')} {clr_bold('Memulai Rule-Based Classification...')}")
    print(f"  {clr_dim(f'  Total baris          : {total_rows}')}")
    print(f"  {clr_orange(f'  Baris Uncategorized  : {uncategorized_cnt}')}")
    print(f"  {clr_dim(f'  Sudah terkategori    : {skipped_count}')}")
    print()

    # ── 4. Apply Rule-Based classifier via pandas apply ───────────────────────
    sp2 = Spinner("Menjalankan Rule-Based Classification (BUSINESS_RULES)...")
    sp2.start()
    df_result = df.apply(classify_merchant_row, axis=1)
    sp2.stop(success=True)

    # ── 5. Post-stats ─────────────────────────────────────────────────────────
    mask_still_uncat = df_result.apply(_is_uncat, axis=1)
    unmatched_count  = int(mask_still_uncat.sum()) - (total_rows - uncategorized_cnt)
    unmatched_count  = max(0, int(mask_still_uncat.sum()) - skipped_count)
    matched_count    = uncategorized_cnt - unmatched_count

    stats_display = {
        "Berhasil dikategorikan (BUSINESS_RULES)" : matched_count,
        "Tidak ada match (tetap Uncategorized)"   : unmatched_count,
        "Sudah terkategori (dilewati)"            : skipped_count,
    }
    print()
    _print_table_cleaning(stats_display, total_rows, 0, total_rows)

    return df_result, tabel, {
        "total"         : total_rows,
        "uncategorized" : uncategorized_cnt,
        "matched"       : matched_count,
        "unmatched"     : unmatched_count,
        "skipped"       : skipped_count,
    }


# ==============================================================================
# EXPORT: EXCEL
# ==============================================================================


SEKTOR_COLORS = {
    "Makanan & Minuman"  : "E2EFDA",
    "Perdagangan"        : "FFF2CC",
    "Fashion & Pakaian"  : "FCE4D6",
    "Kecantikan"         : "F5D0F0",
    "Jasa"               : "DDEBF7",
    "Kerajinan"          : "F9EAD3",
    "Pertanian"          : "D9EAD3",
    "Kehutanan"          : "D5E8D4",
    "Peternakan"         : "EAD9F7",
    "Perikanan"          : "CFE2F3",
    "Properti"           : "FAE5D3",
    "Industri"           : "D5D8DC",
    "Transaksi Online"   : "D6EAF8",
    "Lainnya"            : "F2F2F2",
    "Tidak Terdaftar"    : "EEEEEE",
    "Belum Dikategorikan": "EEEEEE",
}


def save_to_excel(df: pd.DataFrame, out_path: str, sheet_title: str = "Data Cleaned",
                  mode: str = "cleaning") -> str:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]

    # ── Warna tema per mode ────────────────────────────────────────────────────
    if mode == "cleaning":
        HEADER_HEX   = "1F4E79"   # biru gelap
        SECTION_HEX  = "BDD7EE"   # biru muda
        ACCENT_HEX   = "DEEAF1"   # biru sangat muda
    else:
        HEADER_HEX   = "1B3A2F"   # hijau gelap
        SECTION_HEX  = "C6EFCE"   # hijau muda
        ACCENT_HEX   = "E2EFDA"   # hijau sangat muda

    HEADER_FILL = PatternFill("solid", start_color=HEADER_HEX)
    THIN = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )
    MEDIUM = Border(
        left=Side(style="medium"), right=Side(style="medium"),
        top=Side(style="medium"),  bottom=Side(style="medium")
    )

    headers = list(df.columns)

    # ── Sheet 1: Data utama ────────────────────────────────────────────────────
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
        cell.fill      = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = THIN
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

    # Tentukan kolom warna baris berdasarkan mode
    sektor_col_name  = "sektor_industri" if "sektor_industri" in headers else "industri_final"
    bt_col_available = "business_type_name" in headers

    # Peta warna untuk kolom business_type_name (mode kategorisasi)
    BT_PALETTE = [
        "E8F5E9", "E3F2FD", "FFF3E0", "F3E5F5", "E0F7FA",
        "FBE9E7", "F1F8E9", "EDE7F6", "E8EAF6", "FCE4EC",
        "EFEBE9", "F9FBE7", "E0F2F1", "FFF8E1", "E8F5E9",
    ]
    bt_color_map = {}
    if bt_col_available:
        for idx, bt in enumerate(df["business_type_name"].dropna().unique()):
            bt_color_map[str(bt)] = BT_PALETTE[idx % len(BT_PALETTE)]

    for ri, row in enumerate(df.itertuples(index=False), 2):
        if sektor_col_name in headers:
            ind_val  = getattr(row, sektor_col_name, None)
            bg_color = SEKTOR_COLORS.get(str(ind_val), "FFFFFF") if ind_val else "FFFFFF"
        elif bt_col_available:
            bt_val   = getattr(row, "business_type_name", None)
            bg_color = bt_color_map.get(str(bt_val), "FFFFFF") if bt_val else "FFFFFF"
        else:
            bg_color = "FFFFFF"

        row_fill = PatternFill("solid", start_color=bg_color)
        for ci, col_name in enumerate(headers, 1):
            val  = getattr(row, col_name, None)
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font      = Font(name="Calibri", size=10)
            cell.fill      = row_fill
            cell.border    = THIN
            cell.alignment = Alignment(horizontal="left", vertical="center")

    for ci, col_name in enumerate(headers, 1):
        try:
            max_len = df[col_name].astype(str).str.len().max()
        except Exception:
            max_len = 10
        safe_len = int(max_len) if (max_len is not None and str(max_len) != "nan") else 10
        ws.column_dimensions[get_column_letter(ci)].width = min(max(len(col_name), safe_len) + 3, 60)

    # ── Sheet 2: Ringkasan ─────────────────────────────────────────────────────
    ws2 = wb.create_sheet("📊 Ringkasan")

    # Helper styling ringkasan
    def _ws2_cell(row, col, value="", bold=False, italic=False,
                  color="000000", size=10, fill_hex=None,
                  align="left", border=None, wrap=False):
        c = ws2.cell(row=row, column=col, value=value)
        c.font      = Font(bold=bold, italic=italic, color=color,
                           name="Calibri", size=size)
        c.alignment = Alignment(horizontal=align, vertical="center",
                                wrap_text=wrap)
        if fill_hex:
            c.fill = PatternFill("solid", start_color=fill_hex)
        if border:
            c.border = border
        return c

    # ── Header laporan ────────────────────────────────────────────────────────
    ws2.merge_cells("A1:F1")
    _ws2_cell(1, 1,
              value="📋  Laporan Hasil Proses Data — SQL Business Data Cleaner V4.0",
              bold=True, size=13, color="FFFFFF", fill_hex=HEADER_HEX, align="center")
    ws2.row_dimensions[1].height = 24

    ws2.merge_cells("A2:F2")
    _ws2_cell(2, 1,
              value=f"Tanggal Proses  :  {datetime.now().strftime('%d %B %Y   %H:%M:%S WIB')}",
              italic=True, size=9, color="666666", fill_hex="F5F5F5", align="center")
    ws2.row_dimensions[2].height = 16

    ws2.merge_cells("A3:F3")
    mode_label_str = "Standard SQL Cleaning" if mode == "cleaning" else "Kategorisasi Merchant (BUSINESS_RULES Engine)"
    _ws2_cell(3, 1,
              value=f"Mode  :  {mode_label_str}",
              bold=False, size=9, color="444444", fill_hex="EEEEEE", align="center")
    ws2.row_dimensions[3].height = 14

    # ── Baris kosong ──────────────────────────────────────────────────────────
    ws2.row_dimensions[4].height = 8

    # ── Section: Ringkasan Data ───────────────────────────────────────────────
    ws2.merge_cells("A5:F5")
    _ws2_cell(5, 1, value="RINGKASAN DATA",
              bold=True, size=10, color="1F4E79", fill_hex=SECTION_HEX,
              align="left", border=THIN)
    ws2.row_dimensions[5].height = 18

    summary_items = [
        ("Total Baris Data",     len(df),         "baris"),
        ("Total Kolom",          len(df.columns), "kolom"),
        ("File Output",          os.path.basename(out_path), ""),
        ("Sheet Aktif",          sheet_title,     ""),
    ]

    # Tambahkan info khusus per mode
    if mode == "kategorisasi" and "business_type_name" in df.columns:
        bt_series   = df["business_type_name"]
        total       = len(bt_series)
        uncat       = int((bt_series.isin(["Uncategorized", "Belum Dikategorikan", ""])).sum())
        matched     = total - uncat
        summary_items += [
            ("Berhasil Dikategorikan", matched, f"baris  ({matched/max(total,1)*100:.1f}%)"),
            ("Belum Terkategori",      uncat,   f"baris  ({uncat/max(total,1)*100:.1f}%)"),
        ]
    elif mode == "cleaning":
        null_col = None
        for c in ["merchant_name", "business_category_name", "business_type_name", "name"]:
            if c in df.columns:
                null_col = c
                break
        if null_col:
            not_null = int(df[null_col].notna().sum())
            summary_items.append(("Baris Nama Terisi", not_null, "baris"))

    ROW_START_SUMMARY = 6
    for i, (label, value, unit) in enumerate(summary_items):
        r = ROW_START_SUMMARY + i
        is_num = isinstance(value, (int, float))
        bg = ACCENT_HEX if i % 2 == 0 else "FFFFFF"
        _ws2_cell(r, 1, value=label, size=10, fill_hex=bg, border=THIN)
        _ws2_cell(r, 2, value=value, bold=True, size=10,
                  color="1F4E79" if is_num else "333333",
                  fill_hex=bg, align="right", border=THIN)
        _ws2_cell(r, 3, value=unit, size=9, color="888888",
                  fill_hex=bg, border=THIN)
        ws2.row_dimensions[r].height = 17

    ROW_AFTER_SUMMARY = ROW_START_SUMMARY + len(summary_items) + 1

    # ── Section: Distribusi ───────────────────────────────────────────────────
    if sektor_col_name in df.columns:
        # Mode cleaning — distribusi sektor industri
        ws2.merge_cells(f"A{ROW_AFTER_SUMMARY}:F{ROW_AFTER_SUMMARY}")
        _ws2_cell(ROW_AFTER_SUMMARY, 1, value="DISTRIBUSI SEKTOR INDUSTRI",
                  bold=True, size=10, color="1F4E79", fill_hex=SECTION_HEX,
                  align="left", border=THIN)
        ws2.row_dimensions[ROW_AFTER_SUMMARY].height = 18

        hdr_r = ROW_AFTER_SUMMARY + 1
        for ci, hdr in enumerate(["Sektor Industri", "Jumlah", "%", "Tipe Usaha Terbanyak", "", ""], 1):
            _ws2_cell(hdr_r, ci, value=hdr, bold=True, size=9,
                      color="FFFFFF", fill_hex=HEADER_HEX,
                      align="center", border=THIN)
        ws2.row_dimensions[hdr_r].height = 16

        data_r = hdr_r + 1
        for idx, (ind, cnt) in enumerate(df[sektor_col_name].value_counts().items()):
            pct      = f"{cnt / len(df) * 100:.1f}%"
            top_type = "-"
            jenis_col = "jenis_usaha" if "jenis_usaha" in df.columns else "business_type_name"
            if jenis_col in df.columns:
                sub = df[df[sektor_col_name] == ind]
                if not sub.empty:
                    top_type = sub[jenis_col].value_counts().idxmax()
            bg = ACCENT_HEX if idx % 2 == 0 else "FFFFFF"
            _ws2_cell(data_r, 1, value=str(ind),      size=10, fill_hex=bg, border=THIN)
            _ws2_cell(data_r, 2, value=int(cnt),       size=10, fill_hex=bg, align="right", border=THIN)
            _ws2_cell(data_r, 3, value=pct,            size=10, fill_hex=bg, align="center", border=THIN)
            _ws2_cell(data_r, 4, value=str(top_type),  size=10, fill_hex=bg, border=THIN)
            ws2.row_dimensions[data_r].height = 16
            data_r += 1

    elif "business_type_name" in df.columns:
        # Mode kategorisasi — distribusi tipe bisnis
        ws2.merge_cells(f"A{ROW_AFTER_SUMMARY}:F{ROW_AFTER_SUMMARY}")
        _ws2_cell(ROW_AFTER_SUMMARY, 1, value="DISTRIBUSI TIPE BISNIS (business_type_name)",
                  bold=True, size=10, color="FFFFFF", fill_hex="1B3A2F",
                  align="left", border=THIN)
        ws2.row_dimensions[ROW_AFTER_SUMMARY].height = 18

        hdr_r = ROW_AFTER_SUMMARY + 1
        for ci, hdr in enumerate(["Tipe Bisnis", "Jumlah", "%", "Bar", "", ""], 1):
            _ws2_cell(hdr_r, ci, value=hdr, bold=True, size=9,
                      color="FFFFFF", fill_hex="1B3A2F",
                      align="center", border=THIN)
        ws2.row_dimensions[hdr_r].height = 16

        data_r    = hdr_r + 1
        bt_counts = df["business_type_name"].value_counts()
        max_cnt   = int(bt_counts.iloc[0]) if len(bt_counts) > 0 else 1
        BAR_MAX   = 20  # karakter bar maks di kolom D

        for idx, (tname, cnt) in enumerate(bt_counts.items()):
            pct      = f"{cnt / len(df) * 100:.1f}%"
            bar_len  = int(cnt / max_cnt * BAR_MAX)
            bar_str  = "█" * bar_len + "░" * (BAR_MAX - bar_len)
            bg_hex   = BT_PALETTE[idx % len(BT_PALETTE)]
            _ws2_cell(data_r, 1, value=str(tname),  size=10, fill_hex=bg_hex, border=THIN)
            _ws2_cell(data_r, 2, value=int(cnt),     size=10, fill_hex=bg_hex,
                      align="right", bold=True, border=THIN)
            _ws2_cell(data_r, 3, value=pct,          size=10, fill_hex=bg_hex,
                      align="center", border=THIN)
            _ws2_cell(data_r, 4, value=bar_str,      size=9,  fill_hex=bg_hex,
                      color="2E7D32", border=THIN)
            ws2.row_dimensions[data_r].height = 16
            data_r += 1

    # ── Lebar kolom sheet Ringkasan ───────────────────────────────────────────
    ws2.column_dimensions["A"].width = 44
    ws2.column_dimensions["B"].width = 12
    ws2.column_dimensions["C"].width = 10
    ws2.column_dimensions["D"].width = 28
    ws2.column_dimensions["E"].width = 6
    ws2.column_dimensions["F"].width = 6

    # ── Aktifkan sheet data utama saat buka file ──────────────────────────────
    wb.active = ws

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return out_path



# ==============================================================================
# EXPORT: SQL
# ==============================================================================

def sql_escape_val(v) -> str:
    if v is None or str(v) in ("None", "nan", "NaT", "", "NULL"):
        return "NULL"
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, (int, float)):
        try:
            if float(v) == int(float(v)):
                return str(int(v))
        except Exception:
            pass
        return str(v)
    s = str(v).replace("\\", "\\\\").replace("'", "\\'")
    return f"'{s}'"


def save_to_sql(df: pd.DataFrame, tabel: str, out_path: str) -> str:
    cols_str = ", ".join(f"`{c}`" for c in df.columns)

    lines = [
        "-- ======================================================================",
        f"-- Tabel      : {tabel}",
        f"-- Tanggal    : {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        f"-- Baris      : {len(df)}",
        f"-- Generator  : SQL Business Data Cleaner V4.0",
        f"-- Standard   : MySQL 8.x / MariaDB  |  Charset: utf8mb4",
        "-- ======================================================================",
        "",
        "SET NAMES utf8mb4;",
        "SET CHARACTER SET utf8mb4;",
        "SET FOREIGN_KEY_CHECKS = 0;",
        "SET SQL_MODE = 'NO_AUTO_VALUE_ON_ZERO';",
        "SET time_zone = '+07:00';",
        "",
        f"-- Truncate existing data",
        f"DELETE FROM `{tabel}`;",
        "",
        f"-- Insert cleaned data ({len(df)} rows)",
    ]

    for _, row in df.iterrows():
        vals = ", ".join(sql_escape_val(v) for v in row)
        lines.append(f"INSERT INTO `{tabel}` ({cols_str}) VALUES ({vals});")

    lines += [
        "",
        "SET FOREIGN_KEY_CHECKS = 1;",
        "",
        f"-- END OF FILE: {tabel}",
        "",
    ]

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_path


# ==============================================================================
# EXPORT: SQL DUMP — OPSI 2 (QUERY_MERCHANT)
# ==============================================================================

def save_to_sql_dump(df: pd.DataFrame, tabel: str, out_path: str) -> str:
    """
    Export DataFrame query_merchant ke file SQL siap-import.
    Kompatibel dengan phpMyAdmin, Laragon, MySQL 8 / MariaDB.
    - Hanya kolom query_merchant yang ditulis
    - Single-quote di-escape dengan backslash (\\' )
    - Header SET NAMES utf8mb4 disertakan
    """
    TARGET_COLS = [
        "merchant_id", "trainer_id", "trainer_name",
        "business_type_id", "business_type_name",
        "business_category_id", "business_category_new",
        "merchant_name", "merchant_owner_name",
    ]

    # Pastikan semua kolom ada (fallback None jika tidak tersedia)
    for c in TARGET_COLS:
        if c not in df.columns:
            df[c] = None

    cols_str = ", ".join(f"`{c}`" for c in TARGET_COLS)

    lines = [
        "-- ======================================================================",
        f"-- Tabel      : {tabel}",
        f"-- Tanggal    : {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        f"-- Baris      : {len(df)}",
        f"-- Generator  : SQL Business Data Cleaner V4.0  |  Opsi 2 — SQL Export",
        f"-- Standard   : MySQL 8.x / MariaDB  |  Charset: utf8mb4",
        "-- ======================================================================",
        "",
        "SET NAMES utf8mb4;",
        "SET CHARACTER SET utf8mb4;",
        "SET FOREIGN_KEY_CHECKS = 0;",
        "SET SQL_MODE = 'NO_AUTO_VALUE_ON_ZERO';",
        "SET time_zone = '+07:00';",
        "",
        f"-- Truncate existing data",
        f"DELETE FROM `{tabel}`;",
        "",
        f"-- Insert merchant data dengan kategorisasi baru ({len(df)} rows)",
    ]

    for _, row in df.iterrows():
        vals = ", ".join(sql_escape_val(row.get(c)) for c in TARGET_COLS)
        lines.append(f"INSERT INTO `{tabel}` ({cols_str}) VALUES ({vals});")

    lines += [
        "",
        "SET FOREIGN_KEY_CHECKS = 1;",
        "",
        f"-- END OF FILE: {tabel}",
        "",
    ]

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_path


# ==============================================================================
# TAMPILAN CLI — KOMPONEN UI
# ==============================================================================


BORDER_W = 68


# ── Panel helpers (konten di dalam box) ──────────────────────────────────────

def _strip_ansi(s: str) -> str:
    """Hapus kode ANSI dari string untuk menghitung panjang visual."""
    return re.sub(r"\033\[[0-9;]*m", "", s)


def _panel_pad(content: str, width: int) -> str:
    """Pad konten ke lebar lurus panel, mengabaikan kode ANSI."""
    visible_len = len(_strip_ansi(content))
    padding     = max(0, width - visible_len - 1)
    return content + " " * padding


def _print_panel_header(title: str, color_fn=None, width: int = 60):
    if color_fn is None:
        color_fn = clr_teal
    print(f"\n  {color_fn('┏' + '━' * width + '┓')}")
    inner = f" {clr_gold('◈')} {clr_bold(title)}"
    print(f"  {color_fn('┃')}{_panel_pad(inner, width)}{color_fn('┃')}")
    print(f"  {color_fn('┣' + '━' * width + '┫')}")


def _print_panel_row(content: str, width: int = 60, color_fn=None):
    if color_fn is None:
        color_fn = clr_teal
    print(f"  {color_fn('┃')}{_panel_pad(content, width)}{color_fn('┃')}")


def _print_panel_footer(color_fn=None, width: int = 60):
    if color_fn is None:
        color_fn = clr_teal
    print(f"  {color_fn('┗' + '━' * width + '┛')}")


def _print_table_cleaning(stats: dict, original: int, removed: int, final: int):
    """Render tabel hasil cleaning yang rapi dan berwarna."""
    COL1 = 38
    COL2 = 16

    def row_line(k, v):
        sv = str(v)
        if sv.startswith("✓"):
            v_fmt = clr_lime(sv)
            k_fmt = clr_white(k)
        else:
            try:
                n = int(sv)
                v_fmt = clr_orange(sv) if n > 0 else clr_dim(sv)
            except ValueError:
                v_fmt = clr_dim(sv)
            k_fmt = clr_white(k)
        k_pad = _panel_pad(k_fmt, COL1 + 2)
        v_pad = _panel_pad(v_fmt, COL2 + 4)
        return f"  {clr_lime('│')} {k_pad} {clr_lime('│')} {v_pad}{clr_lime('│')}"

    print(f"  {clr_lime('┌' + '─' * (COL1 + 3) + '┬' + '─' * (COL2 + 5) + '┐')}")
    # Title row
    title_content = f" {clr_gold('✦')} {clr_bold('HASIL CLEANING')}"
    title_pad = _panel_pad(title_content, COL1 + COL2 + 10)
    print(f"  {clr_lime('│')}{title_pad}{clr_lime('│')}")
    print(f"  {clr_lime('├' + '─' * (COL1 + 3) + '┼' + '─' * (COL2 + 5) + '┤')}")
    # Header
    hk = _panel_pad(clr_dim("  Operasi"), COL1 + 2)
    hv = _panel_pad(clr_dim("  Hasil"), COL2 + 4)
    print(f"  {clr_lime('│')} {hk} {clr_lime('│')} {hv}{clr_lime('│')}")
    print(f"  {clr_lime('├' + '─' * (COL1 + 3) + '┼' + '─' * (COL2 + 5) + '┤')}")
    for k, v in stats.items():
        print(row_line(k, v))
    print(f"  {clr_lime('├' + '─' * (COL1 + 3) + '┴' + '─' * (COL2 + 5) + '┤')}")
    # Summary rows
    def summary_row(label, value, vc=None):
        if vc is None:
            vc = clr_white
        lpad = _panel_pad(clr_dim(label), COL1 + COL2 + 5)
        print(f"  {clr_lime('│')} {lpad}  {vc(str(value))}")

    rm_color = clr_coral if removed > 0 else clr_dim
    print(f"  {clr_lime('│')}  {clr_dim('Baris awal    :')}  {clr_white(str(original))}")
    print(f"  {clr_lime('│')}  {clr_dim('Baris dihapus :')}  {rm_color(str(removed))}")
    print(f"  {clr_lime('│')}  {clr_dim('Baris bersih  :')}  {clr_lime(str(final))}")
    print(f"  {clr_lime('└' + '─' * (COL1 + COL2 + 9) + '┘')}")


def _print_distribusi_sektor(df: pd.DataFrame, color_fn=None):
    """Render distribusi sektor industri sebagai bar chart berwarna."""
    if color_fn is None:
        color_fn = clr_violet

    SEKTOR_ICONS = {
        "Makanan & Minuman": "🍜", "Perdagangan": "🛒", "Fashion & Pakaian": "👗",
        "Kecantikan": "💄", "Jasa": "🔧", "Kerajinan": "🎨", "Pertanian": "🌾",
        "Kehutanan": "🌲", "Peternakan": "🐄", "Perikanan": "🐟",
        "Properti": "🏠", "Industri": "🏭", "Transaksi Online": "💳", "Lainnya": "📦",
    }
    BAR_COLORS = [
        clr_lime, clr_teal, clr_sky, clr_cyan, clr_violet,
        clr_magenta, clr_orange, clr_gold, clr_mint, clr_pink,
        clr_blue, clr_coral, clr_info, clr_accent,
    ]

    sektor_col = "sektor_industri" if "sektor_industri" in df.columns else None
    if not sektor_col:
        return

    total  = len(df)
    counts = df[sektor_col].value_counts()

    BAR_W = 24
    COL_S = 28  # sektor column
    COL_B = BAR_W + 2  # bar column

    print()
    print(f"  {color_fn('┌' + '─' * (COL_S + 2) + '┬' + '─' * (COL_B + 2) + '┬' + '─' * 9 + '┐')}")
    title_str = f" {clr_gold('📊')} {clr_bold('DISTRIBUSI SEKTOR INDUSTRI')}"
    title_pad = _panel_pad(title_str, COL_S + COL_B + 14)
    print(f"  {color_fn('│')}{title_pad}{color_fn('│')}")
    print(f"  {color_fn('├' + '─' * (COL_S + 2) + '┼' + '─' * (COL_B + 2) + '┼' + '─' * 9 + '┤')}")

    h_sektor = _panel_pad(clr_dim("  Sektor"), COL_S + 2)
    h_bar    = _panel_pad(clr_dim("  Bar"), COL_B + 2)
    h_pct    = clr_dim("    %")
    print(f"  {color_fn('│')}{h_sektor}{color_fn('│')}{h_bar}{color_fn('│')} {h_pct} {color_fn('│')}")
    print(f"  {color_fn('├' + '─' * (COL_S + 2) + '┼' + '─' * (COL_B + 2) + '┼' + '─' * 9 + '┤')}")

    for idx, (ind, cnt) in enumerate(counts.items()):
        cfn   = BAR_COLORS[idx % len(BAR_COLORS)]
        icon  = SEKTOR_ICONS.get(str(ind), "  ")
        filled = int(cnt / total * BAR_W)
        bar   = cfn("█" * filled) + clr_dim("░" * (BAR_W - filled))
        pct   = f"{cnt / total * 100:5.1f}%"
        label = f"  {icon} {str(ind)}"

        s_col = _panel_pad(clr_white(label), COL_S + 2)
        b_col = _panel_pad(f"  {bar}", COL_B + 2)
        print(f"  {color_fn('│')}{s_col}{color_fn('│')}{b_col}{color_fn('│')} {cfn(pct)} {color_fn('│')}")

    print(f"  {color_fn('└' + '─' * (COL_S + 2) + '┴' + '─' * (COL_B + 2) + '┴' + '─' * 9 + '┘')}")


# ── Banner ────────────────────────────────────────────────────────────────────

def banner():
    """Banner CLI dengan gradient palsu menggunakan warna berbeda per baris."""
    W = BORDER_W
    now = datetime.now().strftime("%A, %d %B %Y  |  %H:%M:%S WIB")

    print()

    # ── Baris atas ─────────────────────────────────────────────────────────
    print(f"  {clr_teal('╔' + '═' * W + '╗')}")

    # ── Logo baris 1 ───────────────────────────────────────────────────────
    row1     = f" ⚡ SQL Business Data Cleaner"
    badge    = f"  V4.0"
    edition  = f"  ║ UMKM Edition ║"
    raw_r1   = row1 + badge + "  " + edition
    pad1     = W - len(raw_r1) - 1
    line1    = (clr_title(row1) + clr_gold(badge) +
                clr_dim("  ") + clr_accent(edition) +
                " " * max(pad1, 0))
    print(f"  {clr_teal('║')}{line1}{clr_teal('║')}")

    # ── Logo baris 2 (sub-title) ───────────────────────────────────────────
    row2   = f"   Data Quality Engine  ╴  Cleaning & Kategorisasi"
    pad2   = W - len(row2) - 1
    print(f"  {clr_teal('║')}{clr_sky(row2)}{' ' * max(pad2, 0)}{clr_teal('║')}")

    # ── Separator ──────────────────────────────────────────────────────────
    print(f"  {clr_teal('╠' + '═' * W + '╣')}")

    # ── Waktu ──────────────────────────────────────────────────────────────
    row3   = f"   🕐 {now}"
    pad3   = W - len(row3) - 1
    print(f"  {clr_teal('║')}{clr_dim(row3)}{' ' * max(pad3, 0)}{clr_teal('║')}")

    # ── Info Python & versi ────────────────────────────────────────────────
    pyver  = f"Python {sys.version.split()[0]}"
    row4   = f"   by Data Team  ·  {pyver}  ·  MySQL / MariaDB"
    pad4   = W - len(row4) - 1
    print(f"  {clr_teal('║')}{clr_dim(row4)}{' ' * max(pad4, 0)}{clr_teal('║')}")

    # ── Baris bawah ────────────────────────────────────────────────────────
    print(f"  {clr_teal('╚' + '═' * W + '╝')}")
    print()


# ── Utilitas umum ─────────────────────────────────────────────────────────────

def section_header(title: str, icon: str = "◈"):
    """Section header dengan garis berwarna."""
    inner = f" {icon}  {title} "
    bar   = "─" * (len(inner) + 2)
    print(f"\n  {clr_gold('╔' + bar + '╗')}")
    print(f"  {clr_gold('║')} {clr_bold(inner)} {clr_gold('║')}")
    print(f"  {clr_gold('╚' + bar + '╝')}")


def step_label(n: int, total: int, label: str):
    """Label langkah bergaya dengan progress indicator."""
    pct    = n / total
    filled = int(pct * 20)
    bar    = clr_sky("▓" * filled) + clr_dim("░" * (20 - filled))
    badge  = clr_gold(f" STEP {n}/{total} ")
    print(f"\n  {bg_dark(badge)} {clr_bold(label)}")
    print(f"  {clr_dim('  ')}[{bar}{clr_dim(']')}  {clr_dim(f'{int(pct*100)}%')}")
    print(f"  {clr_dim('  ' + '╌' * 52)}")


def status_badge(level: str, message: str):
    """
    Badge status berwarna di depan pesan.
    level: 'OK' | 'WARN' | 'ERR' | 'INFO'
    """
    badges = {
        "OK"  : clr_lime("  ✔ "),
        "WARN": clr_warn("  ⚠ "),
        "ERR" : clr_err("  ✗ "),
        "INFO": clr_sky("  ℹ "),
    }
    icon = badges.get(level.upper(), clr_dim("  · "))
    print(f"  {icon} {message}")


def divider(style: str = "thin"):
    if style == "double":
        print(clr_dim("  " + "═" * BORDER_W))
    elif style == "thick":
        print(clr_teal("  " + "━" * BORDER_W))
    else:
        print(clr_dim("  " + "─" * BORDER_W))


def success_box(label: str, path: str, rows: int, elapsed: float = 0.0):
    """Kotak sukses berwarna kuat dengan animasi."""
    W     = 64
    fname = os.path.basename(path)
    fdir  = os.path.dirname(path) or "."
    t_str = f"{elapsed:.2f} detik"

    print()
    print(f"  {clr_lime('╔' + '═' * W + '╗')}")

    # Header sukses
    head_txt = f"  ✔  PROSES SELESAI — OUTPUT BERHASIL DIBUAT"
    head_pad = W - len(head_txt) - 1
    head_col = clr_bold("  ") + clr_lime("✔") + clr_bold("  PROSES SELESAI") + " " + clr_dim("—") + " " + clr_gold("OUTPUT BERHASIL DIBUAT")
    head_full = _panel_pad(head_col, W)
    print(f"  {clr_lime('║')}{head_full}{clr_lime('║')}")
    print(f"  {clr_lime('╠' + '═' * W + '╣')}")

    info_rows = [
        ("Format  ", label,                  clr_cyan),
        ("File    ", fname,                  clr_white),
        ("Folder  ", fdir[:W - 18],          clr_sky),
        ("Baris   ", str(rows),              clr_lime),
        ("Durasi  ", t_str,                  clr_gold),
    ]
    _VBAR = '║'
    _BOT  = '╚' + '═' * W + '╝'
    for key, val, vcol in info_rows:
        row_col  = f"  {clr_dim(key + ':')} {vcol(val)}"
        row_full = _panel_pad(row_col, W)
        print(f"  {clr_lime(_VBAR)}{row_full}{clr_lime(_VBAR)}")

    print(f"  {clr_lime(_BOT)}")
    print()


# ── Input helpers ────────────────────────────────────────────────────────────

def ask_file(prompt: str, required: bool = True) -> str | None:
    """Minta user memasukkan path file .sql."""
    _TL = '┌─'
    _BL = '└❯ '
    while True:
        raw = input(
            f"\n  {clr_teal(_TL)} {clr_bold(prompt)}\n"
            f"  {clr_teal(_BL)}"
        ).strip().strip('"').strip("'")

        if raw == "" and not required:
            return None
        if not raw:
            status_badge("ERR", clr_err("Masukkan path file yang valid."))
            continue
        if not os.path.exists(raw):
            status_badge("ERR", clr_err(f"File tidak ditemukan: '{raw}'"))
            continue
        if not raw.lower().endswith(".sql"):
            status_badge("ERR", clr_err("File harus berformat .sql  (contoh: data.sql)"))
            continue
        status_badge("OK", f"{clr_dim('File ditemukan:')} {clr_white(os.path.basename(raw))}")
        return raw


def ask_menu(prompt: str, choices: list) -> str:
    """Minta user memilih pilihan numerik."""
    while True:
        val = input(
            f"\n  {clr_teal('┌─')} {clr_bold(prompt)}\n"
            f"  {clr_teal('└❯ ')}"
        ).strip()
        if val in choices:
            return val
        status_badge("WARN", clr_warn(f"Pilihan tidak valid. Masukkan: {' | '.join(choices)}"))


# ── Menu utama & format ────────────────────────────────────────────────────────

def print_menu_opsi_utama():
    section_header("PILIH OPERASI", "🛠")
    print()
    # Opsi 1
    print(f"  {bg_blue('  1  ')}  {clr_title('Cleaning Database SQL')}")
    print(f"  {clr_dim('         ▸ Hapus NULL, junk, duplikat, koreksi ejaan otomatis')}")
    print()
    # Opsi 2
    print(f"  {bg_cyan('  2  ')}  {clr_title('Kategorisasi Merchant + SQL Export')}")
    print(f"  {clr_dim('         ▸ Input: 3 file SQL (business_type + business_category + merchant)')}")
    print(f"  {clr_dim('         ▸ Smart matching pada baris Uncategorized — Zero Data Loss')}")
    print(f"  {clr_dim('         ▸ Output: SQL siap-import atau Excel dengan distribusi sektor')}")
    print()
    # Opsi 3
    print(f"  {bg_magenta('  3  ')}  {clr_magenta('Kategorisasi Makro (business_type_name)')}")
    print(f"  {clr_dim('         ▸ Kelompokkan tipe bisnis spesifik ke kategori makro (F&B, Jasa, Sembako, dll.)')}")
    print()


def print_menu_format_output(opsi_utama: str):
    section_header("PILIH FORMAT OUTPUT", "💾")
    print()
    # Excel selalu tersedia
    print(f"  {bg_blue('  1  ')}  {clr_title('Excel (.xlsx)')}  {clr_dim('→  folder:')} {clr_gold('xcle/')}")
    print(f"  {clr_dim('         ▸ Warna per sektor, ringkasan distribusi, auto-width kolom')}")
    print()
    # SQL
    if opsi_utama == "2":
        print(f"  {bg_blue('  2  ')}  {clr_title('SQL   (.sql)')}  {clr_dim('→  folder:')} {clr_gold('output/')}")
        print(f"  {clr_dim('         ▸ Siap import ke MySQL / phpMyAdmin — charset utf8mb4')}")
    else:
        print(f"  {bg_blue('  2  ')}  {clr_title('SQL   (.sql)')}  {clr_dim('→  folder:')} {clr_gold('sql/')}")
        print(f"  {clr_dim('         ▸ Siap import ke MySQL / MariaDB — SET NAMES utf8mb4')}")
    print()


# ==============================================================================
# MAIN
# ==============================================================================

def main():
    banner()

    script_dir = os.path.dirname(os.path.abspath(__file__))
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # ── STEP 1: Pilih operasi ──────────────────────────────────────────────────
    step_label(1, 4, "Pilih Operasi")
    print_menu_opsi_utama()
    opsi_utama = ask_menu("Pilihan Anda (1 / 2 / 3)", ["1", "2", "3"])

    # ── STEP 2: Input file ────────────────────────────────────────────────────
    step_label(2, 4, "Input File SQL")

    if opsi_utama == "1":
        print(f"  {clr_dim('  Masukkan 1 file SQL yang ingin dibersihkan.')}")
        f1 = ask_file("Path file SQL")

        sp = Spinner("Membaca file SQL...")
        sp.start()
        try:
            df1, tabel1, _ = parse_sql_file(f1)
            sp.stop(success=True)
        except ValueError as e:
            sp.stop(success=False)
            status_badge("ERR", clr_err(str(e)))
            sys.exit(1)
        status_badge("OK", f"{clr_dim('Berhasil dimuat :')} {clr_gold(str(len(df1)))} baris, {clr_gold(str(len(df1.columns)))} kolom")

    elif opsi_utama == "2":  # Rule-Based Merchant Categorization
        print(f"  {bg_cyan(' INFO ')} {clr_sky('Opsi 2 membutuhkan')} {clr_bold('1 file SQL')} {clr_sky('(merchant target):')}")
        print(f"  {clr_dim('  ▸ File :')} data_sales_merchant.sql     {clr_dim('(data merchant yang akan dikategorisasi)')}")
        print(f"  {clr_dim('  ▸ Engine: BUSINESS_RULES')} {clr_lime(str(len(BUSINESS_RULES)))} {clr_dim('kategori hardcoded — tidak perlu file master')}")

        f1 = ask_file("File Merchant SQL (data_sales_merchant.sql)")

    else:  # opsi 3 — Macro Categorization
        print(f"  {bg_magenta(' INFO ')} {clr_accent('Opsi 3 membutuhkan')} {clr_bold('1 file SQL')} {clr_accent('(merchant target):')}")
        print(f"  {clr_dim('  ▸ Kolom wajib :')} business_type_name")
        print(f"  {clr_dim('  ▸ Metode      :')} keyword matching (lowercase) ke {clr_lime(str(len(MAKRO_KEYWORD_MAP)))} kategori makro")

        f1 = ask_file("File Merchant SQL (untuk kategorisasi makro)")

    # ── STEP 3: Pilih format output ───────────────────────────────────────────
    step_label(3, 4, "Pilih Format Output")
    print_menu_format_output(opsi_utama)

    opsi_output = ask_menu("Pilihan format output (1 atau 2)", ["1", "2"])

    # ── STEP 4: Proses & simpan ───────────────────────────────────────────────
    step_label(4, 4, "Memproses & Menyimpan Data")

    base_name = os.path.splitext(os.path.basename(f1))[0]
    _t_start  = time.time()

    if opsi_utama == "1":
        print(f"  {bg_blue(' MODE ')} {clr_title('Standard SQL Database Cleaning')}\n")
        # standard_sql_cleaning sudah mencetak output sendiri — tidak perlu dibungkus spinner
        df_result  = standard_sql_cleaning(df1.copy(), tabel1)
        tabel_out  = tabel1
        sheet_name = "SQL Cleaned"
        mode_label = "cleaning"
    elif opsi_utama == "2":
        print(f"  {bg_cyan(' MODE ')} {clr_title('Rule-Based Merchant Categorization — BUSINESS_RULES Engine')}\n")
        try:
            df_result, tabel_out, _stats = merchant_categorization_pipeline(f1)
        except ValueError as e:
            status_badge("ERR", clr_err(str(e)))
            sys.exit(1)
        sheet_name = "Merchant Kategorisasi"
        mode_label = "kategorisasi"

    else:  # opsi 3
        print(f"  {bg_magenta(' MODE ')} {clr_magenta('Pengkategorian Makro berbasis business_type_name')}\n")
        try:
            df_result, tabel_out, _stats = macro_categorization_pipeline(f1)
        except ValueError as e:
            status_badge("ERR", clr_err(str(e)))
            sys.exit(1)
        sheet_name = "Makro Kategorisasi"
        mode_label = "makro"

    _elapsed = time.time() - _t_start

    # ── Simpan output ──────────────────────────────────────────────────────────
    print()
    divider("thick")

    if opsi_output == "1":
        out_dir  = os.path.join(script_dir, "xcle")
        out_name = f"{base_name}_{ts}.xlsx"
        out_path = os.path.join(out_dir, out_name)
        os.makedirs(out_dir, exist_ok=True)

        # ── Info pra-simpan ────────────────────────────────────────────────────
        W_info = 64
        print(f"  {clr_gold('┌' + '─' * W_info + '┐')}")
        _hdr = f" {clr_gold('💾')} {clr_bold('MENYIMPAN OUTPUT EXCEL')}"
        print(f"  {clr_gold('│')}{_panel_pad(_hdr, W_info)}{clr_gold('│')}")
        print(f"  {clr_gold('├' + '─' * W_info + '┤')}")
        _r1 = f"  {clr_dim('File    :')} {clr_white(out_name)}"
        _r2 = f"  {clr_dim('Folder  :')} {clr_sky(out_dir)}"
        _r3 = f"  {clr_dim('Baris   :')} {clr_lime(str(len(df_result)))}"
        _r4 = f"  {clr_dim('Sheet   :')} {clr_cyan(sheet_name)}"
        for _r in [_r1, _r2, _r3, _r4]:
            print(f"  {clr_gold('│')}{_panel_pad(_r, W_info)}{clr_gold('│')}")
        print(f"  {clr_gold('└' + '─' * W_info + '┘')}")
        print()

        sp_save = Spinner(f"Membuat file Excel  ({len(df_result):,} baris)...")
        sp_save.start()
        save_to_excel(df_result, out_path, sheet_title=sheet_name, mode=mode_label)
        sp_save.stop(success=True)
        success_box("Excel (.xlsx)", out_path, len(df_result), _elapsed)

    else:
        if opsi_utama == "2":
            out_dir  = os.path.join(script_dir, "output")
            out_name = "data_sales_merchant.sql"
        elif opsi_utama == "3":
            out_dir  = os.path.join(script_dir, "output")
            out_name = f"{base_name}_makro_{ts}.sql"
        else:
            out_dir  = os.path.join(script_dir, "SQL")
            out_name = f"{base_name}_clean_{ts}.sql"
        out_path = os.path.join(out_dir, out_name)
        os.makedirs(out_dir, exist_ok=True)

        sp_save = Spinner("Membuat file SQL...")
        sp_save.start()
        if opsi_utama == "2":
            save_to_sql_dump(df_result, tabel_out, out_path)
        else:
            save_to_sql(df_result, tabel_out, out_path)
        sp_save.stop(success=True)
        success_box("SQL (.sql)", out_path, len(df_result), _elapsed)

    # ── Ringkasan distribusi sektor / kategori ────────────────────────────────
    sektor_col = ("sektor_industri" if "sektor_industri" in df_result.columns else
                  "industri_final"  if "industri_final"  in df_result.columns else None)

    if sektor_col and mode_label == "cleaning":
        _print_distribusi_sektor(df_result, color_fn=clr_gold)

    # ── Untuk Opsi 2 (kategorisasi), tampilkan distribusi business_type_name ──
    if mode_label == "kategorisasi" and "business_type_name" in df_result.columns:
        bt_counts  = df_result["business_type_name"].value_counts()
        total_rows = len(df_result)
        W_dist = 64
        print()
        print(f"  {clr_cyan('┌' + '─' * W_dist + '┐')}")
        _dt = f" {clr_gold('📊')} {clr_bold('DISTRIBUSI TIPE BISNIS HASIL KATEGORISASI')}"
        print(f"  {clr_cyan('│')}{_panel_pad(_dt, W_dist)}{clr_cyan('│')}")
        print(f"  {clr_cyan('├' + '─' * W_dist + '┤')}")
        BAR_COLORS_DIST = [
            clr_lime, clr_teal, clr_sky, clr_cyan, clr_violet,
            clr_magenta, clr_orange, clr_gold, clr_mint, clr_pink,
        ]
        BAR_W_DIST = 18
        COL_N_DIST = 30
        for idx, (tname, cnt) in enumerate(bt_counts.head(15).items()):
            cfn    = BAR_COLORS_DIST[idx % len(BAR_COLORS_DIST)]
            filled = int(cnt / total_rows * BAR_W_DIST)
            bar    = cfn("█" * filled) + clr_dim("░" * (BAR_W_DIST - filled))
            pct    = f"{cnt / total_rows * 100:5.1f}%"
            label  = str(tname)[:COL_N_DIST]
            _row   = f"  {clr_white(_panel_pad(label, COL_N_DIST))}  [{bar}]  {cfn(pct)}  {clr_dim(str(cnt))}"
            print(f"  {clr_cyan('│')}{_panel_pad(_row, W_dist)}{clr_cyan('│')}")
        if len(bt_counts) > 15:
            _more = f"  {clr_dim(f'... dan {len(bt_counts) - 15} tipe bisnis lainnya')}"
            print(f"  {clr_cyan('│')}{_panel_pad(_more, W_dist)}{clr_cyan('│')}")
        print(f"  {clr_cyan('└' + '─' * W_dist + '┘')}")

    # ── Untuk Opsi 3 (makro), tampilkan distribusi makro_kategori ─────────────
    if mode_label == "makro" and "makro_kategori" in df_result.columns:
        mk_counts  = df_result["makro_kategori"].value_counts()
        total_rows = len(df_result)
        W_dist = 64
        print()
        print(f"  {clr_accent('┌' + '─' * W_dist + '┐')}")
        _dt = f" {clr_gold('📊')} {clr_bold('DISTRIBUSI KATEGORI MAKRO HASIL PEMETAAN')}"
        print(f"  {clr_accent('│')}{_panel_pad(_dt, W_dist)}{clr_accent('│')}")
        print(f"  {clr_accent('├' + '─' * W_dist + '┤')}")
        BAR_COLORS_MAKRO = [
            clr_magenta, clr_violet, clr_pink, clr_lime, clr_teal,
            clr_sky, clr_orange, clr_gold, clr_coral, clr_mint,
        ]
        BAR_W_MAKRO = 18
        COL_N_MAKRO = 32
        for idx, (mkname, cnt) in enumerate(mk_counts.items()):
            cfn    = BAR_COLORS_MAKRO[idx % len(BAR_COLORS_MAKRO)]
            filled = int(cnt / total_rows * BAR_W_MAKRO)
            bar    = cfn("█" * filled) + clr_dim("░" * (BAR_W_MAKRO - filled))
            pct    = f"{cnt / total_rows * 100:5.1f}%"
            label  = str(mkname)[:COL_N_MAKRO]
            _row   = f"  {clr_white(_panel_pad(label, COL_N_MAKRO))}  [{bar}]  {cfn(pct)}  {clr_dim(str(cnt))}"
            print(f"  {clr_accent('│')}{_panel_pad(_row, W_dist)}{clr_accent('│')}")
        print(f"  {clr_accent('└' + '─' * W_dist + '┘')}")

    # ── Footer penutup ────────────────────────────────────────────────────────
    divider("double")
    print(f"  {clr_dim('SQL Business Data Cleaner')}  {clr_teal('V4.0')}  "
          f"{clr_dim('|')}  {clr_dim('UMKM Data Quality Engine')}")
    tnow = datetime.now().strftime("%H:%M:%S WIB")
    print(f"  {clr_dim('Selesai pukul')} {clr_gold(tnow)}  "
          f"{clr_dim('|')}  {clr_dim('Durasi total:')} {clr_lime(f'{_elapsed:.2f} detik')}")
    divider("double")
    print()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print(f"\n\n  {bg_yellow(' INFO ')} {clr_warn('Dibatalkan oleh pengguna.')}\n")
        sys.exit(0)
    except Exception as e:
        print(f"\n  {bg_red(' FATAL ERROR ')} {clr_err(str(e))}\n")
        import traceback
        traceback.print_exc()
        sys.exit(1)