#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
core/schema.py — satu sumber kebenaran untuk kosakata kolom

MASALAH YANG DICEGAH FILE INI
-----------------------------
Tiga kali kita menemukan pola yang sama di builder v11:

    operator     diurai dari 2 sumber  ->  dibuang di FINAL_COLUMNS / cache
    macro_micro  diurai dari 1 sumber  ->  tidak ada di FINAL_COLUMNS
    site_type    diurai dari 3 sumber  ->  tidak ada di FINAL_COLUMNS,
                                           0 kemunculan di logika

Bug TQL SF/XL, miss-logic IBC/Macro, dan mode historical yang tak berguna
ketiganya lahir dari satu penyakit ini — bukan tiga masalah terpisah.

Penyebabnya struktural: HEADER_MAP dan FINAL_COLUMNS adalah dua daftar
terpisah yang tidak pernah saling diperiksa. Menambah entri di HEADER_MAP
terasa seperti "menambah dukungan kolom", padahal tanpa entri padanan di
FINAL_COLUMNS kolomnya menguap tanpa suara.

FIELD_REGISTRY di bawah menyatukan keduanya. Setiap field dideklarasikan
sekali, lengkap dengan dari mana ia datang dan sampai mana ia harus hidup.
Lalu verify_registry() menolak keadaan yang tidak konsisten — dijalankan saat
impor, sehingga kebocoran seperti di atas tidak bisa lolos ke produksi.

    from core.schema import verify_registry
    verify_registry()      # angkat SchemaError kalau ada yang bocor

CARA MENAMBAH FIELD BARU
    Tambahkan satu entri Field(...) di FIELD_REGISTRY. Itu saja.
    Peta rename, daftar kolom output, dan pemeriksaan konsistensi ikut
    menyesuaikan sendiri.
"""

from __future__ import annotations

from dataclasses import dataclass, field as dc_field
from typing import Iterable


class SchemaError(RuntimeError):
    """Diangkat ketika deklarasi field tidak konsisten."""


# ════════════════════════════════════════════════════════════════════════════
#  Sejauh mana sebuah field harus hidup
# ════════════════════════════════════════════════════════════════════════════
#
#   PARSE_ONLY  hanya dipakai antara, sengaja tidak disimpan
#   SITEREF     harus muncul di safe_siteref_cell_level.csv
#   CACHE       harus ikut ke siteref_cache.json (dipakai saat runtime)
#   OUTPUT      harus muncul di Excel yang diserahkan ke RNO
#
# CACHE menyiratkan SITEREF: sesuatu tidak bisa masuk cache kalau ia tidak
# selamat sampai siteref. verify_registry() menegakkan itu.

PARSE_ONLY, SITEREF, CACHE, OUTPUT = "parse_only", "siteref", "cache", "output"


@dataclass(frozen=True)
class Field:
    name: str                      # nama kanonikal internal
    reach: str                     # PARSE_ONLY | SITEREF | CACHE | OUTPUT
    sources: tuple = ()            # nama kolom di file sumber (varian sekaligus)
    why: str = ""                  # kenapa field ini ada — wajib untuk CACHE+
    dtype: str = "str"             # str | num | date | bool

    def __post_init__(self):
        if self.reach not in (PARSE_ONLY, SITEREF, CACHE, OUTPUT):
            raise SchemaError(f"{self.name}: reach tidak dikenal {self.reach!r}")


# ════════════════════════════════════════════════════════════════════════════
#  REGISTRY
# ════════════════════════════════════════════════════════════════════════════
#
# Varian nama sumber ditulis LENGKAP dan berdampingan, bukan diganti. Sheet
# referensi terus berevolusi ('Keep/Drop' -> 'Keep/Drop  (Ver 1.7 24 Jul 25)'),
# dan file revisi lama masih beredar. Mencocokkan beberapa varian sekaligus
# jauh lebih murah daripada menebak revisi mana yang sedang dipegang pengguna.

FIELD_REGISTRY: tuple[Field, ...] = (

    # ── Identitas sel ────────────────────────────────────────────────────
    Field("moentity", OUTPUT, ("MOEntity", "CellName", "Cell Name", "CELLNAME"),
          "kunci join ke seluruh data KPI"),
    Field("tower_id", CACHE, ("Tower_ID_2", "Tower ID", "TowerID", "Final TowerID"),
          "pengelompokan sel ke site; dipakai TQL Generator"),
    Field("site_id", CACHE, ("SiteID", "Site ID"),
          "kunci pencocokan ke pairing dan sequence"),
    Field("cluster", OUTPUT, ("Cluster", "Cluster Name", "New Cluster Name",
                              "New Cluster Name 20250714", "HTI Cluster Name"),
          "menentukan pemecahan file output per cluster"),

    # ── Yang selama ini bocor ────────────────────────────────────────────
    # Ketiganya diurai builder v11 lalu dibuang. Sekarang dideklarasikan
    # sampai CACHE, dan verify_registry() akan berteriak kalau hilang lagi.
    Field("operator", CACHE, ("Operator", "(4G Cell FDD)Operator",
                              "(4G Cell FDD_SF)Operator"),
          "memisahkan XL dari SF; tanpa ini TQL SF memuat nama sel XL"),
    Field("site_type", CACHE, ("Site Type", "BTS Type", "Macro/Micro",
                               "Site Type Detail"),
          "membedakan Macro dari IBC per SEL — satu-satunya sumber dengan "
          "granularitas yang benar untuk miss-logic IBC/Macro"),
    Field("site_id_sf", CACHE, ("Site ID SF", "SiteID_SF"),
          "padanan SF dari sebuah site XL; dipakai memperingatkan 'SF tertinggal'"),
    Field("site_id_xl", CACHE, ("New XL ID", "NewXLID", "LTE SITE ID", "Site ID XL"),
          "kunci join ke sheet sequence"),

    # ── Pairing ──────────────────────────────────────────────────────────
    Field("pairing_role", CACHE, ("Keep/Drop", "Keep/Drop  (Ver 1.6)",
                                  "Keep/Drop  (Ver 1.7 24 Jul 25)",
                                  "HTI Keep/ Drop Update", "Keep/Drop PMO"),
          "KEEP atau DROP; ambigu bila satu site punya dua peran"),
    Field("pairing_keep_site_id", CACHE, ("Pairing Keep Site ID", "Keep Site ID"),
          "pasangan yang dipertahankan"),
    Field("pairing_drop_site_id", CACHE, ("Drop Site ID", "Pairing Drop Site ID"),
          "pasangan yang dilepas"),

    # ── MOCN ─────────────────────────────────────────────────────────────
    Field("mocn_status", CACHE, ("NR_MOCN", "NR/MOCN Detail", "NR/MOCN?"),
          "status MOCN saat snapshot"),
    Field("mocn_datetime", CACHE, ("MOCN Date", "MOCN_Date_Tower", "MOCN Date Auto"),
          "batas waktu perpindahan vendor; wajib untuk mode historical",
          dtype="date"),
    Field("vendor_before", CACHE, ("Existing Vendor", "Vendor"),
          "vendor sebelum MOCN"),
    Field("vendor_after", CACHE, ("Final Vendor", "Final RAN Vendor Area"),
          "vendor sesudah MOCN"),

    # ── Atribut radio ────────────────────────────────────────────────────
    Field("system", OUTPUT, ("(4G Cell FDD)System", "(4G Cell FDD_SF)System"),
          "FDD atau TDD"),
    Field("txrxmode", OUTPUT, ("(4G Cell FDD)TxRxMode", "TxRx Mode",
                               "(4G Cell FDD_SF)TxRxMode"),
          "konfigurasi antena"),
    Field("band", OUTPUT, ("(4G Cell FDD)BAND", "Band", "(4G Cell FDD_SF)Band"),
          "pita frekuensi", dtype="num"),

    # ── Sengaja tidak disimpan ───────────────────────────────────────────
    # Dideklarasikan eksplisit supaya jelas ini KEPUTUSAN, bukan kelupaan.
    # Inilah bedanya dengan keadaan sekarang: sebelumnya tidak ada cara
    # membedakan "sengaja dibuang" dari "bocor tanpa sadar".
    Field("longitude", PARSE_ONLY, ("Longitude", "Long"),
          "hanya untuk deteksi site kembar saat QC", dtype="num"),
    Field("latitude", PARSE_ONLY, ("Latitude", "Lat", "Lattitude"),
          "hanya untuk deteksi site kembar saat QC", dtype="num"),
    Field("activity", PARSE_ONLY, ("Activity", "Flag activity", "Flag_Activity"),
          "dipakai memfilter baris mati, tidak perlu ikut ke output"),
)


# ════════════════════════════════════════════════════════════════════════════
#  Turunan — jangan tulis manual, semuanya diturunkan dari registry
# ════════════════════════════════════════════════════════════════════════════

_BY_NAME = {f.name: f for f in FIELD_REGISTRY}

#: nama kolom sumber (huruf besar, dirapikan) -> nama kanonikal
RENAME_MAP: dict[str, str] = {}
for _f in FIELD_REGISTRY:
    for _s in _f.sources:
        RENAME_MAP[" ".join(str(_s).upper().split())] = _f.name


def canon(source_col) -> str | None:
    """Nama kanonikal untuk sebuah kolom sumber, atau None kalau tak dikenal.

    Pencocokan mengabaikan huruf besar-kecil dan spasi berlebih. Itu bukan
    kemewahan: sheet referensi memuat 'Keep/Drop  (Ver 1.6)' dengan DUA spasi,
    dan nilai 'Non-macro' hidup berdampingan dengan 'Non-Macro'.
    """
    return RENAME_MAP.get(" ".join(str(source_col).upper().split()))


def fields_reaching(*reaches: str) -> tuple[str, ...]:
    return tuple(f.name for f in FIELD_REGISTRY if f.reach in reaches)


SITEREF_COLUMNS = fields_reaching(SITEREF, CACHE, OUTPUT)
CACHE_FIELDS = fields_reaching(CACHE, OUTPUT)
OUTPUT_FIELDS = fields_reaching(OUTPUT)


# ════════════════════════════════════════════════════════════════════════════
#  Profil periode
# ════════════════════════════════════════════════════════════════════════════
# Tidak ada field date_basis: rumus default RNO adalah =TEXT(C2,"mm/dd/yyyy")
# atas kolom Time, jadi basisnya SELALU kalender. Operational Day hanya
# relevan untuk split mode, yang sudah tidak dipakai.

@dataclass(frozen=True)
class PeriodProfile:
    name: str
    has_hour: bool
    time_format: str


PERIOD_PROFILES = {
    "HOURLY":    PeriodProfile("HOURLY",    True,  "m/d/yy h:mm"),
    "BUSY_HOUR": PeriodProfile("BUSY_HOUR", True,  "m/d/yy h:mm"),
    "DAILY":     PeriodProfile("DAILY",     False, "m/d/yy"),
    "WEEKLY":    PeriodProfile("WEEKLY",    False, "m/d/yy"),
    "PICO":      PeriodProfile("PICO",      False, "m/d/yy"),
    # UNKNOWN konservatif: pertahankan Hour. Kalau periode gagal terdeteksi,
    # lebih baik menulis kolom kosong daripada membuang dimensi jam yang
    # mungkin ada isinya.
    "UNKNOWN":   PeriodProfile("UNKNOWN",   True,  "m/d/yy h:mm"),
}


def profile_for(period) -> PeriodProfile:
    return PERIOD_PROFILES.get(str(period or "").strip().upper(),
                               PERIOD_PROFILES["UNKNOWN"])


# ════════════════════════════════════════════════════════════════════════════
#  Nilai — normalisasi
# ════════════════════════════════════════════════════════════════════════════

#: Nilai site_type -> kategori kanonikal.
#: 'Non-macro' (1.729 baris) dan 'Non-Macro' (16 baris) hidup berdampingan di
#: sheet Rinjani. Pencocokan huruf-persis melewatkan 16 baris tanpa suara —
#: itulah alasan normalisasi ini ada.
SITE_TYPE_CANON = {
    "MACRO": "MACRO",
    "NON-MACRO": "NON_MACRO", "NONMACRO": "NON_MACRO", "NON MACRO": "NON_MACRO",
    "IBC": "IBC", "INDOOR": "IBC", "DAS": "IBC",
    "MICRO": "MICRO", "PICO": "PICO", "FEMTO": "FEMTO",
    "TX REPEATER": "REPEATER", "RF REPEATER": "REPEATER",
    "POI": "POI", "ASSET ONLY": "ASSET_ONLY",
}

OPERATOR_CANON = {
    "XL": "XL", "XL AXIATA": "XL", "XLA": "XL",
    "SF": "SF", "SMART": "SF", "SMARTFREN": "SF", "SMARTFREN TELECOM": "SF",
}

PAIRING_ROLE_CANON = {
    "KEEP": "KEEP", "DROP": "DROP",
    "TAKE OUT FROM DB": "TAKE_OUT", "PLANNING REFERENCE": "PLANNING_REF",
}


def normalize(field_name: str, value):
    """Rapikan sebuah nilai memakai tabel kanonikal field tersebut.

    Nilai yang tidak dikenal dikembalikan APA ADANYA dalam huruf besar,
    tidak dipaksa ke kategori terdekat. Menebak akan menghasilkan kesalahan
    senyap; nilai tak dikenal yang lolos akan tertangkap di QC.
    """
    if value is None:
        return None
    s = " ".join(str(value).upper().split())
    if not s or s in ("NAN", "-", "NONE"):
        return None
    table = {"site_type": SITE_TYPE_CANON, "operator": OPERATOR_CANON,
             "pairing_role": PAIRING_ROLE_CANON}.get(field_name)
    return table.get(s, s) if table else s


# ════════════════════════════════════════════════════════════════════════════
#  Cluster
# ════════════════════════════════════════════════════════════════════════════

import re as _re

_CANON_CLUSTER = _re.compile(r"^H_\d{2}\.\d{2}_CL\d+_")


def is_canonical_cluster(s) -> bool:
    """Apakah bentuknya H_XX.XX_CLNN_Area.

    PERINGATAN: ini hanya menguji BENTUK, bukan KEANGGOTAAN.
    'H_36.03_CL99_Tangerang' lolos di sini walaupun cluster itu tidak pernah
    ada. Validasi keanggotaan butuh roster dari tracker — lihat
    tracker_sync.py, dan jangan mengandalkan fungsi ini untuk itu.
    """
    return bool(s) and bool(_CANON_CLUSTER.match(str(s).strip()))


def cluster_key(s) -> str:
    """Bentuk padat untuk membandingkan nama cluster antar sumber."""
    return _re.sub(r"[^A-Z0-9]+", "",
                   str(s or "").upper().replace("CLUSTER", "CL"))


# ════════════════════════════════════════════════════════════════════════════
#  Pemeriksaan konsistensi
# ════════════════════════════════════════════════════════════════════════════

def verify_registry(strict: bool = True) -> list[str]:
    """Periksa registry, kembalikan daftar masalah.

    Dengan strict=True, masalah apa pun mengangkat SchemaError. Jalankan ini
    saat impor: kebocoran field jauh lebih murah ditemukan di detik pertama
    startup daripada tiga minggu kemudian lewat laporan RNO yang angkanya
    aneh.
    """
    problems: list[str] = []

    seen: dict[str, str] = {}
    for f in FIELD_REGISTRY:
        if f.name in seen:
            problems.append(f"field ganda: {f.name}")
        seen[f.name] = f.reach

        if not f.sources and f.reach != PARSE_ONLY:
            problems.append(f"{f.name}: reach={f.reach} tapi tidak punya sumber")

        # Justifikasi wajib untuk apa pun yang sampai runtime. Memaksa
        # penulisnya menjawab "kenapa ini disimpan" mencegah field menumpuk
        # tanpa alasan.
        if f.reach in (CACHE, OUTPUT) and not f.why.strip():
            problems.append(f"{f.name}: reach={f.reach} wajib punya 'why'")

    # Satu kolom sumber tidak boleh menunjuk dua field kanonikal
    origin: dict[str, str] = {}
    for f in FIELD_REGISTRY:
        for s in f.sources:
            k = " ".join(str(s).upper().split())
            if k in origin and origin[k] != f.name:
                problems.append(
                    f"kolom sumber {s!r} diklaim dua field: "
                    f"{origin[k]} dan {f.name}")
            origin[k] = f.name

    # Field yang dipakai logika WAJIB sampai CACHE. Daftar ini adalah inti
    # pencegahannya: ketiganya pernah bocor, dan sekarang dijaga.
    must_reach_cache = ("operator", "site_type", "pairing_role",
                        "site_id_sf", "mocn_datetime")
    for name in must_reach_cache:
        f = _BY_NAME.get(name)
        if f is None:
            problems.append(f"{name}: wajib ada di registry, tidak ditemukan")
        elif f.reach not in (CACHE, OUTPUT):
            problems.append(
                f"{name}: reach={f.reach} — field ini DIPAKAI logika runtime "
                f"dan harus mencapai CACHE. Inilah kebocoran yang pernah "
                f"membuat TQL SF memuat nama sel XL.")

    if problems and strict:
        raise SchemaError("Registry skema tidak konsisten:\n  - "
                          + "\n  - ".join(problems))
    return problems


def coerce_frame(df, numeric_cols: Iterable[str] = ()):
    """Paksa tipe sebelum ditulis ke Parquet.

    Tanpa ini, satu file yang membaca kolom KPI sebagai object (karena ada
    'NIL' atau '/0') akan menggeser skema seluruh partisi begitu di-concat,
    lalu PyArrow menulisnya sebagai string atau menolak sama sekali.
    """
    import pandas as pd
    for c in numeric_cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    for f in FIELD_REGISTRY:
        if f.dtype == "str" and f.name in df.columns:
            df[f.name] = df[f.name].astype("string")
    return df


verify_registry()          # gagal keras saat impor, bukan diam-diam nanti


if __name__ == "__main__":
    print(f"{len(FIELD_REGISTRY)} field terdaftar")
    print(f"  sampai siteref : {len(SITEREF_COLUMNS)}")
    print(f"  sampai cache   : {len(CACHE_FIELDS)}")
    print(f"  sampai output  : {len(OUTPUT_FIELDS)}")
    print(f"  varian nama sumber dikenali: {len(RENAME_MAP)}")
    print("\nverify_registry(): OK — tidak ada kebocoran")
