# [F1] dipindah dari ssh_app/band_map.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
band_map.py — kategori band untuk ambang SSH per band
=======================================================

Kolom `band` di arsip (dan kolom `Layer` di siteref) berisi kode mentah
seperti "L850", "L900", "L1800", "L2100", "L2300". Ambang SSH untuk
QPSK/CQI/RANK2/SE tidak dipatok per kode mentah itu, melainkan per KATEGORI
yang disepakati bersama pengguna (2026-09-16):

    LOWBAND     <- L850, L900   (L900 dipakai sebelum MOCN, L850 sesudahnya;
                                  keduanya tetap dihitung satu kategori)
    MIDBAND_18  <- L1800
    MIDBAND_21  <- L2100
    HIGHBAND    <- L2300

Dipisah dari ssh_rules.py supaya pemetaan band bisa disunting sendiri tanpa
menyentuh logika vonis.
"""

from __future__ import annotations

import re

#: Kode mentah -> kategori. Disunting di sini kalau ada band baru
#: (mis. L2600) atau kode berubah.
BAND_CATEGORY: dict[str, str] = {
    "L850": "LOWBAND",
    "L900": "LOWBAND",
    "L1800": "MIDBAND_18",
    "L2100": "MIDBAND_21",
    "L2300": "HIGHBAND",
}


def category_of(band) -> str | None:
    """
    Kembalikan kategori (LOWBAND/MIDBAND_18/MIDBAND_21/HIGHBAND) dari kode
    band mentah, atau None kalau band tidak dikenal / kosong.

    Menerima variasi kecil penulisan (spasi, huruf kecil, tanpa "L" di
    depan) supaya tidak diam-diam kehilangan cell hanya karena beda format
    sumber data.
    """
    if band is None:
        return None
    text = str(band).strip().upper()
    if not text or text in {"-", "NAN", "NONE"}:
        return None
    if text in BAND_CATEGORY:
        return BAND_CATEGORY[text]
    match = re.search(r"(\d{3,4})", text)
    if not match:
        return None
    normalized = f"L{match.group(1)}"
    return BAND_CATEGORY.get(normalized)


#: Nama KPI di profil SSH yang sudah dipecah per band (lihat
#: profil_ssh_4g_EXP.csv). Dipakai ssh_draft.py untuk tahu KPI mana yang
#: perlu difilter ke satu band sebelum dihitung per sektor.
BAND_SPLIT_PREFIXES = ("QPSK ", "CQI ", "RANK2 ", "SE ")


def band_of_kpi_name(name: str) -> str | None:
    """
    Untuk nama KPI seperti "QPSK LOWBAND" atau "SE MIDBAND_18", kembalikan
    kategori band-nya ("LOWBAND"/"MIDBAND_18"/dst). Untuk KPI lain (yang
    tidak dipecah per band), kembalikan None.
    """
    upper = str(name).strip().upper()
    for prefix in BAND_SPLIT_PREFIXES:
        if upper.startswith(prefix):
            candidate = upper[len(prefix):].strip()
            if candidate in {"LOWBAND", "MIDBAND_18", "MIDBAND_21", "HIGHBAND"}:
                return candidate
    return None
