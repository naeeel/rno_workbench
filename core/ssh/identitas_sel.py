# [F1] dipindah dari ssh_app/identitas_sel.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
identitas_sel.py — satu definisi base entity ID untuk seluruh app
==================================================================

SEBELUM ADA BERKAS INI ada TIGA salinan gagasan yang sama, dan dua di
antaranya tidak sepakat:

    tql_tool.generate_tql      base = parts[1]            <- kode band ikut
    workable_dari_tarikan      base = buang kode band
    workable_v2                base = buang kode band

Akibatnya nyata di keluaran TQL: satu site muncul berkali-kali —

    contains '4514313E'      <- benar
    contains '4514313E21'    <- site yang sama, kode band ikut terbawa
    contains '4410980E7'
    contains '4410980E85'

Tiga baris terakhir mubazir: `contains '4514313E'` sudah mencakup
'4514313E21'. Bukan cuma berisik — PMOWS membatasi 64 kriteria filter entitas
per query, jadi setiap baris mubazir memakan jatah yang dibutuhkan site lain.

BENTUK NAMA CELL. Nama cell terdiri dari segmen yang dipisah '_':

    JK4G18_441C358E_4          -> base 441C358E   (tanpa kode band)
    BD4G09_441C358E9_1         -> base 441C358E   (9 = band 900)
    BD4G09_441PL294E9_21_P2M   -> base 441PL294E
    SR5G23_5474130N23_531_MM   -> base 5474130N   (23 = band n78/3500)
    DP4G85_461D798E85_131      -> base 461D798E   (85 = band 850)

Aturannya: ambil segmen kedua, lalu buang angka yang mengekor SETELAH huruf
terakhir. Base ID selalu berakhir huruf — E untuk XL 4G, N untuk 5G — dan
angka sesudahnya adalah kode band, bukan bagian identitas site.

Base ID sah dalam dua bentuk: angka murni (4412956E) dan alfanumerik
(441PX218E, 441PL040E, 441A291E).

KENAPA BASE ID, BUKAN NAMA CELL PENUH. Base ID bertahan melewati swap vendor:
cell yang sama muncul dengan awalan BD (era Ericsson) dan JK (era Huawei),
tapi base-nya tetap sama. Pada siteref nyata, base memetakan 1:1 ke tower pada
958 dari 958 base.
"""

from __future__ import annotations

import re

#: Angka yang mengekor setelah huruf terakhir = kode band.
_EKOR_BAND = re.compile(r"^(.*[A-Za-z])\d*$")


def base_entity(cell: str) -> str:
    """
    Base entity ID dari nama cell. Kembalikan "" kalau bentuknya tidak dikenali.

    >>> base_entity("JK4G18_441C358E_4")
    '441C358E'
    >>> base_entity("BD4G09_441C358E9_1")
    '441C358E'
    >>> base_entity("SR5G23_5474130N23_531_MM")
    '5474130N'
    >>> base_entity("DP4G85_461D798E85_131")
    '461D798E'
    >>> base_entity("BD4G09_441PL294E9_21_P2M")
    '441PL294E'
    >>> base_entity("tanpa-segmen-kedua")
    ''
    """
    bagian = str(cell).split("_")
    if len(bagian) < 2:
        return ""
    segmen = bagian[1].strip()
    if not segmen:
        return ""
    cocok = _EKOR_BAND.match(segmen)
    return cocok.group(1) if cocok else segmen


def ringkas(base_ids) -> list[str]:
    """
    Buang base ID yang sudah tercakup base ID lain yang lebih pendek.

    TQL memakai `contains`, jadi '4410980E' sudah mencakup '4410980E7'.
    Menyertakan keduanya memboroskan jatah 64 kriteria PMOWS. Fungsi ini
    jaring pengaman lapis kedua: base_entity() semestinya sudah membuat
    keduanya menyatu, tapi kalau ada bentuk nama yang belum terpikirkan,
    lapisan ini tetap menahan duplikatnya.
    """
    unik = sorted({b for b in base_ids if b}, key=len)
    hasil: list[str] = []
    for kandidat in unik:
        if not any(kandidat.startswith(sudah) for sudah in hasil):
            hasil.append(kandidat)
    return hasil


if __name__ == "__main__":
    import doctest

    gagal, jumlah = doctest.testmod()
    print(f"{jumlah - gagal}/{jumlah} contoh lolos")
