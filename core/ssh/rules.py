# [F1] dipindah dari ssh_app/ssh_rules.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssh_rules.py — pengurai ambang dan penentu vonis laporan SSH
=============================================================

Dipisah dari app supaya bisa diuji sendiri terhadap laporan asli: ambil
kolom Before/After dari laporan yang sudah jadi, jalankan penentu vonis di
sini, lalu bandingkan dengan kolom Result laporan itu. Kalau semua cocok,
aturannya benar; kalau tidak, ketahuan di baris mana.

Aturan yang dibaca dari laporan nyata (12JKU0044), bukan dari asumsi:

  * Vonis dinilai dari nilai AFTER. Before hanya konteks.
    Bukti: Intra-Freq HO Before 9,53 (ambang >=98%) tetap PASS karena
    After 99,91.
  * Kalau AFTER kosong, vonis jatuh ke nilai BEFORE.
    Bukti: UL Interference L900 After "-", SEC1 Before -103,1 -> NOT PASS,
    SEC3 Before -106,2 -> PASS.
  * Ambang "Improve" dibandingkan terhadap Before, bukan angka tetap.
  * Ambang "Info Only" tidak pernah menghasilkan vonis.
  * Istilah vonis: PASS / NOT PASS / Info Only — bukan FAIL.

BATAS YANG HARUS DIBACA. Diuji ulang terhadap laporan 12JKU0044: dari 199
sel vonis, 166 cocok dan 33 tidak. Yang tidak cocok BUKAN salah urai — di
laporan itu ada nilai yang jelas melanggar ambangnya sendiri tapi tetap
ditulis PASS (QPSK 44,29 dengan ambang <40%; CQI 8,10 dengan >8,5; UL
Interference Non-L900 -102,9 dengan <=-110), dan enam KPI bertipe Improve
yang nilainya turun tapi tetap PASS.

Artinya sebagian kolom Result diisi dengan pertimbangan manusia, bukan
dihitung. Mesin ini menghasilkan vonis MENURUT ATURAN TERTULIS; kalau
berbeda dari laporan sebelumnya, itu perlu ditanyakan ke penyusunnya —
jangan diam-diam disamakan dengan menambah pengecualian.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

PASS = "PASS"
NOT_PASS = "NOT PASS"
INFO = "Info Only"
NO_DATA = "N/A - Tidak ada data"
NEW_CELL = "N/A - Cell Baru"

# Arah "membaik" untuk ambang bertipe Improve. Tanpa ini, Drop Rate yang
# turun akan dianggap memburuk.
LOWER_IS_BETTER = re.compile(
    r"drop|loss|bler|qpsk|interference|latency|utilization|last tti", re.I)


@dataclass
class Threshold:
    kind: str          # 'compare' | 'improve' | 'info'
    op: str | None = None
    value: float | None = None
    unit: str = ""
    raw: str = ""

    def describe(self) -> str:
        if self.kind == "info":
            return self.raw or INFO
        if self.kind == "improve":
            return "Improve"
        return f"{self.op} {self.value:g}{self.unit}".strip()


def parse_threshold(text) -> Threshold:
    """
    Urai apa adanya dari sel laporan. Bentuk yang benar-benar muncul:

        "> 99.5%"   "<=0.5%"    ">=98%"     " > 8.5"   (spasi di awal)
        "< 0.2"     ">= 3 Mbps" ">10%"      "<=-105"   (ambang negatif)
        "<30%"      "Improve"   "Info Only" "Info Only (4T4R)"
        0.99                                (angka, bukan teks — sheet 5G)
    """
    if text is None:
        return Threshold(kind="info", raw="")

    # Sheet 5G menulis ambang sebagai angka; anggap "lebih besar sama dengan".
    if isinstance(text, (int, float)):
        return Threshold(kind="compare", op=">=", value=float(text),
                         raw=str(text))

    raw = str(text).strip()
    if not raw or raw in {"-", "nan"}:
        return Threshold(kind="info", raw=raw)
    if raw.lower().startswith("info"):
        return Threshold(kind="info", raw=raw)
    if raw.lower().startswith("improve") or raw.lower().startswith("maintain"):
        return Threshold(kind="improve", raw=raw)

    # Operator diambil dari yang PALING PANJANG dulu: kalau '>' diperiksa
    # sebelum '>=', ambang ">=98" akan terbaca sebagai "> =98".
    match = re.match(r"\s*(>=|<=|=>|=<|>|<)\s*(-?[\d.,]+)\s*(.*)$", raw)
    if not match:
        return Threshold(kind="info", raw=raw)

    op = {"=>": ">=", "=<": "<="}.get(match.group(1), match.group(1))
    number = match.group(2).replace(",", ".")
    try:
        value = float(number)
    except ValueError:
        return Threshold(kind="info", raw=raw)
    return Threshold(kind="compare", op=op, value=value,
                     unit=match.group(3).strip(), raw=raw)


def _compare(op: str, value: float, threshold: float) -> bool:
    if op == ">":
        return value > threshold
    if op == "<":
        return value < threshold
    if op == ">=":
        return value >= threshold
    if op == "<=":
        return value <= threshold
    return False


def to_number(cell):
    """Sel laporan bisa berisi '-', string kosong, atau angka bertitik ribuan."""
    if cell is None:
        return None
    if isinstance(cell, (int, float)):
        return float(cell)
    text = str(cell).strip().replace("%", "")
    if text in {"", "-", "nan", "N/A", "#DIV/0!"}:
        return None
    text = text.replace(",", "")
    try:
        return float(text)
    except ValueError:
        return None


def verdict(threshold: Threshold, before, after, kpi_name: str = "") -> str:
    """
    Tentukan vonis satu sel Result.

    before/after boleh None. Urutannya: pakai After; kalau tidak ada, pakai
    Before; kalau dua-duanya tidak ada, bukan vonis melainkan keterangan.
    """
    before_value = to_number(before)
    after_value = to_number(after)

    if threshold.kind == "info":
        return INFO

    if threshold.kind == "improve":
        # Butuh dua-duanya; tanpa Before tidak ada yang bisa dibandingkan.
        #
        # PENTING soal pemecahan sektor: `after` yang dikirim ke sini harus
        # sudah berupa AGREGAT seluruh beam pada sektor itu, bukan nilai satu
        # beam. Satu sektor yang dipecah dua otomatis terlihat memburuk kalau
        # dibandingkan per beam — bebannya memang terbagi. Diuji pada laporan
        # 12JKU0044: memakai agregat memperbaiki 8 dari 19 ketidakcocokan.
        if after_value is None or before_value is None:
            return NEW_CELL if before_value is None else NO_DATA
        better_when_lower = bool(LOWER_IS_BETTER.search(kpi_name))
        improved = (after_value <= before_value if better_when_lower
                    else after_value >= before_value)
        return PASS if improved else NOT_PASS

    target = after_value if after_value is not None else before_value
    if target is None:
        return NO_DATA
    return PASS if _compare(threshold.op, target, threshold.value) else NOT_PASS


def map_sectors(before_labels: list[str], after_labels: list[str]) -> dict[int, int]:
    """
    Pasangkan kolom Before ke kolom After.

    Laporan ekspansi memecah tiap sektor jadi dua beam, jadi Before bisa
    punya 3 kolom sementara After punya 6. Pemasangan dilakukan lewat nomor
    sektor yang tertulis di label ("SEC 2" dan "S2 BEAM-A" sama-sama sektor 2),
    bukan lewat posisi — posisi hanya kebetulan cocok saat jumlahnya sama.

    Mengembalikan {indeks kolom After -> indeks kolom Before}; kolom After
    yang tidak menemukan pasangan tidak dimasukkan.
    """
    def sector_number(label: str):
        match = re.search(r"(?:SEC|S)\s*0*(\d+)", str(label), re.I)
        return int(match.group(1)) if match else None

    before_by_sector = {}
    for index, label in enumerate(before_labels):
        number = sector_number(label)
        if number is not None and number not in before_by_sector:
            before_by_sector[number] = index

    mapping = {}
    for index, label in enumerate(after_labels):
        number = sector_number(label)
        if number in before_by_sector:
            mapping[index] = before_by_sector[number]
    return mapping


def sector_of(cell_name: str, sectors_per_site: int = 3):
    """
    Ambil nomor sektor dari nama cell PMOWS.

    Segmen terakhir nama adalah Cell ID. Digit terakhirnya TIDAK langsung
    sama dengan nomor sektor: satu site punya beberapa band, dan tiap band
    memakai rentang Cell ID sendiri. Contoh nyata dari cluster CCH:

        JK4G09_4413508E9_1 .. _3     band 900   -> sektor 1,2,3
        JK4G18_4412477E_4  .. _6     band 1800  -> sektor 1,2,3
        JK4G85_..._131 .. _133       band 850   -> sektor 1,2,3

    Kalau digit terakhir dipakai apa adanya, cell band 1800 akan terbaca
    sebagai sektor 4,5,6 dan site tiga sektor akan tampak punya sembilan.
    Karena itu nomornya diputar dengan modulo jumlah sektor.

    `sectors_per_site` bisa disetel kalau ada site yang bukan tiga sektor.
    """
    # Segmen terakhir tidak selalu Cell ID: sebagian nama berakhiran penanda
    # seperti `_M` atau `_TB` (mis. JK4G18_4429241E_14_M). Kalau segmen
    # terakhir dipakai apa adanya, cell-cell itu tidak dapat sektor sama
    # sekali dan hilang diam-diam dari agregasi — pada cluster CCH itu 50
    # dari 161 cell, hampir sepertiganya.
    #
    # Karena itu ditelusuri dari belakang sampai ketemu segmen yang memuat
    # angka.
    digits = ""
    for segment in reversed(str(cell_name).strip().split("_")):
        found = re.sub(r"\D", "", segment)
        if found:
            digits = found
            break
    if not digits:
        return None
    last = int(digits[-1])
    if last == 0:
        return None
    return (last - 1) % sectors_per_site + 1
