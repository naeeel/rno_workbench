# [F1] dipindah dari ssh_app/workable_status.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
workable_status.py — menyaring site yang layak masuk submission SSH
====================================================================

Guna: dari ratusan site di SSH Task Plan, tentukan mana yang KPI-nya sudah
memenuhi ambang (Workable) sehingga pantas dikerjakan jadi laporan SSH, dan
mana yang belum (Not Workable) sehingga tidak usah ditarik dulu.

Keluarannya satu berkas: sheet "Site List" (satu baris per site, plus vonis)
ditambah sheet mentah per tech/grain (4GD/4GBH) sebagai bahan telusur.

Angka KPI dihitung dari arsip parquet yang sama dengan ssh_draft.py, memakai
kolom num/den di kpi_mapping_4g.csv — bukan ditebak. Tiap KPI punya cara
agregasi sendiri (lihat KPI_SITE): rasio num/den, dijumlah, atau dirata-rata.
Ini penting karena NAV yang dijumlahkan lintas 12 cell menghasilkan ~1200%.

Pemakaian:
    python workable_status.py --archive ./archive \\
           --plan "SSH_TASK_Plan.xlsx" --siteref siteref.parquet \\
           --out Workable_Status.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from core.ssh import band_map as band_map
from core.ssh import identitas_sel as identitas_sel
from core import theme as T

_S = T.excel_styles()
HEAD_FILL, HEAD_FONT = _S["head_fill"], _S["head_font"]
BODY_FONT, TITLE_FONT = _S["body"], _S["title"]
NOTE_FONT = _S["note"]
GOOD_FILL, WARN_FILL, BAD_FILL = _S["good"], _S["warn"], _S["bad"]
NEUTRAL_FILL = _S["neutral"]

#: Urutan penting. Pada SSH Task Plan 16-Sep, kolom "Site ID" memuat seluruh
#: 31 site yang dimaksud (termasuk yang berpola SF: ZBGR_, ZJKT_), sedangkan
#: "New XL ID" hanya 27 — empat site SF punya New XL ID berbeda. Mendahulukan
#: "New XL ID" berarti kehilangan empat site itu tanpa pesan apa pun.
KOLOM_SITE = ("Site ID", "New XL ID")
KOLOM_MOCN = "MOCN Date"
KOLOM_PARTNER = "Partner"
KOLOM_CLUSTER = ("Cluster", "Propose New Cluster Name", "New Cluster MOCN")
KOLOM_REMARK = ("Remark", "Remarks")

#: Nama indikator "KPI jadi" di arsip. Dipakai untuk KPI yang tidak punya
#: pasangan num/den di kpi_mapping_4g.csv. Nama diambil dari
#: indicator_catalog.parquet, bukan ditebak.
NAV_KPI = "4G_NAV_(Avail counter)_KPI"
PAYLOAD_KPI = "4G_Total Payload GB_KPI"

#: Spesifikasi kolom KPI di sheet Site List.
#:   kunci  : nama kolom di keluaran
#:   sumber : "mapping" (num/den dari kpi_mapping_4g.csv) atau "langsung"
#:   agg    : cara menggabungkan banyak cell jadi satu angka site
#:            ratio = sum(num)/sum(den)*skala   — untuk KPI rasio
#:            sum   = sum(value)                — untuk kuantitas (GB)
#:            mean  = mean(value)               — untuk persentase jadi (NAV)
#:   grain  : "1d" (harian) atau "BH" (busy hour)
#:   band   : kategori band, atau None kalau seluruh site
KPI_SITE: list[dict] = [
    dict(kolom="NAV (Day) %", sumber="langsung", indikator=NAV_KPI,
         agg="mean", grain="1d", band=None),
    dict(kolom="Payload (Day) GB", sumber="langsung", indikator=PAYLOAD_KPI,
         agg="sum", grain="1d", band=None),
    dict(kolom="DL Thp (BH) Mbps", sumber="mapping", kpi="EUT (Busy Hour)",
         agg="ratio", grain="BH", band=None),
    dict(kolom="QPSK Lowband (Day) %", sumber="mapping", kpi="QPSK LOWBAND",
         agg="ratio", grain="1d", band="LOWBAND"),
    dict(kolom="QPSK Midband (Day) %", sumber="mapping", kpi="QPSK MIDBAND_18",
         agg="ratio", grain="1d", band="MIDBAND_18"),
    dict(kolom="SE Lowband (Day)", sumber="mapping", kpi="SE LOWBAND",
         agg="ratio", grain="1d", band="LOWBAND"),
    dict(kolom="SE Midband (Day)", sumber="mapping", kpi="SE MIDBAND_18",
         agg="ratio", grain="1d", band="MIDBAND_18"),
    dict(kolom="Rank2 Rate (Day) %", sumber="mapping", kpi="RANK2 LOWBAND",
         agg="ratio", grain="1d", band="LOWBAND"),
    dict(kolom="CQI (Day)", sumber="mapping", kpi="CQI LOWBAND",
         agg="ratio", grain="1d", band="LOWBAND"),
]

#: KPI yang menentukan vonis. Sisanya ditampilkan sebagai bahan lihat saja —
#: menaikkan KPI lain jadi penentu vonis berarti mengubah arti "Workable",
#: jadi itu keputusan pengguna, bukan default diam-diam.
PENENTU_VONIS = ("NAV (Day) %", "DL Thp (BH) Mbps")

KOLOM_KELUARAN = (
    ["Cluster", "TowerID", "Tech", "Remark", "SiteID",
     "Tanggal Acuan (Last Day)", "Cell Payload>0 | Total"]
    + [k["kolom"] for k in KPI_SITE]
    + ["Status Workable", "Catatan (KPI belum memenuhi)"]
)


class DataTidakAda(Exception):
    """Arsip/plan tidak bisa dipakai — pesannya sudah siap tampil ke pengguna."""


# --------------------------------------------------------------- masukan

def baca_mapping(path: Path) -> dict[str, dict]:
    """Baca kpi_mapping_4g.csv — sama persis dengan ssh_draft.read_mapping."""
    mapping: dict[str, dict] = {}
    with path.open(encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            mapping[row["kpi_laporan"].strip()] = {
                "num": (row.get("num") or "").strip(),
                "den": (row.get("den") or "").strip(),
                "skala": float(row.get("skala") or 1),
            }
    return mapping


#: Prio daftar tugas harian berkode "P0".."P3". Kolom Prio yang sama juga
#: memuat label sasaran mingguan ("Target SOW 60 170926") untuk site yang
#: BUKAN tugas hari itu, jadi keduanya harus dibedakan.
POLA_PRIO = re.compile(r"^P\d+$", re.I)

#: Nama sheet yang menandakan berkas HASIL, bukan plan. Dipakai hanya untuk
#: memberi pesan yang menolong saat pengguna salah pilih berkas.
SHEET_HASIL = {"site list", "cek ambang", "cek ambang per cell", "ambang profil",
               "trend 7 hari", "dilewati"}


def baca_sites_5g(path: Path, sheet: str = "5G") -> set[str]:
    """
    Site yang punya sisi 5G, dibaca dari sheet '5G' di plan.

    Dipakai untuk menahan vonis: app ini menghitung KPI 4G saja, jadi site
    yang punya 5G tidak boleh dinyatakan Workable hanya karena 4G-nya lolos —
    itu vonis atas bukti separuh. Kalau sheet-nya tidak ada, kembalikan set
    kosong dan tidak ada yang ditahan.
    """
    try:
        book = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return set()
    if sheet not in book.sheetnames:
        book.close()
        return set()
    rows = list(book[sheet].iter_rows(values_only=True))
    book.close()
    if not rows:
        return set()

    header = [str(h).strip() if h else "" for h in rows[0]]
    kolom = next((header.index(k) for k in ("New XL ID", "Site ID", "SiteID")
                  if k in header), None)
    if kolom is None:
        return set()
    hasil = set()
    for row in rows[1:]:
        if row and kolom < len(row) and row[kolom]:
            teks = str(row[kolom]).strip()
            if teks and teks.lower() not in {"nan", "none", "-"}:
                hasil.add(teks)
    return hasil


def tahan_vonis_5g(status: str, catatan: str, punya_5g: bool) -> tuple[str, str]:
    """
    Turunkan "Workable" jadi "Perlu Cek" untuk site yang punya sisi 5G.

    Satu site = satu vonis, dan vonis itu harus mencakup SEMUA tech yang
    dimiliki site. Selama KPI 5G belum dihitung di sini, "Workable" untuk
    site ber-5G berarti menyatakan layak tanpa pernah melihat 5G-nya.
    "Not Workable" TIDAK diubah: 4G-nya sudah jatuh, dan 5G tidak bisa
    membatalkan itu.
    """
    if not punya_5g or status != "Workable":
        return status, catatan
    alasan = "4G lolos, tapi 5G belum dinilai (app ini menghitung KPI 4G saja)"
    return "Perlu Cek", "; ".join(x for x in (catatan, alasan) if x)


def cari_sheet(book, diminta: str) -> str:
    """
    Pilih sheet yang benar-benar memuat daftar site.

    Nama sheet berbeda antar jenis berkas: SSH Task Plan memakai
    'SSH Sitelist', Submission Plan memakai 'Sheet1'. Menuntut nama yang
    tepat berarti pemakai harus membuka berkasnya dulu untuk tahu — padahal
    yang menentukan bukan namanya, melainkan ada tidaknya kolom Site ID.
    """
    if diminta in book.sheetnames:
        return diminta
    for nama in book.sheetnames:
        lembar = book[nama]
        baris = next(lembar.iter_rows(values_only=True), None)
        if not baris:
            continue
        header = {str(h).strip() for h in baris if h}
        if header & set(KOLOM_SITE):
            return nama
    return ""


def _tanggal(nilai):
    """
    Baca tanggal yang bisa datang sebagai datetime ATAU serial Excel.

    Submission Plan 18-Sep menyimpan MOCN Date sebagai angka (46029), bukan
    tanggal. pd.Timestamp(46029) menafsirkannya sebagai nanodetik dan
    menghasilkan 1970 — salah tanpa memberi galat, yang lebih berbahaya
    daripada gagal terang-terangan.
    """
    if nilai in (None, ""):
        return None
    if isinstance(nilai, (int, float)) and not isinstance(nilai, bool):
        # Serial Excel yang masuk akal: 1990-01-01 sampai 2100-01-01
        if 32874 <= float(nilai) <= 73050:
            return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(nilai))).date()
        return None
    try:
        return pd.Timestamp(nilai).date()
    except (ValueError, TypeError):
        return None


def baca_plan(path: Path, sheet: str, partner: str | None,
              prio_saja: bool = False, lapor=print) -> tuple[list[dict], list[dict]]:
    """
    Baca SSH Task Plan. Kembalikan (dipakai, dilewati).

    `prio_saja` membatasi ke daftar tugas harian, yaitu baris yang kolom
    Prio-nya berkode P0..P3. Ini cara yang tahan banting untuk menemukan
    daftar kerja hari itu: terbitan plan 16-Sep memuat sheet ringkas '4G',
    tapi terbitan 17-Sep tidak — hanya 'SSH Task' (pivot) dan 'SSH Sitelist'.
    Menyaring lewat Prio memberi hasil yang sama di kedua terbitan, tanpa
    bergantung pada sheet yang kebetulan ada.
    """
    book = load_workbook(path, read_only=True, data_only=True)
    terpakai = cari_sheet(book, sheet)
    if not terpakai:
        tersedia = book.sheetnames
        book.close()
        pesan = (f"Tidak ada sheet yang memuat kolom Site ID di {path.name}.\n"
                 f"Dicari '{sheet}' dan salah satu kolom {KOLOM_SITE}.\n"
                 f"Sheet yang ada: {tersedia}")
        if {x.lower() for x in tersedia} & SHEET_HASIL:
            pesan += ("\n\nBerkas ini sepertinya HASIL laporan Workable, bukan "
                      "berkas plan.\nPilih berkas plan-nya "
                      "(SSH_TASK_Plan atau Submission_Plan).")
        raise DataTidakAda(pesan)
    if terpakai != sheet:
        lapor(f"[INFO] sheet '{sheet}' tidak ada; memakai '{terpakai}' "
              "karena di situ ada kolom Site ID")
    sheet = terpakai
    rows = list(book[sheet].iter_rows(values_only=True))
    book.close()
    if not rows:
        raise DataTidakAda(f"Sheet '{sheet}' kosong.")

    header = [str(h).strip() if h else "" for h in rows[0]]

    def cari(kandidat) -> int | None:
        return next((header.index(k) for k in kandidat if k in header), None)

    site_col = cari(KOLOM_SITE)
    if site_col is None:
        raise DataTidakAda(
            f"Tidak ada kolom Site ID. Dicari salah satu dari {KOLOM_SITE}. "
            f"Yang ada di sheet '{sheet}': {header}")
    # MOCN Date TIDAK wajib. Sheet tugas harian (mis. '4G') memang tidak
    # memuatnya — yang dinilai di sini status KPI terkini, bukan
    # perbandingan sebelum/sesudah MOCN. Kalau kolomnya ada, dipakai untuk
    # mencatat site yang belum dijadwalkan.
    mocn_col = header.index(KOLOM_MOCN) if KOLOM_MOCN in header else None
    partner_col = header.index(KOLOM_PARTNER) if KOLOM_PARTNER in header else None
    cluster_col = cari(KOLOM_CLUSTER)
    remark_col = cari(KOLOM_REMARK)
    prio_col = header.index("Prio") if "Prio" in header else None
    if prio_saja and prio_col is None:
        raise DataTidakAda(
            f"Kolom 'Prio' tidak ada di sheet '{sheet}', padahal penyaringan "
            "daftar tugas harian memakainya.\nMatikan penyaringan Prio, atau "
            "pilih sheet yang memuat kolom Prio (biasanya 'SSH Sitelist').")

    dipakai, dilewati, sudah = [], [], set()
    for row in rows[1:]:
        if not row or site_col >= len(row) or not row[site_col]:
            continue
        site_id = str(row[site_col]).strip()

        if partner and partner_col is not None:
            nilai = str(row[partner_col]).strip() if row[partner_col] else ""
            if nilai != partner:
                continue

        if prio_saja:
            prio = (str(row[prio_col]).strip()
                    if prio_col < len(row) and row[prio_col] else "")
            if not POLA_PRIO.match(prio):
                continue

        # Baris tanpa Site ID diperiksa SETELAH saringan partner/prio, supaya
        # yang dilaporkan hanya baris yang memang masuk daftar tugas. Kalau
        # diperiksa lebih dulu, seluruh baris kosong di master sheet ikut
        # membanjiri daftar 'dilewati' dan menenggelamkan yang penting.
        # Site baru sering belum punya XL ID dan ditulis '-'; membuangnya
        # benar, tapi membuangnya DIAM-DIAM membuat site itu lenyap tanpa
        # sebab dari sudut pandang pemakai.
        if not site_id or site_id.lower() in {"nan", "none", "-"}:
            dilewati.append({
                "site_id": site_id or "(kosong)",
                "alasan": "kolom Site ID belum terisi — site baru yang belum "
                          "punya XL ID tidak bisa dicocokkan ke cell mana pun",
            })
            continue
        if site_id in sudah:
            continue
        sudah.add(site_id)

        mocn_date = None
        if mocn_col is not None and mocn_col < len(row):
            mocn_date = _tanggal(row[mocn_col])

        def ambil(col):
            if col is None or col >= len(row) or row[col] is None:
                return ""
            teks = str(row[col]).strip()
            return "" if teks.lower() in {"nan", "none"} else teks

        dipakai.append({
            "site_id": site_id,
            "mocn_date": mocn_date,
            "cluster": ambil(cluster_col),
            "remark": ambil(remark_col),
        })
    return dipakai, dilewati


def buka_arsip(archive: Path) -> duckdb.DuckDBPyConnection:
    if not archive.exists():
        raise DataTidakAda(f"Folder arsip tidak ada: {archive}")
    if not any(archive.rglob("*.parquet")):
        raise DataTidakAda(
            f"Folder arsip belum berisi .parquet: {archive}\n"
            "Masukkan dulu tarikan PMOWS lewat pmows_ingest.py atau tab Data PMOWS.")
    connection = duckdb.connect()
    connection.execute(
        f"""CREATE VIEW obs AS
        SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                   hive_partitioning = 1, union_by_name = true)""")
    return connection


# ------------------------------------------------------------- hitungan

def base_id(entity: str) -> str:
    """Pengalihan ke definisi bersama — lihat identitas_sel.base_entity."""
    return identitas_sel.base_entity(entity)


def peta_cell(siteref_path: Path, sites: list[dict]) -> tuple[pd.DataFrame, list[dict]]:
    """
    Petakan tiap site di plan ke daftar cell-nya, lewat siteref.

    KENAPA LEWAT SITEREF, BUKAN KOLOM site_id DI ARSIP: pada arsip nyata
    kolom itu bisa kosong seluruhnya (mis. kalau siteref ditolak saat ingest),
    dan semua site jadi terlihat "tidak ada data" padahal datanya ada. Kolom
    `entity` selalu terisi karena ia identitas baris tarikan itu sendiri.

    Site dicocokkan dua arah, karena plan kadang memakai TowerID
    (JAW-BT-TGR-0199) dan kadang base entity ID (461D798E):
        1. sama dengan kolom site_id siteref (asalnya TowerID), atau
        2. sama dengan segmen kedua nama cell.

    Kembalikan (tabel entity->site, site yang tidak ketemu).
    """
    from core.ssh import siteref_tool as siteref_tool

    ref = siteref_tool.read_siteref(siteref_path)
    if "entity" not in ref.columns:
        raise DataTidakAda(f"Siteref tidak punya kolom cell/Cellname: {siteref_path}")

    ref = ref.copy()
    ref["entity"] = ref["entity"].astype(str).str.strip()
    ref["_base"] = ref["entity"].map(base_id)
    punya_site = "site_id" in ref.columns
    if punya_site:
        ref["_site"] = ref["site_id"].astype(str).str.strip()

    baris, tidak_ketemu = [], []
    for site in sites:
        kunci = str(site["site_id"]).strip()
        cocok = ref["_base"] == kunci
        if punya_site:
            cocok = cocok | (ref["_site"] == kunci)
        entities = ref.loc[cocok, "entity"].unique()
        if len(entities) == 0:
            tidak_ketemu.append({"site_id": kunci,
                                 "alasan": "tidak ada cell-nya di siteref"})
            continue
        for entity in entities:
            baris.append({"entity": entity, "site_key": kunci})
    return pd.DataFrame(baris, columns=["entity", "site_key"]), tidak_ketemu


def tarik_semua(connection, peta: pd.DataFrame, tech: str, grain: str,
                sampai: date, mundur: int) -> pd.DataFrame:
    """
    Satu query untuk SELURUH site sekaligus.

    Dulu satu query per site; dengan 278 site itu 278 kali baca arsip. Di sini
    peta cell didaftarkan sebagai tabel lalu di-join, jadi arsip dibaca sekali.
    """
    if peta.empty:
        return pd.DataFrame(columns=["site_key", "date", "entity",
                                     "indicator_name", "band", "total"])
    mulai = sampai - timedelta(days=mundur)
    connection.register("peta_cell", peta)
    return connection.execute("""
        SELECT p.site_key, o.date, o.entity, o.indicator_name,
               ANY_VALUE(CAST(o.band AS VARCHAR)) AS band,
               SUM(o.value) AS total
        FROM obs o
        JOIN peta_cell p ON CAST(o.entity AS VARCHAR) = p.entity
        WHERE o.tech = ? AND o.grain = ?
          AND o.date >= CAST(? AS DATE) AND o.date <= CAST(? AS DATE)
        GROUP BY p.site_key, o.date, o.entity, o.indicator_name
    """, [tech, grain, mulai, sampai]).df()


def _saring_band(frame: pd.DataFrame, kategori: str | None,
                 band_lookup: dict | None) -> pd.DataFrame:
    """Batasi ke cell yang bandnya masuk kategori. Siteref didahulukan."""
    if kategori is None or frame.empty:
        return frame
    if band_lookup:
        mentah = frame["entity"].map(band_lookup)
        # Cell yang tidak ada di siteref jangan langsung dibuang — pakai
        # kolom band arsip sebagai cadangan, kalau ada.
        mentah = mentah.fillna(frame["band"])
    else:
        mentah = frame["band"]
    return frame[mentah.map(band_map.category_of) == kategori]


def hitung_kpi(frame: pd.DataFrame, spec: dict, mapping: dict,
               band_lookup: dict | None) -> float | None:
    """
    Satu angka level site untuk satu KPI, atau None kalau datanya tidak ada.

    None berarti "tidak terhitung", dan itu sengaja dibedakan dari 0 —
    0 adalah vonis, None adalah ketiadaan bukti.
    """
    if frame.empty:
        return None
    subset = _saring_band(frame, spec["band"], band_lookup)
    if subset.empty:
        return None

    if spec["sumber"] == "langsung":
        nilai = subset.loc[subset["indicator_name"] == spec["indikator"], "total"]
        if nilai.empty:
            return None
        if spec["agg"] == "sum":
            return float(nilai.sum())
        if spec["agg"] == "mean":
            return float(nilai.mean())
        raise ValueError(f"agg '{spec['agg']}' tidak berlaku untuk sumber langsung")

    info = mapping.get(spec["kpi"])
    if not info or not info["num"]:
        return None
    num = subset.loc[subset["indicator_name"] == info["num"], "total"].sum()
    if not info["den"]:
        return float(num)
    den = subset.loc[subset["indicator_name"] == info["den"], "total"].sum()
    if not den:
        return None
    return float(num / den * info["skala"])


def hitung_cell_payload(frame: pd.DataFrame) -> str:
    """Ringkas "berapa cell yang benar-benar membawa trafik" jadi 'n | total'."""
    if frame.empty:
        return ""
    payload = frame[frame["indicator_name"] == PAYLOAD_KPI]
    total = frame["entity"].nunique()
    if payload.empty:
        return f"? | {total}"
    aktif = payload.loc[payload["total"] > 0, "entity"].nunique()
    return f"{aktif} | {total}"


def vonis(nilai: dict, ambang: dict, penentu: tuple = PENENTU_VONIS) -> tuple[str, str]:
    """
    Tentukan status dari KPI penentu saja.

    Tiga keadaan, bukan dua: KPI yang tidak terhitung tidak boleh jatuh jadi
    "Not Workable", karena tidak adanya data bukan bukti KPI-nya jelek.

    `penentu` bisa diganti oleh pemanggil lain (mis. laporan dari tarikan
    harian, yang kolom throughput-nya berlabel (Day) bukan (BH)) supaya
    aturan tiga-keadaan ini tetap satu definisi, tidak disalin.
    """
    hilang = [k for k in penentu if nilai.get(k) is None]
    if len(hilang) == len(penentu):
        return "Data Kosong", "tidak ada data KPI penentu di jendela ini"

    gagal = []
    for kolom in penentu:
        angka = nilai.get(kolom)
        if angka is None:
            continue
        batas = ambang[kolom]
        if angka < batas:
            gagal.append(f"{kolom} {angka:.2f} < {batas:g}")

    if gagal:
        return "Not Workable", "; ".join(gagal)
    if hilang:
        return "Perlu Cek", "belum terhitung: " + ", ".join(hilang)
    return "Workable", ""


def susun(connection, sites: list[dict], peta: pd.DataFrame, mapping: dict,
          tech: str, sampai: date, mundur: int, ambang: dict,
          band_lookup: dict | None, sites_5g: set | None = None,
          lapor=print) -> pd.DataFrame:
    """Satu baris per site."""
    sites_5g = sites_5g or set()
    if sites_5g:
        kena = sum(1 for s in sites if str(s["site_id"]).strip() in sites_5g)
        lapor(f"[INFO] {kena} site punya sisi 5G — vonisnya ditahan di 'Perlu Cek' "
              "karena app ini menghitung KPI 4G saja")
    grains = sorted({spec["grain"] for spec in KPI_SITE})
    lapor(f"[INFO] membaca arsip untuk {len(sites)} site ({', '.join(grains)})")
    semua = {g: tarik_semua(connection, peta, tech, g, sampai, mundur) for g in grains}
    for g, frame in semua.items():
        lapor(f"[INFO] grain {g}: {len(frame):,} baris, "
              f"{frame['site_key'].nunique() if not frame.empty else 0} site ada datanya")

    per_site = {g: (dict(tuple(f.groupby("site_key"))) if not f.empty else {})
                for g, f in semua.items()}
    kosong = pd.DataFrame(columns=["date", "entity", "indicator_name", "band", "total"])

    baris = []
    for site in sites:
        kunci = str(site["site_id"]).strip()
        frames = {g: per_site[g].get(kunci, kosong) for g in grains}

        harian = frames.get("1d", kosong)
        if harian.empty:
            acuan, cell_info, harian_akhir = None, "", harian
        else:
            acuan = pd.Timestamp(harian["date"].max()).date()
            harian_akhir = harian[harian["date"] == harian["date"].max()]
            cell_info = hitung_cell_payload(harian_akhir)

        # KPI "(Day)" dibaca dari tanggal terakhir yang ADA datanya, bukan dari
        # seluruh jendela — supaya angkanya sesuai label kolomnya.
        terpilih = {"1d": harian_akhir}
        for g in grains:
            if g == "1d":
                continue
            f = frames[g]
            if f.empty:
                terpilih[g] = f
            else:
                terpilih[g] = f[f["date"] == f["date"].max()]

        nilai = {spec["kolom"]: hitung_kpi(terpilih[spec["grain"]], spec, mapping, band_lookup)
                 for spec in KPI_SITE}
        status, catatan = vonis(nilai, ambang)
        punya_5g = kunci in sites_5g
        status, catatan = tahan_vonis_5g(status, catatan, punya_5g)

        baris.append({
            "Cluster": site["cluster"],
            "TowerID": site["site_id"],
            "Tech": f"{tech} + 5G" if punya_5g else tech,
            "Remark": site["remark"],
            "SiteID": site["site_id"],
            "Tanggal Acuan (Last Day)": acuan.isoformat() if acuan else "",
            "Cell Payload>0 | Total": cell_info,
            **nilai,
            "Status Workable": status,
            "Catatan (KPI belum memenuhi)": catatan,
        })
    return pd.DataFrame(baris, columns=KOLOM_KELUARAN)


class KosakataError(RuntimeError):
    """Daftar kolom saling tidak konsisten — diangkat saat impor."""


def _templat(kolom: str) -> str:
    """Samakan '(Day)' dan '(BH)' jadi satu bentuk, supaya bisa dibandingkan."""
    return re.sub(r"\((Day|BH)\)", "({g})", kolom)


def periksa_kosakata(strict: bool = True) -> list[str]:
    """
    Pastikan daftar-daftar kolom masih saling cocok.

    MASALAH YANG DICEGAH FUNGSI INI. KPI_SITE, PENENTU_VONIS, PETA_PROFIL dan
    KOLOM_KELUARAN adalah empat daftar terpisah yang tidak pernah saling
    diperiksa. Mengganti nama satu kolom di KPI_SITE terasa aman, padahal
    entri padanannya di PETA_PROFIL langsung berhenti cocok — dan akibatnya
    bukan galat, melainkan sel yang diam-diam berhenti diwarnai. Persis pola
    yang sama membuat kolom `operator` menguap di builder siteref: diurai,
    lalu dibuang di perbatasan, tanpa suara.

    Dijalankan saat impor supaya ketidakcocokan tidak bisa lolos ke produksi.
    """
    masalah = []
    kolom_kpi = {spec["kolom"] for spec in KPI_SITE}
    templat_kpi = {_templat(k) for k in kolom_kpi}

    for nama in PENENTU_VONIS:
        if nama not in kolom_kpi:
            masalah.append(
                f"PENENTU_VONIS '{nama}' tidak ada di KPI_SITE — "
                "vonisnya tidak akan pernah terhitung")

    for nama in kolom_kpi:
        if nama not in KOLOM_KELUARAN:
            masalah.append(
                f"KPI_SITE '{nama}' tidak ada di KOLOM_KELUARAN — "
                "dihitung tapi tidak ikut tertulis")

    # PETA_PROFIL melayani dua jalur sekaligus: jalur arsip memakai label
    # '(BH)', jalur tarikan harian '(Day)'. Jadi yang dibandingkan templatnya,
    # bukan namanya persis.
    for nama in PETA_PROFIL:
        if _templat(nama) not in templat_kpi:
            masalah.append(
                f"PETA_PROFIL '{nama}' tidak cocok dengan kolom KPI mana pun — "
                "selnya tidak akan pernah diwarnai")

    if masalah and strict:
        raise KosakataError(
            "Daftar kolom tidak konsisten:\n  " + "\n  ".join(masalah))
    return masalah


# ------------------------------------------------------------- keluaran

def muat_ambang_profil(path: Path, lapor=print) -> dict:
    """
    Ambang per KPI dari profil SSH (profil_ssh_4g_EXP.csv).

    Dibaca lewat ssh_draft.read_layout + ssh_rules.parse_threshold, BUKAN
    ditulis ulang di sini, supaya pewarnaan memakai ambang yang sama dengan
    laporan SSH. Ini juga yang menangani arah pembandingan: QPSK justru
    makin KECIL makin baik ('<50%'), jadi mewarnai dengan aturan
    "besar = hijau" akan terbalik.
    """
    if not path.exists():
        lapor(f"[INFO] profil {path.name} tidak ada — sel KPI tidak diwarnai")
        return {}
    from core.ssh import draft as ssh_draft
    ambang = {}
    for baris in ssh_draft.read_layout(path):
        if "kpi" in baris and baris.get("ambang") is not None:
            ambang[baris["kpi"].strip().upper()] = baris["ambang"]
    return ambang


#: Kolom di Site List -> nama KPI di profil SSH. Yang tidak terdaftar di sini
#: sengaja tidak diwarnai: Payload tidak punya ambang lulus/gagal (besar
#: kecilnya tergantung site), dan NAV ambangnya diisi lewat --nav-min.
PETA_PROFIL = {
    # Dua nama kolom untuk KPI profil yang sama: jalur arsip melabelinya (BH),
    # jalur tarikan harian melabelinya (Day).
    "DL Thp (BH) Mbps": "EUT (BUSY HOUR)",
    "DL Thp (Day) Mbps": "EUT (BUSY HOUR)",
    "QPSK Lowband (Day) %": "QPSK LOWBAND",
    "QPSK Midband (Day) %": "QPSK MIDBAND_18",
    "SE Lowband (Day)": "SE LOWBAND",
    "SE Midband (Day)": "SE MIDBAND_18",
    "Rank2 Rate (Day) %": "RANK2 LOWBAND",
    "CQI (Day)": "CQI LOWBAND",
}


def _tulis_tabel(sheet, frame: pd.DataFrame, lebar: dict | None = None,
                 ambang_sel: dict | None = None) -> None:
    """
    Tulis tabel. `ambang_sel` memetakan nama kolom -> Threshold; kolom itu
    diwarnai hijau saat lolos dan merah saat tidak.

    Sel yang KOSONG tidak diwarnai. Kosong berarti tidak terhitung, dan
    mewarnainya merah akan menyamakan "belum ada datanya" dengan "gagal" —
    dua hal yang justru sengaja dibedakan di kolom Status Workable.
    """
    from core.ssh import rules as ssh_rules

    ambang_sel = ambang_sel or {}
    for kolom, nama in enumerate(frame.columns, start=1):
        cell = sheet.cell(1, kolom, nama)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for nomor, row in enumerate(frame.itertuples(index=False), start=2):
        for kolom, (nama, nilai) in enumerate(zip(frame.columns, row), start=1):
            if nilai is None or (isinstance(nilai, float) and nilai != nilai):
                nilai = ""
            cell = sheet.cell(nomor, kolom, nilai)
            cell.font = BODY_FONT
            if isinstance(nilai, float):
                cell.number_format = "#,##0.00"
            if nama == "Status Workable":
                cell.fill = {"Workable": GOOD_FILL, "Not Workable": BAD_FILL,
                             "Perlu Cek": WARN_FILL}.get(nilai, NEUTRAL_FILL)
            elif nama in ambang_sel and isinstance(nilai, (int, float)) and nilai != "":
                batas = ambang_sel[nama]
                if batas.kind == "compare":
                    lolos = ssh_rules._compare(batas.op, float(nilai), batas.value)
                    cell.fill = GOOD_FILL if lolos else BAD_FILL
    for kolom, nama in enumerate(frame.columns, start=1):
        huruf = get_column_letter(kolom)
        sheet.column_dimensions[huruf].width = (lebar or {}).get(nama, 16)
    sheet.freeze_panes = "A2"


def tulis(out: Path, site_list: pd.DataFrame, dilewati: list[dict],
          mentah: dict[str, pd.DataFrame], ambang: dict, meta: dict,
          ambang_sel: dict | None = None) -> Path:
    book = Workbook()
    book.remove(book.active)

    lebar = {"Cluster": 26, "TowerID": 18, "Tech": 8, "Remark": 16, "SiteID": 16,
             "Tanggal Acuan (Last Day)": 18, "Cell Payload>0 | Total": 18,
             "Status Workable": 14, "Catatan (KPI belum memenuhi)": 42}
    _tulis_tabel(book.create_sheet("Site List"), site_list, lebar, ambang_sel)

    catatan = book.create_sheet("Catatan")
    catatan["A1"] = "Cara angka di Site List dihitung"
    catatan["A1"].font = TITLE_FONT
    garis = [
        f"Tech {meta['tech']}, jendela sampai {meta['sampai']}, mundur {meta['mundur']} hari.",
        "KPI berlabel (Day) diambil dari tanggal terakhir yang ADA datanya per site,",
        "bukan rata-rata seluruh jendela — supaya cocok dengan labelnya.",
        "",
        "Penentu vonis: " + ", ".join(
            f"{nama} >= {batas:g}" for nama, batas in ambang.items()),
        "KPI lain ditampilkan sebagai bahan lihat, tidak ikut memutuskan.",
        "",
        "Workable     = semua KPI penentu terhitung dan lolos ambang.",
        "Not Workable = ada KPI penentu yang di bawah ambang.",
        "Perlu Cek    = sebagian KPI penentu tidak terhitung (data belum lengkap).",
        "Data Kosong  = tidak ada KPI penentu sama sekali di jendela ini.",
        "",
        "Warna sel KPI: hijau = lolos ambang profil SSH, merah = tidak lolos.",
        "Sel kosong tidak diwarnai — kosong berarti tidak terhitung, dan itu",
        "beda dari gagal. Arah pembandingan ikut ambangnya: QPSK makin kecil",
        "makin baik (<50%), CQI/SE/Rank2 makin besar makin baik.",
        "",
        "Satu site = satu vonis, mencakup semua tech yang dimilikinya.",
        "Site yang punya sisi 5G ditandai Tech '4G + 5G' dan vonisnya ditahan",
        "di 'Perlu Cek' meski 4G-nya lolos, karena KPI 5G belum dihitung di",
        "sini — menyatakannya Workable berarti memvonis tanpa melihat 5G-nya.",
        "Yang sudah 'Not Workable' tidak diubah: 4G-nya memang sudah jatuh.",
        "",
        "Kolom kosong berarti tidak terhitung, BUKAN nol.",
        "NAV dirata-rata antar cell (bukan dijumlah); Payload dijumlah;",
        "KPI rasio dihitung sum(num)/sum(den) — sama seperti ssh_draft.py.",
        f"Sumber num/den: {meta['mapping']}",
    ]
    if not meta["siteref"]:
        garis += ["",
                  "Siteref tidak diberikan: KPI per band (QPSK/SE/Rank2/CQI) memakai",
                  "kolom band dari tarikan PMOWS, yang sering kosong. Kolom-kolom itu",
                  "kemungkinan besar kosong — beri --siteref supaya terisi."]
    for nomor, teks in enumerate(garis, start=3):
        catatan.cell(nomor, 1, teks).font = NOTE_FONT
    catatan.column_dimensions["A"].width = 100

    if dilewati:
        _tulis_tabel(book.create_sheet("Dilewati"),
                     pd.DataFrame(dilewati).rename(
                         columns={"site_id": "SiteID", "alasan": "Alasan"}),
                     {"SiteID": 18, "Alasan": 52})

    for nama, frame in mentah.items():
        sheet = book.create_sheet(nama)
        if frame.empty:
            sheet["A1"] = f"Tidak ada baris arsip untuk {nama}."
            sheet["A1"].font = BODY_FONT
        else:
            _tulis_tabel(sheet, frame)

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out


def tarik_mentah(connection, peta: pd.DataFrame, tech: str, grain: str,
                 sampai: date, mundur: int, batas: int) -> pd.DataFrame:
    """Dump arsip apa adanya untuk bahan telusur, lewat peta cell yang sama."""
    if peta.empty:
        return pd.DataFrame()
    mulai = sampai - timedelta(days=mundur)
    connection.register("peta_mentah", peta)
    return connection.execute(f"""
        SELECT o.date, p.site_key AS site_id, o.entity,
               CAST(o.band AS VARCHAR) AS band,
               o.indicator_name, SUM(o.value) AS total
        FROM obs o
        JOIN peta_mentah p ON CAST(o.entity AS VARCHAR) = p.entity
        WHERE o.tech = ? AND o.grain = ?
          AND o.date >= CAST(? AS DATE) AND o.date <= CAST(? AS DATE)
        GROUP BY o.date, p.site_key, o.entity, band, o.indicator_name
        ORDER BY o.date, p.site_key, o.entity
        LIMIT {int(batas)}
    """, [tech, grain, mulai, sampai]).df()


# ----------------------------------------------------------------- CLI

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Saring site yang layak masuk submission SSH (Workable/Not Workable)")
    parser.add_argument("--archive", default="./archive")
    parser.add_argument("--plan", required=True, help="SSH Task Plan .xlsx")
    parser.add_argument("--sheet", default="SSH Sitelist",
                        help="sheet yang dibaca (default 'SSH Sitelist')")
    parser.add_argument("--partner", default="ZMG",
                        help="saring kolom Partner (default ZMG); "
                             "kosongkan dengan --partner ''")
    parser.add_argument("--semua-prio", action="store_true",
                        help="jangan batasi ke daftar tugas harian. Default "
                             "hanya baris ber-Prio P0..P3; tanpa itu seluruh "
                             "master ikut dinilai (ratusan site).")
    parser.add_argument("--siteref", help="siteref.parquet — untuk KPI per band")
    parser.add_argument("--mapping", default="kpi_mapping_4g.csv")
    parser.add_argument("--profil", default="profil_ssh_4g_EXP.csv",
                        help="sumber ambang untuk pewarnaan sel KPI")
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--sampai", help="YYYY-MM-DD (default: tanggal terakhir di arsip)")
    parser.add_argument("--mundur", type=int, default=7,
                        help="berapa hari ke belakang dicari data (default 7)")
    parser.add_argument("--nav-min", type=float, default=99.0)
    parser.add_argument("--dl-thrp-min", type=float, default=5.0)
    parser.add_argument("--maks-baris-mentah", type=int, default=100_000)
    parser.add_argument("--out", default="Workable_Status.xlsx")
    args = parser.parse_args()

    here = Path(__file__).resolve().parent
    try:
        mapping_path = Path(args.mapping)
        if not mapping_path.is_absolute() and not mapping_path.exists():
            mapping_path = here / args.mapping
        if not mapping_path.exists():
            raise DataTidakAda(f"Berkas mapping tidak ada: {mapping_path}")

        sites, dilewati = baca_plan(Path(args.plan), args.sheet,
                                    args.partner or None,
                                    prio_saja=not args.semua_prio)
        if not sites:
            raise DataTidakAda(
                f"Tidak ada site terbaca dari sheet '{args.sheet}'"
                + (f" dengan Partner='{args.partner}'." if args.partner else "."))
        print(f"[INFO] sheet '{args.sheet}': {len(sites)} site"
              + (f", Partner={args.partner}" if args.partner else "")
              + ("" if args.semua_prio else ", Prio P0-P3"))

        connection = buka_arsip(Path(args.archive))
        mapping = baca_mapping(mapping_path)

        if args.sampai:
            sampai = datetime.strptime(args.sampai, "%Y-%m-%d").date()
        else:
            baris = connection.execute(
                "SELECT MAX(date) FROM obs WHERE tech = ?", [args.tech]).fetchone()
            if not baris or baris[0] is None:
                raise DataTidakAda(
                    f"Arsip tidak punya baris untuk tech '{args.tech}'. "
                    "Cek ejaan --tech, atau masukkan dulu tarikannya.")
            sampai = pd.Timestamp(baris[0]).date()
            print(f"[INFO] --sampai tidak diisi; pakai tanggal terakhir di arsip: {sampai}")

        if not args.siteref:
            raise DataTidakAda(
                "--siteref wajib: site dicocokkan ke cell lewat siteref, bukan\n"
                "lewat kolom site_id di arsip (kolom itu bisa kosong seluruhnya\n"
                "kalau siteref ditolak waktu ingest).\n"
                "Contoh: --siteref siteref.parquet")

        from core.ssh import siteref_tool as siteref_tool
        siteref_path = Path(args.siteref)
        band_lookup = siteref_tool.band_lookup(siteref_path)
        print(f"[INFO] siteref: {len(band_lookup):,} cell terpetakan ke band")

        contoh_plan = sites[0]["site_id"]
        peta, tanpa_cell = peta_cell(siteref_path, sites)
        dilewati.extend(tanpa_cell)
        sites = [s for s in sites
                 if str(s["site_id"]).strip() not in {d["site_id"] for d in tanpa_cell}]
        print(f"[INFO] {len(sites)} site terpetakan ke {len(peta):,} cell"
              + (f"; {len(tanpa_cell)} site tidak ada di siteref" if tanpa_cell else ""))
        if not sites:
            ref_contoh = siteref_tool.read_siteref(siteref_path).head(3)
            raise DataTidakAda(
                "Tidak ada satu pun Site ID dari plan yang ketemu di siteref.\n"
                "Dicocokkan ke kolom TowerID/Site ID siteref DAN ke segmen kedua\n"
                "nama cell, jadi penamaan keduanya memang berbeda.\n"
                f"  contoh Site ID di plan : {contoh_plan}\n"
                f"  contoh cell di siteref : {list(ref_contoh.get('entity', []))}\n"
                f"  contoh site di siteref : {list(ref_contoh.get('site_id', []))}")

        ambang = {"NAV (Day) %": args.nav_min, "DL Thp (BH) Mbps": args.dl_thrp_min}
        site_list = susun(connection, sites, peta, mapping, args.tech, sampai,
                          args.mundur, ambang, band_lookup)

        mentah = {}
        label = args.tech.split("_")[0]
        for grain, akhiran in (("1d", "D"), ("BH", "BH")):
            mentah[f"{label}{akhiran}"] = tarik_mentah(
                connection, peta, args.tech, grain, sampai, args.mundur,
                args.maks_baris_mentah)

        profil = Path(args.profil)
        if not profil.is_absolute():
            profil = here / args.profil
        semua_ambang = muat_ambang_profil(profil)
        ambang_sel = {k: semua_ambang[n] for k, n in PETA_PROFIL.items()
                      if n in semua_ambang}
        print(f"[INFO] pewarnaan sel memakai {len(ambang_sel)} ambang dari {profil.name}")

        out = tulis(Path(args.out), site_list, dilewati, mentah, ambang,
                    {"tech": args.tech, "sampai": sampai, "mundur": args.mundur,
                     "mapping": mapping_path.name, "siteref": bool(args.siteref)},
                    ambang_sel)

        hitungan = site_list["Status Workable"].value_counts()
        print(f"\n{out}")
        for status in ("Workable", "Not Workable", "Perlu Cek", "Data Kosong"):
            if status in hitungan:
                print(f"  {status:<13} {hitungan[status]}")
        if dilewati:
            print(f"  Dilewati      {len(dilewati)} (lihat sheet Dilewati)")

    except DataTidakAda as salah:
        print(f"\n{salah}\n", file=sys.stderr)
        sys.exit(1)


#: Dijalankan saat impor, setelah semua daftar kolom terdefinisi. Ditaruh di
#: sini dan bukan di dekat definisi fungsinya karena PETA_PROFIL baru ada di
#: bagian keluaran.
periksa_kosakata()


if __name__ == "__main__":
    main()
