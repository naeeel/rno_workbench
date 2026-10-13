# [F1] dipindah dari ssh_app/workable_v2.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
workable_v2.py — laporan Workable format V2
============================================

Bentuknya mengikuti Workable_Status_V2.xlsx:

  - SATU BARIS PER SITE PER TECH. Site yang punya 4G dan 5G menghasilkan dua
    baris, masing-masing dengan Status sendiri.
  - KPI harian diambil dari tarikan Daily; DL Thp diambil dari tarikan Busy
    Hour. Karena itu tiap tech perlu DUA berkas tarikan.
  - Site yang belum MOCN 5G ditulis SiteID "N/A (NY MOCN)", KPI tanda hubung,
    Status Workable — belum ada 5G, jadi tidak ada yang bisa gagal.
  - Ambang ditulis di sheet sebagai blok "Threshold Control", supaya pembaca
    laporan bisa melihat angka yang dipakai tanpa membuka kode.

SiteID BUKAN TowerID. TowerID itu JAW-BT-TGR-0199; SiteID itu base entity ID
yang diambil dari nama cell: 'SR5G23_5474130N23_531_MM' -> segmen kedua
'5474130N23' -> buang kode band di ekor -> '5474130N'. Pola yang sama dipakai
4G ('DP4G85_461D798E85_131' -> '461D798E').
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from core.ssh import band_map as band_map
from core.ssh import identitas_sel as identitas_sel
from core.ssh import rules as ssh_rules
from core import theme as T
from core.ssh import workable_status as ws

_S = T.excel_styles()
HEAD_FILL, HEAD_FONT = _S["head_fill"], _S["head_font"]
BODY_FONT, TITLE_FONT, NOTE_FONT = _S["body"], _S["title"], _S["note"]
GOOD_FILL, WARN_FILL, BAD_FILL, NEUTRAL_FILL = (
    _S["good"], _S["warn"], _S["bad"], _S["neutral"])

KOSONG = "-"
BELUM_MOCN = "N/A (NY MOCN)"

KOLOM = [
    "Cluster", "TowerID", "Tech", "Remark", "SiteID",
    "Tanggal Acuan (Last Day)", "Last Day Count Cell Payload>0 | Total",
    "NAV (Day) %", "Payload (Day) GB", "DL Thp (BH) Mbps",
    "QPSK Distribution Lowband (Day) %", "QPSK Distribution Midband (Day) %",
    "Spectral Efficiency Lowband (Day)", "Spectral Efficiency Midband (Day)",
    "Rank2 Rate (Day) %", "CQI (Day)",
    "Status Workable", "Catatan (KPI belum memenuhi)",
]

#: Pengelompokan band MENURUT LAPORAN INI, bukan menurut band_map.
#: band_map menaruh 2300 di HIGHBAND dan tidak mengenali 700 maupun 2600;
#: kalau dipakai apa adanya, cell 700/2600 hilang diam-diam dan 2300 tidak
#: ikut Midband. Blok Threshold Control di berkas acuan menyebut tegas:
#: Lowband 700/850/900, Midband 1800/2100/2300/2600.
#: Blok Threshold Control ditaruh di kolom T/U/V; rumus vonis menunjuk $U$3..
KOL_AMBANG = "U"

BAND_LOW = {"700", "850", "900"}
BAND_MID = {"1800", "2100", "2300", "2600"}


def kelompok_band(nilai) -> str | None:
    """'LOW' / 'MID' / None. Menerima 1800, '1800', 'L1800'."""
    if nilai is None:
        return None
    teks = str(nilai).strip().upper().lstrip("L")
    if teks.endswith(".0"):
        teks = teks[:-2]
    if teks in BAND_LOW:
        return "LOW"
    if teks in BAND_MID:
        return "MID"
    return None

#: Ambang yang ditulis di blok Threshold Control. Angkanya dari
#: Workable_Status_V2.xlsx; DL Thp 3 juga cocok dengan 'EUT (Busy Hour) >= 3'
#: di profil_ssh_4g_EXP.csv.
AMBANG_BAWAAN = {
    "NAV (%)": 99.0,
    "Payload (GB)": 300.0,
    "DL Thp (Mbps)": 3.0,
    "QPSK Lowband Max (%)": 50.0,
    "QPSK Midband Max (%)": 45.0,
    "SE Lowband Min": 1.1,
    "SE Midband Min": 1.5,
    "Rank2 Min (%)": 20.0,
    "CQI Min": 8.0,
}

#: Keterangan yang ikut ditulis di blok Threshold Control, supaya pembaca tahu
#: arah pembandingannya tanpa membuka kode.
KETERANGAN_AMBANG = {
    "NAV (%)": "NAV harus di ATAS ambang ini",
    "Payload (GB)": "Payload harus di ATAS ambang ini",
    "DL Thp (Mbps)": "DL Thp (BH) harus di ATAS ambang ini",
    "QPSK Lowband Max (%)": "QPSK Distribution band 700/850/900, wajib DI BAWAH ini",
    "QPSK Midband Max (%)": "QPSK Distribution band 1800/2100/2300/2600, wajib DI BAWAH ini",
    "SE Lowband Min": "Spectral Efficiency band 700/850/900, wajib DI ATAS ini",
    "SE Midband Min": "Spectral Efficiency band 1800/2100/2300/2600, wajib DI ATAS ini",
    "Rank2 Min (%)": "MIMO Transmission Rank2 Rate, wajib DI ATAS ini",
    "CQI Min": "CQI, wajib DI ATAS ini",
}

#: KPI yang memvonis. Sisanya ditampilkan sebagai bahan lihat.
#: kolom -> (kunci ambang, operator lolos, label di kolom Catatan)
#: Arahnya TIDAK seragam: NAV/Payload/DL Thp memakai '>' ketat, QPSK '<='
#: (makin kecil makin baik), sisanya '>='. Diambil apa adanya dari rumus di
#: berkas acuan — menyeragamkannya akan mengubah vonis di titik ambang.
PENENTU = {
    "NAV (Day) %": ("NAV (%)", ">", "NAV"),
    "Payload (Day) GB": ("Payload (GB)", ">", "Payload"),
    "DL Thp (BH) Mbps": ("DL Thp (Mbps)", ">", "DL Thp BH"),
    "QPSK Distribution Lowband (Day) %": ("QPSK Lowband Max (%)", "<=", "QPSK Lowband"),
    "QPSK Distribution Midband (Day) %": ("QPSK Midband Max (%)", "<=", "QPSK Midband"),
    "Spectral Efficiency Lowband (Day)": ("SE Lowband Min", ">=", "SE Lowband"),
    "Spectral Efficiency Midband (Day)": ("SE Midband Min", ">=", "SE Midband"),
    "Rank2 Rate (Day) %": ("Rank2 Min (%)", ">=", "Rank2"),
    "CQI (Day)": ("CQI Min", ">=", "CQI"),
}

KOL_SITE_4G = "(4G eNodeB FDD)MSC"
KOL_CELL = "MOEntity"
KOL_BAND_4G = "(4G Cell FDD)BAND"
KOL_WAKTU = ("Date", "Time", "Datetime", "Period")

#: num/den per KPI. Beberapa nama berbeda antar terbitan tarikan, jadi tiap
#: KPI menyebut beberapa kemungkinan dan yang dipakai ditentukan dari isi
#: berkas (lihat petakan()).
KPI_4G_HARIAN = {
    "NAV (Day) %": dict(agg="mean", band=None,
                        num=["4G_NAV_KPI", "4G_NAV_(Avail counter)_KPI"]),
    "Payload (Day) GB": dict(agg="sum", band=None,
                             num=["4G_Total Payload GB_KPI"]),
    "QPSK Distribution Lowband (Day) %": dict(
        agg="ratio", band="LOW", skala=100,
        num=["4G_Cell_QPSK Rate_Num"], den=["4G_Cell_QPSK Rate_Den"]),
    "QPSK Distribution Midband (Day) %": dict(
        agg="ratio", band="MID", skala=100,
        num=["4G_Cell_QPSK Rate_Num"], den=["4G_Cell_QPSK Rate_Den"]),
    "Spectral Efficiency Lowband (Day)": dict(
        agg="ratio", band="LOW",
        num=["4G_Spectral_Efficiency_DL_Num"], den=["4G_Spectral_Efficiency_DL_Den"]),
    "Spectral Efficiency Midband (Day)": dict(
        agg="ratio", band="MID",
        num=["4G_Spectral_Efficiency_DL_Num"], den=["4G_Spectral_Efficiency_DL_Den"]),
    "Rank2 Rate (Day) %": dict(
        agg="ratio", band=None, skala=100,
        num=["4G_Cell_MIMO Transmission Rank eq 2 Rate_Num"],
        den=["4G_Cell_MIMO Transmission Rank eq 2 Rate_Den"]),
    "CQI (Day)": dict(agg="ratio", band=None,
                      num=["4G_Cell_CQI_Num"], den=["4G_Cell_CQI_Den"]),
}
KPI_4G_BH = {
    "DL Thp (BH) Mbps": dict(agg="ratio", band=None,
                             num=["4G_Cell_Downlink User Throughput_Num",
                                  "4G_Downlink User Throughput_Num"],
                             den=["4G_Cell_Downlink User Throughput_Den",
                                  "4G_Downlink User Throughput_Den"]),
}
KPI_5G_HARIAN = {
    "NAV (Day) %": dict(agg="mean", band=None, num=["5G_NAV_KPI"]),
    "Payload (Day) GB": dict(agg="sum", band=None, num=["5G_Payload_KPI"]),
}
KPI_5G_BH = {
    "DL Thp (BH) Mbps": dict(agg="ratio", band=None,
                             num=["5G_User Downlink Average Throughput_Num"],
                             den=["5G_User Downlink Average Throughput_Denom",
                                  "5G_User Downlink Average Throughput_Den"]),
}


def _slug(kunci: str) -> str:
    """'QPSK Lowband Max (%)' -> 'qpsk-lowband-max'."""
    teks = re.sub(r"\(.*?\)", "", kunci).strip().lower()
    return re.sub(r"[^a-z0-9]+", "-", teks).strip("-")


def normalkan(nama) -> str:
    teks = str(nama).replace("\xa0", " ")
    teks = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", teks, flags=re.I)
    return re.sub(r"\s+", " ", teks).strip()




def kenali_tarikan(paths) -> dict:
    """
    Kelompokkan berkas tarikan jadi 4g_daily / 4g_bh / 5g_daily / 5g_bh
    berdasarkan namanya.

    Penamaan yang dipakai konsisten — '20260919_4G_Busy_Hour.csv',
    '20260919_5G_Daily.csv' — jadi keempatnya bisa dikenali sendiri dan
    pemakai tidak perlu memilih satu per satu ke kotak yang berbeda.

    Yang TIDAK dikenali dikembalikan di kunci 'lain' supaya bisa disebut,
    bukan dibuang diam-diam.
    """
    hasil = {"4g_daily": None, "4g_bh": None, "5g_daily": None,
             "5g_bh": None, "lain": []}
    for path in paths:
        nama = Path(path).name.lower()
        tech = "5g" if re.search(r"(^|[^a-z0-9])5g([^a-z0-9]|$)", nama) else (
            "4g" if re.search(r"(^|[^a-z0-9])4g([^a-z0-9]|$)", nama) else None)
        bh = bool(re.search(r"busy[_ -]?hour|[_-]bh[_.-]|[_-]bh$", nama))
        harian = bool(re.search(r"daily|harian", nama))
        # Nama harus menyebut grain-nya. Tanpa syarat ini, berkas seperti
        # 'RAN_5G_20260914.xlsx' — yang juga memuat '5G' — akan dikira tarikan
        # 5G harian, dan benar-tidaknya cuma bergantung urutan pemilihan.
        if tech is None or not (bh or harian):
            hasil["lain"].append(str(path))
            continue
        kunci = f"{tech}_{'bh' if bh else 'daily'}"
        if hasil[kunci] is not None:
            hasil["lain"].append(str(path))
        else:
            hasil[kunci] = str(path)
    return hasil


def baca(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in {".csv", ".txt"}:
        return pd.read_csv(path, low_memory=False)
    if path.suffix.lower() == ".xlsb":
        return pd.read_excel(path, engine="pyxlsb")
    return pd.read_excel(path)


def petakan(frame: pd.DataFrame, spesifikasi: dict, lapor=print) -> dict:
    """Tentukan kolom nyata untuk tiap KPI, dan laporkan yang tidak ketemu."""
    tersedia = {normalkan(c): c for c in frame.columns}
    peta = {}
    for nama, spec in spesifikasi.items():
        num = next((tersedia[n] for n in spec["num"] if n in tersedia), None)
        den = next((tersedia[n] for n in spec.get("den", []) if n in tersedia), None)
        # Urutan penting: **spec ditaruh DULU, supaya "num"/"den" hasil
        # resolusi tidak tertimpa daftar kandidat yang ada di spec.
        peta[nama] = {**spec, "num": num, "den": den}
        ok = num is not None and (den is not None or spec["agg"] != "ratio")
        lapor(f"  {'ok  ' if ok else 'TDK '}{nama:38s} <- {num or '(tidak ada)'}"
              + (f" / {den}" if den else ""))
    return peta


def siapkan_4g(path: Path, siteref: Path | None = None,
               lapor=print) -> pd.DataFrame:
    frame = baca(path)
    if KOL_CELL not in frame.columns:
        raise ws.DataTidakAda(
            f"Kolom '{KOL_CELL}' tidak ada di {path.name}.\n"
            f"Yang terbaca: {list(frame.columns)[:12]}...")
    waktu = next((c for c in KOL_WAKTU if c in frame.columns), None)
    if waktu is None:
        raise ws.DataTidakAda(
            f"Tidak ada kolom tanggal di {path.name}; dicari {list(KOL_WAKTU)}.")
    frame["_cell"] = frame[KOL_CELL].astype(str).str.strip()

    # Site id: dari MSC kalau terisi, selain itu lewat siteref. Tarikan PMOWS
    # mentah TIDAK membawa site id — kolom MSC ada tapi kosong seluruhnya.
    # NA diubah jadi "" LEBIH DULU: dengan tipe string Arrow di pandas 3,
    # astype(str) membiarkan NaN tetap NA sehingga pemeriksaan "kosong" gagal
    # tanpa galat.
    dari_msc = pd.Series([""] * len(frame), index=frame.index, dtype=object)
    if KOL_SITE_4G in frame.columns:
        dari_msc = (frame[KOL_SITE_4G].astype("string").fillna("")
                    .astype(object).astype(str).str.strip())
        dari_msc = dari_msc.mask(
            dari_msc.str.lower().isin({"nan", "none", "-"}), "")
    terisi = int(dari_msc.ne("").sum())

    if terisi == len(frame) and terisi > 0:
        frame["_site"] = dari_msc
    elif siteref is None:
        if terisi == 0:
            raise ws.DataTidakAda(
                f"Kolom '{KOL_SITE_4G}' kosong di SELURUH {len(frame):,} baris "
                f"{path.name}.\nTarikan PMOWS mentah memang tidak membawa "
                "site id — harus dicari lewat siteref.\n"
                "Beri --siteref <siteref.json/.parquet/.xlsb/.xlsx>.")
        kurang = len(frame) - terisi
        lapor(f"[PERINGATAN] '{KOL_SITE_4G}' kosong di {kurang:,} dari "
              f"{len(frame):,} baris — baris itu tidak ikut dinilai. "
              "Beri --siteref supaya bisa dicari lewat nama cell.")
        frame["_site"] = dari_msc.replace("", pd.NA)
    else:
        from core.ssh import siteref_tool as siteref_tool
        ref = siteref_tool.read_siteref(siteref)
        ref = ref[ref["site_id"].notna()]
        per_cell = dict(zip(ref["entity"].astype(str).str.strip(),
                            ref["site_id"].astype(str).str.strip()))
        per_base = {}
        for entity, site in per_cell.items():
            kunci = identitas_sel.base_entity(entity)
            if kunci:
                per_base.setdefault(kunci, site)
        lewat_cell = frame["_cell"].map(per_cell)
        lewat_base = frame["_cell"].map(
            lambda c: per_base.get(identitas_sel.base_entity(c)))
        frame["_site"] = (dari_msc.replace("", pd.NA)
                          .fillna(lewat_cell).fillna(lewat_base))
        n_cell = int(lewat_cell.notna().sum())
        n_base = int(lewat_base.notna().sum() - lewat_cell.notna().sum())
        lapor(f"[INFO] site id dari siteref: {n_cell:,} baris lewat nama cell"
              + (f", {n_base:,} lewat base entity ID" if n_base > 0 else ""))
        hilang = frame["_site"].isna()
        if hilang.any():
            contoh = list(frame.loc[hilang, "_cell"].unique()[:4])
            lapor(f"[PERINGATAN] {int(hilang.sum()):,} baris tidak ketemu "
                  f"site-nya di siteref. Contoh: {contoh}")
    frame["_tanggal"] = pd.to_datetime(frame[waktu], errors="coerce").dt.normalize()
    frame["_band"] = (frame[KOL_BAND_4G].map(kelompok_band)
                      if KOL_BAND_4G in frame.columns else None)
    frame = frame[frame["_site"].notna()]
    frame = frame[frame["_site"].astype(str).str.strip().ne("")]
    lapor(f"[INFO] 4G {path.name}: {frame['_site'].nunique()} site, "
          f"{frame['_cell'].nunique()} cell, kolom tanggal '{waktu}'")
    return frame


def siapkan_5g(path: Path, ref: pd.DataFrame, lapor=print) -> pd.DataFrame:
    frame = baca(path)
    if KOL_CELL not in frame.columns:
        raise ws.DataTidakAda(f"Kolom '{KOL_CELL}' tidak ada di {path.name}.")
    waktu = next((c for c in KOL_WAKTU if c in frame.columns), None)
    if waktu is None:
        raise ws.DataTidakAda(
            f"Tidak ada kolom tanggal di {path.name}; dicari {list(KOL_WAKTU)}.")
    frame["_cell"] = frame[KOL_CELL].astype(str).str.strip()
    frame["_tanggal"] = pd.to_datetime(frame[waktu], errors="coerce").dt.normalize()
    frame = frame.merge(ref, left_on="_cell", right_on="cell", how="left")
    frame["_site"] = frame["site"]
    frame["_band"] = None
    hilang = frame["_site"].isna().sum()
    if hilang:
        contoh = list(frame.loc[frame["_site"].isna(), "_cell"].unique()[:3])
        lapor(f"[PERINGATAN] {hilang:,} baris 5G tidak ketemu site-nya di RAN 5G "
              f"— tidak ikut dinilai. Contoh: {contoh}")
    frame = frame[frame["_site"].notna()]
    lapor(f"[INFO] 5G {path.name}: {frame['_site'].nunique()} site, "
          f"{frame['_cell'].nunique()} cell, kolom tanggal '{waktu}'")
    return frame


def baca_ran_5g(path: Path) -> pd.DataFrame:
    frame = baca(path)
    site_col = next((c for c in ("Tower ID", "TowerID", "Site ID")
                     if c in frame.columns), None)
    cell_col = next((c for c in ("Cell Name", "Cellname", "NR Cell Name")
                     if c in frame.columns), None)
    if site_col is None or cell_col is None:
        raise ws.DataTidakAda(
            f"RAN 5G {path.name} tidak punya kolom site/cell yang dikenali.\n"
            f"Yang ada: {list(frame.columns)[:12]}...")
    hasil = frame[[cell_col, site_col]].copy()
    hasil.columns = ["cell", "site"]
    for kolom in ("cell", "site"):
        hasil[kolom] = hasil[kolom].astype(str).str.strip()
    return hasil.drop_duplicates(subset=["cell"])


def hitung(bagian: pd.DataFrame, spec: dict) -> float | None:
    """Satu angka level site. None = tidak terhitung, dibedakan dari nol."""
    if spec["num"] is None or bagian.empty:
        return None
    subset = bagian
    if spec.get("band") is not None:
        subset = subset[subset["_band"] == spec["band"]]
    if subset.empty:
        return None
    num = pd.to_numeric(subset[spec["num"]], errors="coerce")
    if spec["agg"] == "sum":
        return None if num.dropna().empty else float(num.sum())
    if spec["agg"] == "mean":
        return None if num.dropna().empty else float(num.mean())
    if spec["den"] is None:
        return None
    den = pd.to_numeric(subset[spec["den"]], errors="coerce")
    tn, td = num.sum(), den.sum()
    if not td or pd.isna(td) or pd.isna(tn):
        return None
    return float(tn / td * spec.get("skala", 1))


def hari_terakhir(frame: pd.DataFrame, site: str) -> pd.DataFrame:
    bagian = frame[frame["_site"] == site]
    if bagian.empty:
        return bagian
    return bagian[bagian["_tanggal"] == bagian["_tanggal"].max()]


def cell_payload(bagian: pd.DataFrame, kolom: str | None) -> str:
    if bagian.empty or kolom is None:
        return KOSONG
    total = bagian["_cell"].nunique()
    nilai = pd.to_numeric(bagian[kolom], errors="coerce")
    return f"{bagian.loc[nilai > 0, '_cell'].nunique()} | {total}"


def vonis(nilai: dict, ambang: dict) -> tuple[str, str]:
    """
    Vonis + catatan KPI mana yang belum memenuhi.

    ATURAN DARI BERKAS ACUAN, bukan karangan sendiri:

    - KPI yang TIDAK terhitung ('-') TIDAK menggugurkan. Rumus di berkas
      acuan menulis OR(J2="-", ...) untuk tiap KPI — tidak adanya data bukan
      bukti KPI-nya jelek.
    - Arah pembandingan tidak seragam: NAV/Payload/DL Thp pakai '>' KETAT,
      QPSK '<=' (makin kecil makin baik), SE/Rank2/CQI '>='. Menyeragamkannya
      akan mengubah vonis tepat di titik ambang.
    - Kalau salah satu QPSK tidak terhitung, catatannya menyebut
      '[QPSK: tdk ada data]' — penanda bahwa penilaiannya belum lengkap,
      terpisah dari daftar KPI yang benar-benar gagal.
    """
    gagal = []
    for kolom, (kunci, op, label) in PENENTU.items():
        angka = nilai.get(kolom)
        if angka is None:
            continue
        batas = ambang[kunci]
        lolos = (angka > batas if op == ">" else
                 angka >= batas if op == ">=" else
                 angka <= batas)
        if not lolos:
            gagal.append(label)

    catatan = "; ".join(gagal)
    qpsk_kosong = any(nilai.get(k) is None for k in
                      ("QPSK Distribution Lowband (Day) %",
                       "QPSK Distribution Midband (Day) %"))
    if qpsk_kosong:
        catatan = (catatan + "; " if catatan else "") + "[QPSK: tdk ada data]"

    return ("Need Check" if gagal else "Workable"), catatan


def baris_tech(site: dict, tech: str, harian: pd.DataFrame, bh: pd.DataFrame,
               peta_harian: dict, peta_bh: dict, ambang: dict,
               punya_tech: bool | None) -> dict:
    """
    punya_tech: True = ada datanya; False = tech itu memang belum ada di site
    (belum MOCN); None = tidak diketahui — tidak ada di tarikan, tapi juga
    tidak ada acuan yang bilang site ini tidak punya tech tersebut.

    Ketiganya harus dibedakan. 'Belum MOCN' boleh Workable karena tidak ada
    yang bisa gagal; 'tidak diketahui' TIDAK boleh, karena itu berarti
    meluluskan site yang datanya memang tidak pernah dilihat.
    """
    kunci = site["site_id"]
    baris = {k: "" for k in KOLOM}
    baris.update({"Cluster": site.get("cluster", ""), "TowerID": kunci,
                  "Tech": tech, "Remark": site.get("remark", "")})

    if punya_tech is not True:
        baris["SiteID"] = BELUM_MOCN if punya_tech is False else KOSONG
        for kolom in KOLOM[5:16]:
            baris[kolom] = KOSONG
        baris["Status Workable"] = ("Workable" if punya_tech is False
                                    else "Data Kosong")
        baris["Catatan (KPI belum memenuhi)"] = (
            "" if punya_tech is False else "tidak ada di tarikan")
        return baris

    hari = hari_terakhir(harian, kunci)
    jam = hari_terakhir(bh, kunci)
    sumber = hari if not hari.empty else jam
    baris["SiteID"] = (sorted({identitas_sel.base_entity(c) for c in sumber["_cell"]})[0]
                       if not sumber.empty else KOSONG)
    acuan = hari["_tanggal"].max() if not hari.empty else (
        jam["_tanggal"].max() if not jam.empty else None)
    baris["Tanggal Acuan (Last Day)"] = (
        acuan.date().isoformat() if acuan is not None and pd.notna(acuan) else KOSONG)
    baris["Last Day Count Cell Payload>0 | Total"] = cell_payload(
        hari, peta_harian.get("Payload (Day) GB", {}).get("num"))

    nilai = {}
    for nama, spec in peta_harian.items():
        nilai[nama] = hitung(hari, spec)
    for nama, spec in peta_bh.items():
        nilai[nama] = hitung(jam, spec)
    for kolom in KOLOM[7:16]:
        angka = nilai.get(kolom)
        baris[kolom] = KOSONG if angka is None else angka
    status, catatan = vonis(nilai, ambang)
    baris["Status Workable"] = status
    baris["Catatan (KPI belum memenuhi)"] = catatan
    return baris


#: Tata letak sheet mentah. URUTAN INI MENGIKAT: rumus di Site List menunjuk
#: kolomnya lewat huruf ('4GD'!H:H), jadi menyisipkan kolom di tengah akan
#: membuat setiap rumus menunjuk kolom yang salah tanpa galat apa pun.
#: Huruf kolomnya dihitung dari daftar ini, bukan ditulis tangan.
KOLOM_MENTAH_4G_HARIAN = [
    "TowerID", "SiteID", "Band", "Band Group", "Time", "MOEntity",
    "Actual NAV", "Payload GB",
    "QPSK Num", "QPSK Den", "SE Num", "SE Den",
    "Rank2 Num", "Rank2 Den", "CQI Num", "CQI Den",
]
KOLOM_MENTAH_4G_BH = [
    "TowerID", "SiteID", "Band", "Band Group", "Time", "MOEntity",
    "DL Thp Num", "DL Thp Den",
]
#: Tata letak 5G dibuat SAMA dengan 4G supaya satu rumus bisa melayani
#: keduanya lewat IF(Tech="4G", ..., ...). Kolom yang tidak berlaku untuk 5G
#: (QPSK/SE/Rank2/CQI) tetap ada tapi kosong — rumusnya menghasilkan "-",
#: yang memang artinya "tidak terhitung".
KOLOM_MENTAH_5G_HARIAN = KOLOM_MENTAH_4G_HARIAN
KOLOM_MENTAH_5G_BH = KOLOM_MENTAH_4G_BH


def huruf(kolom: list[str], nama: str) -> str:
    """Huruf kolom Excel untuk sebuah nama di sheet mentah."""
    return get_column_letter(kolom.index(nama) + 1)


#: Sumber tiap kolom mentah: nama KPI di peta + bagian (num/den).
ISI_MENTAH = {
    "Actual NAV": ("NAV (Day) %", "num"),
    "Payload GB": ("Payload (Day) GB", "num"),
    "QPSK Num": ("QPSK Distribution Lowband (Day) %", "num"),
    "QPSK Den": ("QPSK Distribution Lowband (Day) %", "den"),
    "SE Num": ("Spectral Efficiency Lowband (Day)", "num"),
    "SE Den": ("Spectral Efficiency Lowband (Day)", "den"),
    "Rank2 Num": ("Rank2 Rate (Day) %", "num"),
    "Rank2 Den": ("Rank2 Rate (Day) %", "den"),
    "CQI Num": ("CQI (Day)", "num"),
    "CQI Den": ("CQI (Day)", "den"),
    "DL Thp Num": ("DL Thp (BH) Mbps", "num"),
    "DL Thp Den": ("DL Thp (BH) Mbps", "den"),
}


def sheet_mentah_tetap(frame: pd.DataFrame, peta: dict, sites: set,
                       kolom: list[str]) -> pd.DataFrame:
    """
    Sheet mentah dengan tata letak tetap, supaya rumus di Site List bisa
    menunjuknya lewat huruf kolom.

    'Actual NAV' dikosongkan saat NAV bernilai 0 — persis seperti kolom
    bernama sama di berkas acuan. Sebabnya AVERAGEIFS mengabaikan sel kosong
    tapi ikut menghitung nol, jadi cell mati akan menyeret rata-rata NAV
    turun drastis kalau nolnya dibiarkan.
    """
    if frame is None or frame.empty:
        return pd.DataFrame(columns=kolom)
    bagian = frame[frame["_site"].isin(sites)].copy()
    if bagian.empty:
        return pd.DataFrame(columns=kolom)

    hasil = pd.DataFrame(index=bagian.index)
    hasil["TowerID"] = bagian["_site"]
    hasil["SiteID"] = bagian["_cell"].map(identitas_sel.base_entity)
    hasil["Band"] = bagian.get("_band_asli", bagian["_band"])
    hasil["Band Group"] = bagian["_band"]
    hasil["Time"] = bagian["_tanggal"].dt.date.astype(str)
    hasil["MOEntity"] = bagian["_cell"]

    for nama in kolom[6:]:
        kpi, sisi = ISI_MENTAH[nama]
        spec = peta.get(kpi) or {}
        sumber = spec.get(sisi)
        if sumber is None or sumber not in bagian.columns:
            hasil[nama] = pd.NA
            continue
        nilai = pd.to_numeric(bagian[sumber], errors="coerce")
        if nama == "Actual NAV":
            nilai = nilai.where(nilai > 0)
        hasil[nama] = nilai
    return hasil[kolom]


def sheet_mentah(frame: pd.DataFrame, peta: dict, sites: set) -> pd.DataFrame:
    """
    Dump untuk telusur: hanya site yang dilaporkan, hanya kolom yang dipakai.

    Tarikan mentah bisa 53 ribu baris x 81 kolom; menulis semuanya sel per sel
    menghabiskan memori dan tidak menolong — yang dicari pembaca adalah angka
    yang masuk laporan, bukan seluruh tarikan.
    """
    if frame is None or frame.empty:
        return pd.DataFrame()
    bagian = frame[frame["_site"].isin(sites)].copy()
    if bagian.empty:
        return bagian
    hasil = pd.DataFrame({
        "TowerID": bagian["_site"],
        "SiteID": bagian["_cell"].map(identitas_sel.base_entity),
        "Band": bagian["_band"],
        "Time": bagian["_tanggal"].dt.date.astype(str),
        "MOEntity": bagian["_cell"],
    })
    for spec in peta.values():
        for kunci in ("num", "den"):
            nama = spec.get(kunci)
            if nama and nama not in hasil.columns:
                hasil[nama] = bagian[nama].values
    return hasil


def lapor_cakupan_5g(sites: list[dict], data: dict, lapor=print) -> None:
    """
    Sebutkan seberapa jauh data 5G benar-benar menutupi daftar tugas.

    Tanpa ini, site yang 5G-nya tidak tertarik hanya muncul sebagai
    'N/A (NY MOCN)' — yang berarti "belum MOCN 5G". Padahal penyebabnya bisa
    lain sama sekali: RAN 5G belum memuat site itu, atau tarikan 5G-nya dibuat
    untuk daftar site yang berbeda. Ketiganya terlihat sama di laporan, jadi
    bedanya harus disebut di log.
    """
    if data.get("5g_harian") is None:
        return
    plan = {s["site_id"] for s in sites}
    di_ran = plan & set(data.get("site_5g") or set())
    ada_data = plan & set(data.get("site_5g_data") or set())
    di_tarikan = set(data.get("site_5g_data") or set())

    lapor(f"[INFO] cakupan 5G: {len(di_ran)} dari {len(plan)} site di plan "
          f"terdaftar di RAN 5G; {len(ada_data)} punya baris di tarikan 5G")
    if len(di_ran) < len(plan):
        lapor(f"       {len(plan) - len(di_ran)} site ditandai "
              f"'{BELUM_MOCN}'. Itu berarti TIDAK ADA di RAN 5G — bisa karena "
              "memang belum MOCN 5G, bisa juga karena RAN 5G-nya belum "
              "terbitan terbaru.")
    diluar = di_tarikan - plan
    if diluar:
        lapor(f"[PERINGATAN] tarikan 5G memuat {len(diluar)} site yang TIDAK "
              "ada di plan — tarikannya dibuat untuk daftar site lain.")
        lapor(f"             Contoh: {sorted(diluar)[:3]}")
    if not ada_data:
        lapor("[PERINGATAN] TIDAK ADA satu pun site plan yang punya data 5G. "
              "Sheet 5GD/5GBH akan kosong.")


def susun(sites: list[dict], data: dict, ambang: dict, lapor=print) -> pd.DataFrame:
    lapor_cakupan_5g(sites, data, lapor)
    baris = []
    for site in sites:
        kunci = site["site_id"]
        if data["4g_harian"] is not None:
            # Untuk 4G tidak ada acuan sejenis RAN 5G, jadi site yang tidak
            # ada di tarikan berstatus "tidak diketahui" (None), bukan
            # "belum MOCN". Site Smartfren mis. ZJKT_4592 tidak ada di
            # tarikan XL — meluluskannya berarti lolos tanpa data.
            punya = True if kunci in data["site_4g"] else None
            baris.append(baris_tech(site, "4G", data["4g_harian"], data["4g_bh"],
                                    data["peta_4g_harian"], data["peta_4g_bh"],
                                    ambang, punya))
        if data["5g_harian"] is not None:
            # RAN 5G adalah daftar apa yang MEMANG ada, jadi di sini "tidak
            # terdaftar" benar-benar berarti belum MOCN 5G.
            punya = (True if kunci in data["site_5g_data"]
                     else (False if kunci not in data["site_5g"] else None))
            baris.append(baris_tech(site, "5G", data["5g_harian"], data["5g_bh"],
                                    data["peta_5g_harian"], data["peta_5g_bh"],
                                    ambang, punya))
    return pd.DataFrame(baris, columns=KOLOM)


#: Kolom Site List -> huruf kolomnya. Dihitung dari KOLOM supaya tidak ada
#: daftar huruf yang ditulis tangan dan bisa menyimpang.
def _huruf_site(nama: str) -> str:
    return get_column_letter(KOLOM.index(nama) + 1)


def rumus_kpi(nama: str, baris: int, saring_tanggal: bool) -> str:
    """
    Rumus satu sel KPI: AVERAGEIFS/SUMIFS yang menunjuk sheet mentah.

    Ditulis sebagai RUMUS, bukan angka jadi, supaya pembaca laporan bisa
    menelusuri satu angka sampai ke baris mentahnya — dan supaya mengubah
    ambang di blok Threshold Control langsung menghitung ulang vonisnya.

    Penyaringnya: TowerID, tanggal acuan, dan (untuk KPI per band) kelompok
    band. Penyaring tanggal bisa dimatikan lewat --rumus-tanpa-tanggal, untuk
    meniru berkas acuan yang menjumlah SELURUH isi sheet tanpa pandang
    tanggal. Bawaannya menyaring, supaya angkanya sesuai label '(Day)'.
    """
    tower, tanggal = f"${_huruf_site('TowerID')}{baris}", f"${_huruf_site('Tanggal Acuan (Last Day)')}{baris}"
    tech = f"${_huruf_site('Tech')}{baris}"

    def bagian(sheet: str, kolom: list[str], isi: str, fungsi: str,
               band: str | None) -> str:
        k = huruf(kolom, isi)
        syarat = [f"'{sheet}'!{k}:{k}", f"'{sheet}'!A:A", tower]
        if saring_tanggal:
            e = huruf(kolom, "Time")
            syarat += [f"'{sheet}'!{e}:{e}", tanggal]
        if band:
            d = huruf(kolom, "Band Group")
            syarat += [f"'{sheet}'!{d}:{d}", f'"{band}"']
        return f"{fungsi}({', '.join(syarat)})"

    def pasangan(sheet4: str, kol4: list, sheet5: str, kol5: list,
                 num: str, den: str, band: str | None, skala: float) -> str:
        atas4 = bagian(sheet4, kol4, num, "SUMIFS", band)
        bawah4 = bagian(sheet4, kol4, den, "SUMIFS", band)
        atas5 = bagian(sheet5, kol5, num, "SUMIFS", band)
        bawah5 = bagian(sheet5, kol5, den, "SUMIFS", band)
        kali = f" * {skala:g}" if skala != 1 else ""
        return (f'=IFERROR(IF({tech}="4G", {atas4}/{bawah4}, {atas5}/{bawah5})'
                f'{kali}, "-")')

    D, B = KOLOM_MENTAH_4G_HARIAN, KOLOM_MENTAH_4G_BH
    D5, B5 = KOLOM_MENTAH_5G_HARIAN, KOLOM_MENTAH_5G_BH

    if nama == "NAV (Day) %":
        a = bagian("4GD", D, "Actual NAV", "AVERAGEIFS", None)
        b = bagian("5GD", D5, "Actual NAV", "AVERAGEIFS", None)
        return f'=IFERROR(IF({tech}="4G", {a}, {b}), "-")'
    if nama == "Payload (Day) GB":
        # SUMIFS tanpa baris cocok mengembalikan 0, bukan galat — dan 0 gagal
        # ambang, sehingga "tidak ada data" terbaca sebagai "payload nol".
        # COUNTIFS dipakai untuk membedakan keduanya.
        a = bagian("4GD", D, "Payload GB", "SUMIFS", None)
        b = bagian("5GD", D5, "Payload GB", "SUMIFS", None)
        na = bagian("4GD", D, "Payload GB", "COUNTIFS", None).replace(
            f"'4GD'!{huruf(D, 'Payload GB')}:{huruf(D, 'Payload GB')}, ", "")
        nb = bagian("5GD", D5, "Payload GB", "COUNTIFS", None).replace(
            f"'5GD'!{huruf(D5, 'Payload GB')}:{huruf(D5, 'Payload GB')}, ", "")
        return (f'=IFERROR(IF({tech}="4G", IF({na}=0, "-", {a}), '
                f'IF({nb}=0, "-", {b})), "-")')
    if nama == "DL Thp (BH) Mbps":
        return pasangan("4GBH", B, "5GBH", B5, "DL Thp Num", "DL Thp Den", None, 1)
    if nama == "QPSK Distribution Lowband (Day) %":
        return pasangan("4GD", D, "5GD", D5, "QPSK Num", "QPSK Den", "LOW", 100)
    if nama == "QPSK Distribution Midband (Day) %":
        return pasangan("4GD", D, "5GD", D5, "QPSK Num", "QPSK Den", "MID", 100)
    if nama == "Spectral Efficiency Lowband (Day)":
        return pasangan("4GD", D, "5GD", D5, "SE Num", "SE Den", "LOW", 1)
    if nama == "Spectral Efficiency Midband (Day)":
        return pasangan("4GD", D, "5GD", D5, "SE Num", "SE Den", "MID", 1)
    if nama == "Rank2 Rate (Day) %":
        return pasangan("4GD", D, "5GD", D5, "Rank2 Num", "Rank2 Den", None, 100)
    if nama == "CQI (Day)":
        return pasangan("4GD", D, "5GD", D5, "CQI Num", "CQI Den", None, 1)
    raise KeyError(nama)


def rumus_cell_payload(baris: int, saring_tanggal: bool) -> str:
    """'n | total' — cell berpayload >0 dibanding seluruh cell site itu."""
    D = KOLOM_MENTAH_4G_HARIAN
    D5 = KOLOM_MENTAH_5G_HARIAN
    tower = f"${_huruf_site('TowerID')}{baris}"
    tanggal = f"${_huruf_site('Tanggal Acuan (Last Day)')}{baris}"
    tech = f"${_huruf_site('Tech')}{baris}"

    def hitung(sheet, kolom, dengan_payload):
        p = huruf(kolom, "Payload GB")
        e = huruf(kolom, "Time")
        syarat = [f"'{sheet}'!A:A", tower]
        if saring_tanggal:
            syarat += [f"'{sheet}'!{e}:{e}", tanggal]
        if dengan_payload:
            syarat = [f"'{sheet}'!{p}:{p}", '">0"'] + syarat
            return f"COUNTIFS({', '.join(syarat)})"
        return f"COUNTIFS({', '.join(syarat)})"

    a = f'{hitung("4GD", D, True)} & " | " & {hitung("4GD", D, False)}'
    b = f'{hitung("5GD", D5, True)} & " | " & {hitung("5GD", D5, False)}'
    return f'=IFERROR(IF({tech}="4G", {a}, {b}), "-")'


def rumus_vonis(baris: int, ambang_sel: dict) -> str:
    """
    Vonis sebagai rumus, menunjuk blok Threshold Control.

    Tiap KPI dibungkus OR(sel="-", ...) — KPI yang tidak terhitung tidak
    menggugurkan, sesuai rumus di berkas acuan.
    """
    syarat = []
    for kolom, (kunci, op, _) in PENENTU.items():
        sel = f"{_huruf_site(kolom)}{baris}"
        batas = f"${KOL_AMBANG}${ambang_sel[kunci]}"
        syarat.append(f'OR({sel}="-", IFERROR({sel}{op}{batas}, FALSE()))')
    return f'=IF(AND({", ".join(syarat)}), "Workable", "Need Check")'


def rumus_catatan(baris: int, ambang_sel: dict) -> str:
    """Daftar KPI yang belum memenuhi, dirakit dari sel-sel yang sama."""
    balik = {">": "<=", ">=": "<", "<=": ">"}
    potong = []
    for kolom, (kunci, op, label) in PENENTU.items():
        sel = f"{_huruf_site(kolom)}{baris}"
        batas = f"${KOL_AMBANG}${ambang_sel[kunci]}"
        potong.append(f'IF(AND({sel}<>"-", {sel}{balik[op]}{batas}), "{label}; ", "")')
    q1 = f'{_huruf_site("QPSK Distribution Lowband (Day) %")}{baris}'
    q2 = f'{_huruf_site("QPSK Distribution Midband (Day) %")}{baris}'
    potong.append(f'IF(OR({q1}="-", {q2}="-"), "[QPSK: tdk ada data]; ", "")')
    return "=TRIM(" + " & ".join(potong) + ")"


def tulis(out: Path, site_list: pd.DataFrame, ambang: dict,
          mentah: dict, lewat: list[dict], rumus: bool = True,
          saring_tanggal: bool = True) -> Path:
    book = Workbook()
    book.remove(book.active)
    sheet = book.create_sheet("Site List")

    for kolom, nama in enumerate(KOLOM, start=1):
        cell = sheet.cell(1, kolom, nama)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)

    # baris blok ambang, dipakai rumus vonis: {kunci: nomor baris}
    baris_ambang = {kunci: 3 + i for i, kunci in enumerate(ambang)}
    ambang_sel = PENENTU

    for nomor, row in enumerate(site_list.itertuples(index=False), start=2):
        kosong = row[KOLOM.index("SiteID")] in (BELUM_MOCN, KOSONG)
        for kolom, (nama, nilai) in enumerate(zip(KOLOM, row), start=1):
            if rumus and not kosong:
                if nama in PENENTU:
                    nilai = rumus_kpi(nama, nomor, saring_tanggal)
                elif nama == "Last Day Count Cell Payload>0 | Total":
                    nilai = rumus_cell_payload(nomor, saring_tanggal)
                elif nama == "Status Workable":
                    nilai = rumus_vonis(nomor, baris_ambang)
                elif nama == "Catatan (KPI belum memenuhi)":
                    nilai = rumus_catatan(nomor, baris_ambang)
            cell = sheet.cell(nomor, kolom, nilai)
            cell.font = BODY_FONT
            if isinstance(nilai, float):
                cell.number_format = "#,##0.00"
            elif isinstance(nilai, str) and nilai.startswith("="):
                cell.number_format = "#,##0.00" if nama in PENENTU else "General"
            if nama == "Status Workable":
                # Warna diambil dari vonis yang SUDAH dihitung python, bukan
                # dari rumusnya — openpyxl tidak mengevaluasi rumus, jadi
                # nilainya baru ada setelah Excel membukanya.
                asli = row[KOLOM.index("Status Workable")]
                cell.fill = {"Workable": GOOD_FILL, "Need Check": BAD_FILL,
                             "Data Kosong": NEUTRAL_FILL}.get(asli, NEUTRAL_FILL)
            elif nama in ambang_sel and isinstance(
                    row[KOLOM.index(nama)], (int, float)):
                nilai_asli = row[KOLOM.index(nama)]
                kunci, op, _ = ambang_sel[nama]
                batas = ambang[kunci]
                lolos = (nilai_asli > batas if op == ">" else
                         nilai_asli >= batas if op == ">=" else
                         nilai_asli <= batas)
                cell.fill = GOOD_FILL if lolos else BAD_FILL

    lebar = {"Cluster": 30, "TowerID": 18, "Tech": 7, "Remark": 14, "SiteID": 16,
             "Tanggal Acuan (Last Day)": 18,
             "Last Day Count Cell Payload>0 | Total": 16,
             "Status Workable": 14, "Catatan (KPI belum memenuhi)": 38}
    for kolom, nama in enumerate(KOLOM, start=1):
        sheet.column_dimensions[get_column_letter(kolom)].width = lebar.get(nama, 15)
    sheet.freeze_panes = "A2"

    # Blok Threshold Control di samping tabel, seperti di V2 — supaya pembaca
    # laporan bisa melihat ambang yang dipakai tanpa membuka kode.
    kol = KOLOM.index("Catatan (KPI belum memenuhi)") + 3
    sheet.cell(2, kol, "Threshold Control").font = TITLE_FONT
    for nomor, (nama, nilai) in enumerate(ambang.items(), start=3):
        sheet.cell(nomor, kol, nama).font = BODY_FONT
        sel = sheet.cell(nomor, kol + 1, nilai)
        sel.font = BODY_FONT
        sel.number_format = "#,##0.00"
        sheet.cell(nomor, kol + 2,
                   KETERANGAN_AMBANG.get(nama, "")).font = NOTE_FONT
    sheet.column_dimensions[get_column_letter(kol)].width = 22
    sheet.column_dimensions[get_column_letter(kol + 1)].width = 9
    sheet.column_dimensions[get_column_letter(kol + 2)].width = 56

    catatan = book.create_sheet("Catatan")
    garis = [
        "Satu baris per site per tech. Site ber-4G dan 5G menghasilkan dua baris.",
        "",
        "Sembilan KPI ikut memvonis; arah pembandingannya tidak seragam:",
        *[f"    {k}  {op} {ambang[a]:g}" for k, (a, op, _) in PENENTU.items()],
        "",
        "KPI yang tidak terhitung ('-') TIDAK menggugurkan — tidak adanya data",
        "bukan bukti KPI-nya jelek.",
        "",
        f"SiteID '{BELUM_MOCN}' = site belum MOCN di tech itu (menurut RAN 5G).",
        "Statusnya Workable karena belum ada yang bisa gagal, bukan karena",
        "sudah dicek dan lolos.",
        "",
        "SiteID '-' dengan status 'Data Kosong' berbeda artinya: site TIDAK ADA",
        "di tarikan, dan tidak ada acuan yang bilang tech itu memang belum ada.",
        "Itu tidak diluluskan — meluluskannya berarti lolos tanpa data pernah",
        "dilihat. Untuk 4G semua ketidakhadiran jatuh ke sini, karena tidak ada",
        "acuan sejenis RAN 5G untuk 4G.",
        "",
        "Tanda '-' berarti tidak terhitung, BUKAN nol.",
        "NAV dirata-rata antar cell (bukan dijumlah); Payload dijumlah;",
        "KPI rasio dihitung sum(num)/sum(den).",
        "DL Thp diambil dari tarikan Busy Hour; KPI lain dari tarikan Daily.",
        "SiteID diambil dari nama cell (segmen kedua, tanpa kode band).",
        "",
        "Warna sel: hijau = lolos ambang, merah = tidak.",
    ]
    catatan["A1"] = "Cara angka di Site List dihitung"
    catatan["A1"].font = TITLE_FONT
    for nomor, teks in enumerate(garis, start=3):
        catatan.cell(nomor, 1, teks).font = NOTE_FONT
    catatan.column_dimensions["A"].width = 95

    if lewat:
        ws._tulis_tabel(book.create_sheet("Dilewati"),
                        pd.DataFrame(lewat).rename(columns={"site_id": "SiteID",
                                                            "alasan": "Alasan"}),
                        {"SiteID": 18, "Alasan": 52})

    for nama, frame in mentah.items():
        lembar = book.create_sheet(nama)
        if frame is None or frame.empty:
            lembar["A1"] = f"Tidak ada baris untuk {nama}."
            lembar["A1"].font = BODY_FONT
        else:
            # pd.NA tidak bisa ditulis openpyxl; jadikan sel kosong supaya
            # AVERAGEIFS mengabaikannya (bukan menghitungnya sebagai nol).
            bersih = frame.head(100_000).astype(object).where(
                frame.head(100_000).notna(), None)
            ws._tulis_tabel(lembar, bersih)

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out


def main() -> None:
    p = argparse.ArgumentParser(description="Laporan Workable format V2")
    p.add_argument("--plan", required=True)
    p.add_argument("--sheet", default="SSH Sitelist")
    p.add_argument("--partner", default="ZMG")
    p.add_argument("--semua-prio", action="store_true")
    p.add_argument("--tarikan-4g", help="tarikan 4G Daily")
    p.add_argument("--tarikan-4g-bh", help="tarikan 4G Busy Hour")
    p.add_argument("--tarikan-5g", help="tarikan 5G Daily")
    p.add_argument("--tarikan-5g-bh", help="tarikan 5G Busy Hour")
    p.add_argument("--siteref",
                   help="siteref (.json cache / .parquet / .xlsb / .xlsx) — "
                        "wajib kalau kolom MSC di tarikan 4G kosong")
    p.add_argument("--ran-5g", help="RAN 5G (.xlsx)")
    # Satu opsi per ambang, namanya diturunkan dari kunci AMBANG_BAWAAN
    # supaya tidak ada daftar kedua yang bisa menyimpang.
    for _kunci, _nilai in AMBANG_BAWAAN.items():
        p.add_argument(f"--{_slug(_kunci)}", type=float, default=_nilai,
                       # '%' di-escape: argparse memformat teks bantuan,
                       # dan "(%)" di nama ambang akan dianggap penanda format.
                       help=(f"{_kunci} (bawaan {_nilai:g}) — "
                             f"{KETERANGAN_AMBANG.get(_kunci, '')}"
                             ).replace("%", "%%"))
    p.add_argument("--nilai-mati", action="store_true",
                   help="tulis angka jadi, bukan rumus. Bawaannya rumus, "
                        "supaya asal-usul tiap angka bisa ditelusuri dan "
                        "mengubah ambang langsung menghitung ulang vonis.")
    p.add_argument("--rumus-tanpa-tanggal", action="store_true",
                   help="rumus menjumlah SELURUH isi sheet mentah tanpa "
                        "menyaring tanggal, meniru berkas acuan. Bawaannya "
                        "menyaring ke Tanggal Acuan supaya angkanya sesuai "
                        "label '(Day)'.")
    p.add_argument("--out", default="Workable_Status_V2.xlsx")
    args = p.parse_args()

    try:
        if not args.tarikan_4g and not args.tarikan_5g:
            raise ws.DataTidakAda(
                "Beri minimal satu tarikan: --tarikan-4g dan/atau --tarikan-5g.")
        if args.tarikan_5g and not args.ran_5g:
            raise ws.DataTidakAda(
                "--tarikan-5g perlu --ran-5g: tarikan 5G tidak punya kolom MSC, "
                "jadi site-nya hanya bisa dicari lewat RAN 5G.")

        sites, lewat = ws.baca_plan(Path(args.plan), args.sheet,
                                    args.partner or None,
                                    prio_saja=not args.semua_prio)
        print(f"[INFO] sheet '{args.sheet}': {len(sites)} site"
              + (f", Partner={args.partner}" if args.partner else "")
              + ("" if args.semua_prio else ", Prio P0-P3"))

        ambang = {kunci: getattr(args, _slug(kunci).replace("-", "_"))
                  for kunci in AMBANG_BAWAAN}
        data = dict.fromkeys(
            ["4g_harian", "4g_bh", "5g_harian", "5g_bh"], None)
        data.update(peta_4g_harian={}, peta_4g_bh={}, peta_5g_harian={},
                    peta_5g_bh={}, site_4g=set(), site_5g=set(),
                    site_5g_data=set())
        mentah = {}

        if args.tarikan_4g:
            data["4g_harian"] = siapkan_4g(
                Path(args.tarikan_4g),
                Path(args.siteref) if args.siteref else None)
            print("[INFO] pemetaan KPI 4G harian:")
            data["peta_4g_harian"] = petakan(data["4g_harian"], KPI_4G_HARIAN)
            data["site_4g"] = set(data["4g_harian"]["_site"].unique())

        if args.tarikan_4g_bh:
            data["4g_bh"] = siapkan_4g(
                Path(args.tarikan_4g_bh),
                Path(args.siteref) if args.siteref else None)
            print("[INFO] pemetaan KPI 4G busy hour:")
            data["peta_4g_bh"] = petakan(data["4g_bh"], KPI_4G_BH)
            data["site_4g"] |= set(data["4g_bh"]["_site"].unique())

        elif args.tarikan_4g:
            data["4g_bh"] = data["4g_harian"].iloc[0:0]
            print("[INFO] tanpa --tarikan-4g-bh: kolom DL Thp (BH) 4G kosong")

        if args.tarikan_5g:
            ref = baca_ran_5g(Path(args.ran_5g))
            data["5g_harian"] = siapkan_5g(Path(args.tarikan_5g), ref)
            print("[INFO] pemetaan KPI 5G harian:")
            data["peta_5g_harian"] = petakan(data["5g_harian"], KPI_5G_HARIAN)
            # Site yang punya 5G ditentukan dari RAN 5G, bukan dari tarikan:
            # site bisa sudah MOCN tapi kebetulan tidak ada barisnya hari itu.
            data["site_5g"] = set(ref["site"].unique())
            data["site_5g_data"] = set(data["5g_harian"]["_site"].unique())

            if args.tarikan_5g_bh:
                data["5g_bh"] = siapkan_5g(Path(args.tarikan_5g_bh), ref)
                print("[INFO] pemetaan KPI 5G busy hour:")
                data["peta_5g_bh"] = petakan(data["5g_bh"], KPI_5G_BH)

            else:
                data["5g_bh"] = data["5g_harian"].iloc[0:0]
                print("[INFO] tanpa --tarikan-5g-bh: kolom DL Thp (BH) 5G kosong")

        site_list = susun(sites, data, ambang)

        dilaporkan = set(site_list["TowerID"])
        tata = {"4GD": KOLOM_MENTAH_4G_HARIAN, "4GBH": KOLOM_MENTAH_4G_BH,
                "5GD": KOLOM_MENTAH_5G_HARIAN, "5GBH": KOLOM_MENTAH_5G_BH}
        for nama, kunci, peta_kunci in (("4GD", "4g_harian", "peta_4g_harian"),
                                        ("4GBH", "4g_bh", "peta_4g_bh"),
                                        ("5GD", "5g_harian", "peta_5g_harian"),
                                        ("5GBH", "5g_bh", "peta_5g_bh")):
            # Sheet mentah SELALU dibuat, walau tarikannya tidak diberikan:
            # rumus di Site List menunjuk keempat sheet ini, dan sheet yang
            # tidak ada membuat rumusnya jadi #REF!.
            frame = data[kunci]
            mentah[nama] = sheet_mentah_tetap(
                frame if frame is not None else pd.DataFrame(),
                data[peta_kunci], dilaporkan, tata[nama])
        out = tulis(Path(args.out), site_list, ambang, mentah, lewat,
                    rumus=not args.nilai_mati,
                    saring_tanggal=not args.rumus_tanpa_tanggal)
        if not args.nilai_mati:
            print("[INFO] angka ditulis sebagai rumus; buka di Excel untuk "
                  "melihat hasilnya")

        print(f"\n{out}")
        print(f"  {len(site_list)} baris untuk {site_list['TowerID'].nunique()} site")
        for status, jumlah in site_list["Status Workable"].value_counts().items():
            print(f"  {status:<13} {jumlah}")
        belum = (site_list["SiteID"] == BELUM_MOCN).sum()
        if belum:
            print(f"  ({belum} di antaranya {BELUM_MOCN})")

    except ws.DataTidakAda as salah:
        print(f"\n{salah}\n", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
