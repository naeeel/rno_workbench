# [F1] dipindah dari ssh_app/tarikan_5g.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
tarikan_5g.py — baca tarikan 5G dan petakan cell-nya ke site
=============================================================

Tarikan 5G berbeda bentuk dari tarikan 4G, jadi tidak bisa dibaca dengan
jalur yang sama:

  - TIDAK ada kolom MSC, jadi site tidak bisa dibaca dari tarikan itu
    sendiri. Cell dipetakan ke site lewat RAN 5G ('Cell Name' -> 'Tower ID').
  - TIDAK ada kolom BAND yang setara 4G. Frequency Band-nya n40/n41, bukan
    lowband/midband, jadi tidak ada KPI per band di sini.
  - Hanya 4 KPI: NAV, Payload, dan Downlink Throughput (Num/Denom).
  - Akhirannya '_Denom', bukan '_Den' seperti 4G.

Satuan throughput: Num dalam bit, Denom dalam ms, jadi Num/Denom langsung
Mbps — sama seperti 4G, skala 1. (Dicek pada tarikan nyata: median 69,
p95 153, maksimum 372 Mbps — wajar untuk 5G.)
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from core.ssh import workable_status as ws

KOLOM_CELL = "MOEntity"
KOLOM_TANGGAL = ("Time", "Date", "Datetime", "Period")

#: Kolom di RAN 5G. 'Tower ID' berformat sama dengan Site ID di plan
#: (JAW-JK-KYB-1658), jadi bisa langsung dicocokkan.
REF_SITE = ("Tower ID", "TowerID", "Site ID")
REF_CELL = ("Cell Name", "Cellname", "NR Cell Name")

KPI_5G: list[dict] = [
    dict(kolom="NAV 5G ({g}) %", agg="mean",
         num=["5G_NAV_KPI"]),
    dict(kolom="Payload 5G ({g}) GB", agg="sum",
         num=["5G_Payload_KPI"]),
    dict(kolom="DL Thp 5G ({g}) Mbps", agg="ratio",
         num=["5G_User Downlink Average Throughput_Num"],
         den=["5G_User Downlink Average Throughput_Denom",
              "5G_User Downlink Average Throughput_Den"]),
]


def kpi_untuk(grain: str) -> list[dict]:
    return [dict(spec, kolom=spec["kolom"].format(g=grain)) for spec in KPI_5G]


def kolom_5g(grain: str) -> list[str]:
    return [spec["kolom"] for spec in kpi_untuk(grain)]


def baca_ref(path: Path) -> pd.DataFrame:
    """RAN 5G -> tabel (cell, site)."""
    frame = pd.read_excel(path) if path.suffix.lower() in {".xlsx", ".xlsb", ".xls"} \
        else pd.read_csv(path)
    site_col = next((c for c in REF_SITE if c in frame.columns), None)
    cell_col = next((c for c in REF_CELL if c in frame.columns), None)
    if site_col is None or cell_col is None:
        raise ws.DataTidakAda(
            f"RAN 5G {path.name} tidak punya kolom site/cell yang dikenali.\n"
            f"Dicari {REF_SITE} dan {REF_CELL}.\n"
            f"Yang ada: {list(frame.columns)[:12]}...")
    hasil = frame[[cell_col, site_col]].copy()
    hasil.columns = ["cell", "site"]
    hasil["cell"] = hasil["cell"].astype(str).str.strip()
    hasil["site"] = hasil["site"].astype(str).str.strip()
    return hasil.dropna().drop_duplicates(subset=["cell"])


def siapkan(tarikan: Path, ref: Path, grain: str, lapor=print) -> tuple[pd.DataFrame, dict]:
    """Baca tarikan 5G, petakan ke site, kembalikan (frame, peta kolom)."""
    if tarikan.suffix.lower() in {".csv", ".txt"}:
        frame = pd.read_csv(tarikan, low_memory=False)
    else:
        frame = pd.read_excel(tarikan)

    if KOLOM_CELL not in frame.columns:
        raise ws.DataTidakAda(
            f"Kolom '{KOLOM_CELL}' tidak ada di {tarikan.name}.\n"
            f"Yang terbaca: {list(frame.columns)[:12]}...")
    kolom_tanggal = next((c for c in KOLOM_TANGGAL if c in frame.columns), None)
    if kolom_tanggal is None:
        raise ws.DataTidakAda(
            f"Tidak ada kolom tanggal di {tarikan.name}. "
            f"Dicari salah satu dari {list(KOLOM_TANGGAL)}.")

    tersedia = {}
    for kolom in frame.columns:
        tersedia[_normalkan(kolom)] = kolom

    peta = {}
    lapor("[INFO] pemetaan kolom KPI 5G:")
    for spec in kpi_untuk(grain):
        num = next((tersedia[n] for n in spec["num"] if n in tersedia), None)
        den = next((tersedia[n] for n in spec.get("den", []) if n in tersedia), None)
        peta[spec["kolom"]] = {"num": num, "den": den}
        ok = num is not None and (den is not None or spec["agg"] != "ratio")
        lapor(f"  {'ok  ' if ok else 'TDK '}{spec['kolom']:26s} <- "
              f"{num or '(tidak ada)'}" + (f" / {den}" if den else ""))

    frame["_cell"] = frame[KOLOM_CELL].astype(str).str.strip()
    frame["_tanggal"] = pd.to_datetime(frame[kolom_tanggal], errors="coerce").dt.normalize()

    peta_cell = baca_ref(ref)
    frame = frame.merge(peta_cell, left_on="_cell", right_on="cell", how="left")
    frame["_site"] = frame["site"]

    tanpa_site = frame["_site"].isna().sum()
    if tanpa_site:
        contoh = frame.loc[frame["_site"].isna(), "_cell"].unique()[:3]
        lapor(f"[PERINGATAN] {tanpa_site:,} baris 5G tidak ketemu site-nya di "
              f"RAN 5G — tidak ikut dinilai. Contoh cell: {list(contoh)}")
    frame = frame[frame["_site"].notna()]
    lapor(f"[INFO] 5G: {frame['_site'].nunique()} site, "
          f"{frame['_cell'].nunique()} cell, kolom tanggal '{kolom_tanggal}'")
    return frame, peta


def _normalkan(nama) -> str:
    import re
    teks = str(nama).replace("\xa0", " ")
    teks = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", teks, flags=re.I)
    return re.sub(r"\s+", " ", teks).strip()


def hitung_site(frame: pd.DataFrame, peta: dict, grain: str) -> dict[str, dict]:
    """
    Satu angka per site per KPI, dari tanggal terakhir yang ada datanya.

    Kembalikan {site: {kolom: nilai|None}}. None berarti tidak terhitung,
    dan itu sengaja dibedakan dari nol.
    """
    hasil: dict[str, dict] = {}
    if frame.empty:
        return hasil
    for site, bagian in frame.groupby("_site"):
        akhir = bagian["_tanggal"].max()
        hari = bagian[bagian["_tanggal"] == akhir]
        nilai = {}
        for spec in kpi_untuk(grain):
            kolom = peta[spec["kolom"]]
            if kolom["num"] is None:
                nilai[spec["kolom"]] = None
                continue
            num = pd.to_numeric(hari[kolom["num"]], errors="coerce")
            if spec["agg"] == "sum":
                nilai[spec["kolom"]] = None if num.dropna().empty else float(num.sum())
            elif spec["agg"] == "mean":
                nilai[spec["kolom"]] = None if num.dropna().empty else float(num.mean())
            else:
                if kolom["den"] is None:
                    nilai[spec["kolom"]] = None
                    continue
                den = pd.to_numeric(hari[kolom["den"]], errors="coerce")
                tn, td = num.sum(), den.sum()
                nilai[spec["kolom"]] = (None if not td or pd.isna(td) or pd.isna(tn)
                                        else float(tn / td))
        nilai["_tanggal_5g"] = akhir.date().isoformat() if pd.notna(akhir) else ""
        hasil[str(site).strip()] = nilai
    return hasil
