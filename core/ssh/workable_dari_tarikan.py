# [F1] dipindah dari ssh_app/workable_dari_tarikan.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
workable_dari_tarikan.py — laporan Workable langsung dari berkas tarikan PMOWS
==============================================================================

Bedanya dengan workable_status.py: yang ini TIDAK butuh arsip parquet dan
TIDAK butuh siteref. Berkas tarikan seperti
"4G_Trend_Macro_hourly_<tanggal>.xlsx" sudah membawa semuanya sendiri:

    MSC      -> identitas site (mis. JAW-BT-PDG-0588)
    MOEntity -> nama cell
    BAND     -> band (angka: 850/900/1800/2100/2300)

Jadi bisa dipakai saat data baru ditarik dan belum sempat dimasukkan ke arsip.
Untuk pemakaian rutin, workable_status.py tetap yang dipakai karena ia
menggabungkan banyak tarikan lintas waktu.

Aturan vonis dan penulisan sheet diambil dari workable_status.py, bukan
disalin — supaya "Workable" berarti hal yang sama di kedua jalur.

Pemakaian:
    python workable_dari_tarikan.py --tarikan 4G_Trend_Macro_hourly_20260916.xlsx \\
           --plan "SSH_TASK_Plan.xlsx" --out Workable_Status.xlsx

    # tanpa plan: pakai semua site yang ada di tarikan
    python workable_dari_tarikan.py --tarikan <berkas> --out Workable_Status.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

import pandas as pd

from core.ssh import band_map as band_map
from core.ssh import identitas_sel as identitas_sel
from core.ssh import workable_status as ws

KOLOM_SITE = "(4G eNodeB FDD)MSC"
KOLOM_CELL = "MOEntity"
KOLOM_BAND = "(4G Cell FDD)BAND"
#: Kolom tanggal berbeda antar jenis tarikan: berkas harian memuat 'Date'
#: (plus 'Hour' dan 'Time'), berkas Busy Hour hanya 'Time'. Dicoba berurutan.
KOLOM_TANGGAL = ("Date", "Time", "Datetime", "Period")

#: Tiap KPI menyebut BEBERAPA kemungkinan nama kolom, karena penamaan berbeda
#: antar terbitan tarikan. Contoh nyata: NAV muncul sebagai '4G_NAV_KPI' di
#: tarikan ini tapi '4G_NAV_(Avail counter)_KPI' di katalog; throughput pakai
#: awalan 'Cell_' di tarikan ini tapi tidak di kpi_mapping_4g.csv. Yang benar
#: ditentukan dari isi berkas, bukan ditebak — lihat resolve_kolom().
KPI: list[dict] = [
    dict(kolom="NAV ({g}) %", agg="mean", band=None,
         num=["4G_NAV_KPI", "4G_NAV_(Avail counter)_KPI",
              "4G_NAV_Exclude_Project_KPI", "4G_NAV_Include_Project_KPI"]),
    dict(kolom="Payload ({g}) GB", agg="sum", band=None,
         num=["4G_Total Payload GB_KPI"]),
    dict(kolom="DL Thp ({g}) Mbps", agg="ratio", band=None, kpi="EUT (Busy Hour)",
         num=["4G_Cell_Downlink User Throughput_Num", "4G_Downlink User Throughput_Num"],
         den=["4G_Cell_Downlink User Throughput_Den", "4G_Downlink User Throughput_Den"]),
    dict(kolom="QPSK Lowband ({g}) %", agg="ratio", band="LOWBAND", kpi="QPSK LOWBAND",
         num=["4G_Cell_QPSK Rate_Num"], den=["4G_Cell_QPSK Rate_Den"]),
    dict(kolom="QPSK Midband ({g}) %", agg="ratio", band="MIDBAND_18", kpi="QPSK MIDBAND_18",
         num=["4G_Cell_QPSK Rate_Num"], den=["4G_Cell_QPSK Rate_Den"]),
    dict(kolom="SE Lowband ({g})", agg="ratio", band="LOWBAND", kpi="SE LOWBAND",
         num=["4G_Spectral_Efficiency_DL_Num"], den=["4G_Spectral_Efficiency_DL_Den"]),
    dict(kolom="SE Midband ({g})", agg="ratio", band="MIDBAND_18", kpi="SE MIDBAND_18",
         num=["4G_Spectral_Efficiency_DL_Num"], den=["4G_Spectral_Efficiency_DL_Den"]),
    dict(kolom="Rank2 Rate ({g}) %", agg="ratio", band="LOWBAND", kpi="RANK2 LOWBAND",
         num=["4G_Cell_MIMO Transmission Rank eq 2 Rate_Num"],
         den=["4G_Cell_MIMO Transmission Rank eq 2 Rate_Den"]),
    dict(kolom="CQI ({g})", agg="ratio", band="LOWBAND", kpi="CQI LOWBAND",
         num=["4G_Cell_CQI_Num"], den=["4G_Cell_CQI_Den"]),
]

#: Skala cadangan kalau kpi_mapping_4g.csv tidak ada. Angka yang benar-benar
#: dipakai dibaca dari CSV itu (muat_skala) supaya laporan ini dan ssh_draft.py
#: tidak berselisih kalau mapping-nya diubah.
SKALA_CADANGAN = {"QPSK LOWBAND": 100, "QPSK MIDBAND_18": 100, "RANK2 LOWBAND": 100,
                  "SE LOWBAND": 1, "SE MIDBAND_18": 1, "CQI LOWBAND": 1,
                  "EUT (Busy Hour)": 1}


def muat_skala(path: Path, lapor=print) -> dict[str, float]:
    """Ambil skala dari kpi_mapping_4g.csv; jatuh ke cadangan kalau tak ada."""
    if path.exists():
        skala = {}
        with path.open(encoding="utf-8-sig") as handle:
            for row in csv.DictReader(handle):
                skala[row["kpi_laporan"].strip()] = float(row.get("skala") or 1)
        return skala
    lapor(f"[INFO] {path.name} tidak ada — memakai skala bawaan")
    return dict(SKALA_CADANGAN)

def kpi_untuk(grain: str) -> list[dict]:
    """KPI dengan label sesuai jenis tarikan: '(Day)' atau '(BH)'.

    Label ikut isi berkas, bukan dipaku. Menyebut angka dari tarikan harian
    sebagai '(BH)' akan membuat pembaca mengira itu angka jam sibuk, dan
    sebaliknya angka BH berlabel '(Day)' menyembunyikan bahwa itu jam sibuk.
    """
    return [dict(spec, kolom=spec["kolom"].format(g=grain)) for spec in KPI]


def penentu_untuk(grain: str) -> tuple:
    return (f"NAV ({grain}) %", f"DL Thp ({grain}) Mbps")


def kolom_keluaran(grain: str) -> list[str]:
    return (["Cluster", "TowerID", "Tech", "Remark", "SiteID",
             "Tanggal Acuan (Last Day)", "Cell Payload>0 | Total"]
            + [k["kolom"] for k in kpi_untuk(grain)]
            + ["Status Workable", "Catatan (KPI belum memenuhi)"])


def tebak_grain(path: Path) -> str:
    """'BH' kalau nama berkas menandakan Busy Hour, selain itu 'Day'."""
    nama = path.name.lower()
    return "BH" if re.search(r"busy[_ ]?hour|[_-]bh[_.-]|bh", nama) else "Day"

PAYLOAD_NAMA = "4G_Total Payload GB_KPI"


def normalkan(nama) -> str:
    """Samakan penulisan kolom — sama dengan pmows_ingest.normalize_indicator_name."""
    teks = str(nama).replace("\xa0", " ")
    teks = re.sub(r"\((%|#|dBm|dB|GB|Erl|ms|kbps|Mbps|times)\)\s*$", "", teks, flags=re.I)
    return re.sub(r"\s+", " ", teks).strip()


def resolve_kolom(tersedia: dict[str, str], kandidat: list[str]) -> str | None:
    """Pilih kandidat pertama yang benar-benar ada di berkas."""
    for nama in kandidat:
        if nama in tersedia:
            return tersedia[nama]
    return None




def peta_site_dari_siteref(path: Path, lapor=print) -> tuple[dict, dict]:
    """Bangun dua peta dari siteref: cell -> site, dan base ID -> site."""
    from core.ssh import siteref_tool as siteref_tool

    ref = siteref_tool.read_siteref(path)
    if "entity" not in ref.columns or "site_id" not in ref.columns:
        raise ws.DataTidakAda(
            f"Siteref {path.name} tidak punya kolom cell/site yang dikenali.")
    ref = ref.copy()
    ref["entity"] = ref["entity"].astype(str).str.strip()
    ref["site_id"] = ref["site_id"].astype(str).str.strip()
    ref = ref[ref["site_id"].ne("") & ~ref["site_id"].str.lower().isin(
        {"nan", "none", "-"})]

    per_cell = dict(zip(ref["entity"], ref["site_id"]))
    per_base = {}
    for entity, site in per_cell.items():
        kunci = identitas_sel.base_entity(entity)
        if kunci:
            per_base.setdefault(kunci, site)
    lapor(f"[INFO] siteref: {len(per_cell):,} cell -> {len(set(per_cell.values())):,} site "
          f"({len(per_base):,} base entity ID)")
    return per_cell, per_base


def siapkan(path: Path, grain: str = "Day", siteref: Path | None = None,
            lapor=print) -> tuple[pd.DataFrame, dict]:
    """
    Baca tarikan, petakan kolom, kembalikan (frame, peta kolom KPI).

    Peta kolom dilaporkan ke layar supaya kelihatan KPI mana yang ketemu dan
    mana yang tidak — kolom kosong di laporan jadi bisa ditelusuri ke sini,
    bukan jadi misteri.
    """
    if path.suffix.lower() in {".csv", ".txt"}:
        frame = pd.read_csv(path, encoding="utf-8-sig", low_memory=False)
    elif path.suffix.lower() == ".xlsb":
        frame = pd.read_excel(path, engine="pyxlsb")
    else:
        frame = pd.read_excel(path)

    tersedia = {normalkan(c): c for c in frame.columns}
    for wajib in (KOLOM_SITE, KOLOM_CELL):
        if wajib not in frame.columns:
            raise ws.DataTidakAda(
                f"Kolom '{wajib}' tidak ada di {path.name}.\n"
                f"Kolom yang terbaca: {list(frame.columns)[:12]}...")

    kolom_tanggal = next((c for c in KOLOM_TANGGAL if c in frame.columns), None)
    if kolom_tanggal is None:
        raise ws.DataTidakAda(
            f"Tidak ada kolom tanggal di {path.name}. "
            f"Dicari salah satu dari {list(KOLOM_TANGGAL)}.\n"
            f"Kolom yang terbaca: {list(frame.columns)[:12]}...")
    lapor(f"[INFO] kolom tanggal: '{kolom_tanggal}' | jenis tarikan: {grain}")

    peta = {}
    lapor("[INFO] pemetaan kolom KPI:")
    for spec in kpi_untuk(grain):
        num = resolve_kolom(tersedia, spec["num"])
        den = resolve_kolom(tersedia, spec.get("den", [])) if spec["agg"] == "ratio" else None
        ok = num is not None and (den is not None or spec["agg"] != "ratio")
        peta[spec["kolom"]] = {"num": num, "den": den}
        tanda = "ok  " if ok else "TDK "
        lapor(f"  {tanda}{spec['kolom']:26s} <- {num or '(tidak ada)'}"
              + (f" / {den}" if den else ""))

    frame["_cell"] = frame[KOLOM_CELL].astype(str).str.strip()

    # Site id: dari kolom MSC kalau memang terisi, selain itu dicari lewat
    # siteref. Tarikan PMOWS mentah TIDAK membawa site id — kolom MSC ada
    # tapi kosong seluruhnya. Itulah gunanya siteref.
    dari_msc = pd.Series([""] * len(frame), index=frame.index, dtype=object)
    if KOLOM_SITE in frame.columns:
        # NA harus diubah jadi "" LEBIH DULU. Dengan tipe string Arrow di
        # pandas 3, astype(str) membiarkan NaN tetap NA — bukan jadi teks
        # "nan" — sehingga .isin(...) menghasilkan NA, ~NA juga NA, dan
        # pemeriksaan "kosong" gagal tanpa galat: seluruh baris terbaca
        # sebagai terisi padahal semuanya NaN.
        dari_msc = (frame[KOLOM_SITE].astype("string").fillna("")
                    .astype(object).astype(str).str.strip())
        dari_msc = dari_msc.mask(
            dari_msc.str.lower().isin({"nan", "none", "-"}), "")
    terisi = int(dari_msc.ne("").sum())

    if terisi == len(frame) and terisi > 0:
        frame["_site"] = dari_msc
        lapor(f"[INFO] site id dari kolom '{KOLOM_SITE}' (terisi penuh)")
    elif siteref is None:
        # Tiga keadaan, bukan dua. Kolom kosong SELURUHNYA memang tidak bisa
        # dilanjutkan. Tapi kosong SEBAGIAN — mis. 963 dari 53.072 baris —
        # masih bisa dipakai; menolaknya berarti memblokir berkas yang
        # sebenarnya berguna hanya karena 1,8% barisnya pincang.
        if terisi == 0:
            raise ws.DataTidakAda(
                f"Kolom '{KOLOM_SITE}' kosong di SELURUH {len(frame):,} baris "
                f"{path.name}.\n"
                "Tarikan PMOWS mentah memang tidak membawa site id — harus "
                "dicari lewat siteref.\n"
                "Beri --siteref <siteref.json/.parquet/.xlsb/.xlsx>.")
        kurang = len(frame) - terisi
        lapor(f"[PERINGATAN] '{KOLOM_SITE}' kosong di {kurang:,} dari "
              f"{len(frame):,} baris ({kurang / len(frame):.1%}).")
        lapor(f"             Baris itu TIDAK ikut dinilai. Beri --siteref "
              "supaya site-nya bisa dicari lewat nama cell.")
        frame["_site"] = dari_msc.replace("", pd.NA)
    else:
        per_cell, per_base = peta_site_dari_siteref(siteref, lapor)
        lewat_cell = frame["_cell"].map(per_cell)
        # Cell yang tidak ada di siteref dicoba lewat base entity ID-nya,
        # yang bertahan melewati swap vendor (BD -> JK).
        lewat_base = frame["_cell"].map(lambda c: per_base.get(identitas_sel.base_entity(c)))
        frame["_site"] = (dari_msc.replace("", pd.NA)
                          .fillna(lewat_cell).fillna(lewat_base))

        n_cell = int(lewat_cell.notna().sum())
        n_base = int(lewat_base.notna().sum() - lewat_cell.notna().sum())
        lapor(f"[INFO] site id dari siteref: {n_cell:,} baris lewat nama cell"
              + (f", {n_base:,} lewat base entity ID" if n_base > 0 else ""))
        hilang = frame["_site"].isna()
        if hilang.any():
            contoh = list(frame.loc[hilang, "_cell"].unique()[:4])
            lapor(f"[PERINGATAN] {int(hilang.sum()):,} baris "
                  f"({frame.loc[hilang, '_cell'].nunique()} cell) tidak ketemu "
                  "site-nya di siteref — tidak ikut dinilai.")
            lapor(f"             Contoh: {contoh}")
            lapor("             Biasanya siteref belum terbitan terbaru.")
        frame["_site"] = frame["_site"].astype(object)
    frame["_tanggal"] = pd.to_datetime(frame[kolom_tanggal], errors="coerce")
    # Berkas BH memuat jam; yang dipakai tanggalnya saja supaya "hari terakhir"
    # berarti satu hari penuh, bukan satu jam.
    frame["_tanggal"] = frame["_tanggal"].dt.normalize()
    frame.attrs["kolom_tanggal"] = kolom_tanggal
    if KOLOM_BAND in frame.columns:
        frame["_band"] = frame[KOLOM_BAND].map(band_map.category_of)
    else:
        frame["_band"] = None
        lapor(f"[INFO] kolom '{KOLOM_BAND}' tidak ada — KPI per band akan kosong")

    frame = frame[frame["_site"].notna()]
    frame = frame[frame["_site"].astype(str).str.strip().ne("")]
    lapor(f"[INFO] {frame['_site'].nunique()} site, {frame['_cell'].nunique()} cell "
          "siap dinilai")
    return frame, peta


def hitung(frame_site: pd.DataFrame, spec: dict, peta: dict,
           skala: dict) -> float | None:
    """Satu angka level site. None = tidak terhitung, dibedakan dari 0."""
    kolom = peta[spec["kolom"]]
    if kolom["num"] is None:
        return None
    subset = frame_site
    if spec["band"] is not None:
        subset = subset[subset["_band"] == spec["band"]]
    if subset.empty:
        return None

    num = pd.to_numeric(subset[kolom["num"]], errors="coerce")
    if spec["agg"] == "sum":
        return None if num.dropna().empty else float(num.sum())
    if spec["agg"] == "mean":
        return None if num.dropna().empty else float(num.mean())

    if kolom["den"] is None:
        return None
    den = pd.to_numeric(subset[kolom["den"]], errors="coerce")
    total_num, total_den = num.sum(), den.sum()
    if not total_den or pd.isna(total_den) or pd.isna(total_num):
        return None
    faktor = skala.get(spec.get("kpi", ""), 1)
    return float(total_num / total_den * faktor)


def cell_payload(frame_site: pd.DataFrame, kolom_payload: str | None) -> str:
    if kolom_payload is None:
        return ""
    total = frame_site["_cell"].nunique()
    nilai = pd.to_numeric(frame_site[kolom_payload], errors="coerce")
    aktif = frame_site.loc[nilai > 0, "_cell"].nunique()
    return f"{aktif} | {total}"


def susun(frame: pd.DataFrame, peta: dict, sites: list[dict] | None,
          tech: str, ambang: dict, skala: dict, penentu: tuple,
          grain: str = "Day", sites_5g: set | None = None,
          nilai_5g: dict | None = None, kolom_5g: list | None = None,
          lapor=print) -> tuple[pd.DataFrame, list[dict]]:
    ada_di_tarikan = set(frame["_site"].unique())
    if sites is None:
        sites = [{"site_id": s, "cluster": "", "remark": ""} for s in sorted(ada_di_tarikan)]
        lapor(f"[INFO] tanpa plan: memakai {len(sites)} site dari tarikan")

    # Kolom yang headernya ada tapi isinya kosong sama sekali adalah penyebab
    # paling sering laporan "semua Perlu Cek". Sebut di muka, jangan biarkan
    # pemakai menebak dari kolom kosong di hasil.
    for spec in kpi_untuk(grain):
        sumber = peta[spec["kolom"]]["num"]
        if sumber and pd.to_numeric(frame[sumber], errors="coerce").notna().sum() == 0:
            tanda = "  <- PENENTU VONIS" if spec["kolom"] in penentu else ""
            lapor(f"[PERINGATAN] '{sumber}' kosong di SELURUH tarikan "
                  f"-> kolom '{spec['kolom']}' akan kosong{tanda}")

    nilai_5g = nilai_5g or {}
    kolom_5g = kolom_5g or []
    # Site yang KPI 5G-nya sudah terhitung tidak perlu ditahan lagi: vonisnya
    # kini memang sudah mencakup 5G.
    sites_5g = (sites_5g or set()) - set(nilai_5g)
    if nilai_5g:
        lapor(f"[INFO] {len(nilai_5g)} site punya KPI 5G terhitung — "
              "ikut menentukan vonis")
    if sites_5g:
        kena = sum(1 for s in sites if str(s["site_id"]).strip() in sites_5g)
        lapor(f"[INFO] {kena} site punya sisi 5G — vonisnya ditahan di "
              "'Perlu Cek' karena laporan ini menghitung KPI 4G saja")

    kolom_payload = peta.get(f"Payload ({grain}) GB", {}).get("num")
    baris, tanpa_data = [], []
    for site in sites:
        kunci = str(site["site_id"]).strip()
        bagian = frame[frame["_site"] == kunci]
        if bagian.empty:
            tanpa_data.append({"site_id": kunci, "alasan": "tidak ada barisnya di tarikan"})
            continue

        akhir = bagian["_tanggal"].max()
        hari_akhir = bagian[bagian["_tanggal"] == akhir]
        nilai = {spec["kolom"]: hitung(hari_akhir, spec, peta, skala)
                 for spec in kpi_untuk(grain)}
        lima = nilai_5g.get(kunci, {})
        for kolom in kolom_5g:
            nilai[kolom] = lima.get(kolom)
        # Penentu 5G hanya berlaku untuk site yang memang punya 5G. Menuntut
        # NAV 5G pada site 4G-saja akan membuat semuanya jatuh ke Perlu Cek.
        penentu_site = tuple(penentu) + tuple(
            k for k in kolom_5g if k in ambang and kunci in nilai_5g)
        status, catatan = ws.vonis(nilai, ambang, penentu_site)
        punya_5g = kunci in sites_5g
        status, catatan = ws.tahan_vonis_5g(status, catatan, punya_5g)

        baris.append({
            "Cluster": site.get("cluster", ""),
            "TowerID": kunci,
            "Tech": (f"{tech} + 5G" if (punya_5g or kunci in nilai_5g) else tech),
            "Remark": site.get("remark", ""),
            "SiteID": kunci,
            "Tanggal Acuan (Last Day)": akhir.date().isoformat() if pd.notna(akhir) else "",
            "Cell Payload>0 | Total": cell_payload(hari_akhir, kolom_payload),
            **nilai,
            "Status Workable": status,
            "Catatan (KPI belum memenuhi)": catatan,
        })
    kolom = kolom_keluaran(grain)
    if kolom_5g:
        sisip = kolom.index("Status Workable")
        kolom = kolom[:sisip] + list(kolom_5g) + kolom[sisip:]
    return pd.DataFrame(baris, columns=kolom), tanpa_data


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Laporan Workable langsung dari berkas tarikan PMOWS "
                    "(tanpa arsip, tanpa siteref)")
    parser.add_argument("--tarikan", required=True, help="berkas tarikan PMOWS")
    parser.add_argument("--plan", help="SSH Task Plan .xlsx — untuk Cluster/Remark "
                                       "dan untuk membatasi daftar site")
    parser.add_argument("--sheet", default="SSH Sitelist",
                        help="sheet yang dibaca (default 'SSH Sitelist')")
    parser.add_argument("--partner", default="ZMG",
                        help="saring kolom Partner (default ZMG)")
    parser.add_argument("--semua-prio", action="store_true",
                        help="jangan batasi ke daftar tugas harian (Prio P0..P3)")
    parser.add_argument("--tech", default="4G")
    parser.add_argument("--profil", default="profil_ssh_4g_EXP.csv",
                        help="sumber ambang untuk pewarnaan sel KPI")
    parser.add_argument("--mapping", default="kpi_mapping_4g.csv",
                        help="sumber skala KPI, disamakan dengan ssh_draft.py")
    parser.add_argument("--nav-min", type=float, default=99.0)
    parser.add_argument("--dl-thrp-min", type=float, default=5.0)
    parser.add_argument("--tarikan-5g", help="tarikan 5G (.csv/.xlsx)")
    parser.add_argument("--siteref",
                        help="siteref (.parquet/.xlsb/.xlsx) — WAJIB kalau kolom "
                             "MSC di tarikan kosong, yang normal untuk tarikan "
                             "PMOWS mentah")
    parser.add_argument("--ran-5g", help="RAN 5G (.xlsx) — peta Cell Name -> Tower ID")
    parser.add_argument("--nav-5g-min", type=float, default=99.0,
                        help="ambang NAV 5G (default 99, sama seperti 4G)")
    parser.add_argument("--dl-thrp-5g-min", type=float, default=None,
                        help="ambang DL Thp 5G (Mbps). TIDAK diisi secara "
                             "bawaan: belum ada ambang 5G yang disepakati di "
                             "profil SSH, dan menebak angkanya berarti "
                             "menentukan nasib site dengan angka karangan. "
                             "Tanpa ini, DL Thp 5G ditampilkan saja.")
    parser.add_argument("--grain", default="auto", choices=["auto", "Day", "BH"],
                        help="jenis tarikan: harian (Day) atau Busy Hour (BH). "
                             "'auto' menebak dari nama berkas.")
    parser.add_argument("--penentu", default="",
                        help="KPI yang menentukan vonis, dipisah koma. Default: "
                             "NAV + DL Thp. Kalau NAV kosong di tarikan, "
                             "bisa dipersempit, mis. --penentu 'DL Thp (Day) Mbps'. "
                             "Ini mengubah arti 'Workable', jadi sengaja tidak "
                             "otomatis.")
    parser.add_argument("--maks-baris-mentah", type=int, default=100_000)
    parser.add_argument("--out", default="Workable_Status.xlsx")
    args = parser.parse_args()

    try:
        tarikan = Path(args.tarikan)
        grain = tebak_grain(tarikan) if args.grain == "auto" else args.grain
        frame, peta = siapkan(tarikan, grain,
                              Path(args.siteref) if args.siteref else None)

        penentu = (tuple(p.strip() for p in args.penentu.split(",") if p.strip())
                   or penentu_untuk(grain))
        sah = {k["kolom"] for k in kpi_untuk(grain)}

        # KPI penentu yang kolomnya tidak ada sama sekali membuat SELURUH baris
        # jatuh ke "Perlu Cek" — laporan jadi, tapi tidak memutuskan apa pun.
        # Lebih baik dikatakan di depan daripada baru ketahuan dari hasil.
        buntu = [k for k in penentu if peta.get(k, {}).get("num") is None]
        if buntu and len(buntu) == len(penentu):
            raise ws.DataTidakAda(
                "Tidak satu pun KPI penentu ada di tarikan ini: "
                + ", ".join(buntu) + ".\n"
                "Semua site akan jadi 'Perlu Cek' dan laporannya tidak "
                "memutuskan apa pun.\n"
                "Pilihannya: tarik ulang dengan kolom itu disertakan, atau "
                "pindahkan vonis ke KPI yang ada, mis.\n"
                f"  --penentu \"{sorted(k for k in sah if peta.get(k, {}).get('num'))[0]}\"")
        if buntu:
            sisa = [k for k in penentu if k not in buntu]
            print(f"[PERINGATAN] KPI penentu tidak ada di tarikan: "
                  f"{', '.join(buntu)}")
            print("             Akibatnya SEMUA site jadi 'Perlu Cek', bahkan "
                  "yang KPI lainnya lolos —")
            print("             karena KPI penentu yang tidak terhitung tidak "
                  "boleh dianggap lolos.")
            print(f"             Kalau memang mau divonis tanpa itu: "
                  f"--penentu \"{','.join(sisa)}\"")
        salah = [p for p in penentu if p not in sah]
        if salah:
            raise ws.DataTidakAda(
                f"--penentu tidak dikenal: {salah}\nPilihan: {sorted(sah)}")

        semua_ambang = {f"NAV ({grain}) %": args.nav_min,
                        f"DL Thp ({grain}) Mbps": args.dl_thrp_min}
        ambang = {k: semua_ambang[k] for k in penentu if k in semua_ambang}
        tanpa_ambang = [p for p in penentu if p not in semua_ambang]
        if tanpa_ambang:
            raise ws.DataTidakAda(
                f"Belum ada ambang untuk: {tanpa_ambang}. "
                f"Yang punya ambang: NAV ({grain}) %, DL Thp ({grain}) Mbps.")

        lewat: list[dict] = []
        sites = None
        sites_5g: set = set()
        if args.plan:
            sites, lewat = ws.baca_plan(Path(args.plan), args.sheet,
                                        args.partner or None,
                                        prio_saja=not args.semua_prio)
            sites_5g = ws.baca_sites_5g(Path(args.plan))
            print(f"[INFO] sheet '{args.sheet}': {len(sites)} site dari plan"
                  + ("" if args.semua_prio else " (Prio P0-P3)"))
        print(f"[INFO] penentu vonis: {', '.join(penentu)}")

        skala = muat_skala(Path(args.mapping) if Path(args.mapping).is_absolute()
                           else Path(__file__).resolve().parent / args.mapping)
        nilai_5g: dict = {}
        kolom5: list = []
        if args.tarikan_5g:
            if not args.ran_5g:
                raise ws.DataTidakAda(
                    "--tarikan-5g perlu --ran-5g: tarikan 5G tidak punya kolom "
                    "MSC, jadi site-nya hanya bisa dicari lewat RAN 5G "
                    "(Cell Name -> Tower ID).")
            from core.ssh import tarikan_5g as t5
            grain5 = tebak_grain(Path(args.tarikan_5g)) if args.grain == "auto" else args.grain
            f5, p5 = t5.siapkan(Path(args.tarikan_5g), Path(args.ran_5g), grain5)
            nilai_5g = t5.hitung_site(f5, p5, grain5)
            kolom5 = t5.kolom_5g(grain5)
            ambang[f"NAV 5G ({grain5}) %"] = args.nav_5g_min
            if args.dl_thrp_5g_min is not None:
                ambang[f"DL Thp 5G ({grain5}) Mbps"] = args.dl_thrp_5g_min
            else:
                print("[INFO] DL Thp 5G ditampilkan saja, tidak ikut memvonis "
                      "(beri --dl-thrp-5g-min kalau mau ikut)")

        site_list, tanpa_data = susun(frame, peta, sites, args.tech, ambang,
                                      skala, penentu, grain=grain,
                                      sites_5g=sites_5g, nilai_5g=nilai_5g,
                                      kolom_5g=kolom5)
        lewat.extend(tanpa_data)
        if site_list.empty:
            raise ws.DataTidakAda(
                "Tidak ada satu pun site dari plan yang ada di tarikan.\n"
                f"  contoh site di plan    : {[s['site_id'] for s in (sites or [])][:3]}\n"
                f"  contoh site di tarikan : {sorted(frame['_site'].unique())[:3]}")

        dipakai = set(site_list["SiteID"])
        mentah = frame.loc[frame["_site"].isin(dipakai),
                           [frame.attrs["kolom_tanggal"], KOLOM_SITE,
                            KOLOM_CELL, KOLOM_BAND]
                           + [c for c in {v["num"] for v in peta.values()} |
                              {v["den"] for v in peta.values()} if c]
                           ].head(args.maks_baris_mentah)

        profil = Path(args.profil)
        if not profil.is_absolute():
            profil = Path(__file__).resolve().parent / args.profil
        ambang_sel = {kolom: ws.muat_ambang_profil(profil).get(nama)
                      for kolom, nama in ws.PETA_PROFIL.items()}
        ambang_sel = {k: v for k, v in ambang_sel.items() if v is not None}
        print(f"[INFO] pewarnaan sel memakai {len(ambang_sel)} ambang dari {profil.name}")

        out = ws.tulis(Path(args.out), site_list, lewat, {f"{args.tech}D": mentah}, ambang,
                       {"tech": args.tech,
                        "sampai": frame["_tanggal"].max().date(),
                        "mundur": frame["_tanggal"].nunique(),
                        "mapping": Path(args.tarikan).name, "siteref": True},
                       ambang_sel)

        hitungan = site_list["Status Workable"].value_counts()
        print(f"\n{out}")
        for status in ("Workable", "Not Workable", "Perlu Cek", "Data Kosong"):
            if status in hitungan:
                print(f"  {status:<13} {hitungan[status]}")
        if lewat:
            print(f"  Dilewati      {len(lewat)} (lihat sheet Dilewati)")

    except ws.DataTidakAda as salah:
        print(f"\n{salah}\n", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
