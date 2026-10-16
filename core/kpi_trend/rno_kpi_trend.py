#!/usr/bin/env python3
"""
RNO KPI Trend — olah ekspor PRS (Huawei U2020) 4G menjadi workbook KPI siap baca.

Input  : satu atau beberapa file ekspor PRS (.xlsx / .csv / .zip berisi csv) dari template
         4G_CQI_SE_THP_Rank2_QPSK_RSSI, 4G_Trend_Rank2_QPSK_RSSI, 4G_Workable_Daily, dsb.
         IP69 + IP197 boleh dicampur. Sub-report dikenali dari header counter, bukan nama sheet.
Output : satu .xlsx berisi nilai KPI (bukan counter mentah) per site/band/cell, harian dan per jam,
         ringkasan vs ambang, watchlist cell, cek kualitas data, dan grafik trend per site.

Kenapa "angka ribuan / anomali": ekspor PRS berisi COUNTER mentah (bit, jumlah sampel, TB), bukan KPI.
Selain itu, CSV PRS memakai titik sebagai desimal; dibuka langsung di Excel berlokal Indonesia,
45.7529 terbaca 457.529. Tool ini membaca CSV sendiri (titik = desimal) lalu menghitung KPI.

Pemakaian:
  GUI : rno_kpi_trend.exe            (atau: python rno_kpi_trend.py)
  CLI : rno_kpi_trend.exe file1.xlsx file2.csv -o hasil.xlsx
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import sys
import threading
import time
import traceback
import zipfile
from dataclasses import dataclass, field, asdict

import numpy as np
import pandas as pd

APP = "RNO KPI Trend"
VERSION = "1.1.2"
AUTHOR = "Natanael"
AUTHOR_EMAIL = "nmanullang6@gmail.com"
CREDIT = f"Build by {AUTHOR} · {AUTHOR_EMAIL}"

BAND_CODE = {"07": "L700", "09": "L900", "85": "L850", "18": "L1800", "21": "L2100", "23": "L2300"}
BAND_ORDER = ["L700", "L850", "L900", "L1800", "L2100", "L2300", "?"]
CQI = [f"L.ChMeas.CQI.DL.{i}" for i in range(16)]
RI = [f"L.ChMeas.RI.Rank{i}" for i in range(1, 5)]
TB = ["L.Traffic.DL.SCH.QPSK.TB", "L.Traffic.DL.SCH.16QAM.TB", "L.Traffic.DL.SCH.64QAM.TB", "L.Traffic.DL.SCH.256QAM.TB"]
RSSI = ["L.UL.Interference.Avg", "L.UL.Interference.Max", "L.UL.Interference.Min"]
TA4 = [f"L.RA.TA.UE.Index{i}" for i in range(12)]
TA5 = [f"N.RA.TA.UE.Index{i}" for i in range(16)]
ASM = [f"L.CellSectorEQUIP.UL.RSSI.Avg.Ant{i}" for i in range(8)]
NRNI = "N.UL.NI.Avg"
# batas bin TA (m). 4G: indeks TA Huawei (1 TA = 78 m); 5G: dari user counter NR_Average TA (5G_TA_Dhika), indeks 0..12
TA4_LO = [0, 156, 234, 546, 1014, 1950, 3510, 6630, 14430, 30030, 53430, 76830]
TA5_LO = [0, 39, 117, 273, 507, 975, 1755, 3315, 7215, 15015, 30615, 57915, 100815]
ID_COLS = ["eNodeB Name", "Cell FDD TDD Indication", "Cell Name", "LocalCell Id", "eNodeB Function Name", "Integrity"]


# ----------------------------------------------------------------------------- konfigurasi
@dataclass
class Cfg:
    rank2_min: float = 20.0      # PIC 13 Okt: Rank2 > 20
    qpsk_max: float = 50.0       # PIC 8 Okt: QPSK < 50 (>=50 jangan submit)
    cqi_min: float = 7.0         # PIC 13 Okt: CQI > 7
    rssi_max: float = -105.0     # Hygiene RNO: UL RSSI <= -105 dBm
    se_lb: float = 1.1           # L700/L850/L900 (PIC 13 Okt)
    se_mb: float = 1.5           # L1800/L2100
    se_l2300: float = 1.9
    tdd_factor: float = 0.66     # porsi subframe DL L2300 (perkiraan)
    rssi_only_kpi_sites: bool = True
    trend_sites_max: int = 10    # sheet grafik per site, maksimum
    cell_sheet_sites_max: int = 3
    # --- TA (4G & 5G)
    ta_weight: str = "tengah"    # "tengah" = titik tengah bin (NR_Average TA Dhika) · "atas" = batas atas bin (user counter 4G_TA lama)
    ta_far_km: float = 3.0       # kolom % sampel TA > X km
    ta_far_pct_max: float = 0.0  # merah bila % TA > X km melebihi ini (0 = tidak dinilai)
    ta_avg_max: float = 0.0      # merah bila Avg TA (m) melebihi ini (0 = tidak dinilai)
    ta_bins: bool = False        # tampilkan % per bin
    ta_p90: bool = True          # tampilkan TA P90 (m)
    # --- ASM
    asm_thr: float = 6.0         # ASM imbalance (dB) > ambang = merah (Hygiene 06 ASM > 6)
    asm_method: str = "max-min"  # "max-min" | "max-median" | "max-mean"
    asm_ignore_below: float = -130.0  # antena dengan nilai ≤ ini dianggap tidak terpakai
    # --- 5G
    nr_ni_max: float = -105.0    # N.UL.NI.Avg > ambang = merah (sesuaikan)
    out_dir: str = ""

    def se_thr(self, band: str) -> float:
        if band in ("L700", "L850", "L900"):
            return self.se_lb
        if band in ("L1800", "L2100"):
            return self.se_mb
        if band == "L2300":
            return self.se_l2300
        return np.nan


def cfg_path() -> str:
    base = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    return os.path.join(base, "rno_kpi_trend_settings.json")


def load_cfg() -> Cfg:
    try:
        with open(cfg_path(), encoding="utf-8") as f:
            d = json.load(f)
        return Cfg(**{k: v for k, v in d.items() if k in Cfg.__dataclass_fields__})
    except Exception:
        return Cfg()


def save_cfg(c: Cfg) -> None:
    try:
        with open(cfg_path(), "w", encoding="utf-8") as f:
            json.dump(asdict(c), f, indent=1)
    except Exception:
        pass


# ----------------------------------------------------------------------------- baca input
NA_TOKENS = {"", "NIL", "/0", "-", "N/A", "NULL", "nan"}


def _clean_cols(cols):
    out = []
    for c in cols:
        c = str(c).strip().lstrip("﻿")
        c = re.sub(r"^((?:[LN])\.[A-Za-z0-9.]+)\([^()]*\)$", r"\1", c)  # buang satuan: X(bit) -> X
        out.append(c)
    return out


def _csv_text_to_df(text: str) -> pd.DataFrame | None:
    lines = text.splitlines()
    try:
        i = next(k for k, l in enumerate(lines) if l.lstrip("﻿").startswith(("Time,", "Date,", "Start Time,")))
    except StopIteration:
        return None
    body = [l for l in lines[i:] if l.strip() and not re.match(r"^\s*Total\s+\d+\s+Records", l)]
    df = pd.read_csv(io.StringIO("\n".join(body)), dtype=str, keep_default_na=False)
    df.columns = _clean_cols(df.columns)
    return df


def _xlsx_to_dfs(path: str):
    try:
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine="calamine")
    except Exception:
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    for name, raw in sheets.items():
        hdr = None
        for k in range(min(len(raw), 30)):
            v = str(raw.iat[k, 0]).strip()
            if v in ("Time", "Date", "Start Time"):
                hdr = k
                break
        if hdr is None:
            continue
        df = raw.iloc[hdr + 1:].copy()
        df.columns = _clean_cols(raw.iloc[hdr].tolist())
        df = df[~df.iloc[:, 0].astype(str).str.match(r"^\s*Total\s+\d+\s+Records")]
        yield name, df


def read_inputs(paths, log):
    """-> list of (label, DataFrame) mentah (string/objek)."""
    out = []
    for p in paths:
        base = os.path.basename(p)
        low = p.lower()
        try:
            if low.endswith(".zip"):
                with zipfile.ZipFile(p) as z:
                    for m in z.namelist():
                        if m.lower().endswith(".csv"):
                            df = _csv_text_to_df(z.read(m).decode("utf-8-sig", errors="replace"))
                            if df is not None:
                                out.append((f"{base}:{m}", df))
                            else:
                                log(f"  lewati {m}: header Time/Date tidak ditemukan")
            elif low.endswith(".csv"):
                with open(p, encoding="utf-8-sig", errors="replace") as f:
                    df = _csv_text_to_df(f.read())
                if df is None:
                    log(f"  lewati {base}: header Time/Date tidak ditemukan")
                else:
                    out.append((base, df))
            elif low.endswith((".xlsx", ".xlsm", ".xls")):
                n0 = len(out)
                for name, df in _xlsx_to_dfs(p):
                    out.append((f"{base}:{name}", df))
                if len(out) == n0:
                    log(f"  lewati {base}: tidak ada sheet dengan header Time/Date")
            else:
                log(f"  lewati {base}: format tidak dikenal")
        except Exception as e:
            log(f"  GAGAL baca {base}: {e}")
    return out


def normalize(df: pd.DataFrame) -> pd.DataFrame:
    df = df.loc[:, ~pd.Index(df.columns).duplicated()].copy()
    tcol = next(c for c in df.columns if c in ("Time", "Date", "Start Time"))
    cols = list(df.columns)
    first_ctr = next((i for i, c in enumerate(cols) if c.startswith(("L.", "N."))), len(cols))
    keep = [c for i, c in enumerate(cols) if c == tcol or i < first_ctr or c.startswith(("L.", "N."))]
    df = df[keep].rename(columns={tcol: "Time"})
    df = df.drop(columns=[c for c in ("Site", "Band", "Date") if c in df.columns])  # kolom turunan dari workbook olahan
    t = df["Time"]
    if pd.api.types.is_datetime64_any_dtype(t) or (len(t) and isinstance(t.iloc[0], (pd.Timestamp,))):
        t = pd.to_datetime(t).dt.strftime("%Y-%m-%d %H:%M")
    df["Time"] = t.astype(str).str.strip().str.slice(0, 16)
    for c in df.columns:
        if c.startswith(("L.", "N.")):
            s = df[c]
            if not pd.api.types.is_numeric_dtype(s):
                s = s.astype(str).str.strip()
                s = s.where(~s.isin(NA_TOKENS))
                s = s.str.replace(",", "", regex=False)  # pemisah ribuan bila ada
            df[c] = pd.to_numeric(s, errors="coerce")
    if "Integrity" in df:
        s = df["Integrity"].astype(str).str.strip()
        pct = s.str.endswith("%")
        v = pd.to_numeric(s.str.rstrip("%"), errors="coerce")
        df["Integrity"] = np.where(pct, v / 100.0, v)
    nename = "eNodeB Name" if "eNodeB Name" in df else ("gNodeB Name" if "gNodeB Name" in df else None)
    enb = (df[nename] if nename else pd.Series([""] * len(df), index=df.index)).astype(str)
    parts = enb.str.split("#")
    df["Site"] = np.where(parts.str.len() >= 2, parts.str[1], enb)
    cell = df.get("Cell Name", pd.Series([""] * len(df))).astype(str)
    df["Band"] = "NR" if nename == "gNodeB Name" else cell.str.extract(r"4G(\d\d)")[0].map(BAND_CODE).fillna("?")
    df["Date"] = df["Time"].str.slice(0, 10)
    return df


def classify(df):
    cols = set(df.columns)
    kinds = []
    if cols & set(RSSI):
        kinds.append("rssi")
    if (cols & set(RI)) or (cols & set(TB)) or (cols & set(CQI)) or "L.Thrp.bits.DL" in cols:
        kinds.append("kpi")
    if cols & set(TA4):
        kinds.append("ta4")
    if cols & set(TA5):
        kinds.append("ta5")
    if cols & set(ASM):
        kinds.append("asm")
    if NRNI in cols:
        kinds.append("nrni")
    return kinds


def ta_far_col(cfg):
    return f"% TA > {cfg.ta_far_km:g} km"


def ta_metrics(sums: pd.DataFrame, tech: str, cfg: Cfg) -> pd.DataFrame:
    """sums: jumlah counter TA per baris → Avg TA, P90, % jauh, % per bin."""
    lo = np.array(TA4_LO if tech == "4G" else TA5_LO, dtype=float)
    up = np.append(lo[1:], lo[-1])
    cols = (TA4 if tech == "4G" else TA5)[:len(lo)]
    C = sums.reindex(columns=cols).to_numpy(dtype=float)
    C = np.nan_to_num(C)
    n = C.sum(1)
    w = up if cfg.ta_weight == "atas" else (lo + up) / 2
    out = pd.DataFrame(index=sums.index)
    out["Sampel TA"] = n
    with np.errstate(invalid="ignore", divide="ignore"):
        out["Avg TA (m)"] = np.where(n > 0, (C * w).sum(1) / n, np.nan)
        X = cfg.ta_far_km * 1000
        frac = np.where(lo >= X, 1.0, np.where(up <= X, 0.0, (up - X) / np.where(up > lo, up - lo, 1)))
        out[ta_far_col(cfg)] = np.where(n > 0, (C * frac).sum(1) / n * 100, np.nan)
        if cfg.ta_p90:
            cum = np.cumsum(C, 1) / np.where(n > 0, n, 1)[:, None]
            p = []
            for i in range(len(C)):
                if n[i] <= 0:
                    p.append(np.nan); continue
                k = int(np.argmax(cum[i] >= 0.9))
                prev = cum[i][k - 1] if k > 0 else 0.0
                share = cum[i][k] - prev
                p.append(lo[k] + (up[k] - lo[k]) * ((0.9 - prev) / share if share > 0 else 0))
            out["TA P90 (m)"] = p
        if cfg.ta_bins:
            for j in range(len(lo)):
                lab = f"% {lo[j]/1000:g}-{up[j]/1000:g} km" if up[j] > lo[j] else f"% ≥{lo[j]/1000:g} km"
                out[lab] = np.where(n > 0, C[:, j] / n * 100, np.nan)
    return out


# ----------------------------------------------------------------------------- KPI
def kpi_defs(df, period_sec, cfg: Cfg):
    """nama -> (Series num, Series den, faktor, format) — hanya yang kolomnya tersedia."""
    d = {}
    c = df.columns
    if all(x in c for x in CQI):
        q = df[CQI]
        d["CQI"] = ((q.fillna(0).values * np.arange(16)).sum(axis=1), q.sum(axis=1, min_count=1), 1.0)
    if "L.Thrp.bits.DL" in c and "L.ChMeas.PRB.DL.Used.Avg" in c:
        tdd = df.get("Cell FDD TDD Indication", pd.Series([""] * len(df))).astype(str).str.upper().eq("CELL_TDD")
        den = df["L.ChMeas.PRB.DL.Used.Avg"] * 180e3 * period_sec * np.where(tdd, cfg.tdd_factor, 1.0)
        d["SE (bps/Hz)"] = (df["L.Thrp.bits.DL"], den, 1.0)
    if "L.Thrp.bits.DL" in c and "L.Thrp.Time.Cell.DL.HighPrecision" in c:
        d["DL THP (Mbps)"] = (df["L.Thrp.bits.DL"], df["L.Thrp.Time.Cell.DL.HighPrecision"], 1 / 1000)
    if all(x in c for x in RI):
        d["Rank2 %"] = (df["L.ChMeas.RI.Rank2"], df[RI].sum(axis=1, min_count=1), 100.0)
    if all(x in c for x in TB):
        d["QPSK %"] = (df["L.Traffic.DL.SCH.QPSK.TB"], df[TB].sum(axis=1, min_count=1), 100.0)
    if "L.ChMeas.PRB.DL.Used.Avg" in c and "L.ChMeas.PRB.DL.Avail" in c:
        d["PRB Util %"] = (df["L.ChMeas.PRB.DL.Used.Avg"], df["L.ChMeas.PRB.DL.Avail"], 100.0)
    return d


FMT = {"CQI": "#,##0.00", "SE (bps/Hz)": "#,##0.000", "DL THP (Mbps)": "#,##0.00", "Rank2 %": "#,##0.00",
       "QPSK %": "#,##0.00", "PRB Util %": "#,##0.00", "RSSI Avg (dBm)": "#,##0.0", "RSSI Max (dBm)": "#,##0.0",
       "Avg TA (m)": "#,##0", "TA P90 (m)": "#,##0", "Sampel TA": "#,##0", "ASM imbalance (dB)": "#,##0.0",
       "ASM max (dBm)": "#,##0.0", "NR UL NI Avg (dBm)": "#,##0.0", "NR UL NI Max jam (dBm)": "#,##0.0",
       **{f"Ant{i} (dBm)": "#,##0.0" for i in range(8)}}


def add_numden(df, defs):
    out = df.copy()
    names = []
    for n, (num, den, k) in defs.items():
        out[f"_n_{n}"] = np.asarray(num, dtype=float)
        out[f"_d_{n}"] = np.asarray(den, dtype=float)
        names.append((n, k))
    return out, names


def aggregate(df, keys, names):
    cols = [c for c in df.columns if c.startswith(("_n_", "_d_"))]
    g = df.groupby(keys, sort=True)
    s = g[cols].sum(min_count=1)
    res = pd.DataFrame(index=s.index)
    res["n_cell"] = g["Cell Name"].nunique() if "Cell Name" in df else g.size()
    if "_down" in df:
        res["# cell down"] = g["_down"].sum()
    for n, k in names:
        den = s[f"_d_{n}"]
        res[n] = s[f"_n_{n}"] / den.where(den != 0) * k
    return res.reset_index()


def aggregate_rssi(df, keys):
    g = df.groupby(keys, sort=True)
    res = pd.DataFrame(index=g.size().index)
    if "L.UL.Interference.Avg" in df:
        res["RSSI Avg (dBm)"] = g["L.UL.Interference.Avg"].mean()
    if "L.UL.Interference.Max" in df:
        res["RSSI Max (dBm)"] = g["L.UL.Interference.Max"].max()
    return res.reset_index()


def band_key(b):
    return BAND_ORDER.index(b) if b in BAND_ORDER else 99


def flags(row, cfg: Cfg, band=None):
    f = []
    if (row.get("# cell down") or 0) > 0:
        f.append("CELL DOWN")
    b = band or row.get("Band")
    v = row.get("CQI")
    if pd.notna(v) and v <= cfg.cqi_min:
        f.append(f"CQI≤{cfg.cqi_min:g}")
    v = row.get("SE (bps/Hz)")
    t = cfg.se_thr(b) if b else np.nan
    if pd.notna(v) and pd.notna(t) and v <= t:
        f.append(f"SE≤{t:g}")
    v = row.get("Rank2 %")
    if pd.notna(v) and v <= cfg.rank2_min:
        f.append(f"Rank2≤{cfg.rank2_min:g}")
    v = row.get("QPSK %")
    if pd.notna(v) and v >= cfg.qpsk_max:
        f.append(f"QPSK≥{cfg.qpsk_max:g}")
    v = row.get("RSSI Avg (dBm)")
    if pd.notna(v) and v > cfg.rssi_max:
        f.append(f"RSSI>{cfg.rssi_max:g}")
    v = row.get("ASM imbalance (dB)")
    if pd.notna(v) and v > cfg.asm_thr:
        f.append(f"ASM>{cfg.asm_thr:g}dB")
    v = row.get("NR UL NI Avg (dBm)")
    if pd.notna(v) and v > cfg.nr_ni_max:
        f.append(f"NR NI>{cfg.nr_ni_max:g}")
    v = row.get(ta_far_col(cfg))
    if cfg.ta_far_pct_max > 0 and pd.notna(v) and v > cfg.ta_far_pct_max:
        f.append(f"TA>{cfg.ta_far_km:g}km {v:.0f}%")
    v = row.get("Avg TA (m)")
    if cfg.ta_avg_max > 0 and pd.notna(v) and v > cfg.ta_avg_max:
        f.append(f"AvgTA>{cfg.ta_avg_max:g}m")
    return "; ".join(f)


# ----------------------------------------------------------------------------- proses
@dataclass
class Result:
    tables: dict = field(default_factory=dict)   # nama sheet -> DataFrame
    checks: pd.DataFrame | None = None
    meta: dict = field(default_factory=dict)


def process(paths, cfg: Cfg, log=print) -> Result:
    t0 = time.time()
    log(f"Baca {len(paths)} file …")
    raw = read_inputs(paths, log)
    kpi_parts, rssi_parts = [], []
    extra = {"ta4": [], "ta5": [], "asm": [], "nrni": []}
    for label, df in raw:
        if df.empty:
            continue
        df = normalize(df)
        kinds = classify(df)
        log(f"  {label}: {len(df):,} baris · {', '.join(kinds) or 'tidak dikenali'}")
        if "kpi" in kinds:
            kpi_parts.append(df)
        if "rssi" in kinds:
            rssi_parts.append(df)
        for k in extra:
            if k in kinds:
                extra[k].append(df)
    if not kpi_parts and not rssi_parts and not any(extra.values()):
        raise ValueError("Tidak ada counter PRS (L.*/N.*) di file input. Masukkan ekspor PRS mentah, bukan file KPI_Trend hasil tool ini.")
    R = Result()
    kp = pd.concat(kpi_parts, ignore_index=True) if kpi_parts else pd.DataFrame()
    rp = pd.concat(rssi_parts, ignore_index=True) if rssi_parts else pd.DataFrame()
    checks = []
    # duplikat (mis. file IP sama dua kali, atau dua template beririsan): gabung, ambil nilai pertama yang terisi
    def dedup(d, nm):
        if not len(d) or "Cell Name" not in d:
            return d
        dup = d.duplicated(["Time", "Cell Name"], keep=False)
        if not dup.any():
            return d
        n = int(d.duplicated(["Time", "Cell Name"]).sum())
        checks.append(("Duplikat baris", nm, "-", "-", f"{n:,} baris",
                       "Time+Cell muncul >1 kali (file sama dimasukkan dua kali / template beririsan) — digabung, nilai pertama yang terisi dipakai"))
        merged = d[dup].groupby(["Time", "Cell Name"], as_index=False, sort=False).first()
        return pd.concat([d[~dup], merged], ignore_index=True)
    kp = dedup(kp, "KPI")
    rp = dedup(rp, "RSSI")
    if len(kp) and len(rp) and cfg.rssi_only_kpi_sites:
        n0 = len(rp)
        rp = rp[rp["Site"].isin(set(kp["Site"]))]
        if len(rp) < n0:
            log(f"  RSSI difilter ke site di data KPI: {n0:,} → {len(rp):,} baris")
            checks.append(("RSSI difilter", "RSSI", "-", "-", "-", f"{n0:,} → {len(rp):,} baris (objek RSSI di template mencakup site lain)"))

    def grain(d):
        if not len(d):
            return None
        hrs = d["Time"].str.slice(11, 16)
        return "hour" if (hrs.str.len() > 0).any() and hrs.nunique() > 1 else "day"

    gk, gr = grain(kp), grain(rp)
    R.meta.update(kpi_grain=gk, rssi_grain=gr)
    names = []
    if len(kp):
        period = 3600 if gk == "hour" else 86400
        defs = kpi_defs(kp, period, cfg)
        kp, names = add_numden(kp, defs)
        log(f"  KPI dihitung: {', '.join(n for n, _ in names)} · granularitas {gk}")
        # --- cek kualitas
        ctr = [c for c in kp.columns if c.startswith("L.")]
        allzero = kp[ctr].fillna(0).eq(0).all(axis=1)
        if allzero.any():
            z = kp[allzero].groupby(["Site", "Band", "Cell Name"]).agg(n=("Time", "size"), t0=("Time", "min"), t1=("Time", "max"))
            unit = "jam" if gk == "hour" else "hari"
            for (s, b, c), r in z.iterrows():
                checks.append(("Cell down (semua counter 0)", s, b, c, f"{r.n} {unit}", f"{r.t0} s/d {r.t1} — PRB.Avail=0 → cell tidak melayani; KPI cell ini kosong, bukan 0"))
        allnan = kp[ctr].isna().all(axis=1)
        if allnan.any():
            z = kp[allnan].groupby(["Site", "Band", "Cell Name"]).size()
            for (s, b, c), n in z.items():
                checks.append(("Counter NIL", s, b, c, f"{n} baris", "semua counter NIL/kosong"))
        if "Integrity" in kp:
            low = kp[kp["Integrity"] < 1]
            if len(low):
                z = low.groupby(["Site", "Band", "Cell Name"]).agg(n=("Time", "size"), m=("Integrity", "min"))
                for (s, b, c), r in z.iterrows():
                    checks.append(("Integrity < 100%", s, b, c, f"{r.n} baris", f"min {r.m:.0%} — data periode tidak lengkap"))
        exp = kp["Time"].nunique()
        cnt = kp.groupby(["Site", "Band", "Cell Name"])["Time"].nunique()
        for (s, b, c), n in cnt[cnt < exp].items():
            checks.append(("Sampel hilang", s, b, c, f"{n}/{exp}", "jam/hari tidak ada di ekspor"))
        unk = kp[kp["Band"] == "?"]["Cell Name"].unique()
        for c in unk[:50]:
            checks.append(("Band tidak dikenali", "-", "?", c, "-", "kode band di nama cell XX4G<kode> tidak ada di tabel"))
        # cell down → kosongkan num/den supaya tidak menurunkan rata-rata
        for n, _ in names:
            kp.loc[allzero, [f"_n_{n}", f"_d_{n}"]] = np.nan
        kp["_down"] = allzero.astype(int)

    def with_rssi(t, keys, level_cell):
        if not len(rp):
            return t
        same = (gr == gk) or ("Time" not in keys)
        if not same:
            return t
        rk = [k if k != "Cell Name" else "Cell Name" for k in keys]
        ra = aggregate_rssi(rp, rk)
        return t.merge(ra, on=keys, how="outer") if len(t) else ra

    def finish(t, band_col=True):
        if not len(t):
            return t
        if band_col and "Band" in t:
            t["_b"] = t["Band"].map(band_key)
            sort = [k for k in ("Site", "_b", "Cell Name", "Date", "Time") if k in t]
            t = t.sort_values(sort).drop(columns="_b")
        t["Flag"] = [flags(r, cfg) for r in t.to_dict("records")]
        return t.reset_index(drop=True)

    T = {}
    if len(kp):
        T["Daily_Site_Band"] = finish(with_rssi(aggregate(kp, ["Date", "Site", "Band"], names), ["Date", "Site", "Band"], False))
        T["Daily_Cell"] = finish(with_rssi(aggregate(kp, ["Date", "Site", "Band", "Cell Name"], names), ["Date", "Site", "Band", "Cell Name"], True))
        if gk == "hour":
            T["Hourly_Site_Band"] = finish(with_rssi(aggregate(kp, ["Time", "Site", "Band"], names), ["Time", "Site", "Band"], False))
            T["Hourly_Cell"] = finish(with_rssi(aggregate(kp, ["Time", "Site", "Band", "Cell Name"], names), ["Time", "Site", "Band", "Cell Name"], True))
        # ringkasan periode
        per = aggregate(kp, ["Site", "Band"], names)
        if len(rp):
            per = per.merge(aggregate_rssi(rp, ["Site", "Band"]), on=["Site", "Band"], how="left")
        base = T["Hourly_Site_Band"] if gk == "hour" else T["Daily_Site_Band"]
        unit = "jam" if gk == "hour" else "hari"
        cnt = base.assign(_f=base["Flag"].fillna("")).groupby(["Site", "Band"])
        per[f"# {unit} sampel"] = cnt.size().reindex(pd.MultiIndex.from_frame(per[["Site", "Band"]])).values
        for lab, key in (("SE", "SE≤"), ("CQI", "CQI≤"), ("Rank2", "Rank2≤"), ("QPSK", "QPSK≥")):
            per[f"# {unit} gagal {lab}"] = cnt["_f"].apply(lambda s, k=key: int(s.str.contains(k, regex=False).sum())) \
                .reindex(pd.MultiIndex.from_frame(per[["Site", "Band"]])).values
        per["Flag periode"] = [flags(r, cfg) for r in per.to_dict("records")]
        per["SE ambang"] = per["Band"].map(cfg.se_thr)
        per["_b"] = per["Band"].map(band_key)
        T["Ringkasan"] = per.sort_values(["Site", "_b"]).drop(columns="_b").reset_index(drop=True)
        # watchlist cell
        cell = aggregate(kp, ["Site", "Band", "Cell Name"], names)
        if len(rp):
            cell = cell.merge(aggregate_rssi(rp, ["Site", "Band", "Cell Name"]), on=["Site", "Band", "Cell Name"], how="left")
        cb = T["Hourly_Cell"] if gk == "hour" else T["Daily_Cell"]
        cc = cb.assign(_f=cb["Flag"].fillna("")).groupby("Cell Name")["_f"]
        for lab, key in (("QPSK", "QPSK≥"), ("Rank2", "Rank2≤"), ("SE", "SE≤"), ("CQI", "CQI≤")):
            cell[f"# {unit} gagal {lab}"] = cell["Cell Name"].map(cc.apply(lambda s, k=key: int(s.str.contains(k, regex=False).sum()))).fillna(0).astype(int)
        cell["Flag periode"] = [flags(r, cfg) for r in cell.to_dict("records")]
        fail_cols = [c for c in cell.columns if c.startswith("# ")]
        cell["_score"] = cell[fail_cols].sum(axis=1) + cell["Flag periode"].str.len().gt(0) * 1000
        T["Cell_Watchlist"] = cell.sort_values(["_score", "Site"], ascending=[False, True]).drop(columns="_score").reset_index(drop=True)
    elif len(rp):
        T["RSSI_Cell"] = finish(aggregate_rssi(rp, ["Time", "Site", "Band", "Cell Name"]).rename(columns={"Time": "Waktu"}), True)
        T["RSSI_Site_Band"] = finish(aggregate_rssi(rp, ["Time", "Site", "Band"]).rename(columns={"Time": "Waktu"}), True)
    if len(rp) and len(kp) and gr != gk:
        rt = "Time" if gr == "hour" else "Date"
        T["RSSI_Cell"] = finish(aggregate_rssi(rp, [rt, "Site", "Band", "Cell Name"]), True)
        checks.append(("Granularitas beda", "RSSI", "-", "-", "-", f"KPI {gk}, RSSI {gr} → RSSI ditaruh di sheet RSSI_Cell, tidak digabung ke tabel {gk}"))
    # ------------------------------------------------ TA, ASM, 5G NI (tarikan harian ZMG)
    def cat(k):
        return pd.concat(extra[k], ignore_index=True) if extra[k] else pd.DataFrame()

    def sort_t(t):
        if "Band" in t:
            t = t.assign(_b=t["Band"].map(band_key))
            t = t.sort_values([k for k in ("Date", "Time", "Site", "_b", "Cell Name") if k in t]).drop(columns="_b")
        t = t.reset_index(drop=True)
        t["Flag"] = [flags(r, cfg) for r in t.to_dict("records")]
        return t

    daily4 = []   # potongan untuk Harian_4G_Cell
    daily5 = []
    for k, tech, ctrs in (("ta4", "4G", TA4), ("ta5", "5G", TA5)):
        d = dedup(cat(k), f"TA {tech}")
        if not len(d):
            continue
        cols = [c for c in ctrs if c in d]
        if tech == "5G":
            beyond = [c for c in cols if int(c.rsplit("Index", 1)[1]) >= len(TA5_LO)]
            if beyond and d[beyond].fillna(0).sum().sum() > 0:
                checks.append(("TA 5G indeks di luar bobot", "5G", "NR", "-", f"{int(d[beyond].fillna(0).sum().sum()):,} sampel",
                               f"{', '.join(beyond)} tidak punya bobot di NR_Average TA (Dhika) → tidak dihitung"))
        for keys, name in ((["Date", "Site", "Band", "Cell Name"], f"TA_{tech}_Cell"), (["Date", "Site", "Band"], f"TA_{tech}_Site_Band")):
            g = d.groupby(keys)[cols].sum(min_count=1)
            m = ta_metrics(g, tech, cfg)
            T[name] = sort_t(m.reset_index())
        cellt = T[f"TA_{tech}_Cell"][["Date", "Site", "Band", "Cell Name", "Sampel TA", "Avg TA (m)", ta_far_col(cfg)] + (["TA P90 (m)"] if cfg.ta_p90 else [])]
        (daily4 if tech == "4G" else daily5).append(cellt)
        log(f"  TA {tech}: {d['Cell Name'].nunique():,} cell · bobot {cfg.ta_weight}")
    a = cat("asm")
    if len(a):
        lc = next((c for c in a.columns if c.lower().replace(" ", "") == "localcellid"), None)
        se = next((c for c in a.columns if c.lower().startswith("sector equipment")), None)
        ac = [c for c in ASM if c in a]
        V = a[ac].to_numpy(dtype=float)
        med = np.nanmedian(V) if np.isfinite(V).any() else np.nan
        if pd.notna(med) and med < -300:
            V = V / 10.0
            log("  ASM: nilai terdeteksi dalam 0,1 dBm → dibagi 10")
            checks.append(("ASM skala 0,1 dBm", "ASM", "-", "-", "-", f"median {med:.0f} → dibagi 10"))
        a[ac] = V
        # peta cell name dari data LTECell lain (eNodeB Name + LocalCell Id)
        cmap = {}
        for part in kpi_parts + rssi_parts + extra["ta4"]:
            if {"eNodeB Name", "LocalCell Id", "Cell Name"} <= set(part.columns):
                for e, l, c in part[["eNodeB Name", "LocalCell Id", "Cell Name"]].drop_duplicates().itertuples(index=False):
                    try:
                        cmap[(str(e), str(int(float(l))))] = c
                    except (TypeError, ValueError):
                        pass
        def lcid(x):
            try:
                return str(int(float(x)))
            except (TypeError, ValueError):
                return str(x)
        a["_lc"] = a[lc].map(lcid) if lc else ""
        a["Cell Name"] = [cmap.get((str(e), l)) for e, l in zip(a.get("eNodeB Name", ""), a["_lc"])]
        miss = a["Cell Name"].isna()
        if miss.any():
            checks.append(("ASM tanpa nama cell", "ASM", "-", "-", f"{int(miss.sum()):,} baris",
                           "eNodeB+LocalCell tidak ditemukan di data LTE Cell lain → ditulis <eNodeB>/LC<id>. Ikutkan sheet 4G_TA/4G_RSSI di file yang sama."))
            a.loc[miss, "Cell Name"] = a.loc[miss, "eNodeB Name"].astype(str).str.split("#").str[0] + "/LC" + a.loc[miss, "_lc"]
        a["Band"] = a["Cell Name"].astype(str).str.extract(r"4G(\d\d)")[0].map(BAND_CODE).fillna("?")
        a["SE ID"] = a[se].astype(str) if se else "-"
        g = a.groupby(["Date", "Site", "Band", "Cell Name", "SE ID"])[ac].mean()
        V = g.to_numpy(dtype=float)
        valid = np.isfinite(V) & (V > cfg.asm_ignore_below) & (V != 0)
        Vm = np.where(valid, V, np.nan)
        with np.errstate(all="ignore"):
            mx = np.nanmax(Vm, 1)
            ref = {"max-min": np.nanmin(Vm, 1), "max-median": np.nanmedian(Vm, 1), "max-mean": np.nanmean(Vm, 1)}[cfg.asm_method]
        g.columns = [f"Ant{c.rsplit('Ant', 1)[1]} (dBm)" for c in g.columns]
        g["# antena aktif"] = valid.sum(1)
        g["ASM max (dBm)"] = mx
        g["ASM imbalance (dB)"] = np.where(valid.sum(1) >= 2, mx - ref, np.nan)
        T["ASM_Cell"] = sort_t(g.reset_index())
        worst = T["ASM_Cell"].groupby(["Date", "Site", "Band", "Cell Name"], as_index=False).agg(
            **{"ASM imbalance (dB)": ("ASM imbalance (dB)", "max"), "ASM max (dBm)": ("ASM max (dBm)", "max")})
        daily4.append(worst)
        log(f"  ASM: {len(g):,} baris cell×SE · metode {cfg.asm_method}")
    nr = dedup(cat("nrni"), "NR NI")
    if len(nr):
        gnr = grain(nr)
        h = nr.groupby(["Time", "Site", "Band", "Cell Name"], as_index=False)[NRNI].mean().rename(columns={NRNI: "NR UL NI Avg (dBm)"})
        if gnr == "hour":
            T["NR_NI_Hourly_Cell"] = sort_t(h)
        dd = nr.groupby(["Date", "Site", "Band", "Cell Name"]).agg(**{"NR UL NI Avg (dBm)": (NRNI, "mean"), "NR UL NI Max jam (dBm)": (NRNI, "max")})
        if gnr == "hour":
            dd[f"# jam NI > {cfg.nr_ni_max:g}"] = h.assign(Date=h["Time"].str.slice(0, 10)).groupby(["Date", "Site", "Band", "Cell Name"])["NR UL NI Avg (dBm)"].apply(lambda s: int((s > cfg.nr_ni_max).sum()))
        T["NR_NI_Daily_Cell"] = sort_t(dd.reset_index())
        daily5.append(dd.reset_index()[["Date", "Site", "Band", "Cell Name", "NR UL NI Avg (dBm)"]])
        log(f"  5G NI: {nr['Cell Name'].nunique():,} cell · granularitas {gnr}")
    if daily4 and (extra["ta4"] or extra["asm"]):
        base = None
        if len(rp):
            rr = aggregate_rssi(rp, ["Date", "Site", "Band", "Cell Name"])
            base = rr
        for p_ in daily4:
            base = p_ if base is None else base.merge(p_, on=["Date", "Site", "Band", "Cell Name"], how="outer")
        T["Harian_4G_Cell"] = sort_t(base)
    if daily5:
        base = daily5[0]
        for p_ in daily5[1:]:
            base = base.merge(p_, on=["Date", "Site", "Band", "Cell Name"], how="outer")
        T["Harian_5G_Cell"] = sort_t(base)
    R.tables = T
    R.checks = pd.DataFrame(checks, columns=["Cek", "Site", "Band", "Cell", "Jumlah", "Keterangan"])
    allparts = [x for x in (kp, rp) if len(x)] + [x for v in extra.values() for x in v]
    times = sorted(set(kp["Time"])) if len(kp) else sorted(set().union(*[set(x["Time"]) for x in allparts]))
    R.meta.update(sites=sorted(set().union(*[set(x["Site"]) for x in allparts])),
                  t0=times[0] if times else "", t1=times[-1] if times else "",
                  n_kpi=len(kp), n_rssi=len(rp), kpis=[n for n, _ in names],
                  extra={k: sum(len(x) for x in v) for k, v in extra.items()},
                  n_times=len(times), files=[os.path.basename(p) for p in paths])
    R.meta["kp"] = kp
    log(f"  selesai olah {time.time()-t0:.1f}s · {len(R.meta['sites'])} site · {R.meta['t0']} s/d {R.meta['t1']}")
    return R


# ----------------------------------------------------------------------------- tulis xlsx
def write_xlsx(R: Result, cfg: Cfg, out: str, log=print):
    import xlsxwriter
    t0 = time.time()
    wb = xlsxwriter.Workbook(out, {"nan_inf_to_errors": False, "strings_to_numbers": False})
    wb.set_properties({"title": f"{APP} — KPI dari ekspor PRS", "author": AUTHOR, "company": AUTHOR_EMAIL,
                       "comments": f"{APP} v{VERSION} · {CREDIT}"})
    wb.set_custom_property("Built by", f"{AUTHOR} <{AUTHOR_EMAIL}>")
    F = {"font_name": "Arial", "font_size": 10}
    fh = wb.add_format({**F, "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F3864", "text_wrap": True, "valign": "vcenter", "border": 1})
    ft = wb.add_format({**F, "bold": True, "font_size": 12})
    fb = wb.add_format({**F, "bold": True})
    fn = wb.add_format(F)
    fsum = wb.add_format({**F, "bold": True, "bg_color": "#D9E1F2"})
    fred = wb.add_format({"bg_color": "#F8CBAD"})
    fflag = wb.add_format({**F, "font_color": "#C00000"})
    FMT_ = dict(FMT)
    for t_ in R.tables.values():
        for c in t_.columns:
            if c.startswith("% ") and c not in FMT_:
                FMT_[c] = "#,##0.0"
    fmts = {k: wb.add_format({**F, "num_format": v}) for k, v in FMT_.items()}
    fmts_sum = {k: wb.add_format({**F, "bold": True, "bg_color": "#D9E1F2", "num_format": v}) for k, v in FMT.items()}
    fint = wb.add_format({**F, "num_format": "#,##0"})
    fthr = wb.add_format({**F, "bold": True, "bg_color": "#EDEDED", "num_format": "#,##0.00"})
    meta = R.meta
    unit = "jam" if meta.get("kpi_grain") == "hour" else "hari"

    def nanv(v):
        return None if (v is None or (isinstance(v, float) and not np.isfinite(v))) else v

    def thr_for(kpi, band):
        return {"CQI": ("<=", cfg.cqi_min), "SE (bps/Hz)": ("<=", cfg.se_thr(band)), "Rank2 %": ("<=", cfg.rank2_min),
                "QPSK %": (">=", cfg.qpsk_max), "RSSI Avg (dBm)": (">", cfg.rssi_max),
                "ASM imbalance (dB)": (">", cfg.asm_thr), "NR UL NI Avg (dBm)": (">", cfg.nr_ni_max),
                ta_far_col(cfg): (">", cfg.ta_far_pct_max) if cfg.ta_far_pct_max > 0 else None,
                "Avg TA (m)": (">", cfg.ta_avg_max) if cfg.ta_avg_max > 0 else None}.get(kpi)

    def write_table(ws, df, r0=0, c0=0, widths=None):
        cols = list(df.columns)
        for j, c in enumerate(cols):
            ws.write(r0, c0 + j, c, fh)
        vals = df.to_numpy(dtype=object)
        for i in range(len(df)):
            row = vals[i]
            for j, c in enumerate(cols):
                v = nanv(row[j])
                if v is None:
                    continue
                if c in fmts:
                    ws.write_number(r0 + 1 + i, c0 + j, float(v), fmts[c])
                elif c.startswith("# ") or c == "n_cell":
                    ws.write_number(r0 + 1 + i, c0 + j, float(v), fint)
                elif c.startswith("Flag"):
                    ws.write_string(r0 + 1 + i, c0 + j, str(v), fflag)
                elif isinstance(v, (int, float, np.integer, np.floating)):
                    ws.write_number(r0 + 1 + i, c0 + j, float(v), fn)
                else:
                    ws.write_string(r0 + 1 + i, c0 + j, str(v), fn)
        n = len(df)
        if n:
            # merah per KPI vs ambang (SE per band → pakai kolom Band)
            bcol = cols.index("Band") if "Band" in cols else None
            for j, c in enumerate(cols):
                if c not in FMT_ or c in ("DL THP (Mbps)", "PRB Util %", "RSSI Max (dBm)"):
                    continue
                rng = (r0 + 1, c0 + j, r0 + n, c0 + j)
                cell = xlsxwriter.utility.xl_rowcol_to_cell(r0 + 1, c0 + j, row_abs=False, col_abs=True)
                if c == "SE (bps/Hz)" and bcol is not None:
                    bref = xlsxwriter.utility.xl_rowcol_to_cell(r0 + 1, c0 + bcol, row_abs=False, col_abs=True)
                    f = (f'AND(ISNUMBER({cell}),{cell}<=IF(OR({bref}="L700",{bref}="L850",{bref}="L900"),{cfg.se_lb},'
                         f'IF(OR({bref}="L1800",{bref}="L2100"),{cfg.se_mb},IF({bref}="L2300",{cfg.se_l2300},-1E9))))')
                else:
                    th = thr_for(c, None)
                    if not th:
                        continue
                    f = f"AND(ISNUMBER({cell}),{cell}{th[0]}{th[1]})"
                ws.conditional_format(*rng, {"type": "formula", "criteria": "=" + f, "format": fred})
            ws.autofilter(r0, c0, r0 + n, c0 + len(cols) - 1)
        for j, c in enumerate(cols):
            w = (widths or {}).get(c) or (26 if c in ("Cell Name", "Cell") else 18 if c in ("Site", "Time", "Flag", "Flag periode", "Keterangan") else 12)
            if c in ("Flag", "Flag periode", "Keterangan"):
                w = 40
            ws.set_column(c0 + j, c0 + j, w)
        ws.freeze_panes(r0 + 1, c0 + (cols.index("Cell Name") + 1 if "Cell Name" in cols else min(3, len(cols))))

    # --- Info
    ws = wb.add_worksheet("Info")
    ws.write(0, 0, f"{APP} v{VERSION} — hasil olah ekspor PRS", ft)
    ws.write(1, 0, CREDIT, wb.add_format({**F, "italic": True, "font_color": "#7F7F7F"}))
    info = [("Dibuat", time.strftime("%Y-%m-%d %H:%M")), ("File input", ", ".join(meta["files"])),
            ("Site", f"{len(meta['sites'])}: " + ", ".join(meta["sites"][:30]) + (" …" if len(meta["sites"]) > 30 else "")),
            ("Periode", f"{meta['t0']} s/d {meta['t1']} ({meta['n_times']} {unit})"),
            ("Granularitas", f"KPI: {meta.get('kpi_grain') or '-'} · RSSI: {meta.get('rssi_grain') or '-'}"),
            ("KPI", ", ".join(meta["kpis"]) + (", RSSI 4G" if meta["n_rssi"] else "")
             + "".join(f", {lab}" for k, lab in (("ta4", "TA 4G"), ("ta5", "TA 5G"), ("asm", "ASM"), ("nrni", "5G UL NI")) if meta["extra"].get(k))),
            ("Baris data", f"KPI {meta['n_kpi']:,} · RSSI {meta['n_rssi']:,}")]
    for i, (a, b) in enumerate(info, 3):
        ws.write(i, 0, a, fb); ws.write(i, 1, b, fn)
    r = len(info) + 4
    ws.write(r, 0, "Ambang", fb); r += 1
    for a, b in [("CQI >", cfg.cqi_min), ("SE L700/L850/L900 >", cfg.se_lb), ("SE L1800/L2100 >", cfg.se_mb), ("SE L2300 >", cfg.se_l2300),
                 ("Rank2 % >", cfg.rank2_min), ("QPSK % <", cfg.qpsk_max), ("UL RSSI Avg (dBm) ≤", cfg.rssi_max), ("Faktor SE TDD (L2300)", cfg.tdd_factor)]:
        ws.write(r, 0, a, fn); ws.write_number(r, 1, b, fn); r += 1
    r += 1
    ws.write(r, 0, "Rumus", fb); r += 1
    for t in ["CQI = Σ(i·CQI.DL.i) / Σ CQI.DL.i, i = 0..15",
              "SE (bps/Hz) = L.Thrp.bits.DL / (L.ChMeas.PRB.DL.Used.Avg × 180 kHz × detik periode) — struktur SE V2; L2300 (TDD) × faktor",
              "DL THP (Mbps) = L.Thrp.bits.DL / L.Thrp.Time.Cell.DL.HighPrecision(ms) / 1000",
              "Rank2 % = RI.Rank2 / Σ RI.Rank1..4 × 100 · QPSK % = DL.SCH.QPSK.TB / Σ TB (QPSK+16QAM+64QAM+256QAM) × 100",
              "PRB Util % = PRB.DL.Used.Avg / PRB.DL.Avail × 100 · RSSI = rata-rata L.UL.Interference.Avg antar cell (dBm)",
              "Agregasi site/band/hari/periode = ΣNum / ΣDen (bukan rata-rata rasio). Cell dengan semua counter 0 (cell down) tidak ikut dihitung — lihat Data_Check.",
              "Band dari nama cell XX4G<kode>: 07=L700, 85=L850, 09=L900, 18=L1800, 21=L2100, 23=L2300.",
              f"Avg TA (m) = Σ(bobot bin × sampel) / Σ sampel. Bobot = {'titik tengah bin' if cfg.ta_weight == 'tengah' else 'batas atas bin (setara user counter 4G_TA lama)'}.",
              "  4G batas bin (m): 0,156,234,546,1014,1950,3510,6630,14430,30030,53430,≥76830 (L.RA.TA.UE.Index0..11)",
              "  5G batas bin (m): 0,39,117,273,507,975,1755,3315,7215,15015,30615,57915,≥100815 (N.RA.TA.UE.Index0..12, bobot NR_Average TA Dhika)",
              f"{ta_far_col(cfg)} = porsi sampel di luar {cfg.ta_far_km:g} km (bin yang terpotong dibagi linear). TA P90 = jarak 90% sampel (interpolasi dalam bin).",
              f"ASM imbalance (dB) = {cfg.asm_method} dari L.CellSectorEQUIP.UL.RSSI.Avg.Ant0..7 antena aktif (> {cfg.asm_ignore_below:g} dBm, ≠ 0), per cell × sector equipment.",
              "  Nama cell ASM diambil dari data LTE Cell lain di input yang sama (eNodeB Name + LocalCell Id).",
              "5G UL NI = N.UL.NI.Avg (dBm); harian = rata-rata jam, Max jam = jam terburuk.",
              "Merah = di luar ambang. Kolom Flag = daftar KPI yang gagal pada baris itu; CELL DOWN = ada cell tanpa layanan.",
              "# cell down = jumlah cell × jam/hari dengan semua counter 0 (PRB.Avail = 0) di baris itu.",
              "Catatan angka 'ribuan': ekspor PRS berisi counter mentah (bit, sampel, TB), bukan KPI; dan CSV PRS memakai titik desimal",
              "  sehingga di Excel berlokal Indonesia 45.7529 terbaca 457.529. Pakai tabel di workbook ini, bukan CSV mentah."]:
        ws.write(r, 0, t, fn); r += 1
    r += 1
    ws.write(r, 0, "Sheet", fb); r += 1
    desc = {"Ringkasan": "per site × band, seluruh periode + jumlah jam/hari gagal per KPI",
            "Cell_Watchlist": "per cell seluruh periode, urut dari yang paling bermasalah",
            "Trend_*": "grafik + tabel trend per site (harian & per jam per band)",
            "Cell_*": "tabel per jam per cell + grafik (hanya bila jumlah site sedikit)",
            "Daily_Site_Band / Hourly_Site_Band": "tabel panjang, siap filter / pivot",
            "Daily_Cell / Hourly_Cell": "tabel panjang per cell, siap filter / pivot",
            "RSSI_Cell": "RSSI bila granularitasnya beda dengan KPI",
            "Harian_4G_Cell": "per cell per hari: RSSI 4G + ASM + TA 4G dalam satu baris (hygiene)",
            "Harian_5G_Cell": "per cell per hari: TA 5G + UL NI 5G",
            "TA_4G_* / TA_5G_*": "detail TA per cell dan per site × band",
            "ASM_Cell": "RSSI per antena per cell × sector equipment",
            "NR_NI_*": "5G UL NI per jam / per hari",
            "Data_Check": "cell down, integrity < 100%, sampel hilang, duplikat — sumber 'anomali'"}
    for a, b in desc.items():
        ws.write(r, 0, a, fn); ws.write(r, 1, b, fn); r += 1
    ws.set_column(0, 0, 34); ws.set_column(1, 1, 110)

    T = R.tables
    order = ["Ringkasan", "Cell_Watchlist", "Harian_4G_Cell", "Harian_5G_Cell"]
    for name in order:
        if name in T:
            w = wb.add_worksheet(name)
            write_table(w, T[name])
            log(f"  sheet {name}: {len(T[name]):,} baris")

    # --- Trend per site (wide + grafik)
    def wide_block(ws, df, idx, kpi, r0, c0, keys, title, keyband):
        piv = df.pivot_table(index=idx, columns=keys[0], values=kpi, aggfunc="first")
        cols = [k for k in keys[1] if k in piv.columns]
        piv = piv.reindex(columns=cols)
        ws.write(r0, c0, f"{kpi} — {title}", fb)
        ws.write(r0 + 1, c0, idx if idx != "Time" else "Jam", fh)
        for j, k in enumerate(cols):
            ws.write(r0 + 1, c0 + 1 + j, k, fh)
        th = [thr_for(kpi, keyband(k)) for k in cols]
        ws.write(r0 + 2, c0, "Ambang", fsum)
        for j, t in enumerate(th):
            if t and pd.notna(t[1]):
                ws.write_number(r0 + 2, c0 + 1 + j, t[1], fthr)
            else:
                ws.write(r0 + 2, c0 + 1 + j, "-", fthr)
        d0 = r0 + 3
        for i, (rv, row) in enumerate(piv.iterrows()):
            ws.write_string(d0 + i, c0, str(rv), fn)
            for j, v in enumerate(row.values):
                v = nanv(v)
                if v is not None:
                    ws.write_number(d0 + i, c0 + 1 + j, float(v), fmts.get(kpi, fn))
        n = len(piv)
        s0 = d0 + n
        labs = ["Avg periode (ΣNum/ΣDen)", "Rata-rata sederhana", "Min", "Max"]
        for i, lab in enumerate(labs):
            ws.write(s0 + i, c0, lab, fsum)
            for j, k in enumerate(cols):
                col = xlsxwriter.utility.xl_col_to_name(c0 + 1 + j)
                rng = f"{col}{d0+1}:{col}{s0}"
                if i == 0:
                    v = nanv(keys[2].get(k, {}).get(kpi)) if keys[2] is not None else None
                    if v is not None:
                        ws.write_number(s0, c0 + 1 + j, float(v), fmts_sum.get(kpi, fsum))
                    else:
                        ws.write(s0, c0 + 1 + j, "", fsum)
                else:
                    fn_ = ["", "AVERAGE", "MIN", "MAX"][i]
                    ws.write_formula(s0 + i, c0 + 1 + j, f'=IFERROR({fn_}({rng}),"")', fmts_sum.get(kpi, fsum))
        for j, t in enumerate(th):
            if t and pd.notna(t[1]):
                cell = xlsxwriter.utility.xl_rowcol_to_cell(d0, c0 + 1 + j, row_abs=False, col_abs=True)
                ws.conditional_format(d0, c0 + 1 + j, s0 + 3, c0 + 1 + j,
                                      {"type": "formula", "criteria": f"=AND(ISNUMBER({cell}),{cell}{t[0]}{t[1]})", "format": fred})
        ws.set_column(c0, c0, 24)
        ws.set_column(c0 + 1, c0 + len(cols), 11 if len(cols) < 8 else 14)
        return (r0 + 1, c0, len(cols), n)

    def add_charts(ws, sheetname, blocks, anchor_row, suffix, xlab, nrow_skip):
        for b, (kpi, (hr, c0, nk, nrw)) in enumerate(blocks):
            if nk == 0 or nrw == 0:
                continue
            ch = wb.add_chart({"type": "line"})
            for j in range(nk):
                ch.add_series({"name": [sheetname, hr, c0 + 1 + j],
                               "categories": [sheetname, hr + 2, c0, hr + 1 + nrw, c0],
                               "values": [sheetname, hr + 2, c0 + 1 + j, hr + 1 + nrw, c0 + 1 + j],
                               "line": {"width": 1.25}, "marker": {"type": "none"}})
            ch.set_title({"name": f"{kpi} {suffix}", "name_font": {"size": 11}})
            ch.set_x_axis({"name": xlab, "num_font": {"rotation": -45, "size": 8}, "interval_unit": nrow_skip})
            ch.set_y_axis({"name": kpi, "major_gridlines": {"visible": True, "line": {"color": "#E0E0E0"}}})
            ch.set_legend({"position": "bottom", "font": {"size": 8}})
            ch.set_size({"width": 620, "height": 300})
            ws.insert_chart(anchor_row + (b // 3) * 16, 1 + (b % 3) * 10, ch)

    kpis_all = [k for k in ["CQI", "SE (bps/Hz)", "DL THP (Mbps)", "Rank2 %", "QPSK %", "PRB Util %", "RSSI Avg (dBm)"]]
    sites = meta["sites"]
    kp = meta.get("kp")
    if len(sites) > cfg.trend_sites_max:
        log(f"  {len(sites)} site > {cfg.trend_sites_max}: sheet Trend_* hanya untuk {cfg.trend_sites_max} site pertama (tabel panjang tetap lengkap)")
    names_kp = [n for n in meta["kpis"]]
    used = set()
    if "Daily_Site_Band" in T:
        sites = sorted(T["Daily_Site_Band"]["Site"].unique())
    else:
        sites = []
    for site in sites[:cfg.trend_sites_max]:
        sn = re.sub(r"[\[\]:*?/\\]", "_", f"Trend_{site}")[:31]
        while sn in used:
            sn = sn[:29] + str(len(used))
        used.add(sn)
        ws = wb.add_worksheet(sn)
        ws.write(0, 0, f"Trend {site} · {meta['t0']} s/d {meta['t1']} · merah = di luar ambang (lihat Info)", ft)
        rr = 2
        for lvl, tname, idx in (("harian per band", "Daily_Site_Band", "Date"), ("per jam per band", "Hourly_Site_Band", "Time")):
            if tname not in T:
                continue
            d = T[tname][T[tname]["Site"] == site]
            if not len(d):
                continue
            bands = sorted(d["Band"].unique(), key=band_key)
            per = T["Ringkasan"][T["Ringkasan"]["Site"] == site].set_index("Band").to_dict("index") if "Ringkasan" in T else {}
            ks = [k for k in kpis_all if k in d.columns and d[k].notna().any()]
            blocks = []
            c0 = 0
            nrows = d[idx].nunique()
            for k in ks:
                blocks.append((k, wide_block(ws, d, idx, k, rr, c0, ("Band", bands, per), lvl, lambda b: b)))
                c0 += len(bands) + 2
            add_charts(ws, sn, blocks, rr + nrows + 9, lvl, "Tanggal" if idx == "Date" else "Jam", 1 if nrows <= 31 else 24)
            rr += nrows + 9 + ((len(blocks) + 2) // 3) * 16 + 2
        ws.freeze_panes(4, 1)
    # Cell sheets
    if "Hourly_Cell" in T and len(sites) <= cfg.cell_sheet_sites_max:
        for site in sites:
            d = T["Hourly_Cell"][T["Hourly_Cell"]["Site"] == site]
            if not len(d):
                continue
            sn = re.sub(r"[\[\]:*?/\\]", "_", f"Cell_{site}")[:31]
            if sn in used:
                continue
            used.add(sn)
            ws = wb.add_worksheet(sn)
            ws.write(0, 0, f"Per jam per cell — {site} · merah = di luar ambang", ft)
            cells = sorted(d["Cell Name"].unique(), key=lambda c: (band_key(BAND_CODE.get((re.search(r"4G(\d\d)", c) or [None, ""])[1], "?")), c))
            cb = {c: BAND_CODE.get((re.search(r"4G(\d\d)", c) or [None, ""])[1], "?") for c in cells}
            wl = T["Cell_Watchlist"].set_index("Cell Name").to_dict("index")
            ks = [k for k in kpis_all if k in d.columns and d[k].notna().any()]
            blocks = []; c0 = 0
            nrows = d["Time"].nunique()
            for k in ks:
                blocks.append((k, wide_block(ws, d, "Time", k, 2, c0, ("Cell Name", cells, wl), "per jam per cell", lambda c: cb[c])))
                c0 += len(cells) + 2
            add_charts(ws, sn, blocks, 2 + nrows + 9, "per jam per cell", "Jam", 24)
            ws.freeze_panes(4, 1)
    for name in ["Daily_Site_Band", "Hourly_Site_Band", "Daily_Cell", "Hourly_Cell", "RSSI_Cell", "RSSI_Site_Band",
                 "TA_4G_Site_Band", "TA_4G_Cell", "ASM_Cell", "TA_5G_Site_Band", "TA_5G_Cell", "NR_NI_Daily_Cell", "NR_NI_Hourly_Cell"]:
        if name in T:
            if len(T[name]) > 1_000_000:
                log(f"  {name}: {len(T[name]):,} baris > batas Excel, dipotong")
            w = wb.add_worksheet(name)
            write_table(w, T[name].head(1_000_000))
            log(f"  sheet {name}: {len(T[name]):,} baris")
    w = wb.add_worksheet("Data_Check")
    chk = R.checks if R.checks is not None and len(R.checks) else pd.DataFrame([("Tidak ada temuan", "-", "-", "-", "-", "-")], columns=["Cek", "Site", "Band", "Cell", "Jumlah", "Keterangan"])
    write_table(w, chk, widths={"Cek": 26, "Jumlah": 12})
    log(f"  sheet Data_Check: {len(chk):,} temuan")
    for w_ in wb.worksheets():   # tanda di header/footer cetak semua sheet
        w_.set_footer(f"&L&8{APP} v{VERSION}&R&8{CREDIT}")
    wb.close()
    log(f"Tulis {os.path.basename(out)} {time.time()-t0:.1f}s")


def run(paths, cfg: Cfg, out: str | None = None, log=print) -> str:
    R = process(paths, cfg, log)
    if not out:
        sites = R.meta["sites"]
        tag = sites[0] if len(sites) == 1 else f"{len(sites)}site"
        d0 = R.meta["t0"][:10].replace("-", "")
        d1 = R.meta["t1"][:10].replace("-", "")
        folder = cfg.out_dir or os.path.dirname(os.path.abspath(paths[0]))
        out = os.path.join(folder, f"KPI_Trend_{tag}_{d0}-{d1}_{time.strftime('%H%M%S')}.xlsx")
    write_xlsx(R, cfg, out, log)
    return out


# ----------------------------------------------------------------------------- GUI
def gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import queue

    cfg = load_cfg()
    root = tk.Tk()
    root.title(f"{APP} v{VERSION} — build by {AUTHOR}")
    root.geometry("1100x680")
    q: "queue.Queue[tuple]" = queue.Queue()
    files: list[str] = []

    top = ttk.Frame(root, padding=6); top.pack(fill="x")
    ttk.Button(top, text="Tambah file…", command=lambda: add_files()).pack(side="left")
    ttk.Button(top, text="Hapus terpilih", command=lambda: del_sel()).pack(side="left", padx=4)
    ttk.Button(top, text="Kosongkan", command=lambda: (files.clear(), refresh())).pack(side="left")
    ttk.Label(top, text="   Folder output:").pack(side="left")
    out_var = tk.StringVar(value=cfg.out_dir)
    ttk.Entry(top, textvariable=out_var, width=48).pack(side="left", padx=4)
    ttk.Button(top, text="…", width=3, command=lambda: out_var.set(filedialog.askdirectory() or out_var.get())).pack(side="left")

    mid = ttk.Frame(root, padding=(6, 0)); mid.pack(fill="x")
    lb = tk.Listbox(mid, height=6, selectmode="extended", font=("Consolas", 9)); lb.pack(side="left", fill="x", expand=True)
    nb = ttk.Notebook(mid); nb.pack(side="left", padx=6)
    vars_ = {}

    def grid_fields(frame, fields, ncol_pairs=2):
        rows = (len(fields) + ncol_pairs - 1) // ncol_pairs
        for i, (lab, key) in enumerate(fields):
            r, c = i % rows, (i // rows) * 2
            ttk.Label(frame, text=lab).grid(row=r, column=c, sticky="e", padx=2)
            v = tk.StringVar(value=str(getattr(cfg, key))); vars_[key] = v
            ttk.Entry(frame, textvariable=v, width=8).grid(row=r, column=c + 1, padx=2, pady=1)
        return rows

    t1 = ttk.Frame(nb, padding=4); nb.add(t1, text="4G KPI")
    grid_fields(t1, [("CQI >", "cqi_min"), ("SE LB (L700/850/900) >", "se_lb"), ("SE L1800/L2100 >", "se_mb"), ("SE L2300 >", "se_l2300"),
                     ("Rank2 % >", "rank2_min"), ("QPSK % <", "qpsk_max"), ("4G UL RSSI ≤ (dBm)", "rssi_max"), ("Faktor SE TDD", "tdd_factor")])
    t2 = ttk.Frame(nb, padding=4); nb.add(t2, text="TA")
    n2 = grid_fields(t2, [("Jarak jauh X (km)", "ta_far_km"), ("% TA > X maks (0=off)", "ta_far_pct_max"), ("Avg TA maks m (0=off)", "ta_avg_max")], 1)
    ttk.Label(t2, text="Bobot bin").grid(row=0, column=2, sticky="e", padx=(10, 2))
    ta_w = tk.StringVar(value=cfg.ta_weight)
    ttk.Combobox(t2, textvariable=ta_w, values=["tengah", "atas"], width=8, state="readonly").grid(row=0, column=3)
    ta_p90 = tk.BooleanVar(value=cfg.ta_p90); ta_bins = tk.BooleanVar(value=cfg.ta_bins)
    ttk.Checkbutton(t2, text="TA P90", variable=ta_p90).grid(row=1, column=2, columnspan=2, sticky="w", padx=(10, 0))
    ttk.Checkbutton(t2, text="% per bin", variable=ta_bins).grid(row=2, column=2, columnspan=2, sticky="w", padx=(10, 0))
    t3 = ttk.Frame(nb, padding=4); nb.add(t3, text="ASM / 5G")
    grid_fields(t3, [("ASM imbalance > (dB)", "asm_thr"), ("Abaikan antena ≤ (dBm)", "asm_ignore_below"), ("5G UL NI ≤ (dBm)", "nr_ni_max")], 1)
    ttk.Label(t3, text="Metode ASM").grid(row=0, column=2, sticky="e", padx=(10, 2))
    asm_m = tk.StringVar(value=cfg.asm_method)
    ttk.Combobox(t3, textvariable=asm_m, values=["max-min", "max-median", "max-mean"], width=11, state="readonly").grid(row=0, column=3)
    t4 = ttk.Frame(nb, padding=4); nb.add(t4, text="Output")
    rssi_f = tk.BooleanVar(value=cfg.rssi_only_kpi_sites)
    ttk.Checkbutton(t4, text="RSSI hanya site yang ada di data KPI", variable=rssi_f).grid(row=0, column=0, columnspan=2, sticky="w")
    ttk.Label(t4, text="Maks sheet Trend per site").grid(row=1, column=0, sticky="e")
    tmax = tk.StringVar(value=str(cfg.trend_sites_max)); ttk.Entry(t4, textvariable=tmax, width=6).grid(row=1, column=1)
    ttk.Label(t4, text="Sheet Cell bila site ≤").grid(row=2, column=0, sticky="e")
    cmax = tk.StringVar(value=str(cfg.cell_sheet_sites_max)); ttk.Entry(t4, textvariable=cmax, width=6).grid(row=2, column=1)
    ttk.Button(t4, text="Reset ambang default", command=lambda: reset_defaults()).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))

    def reset_defaults():
        d = Cfg()
        for k, v in vars_.items():
            v.set(str(getattr(d, k)))
        ta_w.set(d.ta_weight); asm_m.set(d.asm_method); ta_p90.set(d.ta_p90); ta_bins.set(d.ta_bins)
        log("Ambang dikembalikan ke default (belum disimpan sampai Proses).")

    act = ttk.Frame(root, padding=6); act.pack(fill="x")
    run_btn = ttk.Button(act, text="Proses ▶", command=lambda: start()); run_btn.pack(side="left")
    open_btn = ttk.Button(act, text="Buka hasil", state="disabled", command=lambda: os.startfile(last["out"]) if hasattr(os, "startfile") else None)
    open_btn.pack(side="left", padx=4)
    ttk.Button(act, text="Buka folder", command=lambda: os.startfile(os.path.dirname(last["out"])) if last.get("out") and hasattr(os, "startfile") else None).pack(side="left")
    pb = ttk.Progressbar(act, mode="indeterminate", length=200); pb.pack(side="left", padx=10)
    status = ttk.Label(act, text="Pilih ekspor PRS (.xlsx / .csv / .zip): CQI_SE_THP, Trend, Workable, ZMG_Harian (TA/ASM/RSSI/5G). IP69 + IP197 boleh sekaligus."); status.pack(side="left")

    foot = ttk.Frame(root, padding=(6, 0, 6, 4)); foot.pack(side="bottom", fill="x")
    ttk.Label(foot, text=CREDIT, foreground="#7F7F7F").pack(side="right")
    logf = ttk.Frame(root, padding=(6, 0, 6, 6)); logf.pack(fill="both", expand=True)
    txt = tk.Text(logf, font=("Consolas", 9), wrap="none", bg="#111", fg="#ddd", insertbackground="#ddd")
    sb = ttk.Scrollbar(logf, command=txt.yview); txt.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y"); txt.pack(side="left", fill="both", expand=True)
    last = {}

    def refresh():
        lb.delete(0, "end")
        for f in files:
            lb.insert("end", f)

    def add_files():
        ps = filedialog.askopenfilenames(title="File ekspor PRS", filetypes=[("Ekspor PRS", "*.xlsx *.csv *.zip"), ("Semua", "*.*")])
        for p in ps:
            if p not in files:
                files.append(p)
        refresh()

    def del_sel():
        for i in reversed(lb.curselection()):
            files.pop(i)
        refresh()

    def log(msg):
        q.put(("log", f"{time.strftime('%H:%M:%S')} {msg}"))

    def poll():
        try:
            while True:
                kind, val = q.get_nowait()
                if kind == "log":
                    txt.insert("end", val + "\n"); txt.see("end")
                elif kind == "done":
                    pb.stop(); run_btn.configure(state="normal")
                    last["out"] = val; open_btn.configure(state="normal")
                    status.configure(text=f"Selesai: {os.path.basename(val)}")
                elif kind == "err":
                    pb.stop(); run_btn.configure(state="normal")
                    status.configure(text="GAGAL — lihat log")
                    messagebox.showerror(APP, val.splitlines()[-1] if val else "Galat")
        except queue.Empty:
            pass
        root.after(120, poll)

    def start():
        if not files:
            messagebox.showwarning(APP, "Tambahkan file ekspor PRS dulu."); return
        try:
            for k, v in vars_.items():
                setattr(cfg, k, float(v.get().replace(",", ".")))
            cfg.rssi_only_kpi_sites = bool(rssi_f.get())
            cfg.ta_weight = ta_w.get(); cfg.asm_method = asm_m.get()
            cfg.ta_p90 = bool(ta_p90.get()); cfg.ta_bins = bool(ta_bins.get())
            cfg.trend_sites_max = int(tmax.get()); cfg.cell_sheet_sites_max = int(cmax.get())
            cfg.out_dir = out_var.get().strip()
        except ValueError as e:
            messagebox.showerror(APP, f"Nilai ambang/opsi tidak valid: {e}"); return
        save_cfg(cfg)
        run_btn.configure(state="disabled"); open_btn.configure(state="disabled"); pb.start(12)
        status.configure(text="Memproses…")
        fl = list(files)

        def work():
            try:
                out = run(fl, cfg, None, log)
                log(f"OUTPUT: {out}")
                q.put(("done", out))
            except Exception:
                tb = traceback.format_exc()
                log("GAGAL:\n" + tb)
                q.put(("err", tb))
        threading.Thread(target=work, daemon=True).start()

    # drag & drop sederhana tidak tersedia di tkinter standar; argumen baris perintah ikut dimuat
    for p in sys.argv[1:]:
        if os.path.isfile(p):
            files.append(p)
    refresh()
    log(f"{APP} v{VERSION} · {CREDIT}")
    log(f"Siap. Pengaturan: {cfg_path()}")
    poll()
    root.mainloop()


def main():
    if len(sys.argv) == 1 or (len(sys.argv) > 1 and all(os.path.isfile(a) for a in sys.argv[1:]) and getattr(sys, "frozen", False) and "-o" not in sys.argv and "--cli" not in sys.argv):
        # dobel-klik exe, atau file di-drop ke ikon exe → GUI
        return gui()
    ap = argparse.ArgumentParser(description=APP)
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--out")
    ap.add_argument("--cli", action="store_true", help="paksa mode baris perintah")
    a = ap.parse_args()
    cfg = load_cfg()
    print(f"{APP} v{VERSION} · {CREDIT}")
    print(run(a.files, cfg, a.out))


if __name__ == "__main__":
    main()
