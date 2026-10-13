#!/usr/bin/env python3
"""
kpi_4g_derive.py - Hitung KPI 4G dari counter mentah template
4G_CQI_SE_THP_Rank2_QPSK_IP69.xml (ekspor PRS per cell per jam/hari).

KPI_DEFS adalah satu-satunya tempat rumus. Num/Den selalu ikut ditulis supaya
agregasi ke site/cluster dihitung sum(Num)/sum(Den), bukan rata-rata rasio.

Pemakaian:
  python kpi_4g_derive.py export_prs.csv [--period-sec 3600] [--out hasil.csv]
  (atau import: derive(df, period_sec=3600))
"""
from __future__ import annotations

import argparse
import io
import re
import sys

import numpy as np
import pandas as pd

CQI = [f"L.ChMeas.CQI.DL.{i}" for i in range(16)]
RANK = {r: [f"L.ChMeas.MIMO.PRB.CL.Rank{r}", f"L.ChMeas.MIMO.PRB.OL.Rank{r}"]
        + ([f"L.ChMeas.BF.PRB.OL.Rank{r}"] if r <= 2 else []) for r in range(1, 5)}
MOD_TB = ["L.Traffic.DL.SCH.QPSK.TB", "L.Traffic.DL.SCH.16QAM.TB",
          "L.Traffic.DL.SCH.64QAM.TB", "L.Traffic.DL.SCH.256QAM.TB"]


def _s(df, cols):
    """Jumlah beberapa kolom; NaN bila SEMUA kolom kosong (bukan 0 palsu)."""
    sub = df[cols].apply(pd.to_numeric, errors="coerce")
    return sub.sum(axis=1, min_count=1)


def _c(df, col):
    return pd.to_numeric(df[col], errors="coerce")


# nama KPI -> (fungsi Num, fungsi Den, faktor, satuan, keterangan)
KPI_DEFS = {
    "Avg CQI": (
        lambda d, p: sum(i * _c(d, c).fillna(0) for i, c in enumerate(CQI)).where(_s(d, CQI).notna()),
        lambda d, p: _s(d, CQI), 1, "-", "sum(i*CQI.i)/sum(CQI.i), i=0..15"),
    "Cell DL THP (Mbps)": (
        lambda d, p: _c(d, "L.Thrp.bits.DL"),
        lambda d, p: _c(d, "L.Thrp.Time.Cell.DL.HighPrecision"), 1 / 1000, "Mbps",
        "L.Thrp.bits.DL / L.Thrp.Time.Cell.DL.HighPrecision(ms) / 1000"),
    "DL SE (bps/Hz)": (
        lambda d, p: _c(d, "L.Thrp.bits.DL"),
        lambda d, p: _c(d, "L.ChMeas.PRB.DL.Avail") * 180e3 * p, 1, "bps/Hz",
        "bits DL / (PRB tersedia x 180 kHz x detik periode)"),
    "DL SE per PRB terpakai (bps/Hz)": (
        lambda d, p: _c(d, "L.Thrp.bits.DL"),
        lambda d, p: _c(d, "L.ChMeas.PRB.DL.Used.Avg") * 180e3 * p, 1, "bps/Hz",
        "bits DL / (PRB terpakai rata-rata x 180 kHz x detik periode)"),
    "SQM_Rank2_hyl (%)": (
        lambda d, p: _c(d, "L.ChMeas.RI.Rank2"),
        lambda d, p: _s(d, [f"L.ChMeas.RI.Rank{r}" for r in range(1, 5)]), 100, "%",
        "Definisi RNO, terverifikasi identik: L.ChMeas.RI.Rank2 / sum(L.ChMeas.RI.Rank1..4)"),
    "Rank2 Ratio (%)": (
        lambda d, p: _s(d, RANK[2]),
        lambda d, p: _s(d, sum(RANK.values(), [])), 100, "%",
        "PRB Rank2 (MIMO CL+OL, BF OL) / PRB semua rank — BUKAN definisi RNO"),
    "DL QPSK Ratio_s (%)": (
        lambda d, p: _c(d, "L.Traffic.DL.SCH.QPSK.TB"),
        lambda d, p: _s(d, MOD_TB) * 100, 10000, "%",
        "Definisi RNO, terverifikasi identik: Num = TB QPSK; Den = 100 x TB (QPSK+16QAM+64QAM+256QAM); "
        "KPI = Num/Den x 10000 (Den sudah membawa faktor 100)"),
}


def read_prs_csv(path):
    """Ekspor PRS: (opsional) preamble + header 'Time,...' + footer 'Total N Records'."""
    lines = open(path, encoding="utf-8-sig", errors="replace").read().splitlines()
    i = next(k for k, l in enumerate(lines) if l.startswith("Time,"))
    body = [l for l in lines[i:] if l.strip() and not re.match(r"^\s*Total\s+\d+\s+Records", l)]
    df = pd.read_csv(io.StringIO("\n".join(body)), dtype=str, keep_default_na=False)
    # ekspor "Query Result" menempelkan satuan di header: 'L.Thrp.bits.DL(bit)' -> 'L.Thrp.bits.DL'
    df.columns = [re.sub(r"^((?:[LN])\.[A-Za-z0-9.]+)\([^()]*\)$", r"\1", c.strip()) for c in df.columns]
    return df.replace(["/0", "NIL", "-", ""], np.nan)


def derive(df: pd.DataFrame, period_sec: int = 3600) -> pd.DataFrame:
    out = df.copy()
    for name, (fn, fd, k, unit, _) in KPI_DEFS.items():
        try:
            num, den = fn(df, period_sec), fd(df, period_sec)
        except KeyError as e:
            # [F4 perbaikan] lewat logger 'rno' supaya tampil di panel log Workbench
            import logging
            logging.getLogger("rno").warning("KPI %s dilewati: kolom tidak ada di data (%s)", name, str(e)[:80])
            continue
        out[f"{name}_Num"] = num
        out[f"{name}_Den"] = den
        out[name] = (num / den.where(den != 0)) * k
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("csv")
    ap.add_argument("--period-sec", type=int, default=3600, help="3600 hourly, 86400 daily")
    ap.add_argument("--out")
    a = ap.parse_args(argv)
    df = derive(read_prs_csv(a.csv), a.period_sec)
    out = a.out or a.csv.rsplit(".", 1)[0] + "_kpi.csv"
    df.to_csv(out, index=False)
    for n in KPI_DEFS:
        if n in df:
            s = df[n]
            print(f"{n:34} terisi {s.notna().sum():6d}/{len(s)}  min {s.min():10.3f}  median {s.median():10.3f}  max {s.max():10.3f}")
    print("OUTPUT:", out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
