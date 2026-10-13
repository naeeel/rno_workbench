"""
core/kpi_prs.py — [F4] PRS terpadu: arsip PRS → KPI (definisi RNO) → ringkasan per cell/band.

    df = load(archive_prs, site, start, end)          # wide: satu baris per (time, cell)
    kpi = summarize(df, by="band")                     # Σ Num / Σ Den × faktor, per band/cell/site

Memakai definisi yang sama dengan core.kpi_derive (Rank2 = SQM_Rank2_hyl via RI,
QPSK = DL QPSK Ratio_s), jadi angka di tab KPI = angka XML PRS = angka Excel.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from core import kpi_derive as K
from core.resolver import parse_name


def load(archive_prs, site: str | None, start: str, end: str) -> pd.DataFrame:
    files = sorted(Path(archive_prs).glob("source=PRS/tech=*/ip=*/date=*/*.parquet"))
    keep = [f for f in files if start <= f.parent.name[5:] <= end]
    if not keep:
        return pd.DataFrame()
    long = pd.concat((pd.read_parquet(f) for f in keep), ignore_index=True)
    if site:
        long = long[long["site_id"] == site]
    if long.empty:
        return pd.DataFrame()
    long = long.drop_duplicates(["time", "entity", "indicator_name"], keep="last")
    wide = long.pivot_table(index=["time", "entity", "site_id", "ip"], columns="indicator_name",
                            values="value", aggfunc="first").reset_index()
    wide.columns.name = None
    wide = wide.rename(columns={"time": "Time", "entity": "Cell Name"})
    wide["band"] = wide["Cell Name"].map(lambda n: parse_name(n).get("band"))
    return wide


def summarize(wide: pd.DataFrame, by: str = "band") -> pd.DataFrame:
    if wide.empty:
        return pd.DataFrame()
    d = K.derive(wide)
    rows = []
    keys = {"band": ["band"], "cell": ["band", "Cell Name"], "site": ["site_id"]}[by]
    for k, g in d.groupby(keys, dropna=False):
        r = dict(zip(keys, k if isinstance(k, tuple) else (k,)))
        for name, (_, _, f, unit, _) in K.KPI_DEFS.items():
            if f"{name}_Num" in g:
                den = g[f"{name}_Den"].sum()
                r[name] = round(g[f"{name}_Num"].sum() / den * f, 4) if den else None
        r["jam"] = g["Time"].nunique()
        rows.append(r)
    out = pd.DataFrame(rows)
    return out.dropna(axis=1, how="all")
