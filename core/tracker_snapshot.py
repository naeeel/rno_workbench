"""
core/tracker_snapshot.py — Master Tracker MOCN harian: snapshot + diff.

    snap = read_master(xlsx)               # DataFrame site, kolom baku
    path = save(snap, store, tanggal)      # store/tracker_YYYY-MM-DD.parquet
    d    = diff(lama, baru)                # Perubahan: status, MOCN date, site baru/hilang
    s    = summary(snap, partners=("ZMG","GSC-ZMG"))

Kolom bertanggal (mis. 'Cell Status 4G RAN Report (29-Sep-26)') dinormalisasi
dengan membuang '(tanggal)'; tanggal aslinya disimpan di snap.attrs['dated'].
Baris 1 berkas = hitungan/grup, kepala asli di baris 2.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from core.runtime import KontrakRusak

KEY = "Site ID Final"
KEEP = ["Site ID Final", "Site ID Old", "Operator", "Partners", "RFP_VendorZone", "Sub Zone [JABO Only]",
        "Kabupaten SDPPI", "New Cluster Name (15/07/25)", "Keep/Drop", "MOCN Status", "Plan MOCN Date",
        "Actual MOCN Date", "Hour", "Workable Status [JABO Only]", "Pair Site ID", "Pair Type",
        "NE Name After MOCN", "5G Activation Status", "5G Activation Date", "Cell Status 4G RAN Report",
        "Cell Status 5G RAN Report", "Active / Inactive ISDP", "MOCN Activation Date ISDP",
        "Remark Issue MOCN", "L850 Integration Date", "L2100 Integration Date", "L2300 Integration Date"]
WATCH = ["MOCN Status", "Actual MOCN Date", "Plan MOCN Date", "Keep/Drop", "5G Activation Status",
         "Cell Status 4G RAN Report", "Cell Status 5G RAN Report", "Workable Status [JABO Only]"]
_DATED = re.compile(r"\s*\((\d{1,2}-[A-Za-z]{3}-\d{2}|\d{8})\)\s*$")


def _norm_header(h) -> tuple[str, str]:
    h = re.sub(r"\s+", " ", str(h).replace("\n", " ")).strip()
    m = _DATED.search(h)
    return (_DATED.sub("", h), m.group(1)) if m else (h, "")


def read_master(path) -> pd.DataFrame:
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(str(path))
    if "Master Tracker" not in wb.sheet_names:
        raise KontrakRusak(f"{Path(path).name}: sheet 'Master Tracker' tidak ada")
    rows = wb.get_sheet_by_name("Master Tracker").to_python()
    hi = next((i for i, r in enumerate(rows[:5]) if KEY in [str(x).strip() for x in r]), None)
    if hi is None:
        raise KontrakRusak(f"{Path(path).name}: kepala '{KEY}' tidak ditemukan di 5 baris pertama")
    names, dated = [], {}
    for x in rows[hi]:
        n, d = _norm_header(x)
        if d:
            dated[n] = d
        names.append(n)
    df = pd.DataFrame(rows[hi + 1:], columns=names)
    df = df.loc[:, ~pd.Index(df.columns).duplicated()]
    df = df[df[KEY].astype(str).str.strip().ne("")]
    keep = [c for c in KEEP if c in df.columns]
    out = df[keep].copy()
    for c in out.columns:
        if "Date" in c:
            out[c] = pd.to_datetime(out[c], errors="coerce")
        elif c != "Hour":
            out[c] = out[c].astype("string").str.strip().replace({"": pd.NA})
    out["Hour"] = out.get("Hour", pd.Series(dtype=str)).astype("string")
    if out[KEY].duplicated().any():
        raise KontrakRusak(f"{int(out[KEY].duplicated().sum())} Site ID Final ganda")
    out.attrs["dated"] = dated
    return out.reset_index(drop=True)


def save(snap: pd.DataFrame, store, tanggal: str) -> Path:
    store = Path(store)
    store.mkdir(parents=True, exist_ok=True)
    p = store / f"tracker_{tanggal}.parquet"
    snap.to_parquet(p, index=False)
    return p


def snapshots(store) -> list[Path]:
    return sorted(Path(store).glob("tracker_*.parquet"))


@dataclass
class Perubahan:
    baru: list[str] = field(default_factory=list)
    hilang: list[str] = field(default_factory=list)
    berubah: pd.DataFrame = field(default_factory=pd.DataFrame)  # site, kolom, lama, baru

    def ringkas(self) -> dict:
        per = self.berubah.groupby("kolom").size().to_dict() if len(self.berubah) else {}
        return {"site_baru": len(self.baru), "site_hilang": len(self.hilang), **per}


def diff(lama: pd.DataFrame, baru: pd.DataFrame) -> Perubahan:
    a, b = lama.set_index(KEY), baru.set_index(KEY)
    p = Perubahan(sorted(set(b.index) - set(a.index)), sorted(set(a.index) - set(b.index)))
    common = a.index.intersection(b.index)
    rows = []
    for c in WATCH:
        if c in a.columns and c in b.columns:
            x, y = a.loc[common, c], b.loc[common, c]
            ch = ~((x == y).fillna(False) | (x.isna() & y.isna()))
            for site in common[ch.to_numpy()]:
                rows.append({"site": site, "kolom": c, "lama": x[site], "baru": y[site]})
    p.berubah = pd.DataFrame(rows, columns=["site", "kolom", "lama", "baru"])
    return p


def summary(snap: pd.DataFrame, partners=("ZMG", "GSC-ZMG")) -> dict:
    z = snap[snap["Partners"].isin(partners)] if partners else snap
    st = z["MOCN Status"].value_counts().to_dict()
    pend = z[z["MOCN Status"].eq("Pending")]
    return {"site": len(z), "status": st,
            "pending_tanpa_plan": int(pend["Plan MOCN Date"].isna().sum()) if "Plan MOCN Date" in z else None,
            "cluster": int(z["New Cluster Name (15/07/25)"].nunique())}


def per_cluster(snap: pd.DataFrame, partners=("ZMG", "GSC-ZMG")) -> pd.DataFrame:
    z = snap[snap["Partners"].isin(partners)] if partners else snap
    g = z.groupby("New Cluster Name (15/07/25)")
    out = pd.DataFrame({
        "zona": g["RFP_VendorZone"].first(),
        "site": g.size(),
        "done": g["MOCN Status"].apply(lambda s: int((s == "Done").sum())),
        "locked": g["MOCN Status"].apply(lambda s: int((s == "Locked").sum())),
        "pending": g["MOCN Status"].apply(lambda s: int((s == "Pending").sum())),
        "ny_locked": g["MOCN Status"].apply(lambda s: int((s == "NY Locked").sum())),
        "mocn_terakhir": g["Actual MOCN Date"].max(),
    })
    return out.reset_index().rename(columns={"New Cluster Name (15/07/25)": "cluster"})


# ── baca di proses terpisah ─────────────────────────────────────────────────
def read_master_isolated(path, tmp_dir) -> pd.DataFrame:
    """read_master di proses Python terpisah. Pembaca xlsx (calamine) menahan GIL selama parsing
    34 MB (1–4 s); di thread biasa itu membekukan jendela. Proses anak menulis parquet + attrs,
    induk hanya membaca parquet. Gagal → galat anak diteruskan sebagai KontrakRusak."""
    import json
    import subprocess
    import sys
    out = Path(tmp_dir) / f"_tracker_baca_{Path(path).stem[:40]}.parquet"
    out.parent.mkdir(parents=True, exist_ok=True)
    root = Path(__file__).resolve().parent.parent
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)          # Windows: tanpa jendela konsol
    r = subprocess.run([sys.executable, "-m", "core.tracker_snapshot", str(path), str(out)], cwd=str(root),
                       capture_output=True, text=True, creationflags=flags)
    if r.returncode != 0:
        msg = (r.stderr.strip().splitlines() or ["proses baca Tracker gagal"])[-1]
        raise KontrakRusak(f"{Path(path).name}: {msg}")
    snap = pd.read_parquet(out)
    snap.attrs["dated"] = json.loads(out.with_suffix(".json").read_text(encoding="utf-8"))
    out.unlink(missing_ok=True)
    out.with_suffix(".json").unlink(missing_ok=True)
    return snap


if __name__ == "__main__":
    import json
    import sys
    snap = read_master(sys.argv[1])
    snap.astype({c: "string" for c in snap.columns if snap[c].dtype == object}).to_parquet(sys.argv[2], index=False)
    Path(sys.argv[2]).with_suffix(".json").write_text(json.dumps(snap.attrs.get("dated", {})), encoding="utf-8")
