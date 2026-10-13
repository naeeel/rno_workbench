"""
core/archive/prs_ingest.py — ingest ekspor PRS (preamble atau Query Result) ke arsip.

Bentuk long sama gagasannya dengan arsip PMOWS, ditambah kolom `source`='PRS' dan
`ip`. Nama indikator dipertahankan apa adanya (counter L.xxx tanpa satuan, atau
user counter RNO seperti SQM_Rank2_Num_hyl) — definisi PRS tidak pernah dicampur
dengan definisi PMOWS.

Akar arsip PRS terpisah dari arsip PMOWS (pembaca lama seperti ssh_draft.fetch membaca
<archive>/**/*.parquet dan menuntut kolom grain). Dimensi `source` tetap ada di data.

Partisi: <archive_prs>/source=PRS/tech=<4G|5G>/ip=<69|197|unknown>/date=<YYYY-MM-DD>/<sidik>.parquet
Idempoten: berkas yang sidiknya sudah ada dilewati.
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path

import pandas as pd

from core.kpi_derive import read_prs_csv
from core.runtime import KontrakRusak

ID_COLS = ["Time", "eNodeB Name", "gNodeB Name", "Cell FDD TDD Indication", "Cell Name",
           "LocalCell Id", "NR Cell ID", "eNodeB Function Name", "gNodeB Function Name", "Integrity"]
TAG = re.compile(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})")


def fingerprint(path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for c in iter(lambda: f.read(1 << 20), b""):
            h.update(c)
    return h.hexdigest()[:16]


def to_long(path, ip: str = "unknown") -> pd.DataFrame:
    df = read_prs_csv(path)
    if "Time" not in df.columns or "Cell Name" not in df.columns:
        raise KontrakRusak(f"{Path(path).name}: kolom Time/Cell Name tidak ada")
    tech = "4G" if "eNodeB Name" in df.columns else "5G"
    ne_col = "eNodeB Name" if tech == "4G" else "gNodeB Name"
    ids = [c for c in ID_COLS if c in df.columns]
    val = [c for c in df.columns if c not in ids]
    long = df.melt(id_vars=ids, value_vars=val, var_name="indicator_name", value_name="value")
    long["value"] = pd.to_numeric(long["value"], errors="coerce")
    long["time"] = pd.to_datetime(long["Time"])
    long["date"] = long["time"].dt.strftime("%Y-%m-%d")
    long["entity"] = long["Cell Name"].astype(str)
    long["ne"] = long[ne_col].astype(str)
    long["site_id"] = long["ne"].str.extract(TAG)[0]
    long["tech"], long["ip"], long["source"] = tech, ip, "PRS"
    return long[["source", "tech", "ip", "date", "time", "entity", "ne", "site_id",
                 "indicator_name", "value"]]


def ingest(path, archive, ip: str = "unknown", log=print) -> dict:
    archive = Path(archive)
    fp = fingerprint(path)
    if list(archive.glob(f"source=PRS/**/{fp}.parquet")):
        log(f"  [LEWAT] {Path(path).name}: isi identik sudah ada di arsip PRS")
        return {"status": "lewat", "fingerprint": fp}
    long = to_long(path, ip)
    n = 0
    for (tech, date), part in long.groupby(["tech", "date"]):
        d = archive / "source=PRS" / f"tech={tech}" / f"ip={ip}" / f"date={date}"
        d.mkdir(parents=True, exist_ok=True)
        part.to_parquet(d / f"{fp}.parquet", index=False)
        n += 1
    sites = long["site_id"].dropna().unique()
    log(f"  PRS {long['tech'].iloc[0]} IP{ip}: {len(long):,} baris long, {long['entity'].nunique()} cell, "
        f"{len(sites)} site, {n} partisi tanggal, {long['indicator_name'].nunique()} indikator")
    return {"status": "masuk", "fingerprint": fp, "baris": len(long), "partisi": n, "site": list(sites)}


def list_files(archive, limit: int = 30) -> list[dict]:
    """Riwayat ingest PRS: satu entri per fingerprint (berkas), terbaru di atas."""
    archive = Path(archive)
    by: dict[str, dict] = {}
    for p in archive.glob("source=PRS/tech=*/ip=*/date=*/*.parquet"):
        fp = p.stem
        tech, ip, date = (x.split("=", 1)[1] for x in p.parts[-4:-1])
        r = by.setdefault(fp, {"batch_id": fp, "tech": tech, "ip": ip, "tanggal": set(), "mtime": 0.0})
        r["tanggal"].add(date)
        r["mtime"] = max(r["mtime"], p.stat().st_mtime)
    out = sorted(by.values(), key=lambda r: -r["mtime"])[:limit]
    for r in out:
        d = sorted(r.pop("tanggal"))
        r["tanggal"] = d[0] if len(d) == 1 else f"{d[0]}..{d[-1]}"
    return out


def undo(archive, fp: str) -> dict:
    """Hapus semua partisi milik satu berkas PRS (fingerprint). Folder tanggal kosong ikut dihapus."""
    archive = Path(archive)
    files = list(archive.glob(f"source=PRS/**/{fp}.parquet"))
    rows = 0
    for p in files:
        rows += len(pd.read_parquet(p, columns=["entity"]))
        d = p.parent
        p.unlink()
        if not any(d.iterdir()):
            d.rmdir()
    return {"rows_removed": rows, "partitions": len(files)}
