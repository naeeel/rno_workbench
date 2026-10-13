"""
core/siteref_model.py — satu siteref (F3): cells.parquet + sites.parquet + MocnEvent.

Sumber dan perannya (keputusan 2 Okt 2026):
    W36   (Mapping Cell name to Sector)  utama 4G/5G — slot siap, berkas belum ada di sesi ini
    cache (siteref_cache_all_cluster)    cadangan 4G/2G sampai W36 dimuat
    RAN 5G                               lapis cell 5G + status (pendukung)
    Hygiene REF                          site baru yang belum ada di Rinjani/Tracker
    Rinjani                              cluster (HTI Cluster Name), ID lama SF, operator
    Tracker                              MOCN (Actual Date + Hour), Keep/Drop, pasangan, nama NE

Aturan gabung per kolom dicatat di kolom *_src (asal nilai), jadi QC dan
pemakai bisa melihat dari mana sebuah cluster/tower berasal.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from core.resolver import parse_name, tower_from_ne

CANON_CLUSTER = re.compile(r"^H_\d{2}\.\d{2}_CL\d+_")
CELL_COLS = ["cell", "tower", "tech", "band", "sector", "operator", "vendor", "system", "txrx", "ne",
             "status", "server", "snapshot", "src"]


# ── pembaca sumber ──────────────────────────────────────────────────────────
def cells_from_cache(path) -> pd.DataFrame:
    from core import siteref_cache as SC
    c = SC.load(path)          # cache JSON, zip, atau siteref xlsx/xlsb/csv — galat jelas, bukan UnicodeDecodeError
    d = pd.DataFrame.from_dict(c["lookup"], orient="index")
    d.index.name = "cell"
    d = d.reset_index()
    d["cluster_cache"] = d["cell"].map(c.get("mo_to_cluster", {}))
    p = d["cell"].map(parse_name)
    d["tech"] = p.map(lambda x: x.get("tech"))
    d["sector"] = p.map(lambda x: x.get("sector"))
    d["operator"] = p.map(lambda x: x.get("operator"))
    d["band"] = d["band"].map(lambda b: None if pd.isna(b) else (f"L{int(b)}" if str(b).replace(".0", "").isdigit()
                                                                 and d is not None else str(b)))
    d = d.rename(columns={"txrx": "txrx"})
    d["src"] = "cache"
    d["status"] = None
    d["ne"] = None
    keep = CELL_COLS + ["cluster_cache", "mocn_status", "mocn_datetime"]
    for k in keep:
        if k not in d.columns:
            d[k] = None
    return d[keep]


def cells_from_ran5g(path) -> pd.DataFrame:
    from python_calamine import CalamineWorkbook
    r = CalamineWorkbook.from_path(str(path)).get_sheet_by_name("RAN 5G").to_python()
    d = pd.DataFrame(r[1:], columns=r[0])
    out = pd.DataFrame({
        "cell": d["Cell Name"].astype(str), "tower": d["Tower ID"].astype(str), "tech": "5G",
        "band": d["Frequency Band"].astype(str), "operator": "XLSmart", "vendor": "HUAWEI", "system": "TDD",
        "txrx": d["Transmit and Receive Mode"].astype(str), "ne": d["NR NE Name"].astype(str),
        "status": d["Activation Status"].astype(str) + "/" + d["Operating Status"].astype(str), "src": "RAN 5G",
        # [F3 perbaikan] Server disimpan sebagai atribut (BUKAN IP PRS); tanggal snapshot ikut per baris
        "server": d["Server"].astype(str) if "Server" in d else None})
    out["sector"] = out["cell"].map(lambda n: parse_name(n).get("sector"))
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", Path(path).name)
    out["snapshot"] = f"{m.group(1)}-{m.group(2)}-{m.group(3)}" if m else None
    out.attrs["tanggal"] = out["snapshot"].iloc[0] if len(out) else ""
    return out[CELL_COLS]


def cells_from_hygiene_ref(path) -> pd.DataFrame:
    from python_calamine import CalamineWorkbook
    r = CalamineWorkbook.from_path(str(path)).get_sheet_by_name("REF").to_python()
    d = pd.DataFrame(r[1:], columns=[str(x) for x in r[0]])
    cell = d.get("Cell Name After", d.get("Cell Name Before")).astype(str)
    out = pd.DataFrame({"cell": cell, "tower": d["Tower ID"].astype(str), "ne": d["NE Name"].astype(str),
                        "band": d["band"].map(lambda b: f"L{int(float(b))}" if str(b).replace(".0", "").isdigit() else None),
                        "src": "Hygiene REF"})
    p = out["cell"].map(parse_name)
    out["tech"] = p.map(lambda x: x.get("tech"))
    out["sector"] = p.map(lambda x: x.get("sector"))
    out["operator"] = p.map(lambda x: x.get("operator"))
    for k in CELL_COLS:
        if k not in out.columns:
            out[k] = None
    out = out[out["cell"].str.match(r"^[A-Z]{2}\dG\d{2}_")]
    return out[CELL_COLS].drop_duplicates("cell")


def read_w36(path) -> pd.DataFrame:
    """W36 'Mapping Cell name to Sector XLSmart Huawei' (.xlsb). Kepala dicari dari isi
    (kolom nama cell + sektor); bila bentuknya tidak dikenali, berhenti dengan pesan jelas."""
    from python_calamine import CalamineWorkbook
    from core.runtime import KontrakRusak
    wb = CalamineWorkbook.from_path(str(path))
    for sh in wb.sheet_names:
        rows = wb.get_sheet_by_name(sh).to_python(nrows=8)
        for i, r in enumerate(rows):
            low = [str(x).strip().lower() for x in r]
            cell_i = next((j for j, x in enumerate(low) if x in ("cellname", "cell name", "cell_name")), None)
            sec_i = next((j for j, x in enumerate(low) if "sector" in x), None)
            if cell_i is not None and sec_i is not None:
                full = wb.get_sheet_by_name(sh).to_python()
                d = pd.DataFrame(full[i + 1:], columns=[str(x).strip() for x in full[i]])
                tw = next((c for c in d.columns if c.lower().replace(" ", "") in ("towerid", "siteid", "newxlid")), None)
                out = pd.DataFrame({"cell": d.iloc[:, cell_i].astype(str).str.strip(),
                                    "tower": d[tw].astype(str) if tw else None, "src": f"W36 › {sh}"})
                out["sector"] = pd.to_numeric(d.iloc[:, sec_i].astype(str).str.extract(r"(\d+)")[0], errors="coerce")
                p = out["cell"].map(parse_name)
                for k in ("tech", "band", "operator"):
                    out[k] = p.map(lambda x, k=k: x.get(k))
                for k in CELL_COLS:
                    if k not in out.columns:
                        out[k] = None
                return out[CELL_COLS]
    raise KontrakRusak(f"{Path(path).name}: tidak ada sheet dengan kolom nama cell + sektor")


# ── gabung ──────────────────────────────────────────────────────────────────
def build_cells(*layers: pd.DataFrame) -> pd.DataFrame:
    """Lapis dengan urutan prioritas (pertama menang per cell); nilai kosong diisi lapis berikut."""
    layers = [l for l in layers if l is not None and len(l)]
    if not layers:
        return pd.DataFrame(columns=CELL_COLS)
    allc = pd.concat([l.assign(_rank=i) for i, l in enumerate(layers)], ignore_index=True)
    allc = allc.sort_values("_rank", kind="stable")
    agg = {c: "first" for c in allc.columns if c not in ("cell", "_rank")}
    out = allc.groupby("cell", sort=False).agg(agg)          # first() = nilai tidak-kosong pertama
    out["src"] = allc.groupby("cell", sort=False)["src"].agg(lambda s: "+".join(dict.fromkeys(s)))
    return out.reset_index()


def build_sites(cells: pd.DataFrame, rinjani: pd.DataFrame | None = None,
                tracker: pd.DataFrame | None = None) -> pd.DataFrame:
    g = cells.groupby("tower")
    s = pd.DataFrame({"n_cell": g.size(),
                      "n_4g": g["tech"].apply(lambda x: int((x == "4G").sum())),
                      "n_5g": g["tech"].apply(lambda x: int((x == "5G").sum())),
                      "n_2g": g["tech"].apply(lambda x: int((x == "2G").sum())),
                      "cluster_cache": g["cluster_cache"].first() if "cluster_cache" in cells else None,
                      "sumber": g["src"].agg(lambda x: "+".join(sorted({p for v in x for p in str(v).split("+")})))})
    s.index.name = "tower"
    s = s.reset_index()
    s["cluster"], s["cluster_src"] = None, None
    if rinjani is not None:
        rj = rinjani.drop_duplicates("New XL ID").set_index("New XL ID")
        s["cluster_rinjani"] = s["tower"].map(rj["HTI Cluster Name"])
        s["operator_rinjani"] = s["tower"].map(rj["Operator"]) if "Operator" in rj else None
    if tracker is not None:
        tr = tracker.set_index("Site ID Final")
        s["cluster_tracker"] = s["tower"].map(tr["New Cluster Name (15/07/25)"])
        for a, b in [("operator_tracker", "Operator"), ("keep_drop", "Keep/Drop"), ("mocn_status", "MOCN Status"),
                     ("pair_site", "Pair Site ID"), ("partner", "Partners")]:
            s[a] = s["tower"].map(tr[b])
        s["mocn_datetime"] = s["tower"].map(mocn_datetime(tracker))
    for col, src in [("cluster_rinjani", "Rinjani"), ("cluster_tracker", "Tracker"), ("cluster_cache", "cache")]:
        if col in s:
            m = s["cluster"].isna() & s[col].notna() & s[col].astype(str).str.len().gt(0)
            s.loc[m, "cluster"], s.loc[m, "cluster_src"] = s.loc[m, col], src
    return s


def finalize(cells: pd.DataFrame, sites: pd.DataFrame) -> pd.DataFrame:
    """Cluster per cell dari site; operator yang tidak terbaca dari nama cell (mis. nama
    numerik Ericsson '14654') diisi operator site (Rinjani, lalu Tracker) dengan asal dicatat."""
    c = cells.copy()
    st = sites.set_index("tower")
    c["cluster"] = c["tower"].map(st["cluster"])
    c["operator_src"] = c["operator"].notna().map({True: "nama/sumber", False: None})
    for col, src in (("operator_rinjani", "site Rinjani"), ("operator_tracker", "site Tracker")):
        if col in st:
            m = c["operator"].isna()
            c.loc[m, "operator"] = c.loc[m, "tower"].map(st[col])
            c.loc[m & c["operator"].notna(), "operator_src"] = src
    return c


def mocn_datetime(tracker: pd.DataFrame) -> pd.Series:
    """MocnEvent: Actual MOCN Date + Hour dari Tracker (sumber resmi harian)."""
    t = tracker.set_index("Site ID Final")
    d = pd.to_datetime(t["Actual MOCN Date"], errors="coerce")
    h = pd.to_timedelta(t["Hour"].astype(str).str.extract(r"(\d{1,2}:\d{2}(?::\d{2})?)")[0].fillna("00:00:00")
                        .map(lambda x: x if x.count(":") == 2 else x + ":00"), errors="coerce")
    return (d + h.fillna(pd.Timedelta(0))).where(d.notna())


@dataclass
class MocnEvent:
    tower: str
    waktu: pd.Timestamp
    status: str
    operator: str


def mocn_events(tracker: pd.DataFrame, towers=None) -> list[MocnEvent]:
    dt = mocn_datetime(tracker)
    t = tracker.set_index("Site ID Final")
    ids = [x for x in (towers or dt.index) if x in dt.index and pd.notna(dt.get(x))]
    return [MocnEvent(x, dt[x], str(t.at[x, "MOCN Status"]), str(t.at[x, "Operator"])) for x in ids]


# ── QC ──────────────────────────────────────────────────────────────────────
def selisih_lapis(utama: pd.DataFrame, pendukung: pd.DataFrame, tech: str = "5G") -> dict:
    """[F3 perbaikan] Selisih lapis utama (W36) vs pendukung (RAN 5G) untuk satu tech:
    cell hanya di salah satu, dan cell sama dengan tower berbeda. W36 menang; ini untuk QC."""
    a = utama[utama["tech"] == tech].set_index("cell")
    b = pendukung[pendukung["tech"] == tech].set_index("cell")
    both = a.index.intersection(b.index)
    beda_tower = [c for c in both if str(a.at[c, "tower"]) != str(b.at[c, "tower"])]
    return {"hanya_utama": sorted(set(a.index) - set(b.index)), "hanya_pendukung": sorted(set(b.index) - set(a.index)),
            "beda_tower": beda_tower, "sama": len(both)}


def qc(cells: pd.DataFrame, sites: pd.DataFrame, area: str | None = None, partners=("ZMG", "GSC-ZMG"),
       tracker: pd.DataFrame | None = None, lapis: dict | None = None) -> pd.DataFrame:
    """Invarian siteref_check (yang berlaku untuk model ini) + cek terhadap Tracker.
    area: batasi ke cluster yang memuat teks ini (mis. 'Karawang')."""
    c, s = cells, sites
    if area:
        s = s[s["cluster"].astype(str).str.contains(area, case=False, na=False)]
        c = c[c["tower"].isin(s["tower"])]
    rows = []

    def add(nama, ok, detail):
        rows.append({"cek": nama, "status": "LULUS" if ok else "GAGAL", "detail": detail})
    n = len(c)
    add("Semua cell punya nama dan tower", n > 0 and c["tower"].notna().all() and c["cell"].str.len().gt(0).all(),
        f"{n:,} cell, tanpa tower {int(c['tower'].isna().sum())}")
    dup = int(c["cell"].duplicated().sum())
    add("Tidak ada cell ganda", dup == 0, f"{dup} ganda")
    blank = int(s["cluster"].isna().sum())
    noncanon = int((~s["cluster"].dropna().astype(str).str.match(CANON_CLUSTER)).sum())
    add("Cluster terisi & kanonikal (per tower)", blank == 0 and noncanon == 0,
        f"{len(s):,} tower · kosong {blank} · tidak kanonikal {noncanon} · asal {s['cluster_src'].value_counts().to_dict()}")
    op_blank = int(c["operator"].isna().sum())
    add("Operator terisi", op_blank == 0, f"kosong {op_blank:,} dari {n:,} · {c['operator'].value_counts().to_dict()}")
    sec_blank = int(c.loc[c["tech"].isin(["4G", "5G"]), "sector"].isna().sum())
    add("Sektor 4G/5G terbaca", sec_blank == 0, f"tanpa sektor {sec_blank}")
    if "cluster_cache" in s and "cluster_rinjani" in s:
        both = s.dropna(subset=["cluster_cache", "cluster_rinjani"])
        beda = both[both["cluster_cache"] != both["cluster_rinjani"]]
        rows.append({"cek": "Cluster cache = Rinjani (info)", "status": "INFO" if len(beda) else "LULUS",
                     "detail": f"{len(beda)}/{len(both)} beda; contoh {', '.join(beda['tower'].head(4))}"})
    if tracker is not None:
        tz = tracker[tracker["Partners"].isin(partners)] if partners else tracker
        if area:
            tz = tz[tz["New Cluster Name (15/07/25)"].astype(str).str.contains(area, case=False, na=False)]
        keep = tz[tz["Keep/Drop"].astype(str).str.upper() == "KEEP"]
        onair = keep[keep["MOCN Status"].astype(str).eq("Done")]
        cov = onair["Site ID Final"].isin(s["tower"])
        add("Site KEEP + MOCN Done di Tracker punya cell di siteref", bool(cov.all()),
            f"{int(cov.sum())}/{len(onair)} · tanpa cell: {', '.join(onair.loc[~cov, 'Site ID Final'].head(5))}")
        lain = keep[~keep["MOCN Status"].astype(str).eq("Done") & ~keep["Site ID Final"].isin(s["tower"])]
        if len(lain):
            rows.append({"cek": "KEEP belum on-air tanpa cell (info)", "status": "INFO",
                         "detail": ", ".join(f"{a} ({b})" for a, b in lain[["Site ID Final", "MOCN Status"]].head(6).values)})
        if "cluster_tracker" in s:
            m = s.dropna(subset=["cluster_tracker"])
            indoor = m["cluster_tracker"].astype(str).str.contains("Indoor Non Cluster", na=False)
            beda = m[(m["cluster"] != m["cluster_tracker"]) & ~indoor]
            add("Cluster siteref = Tracker", beda.empty,
                f"{len(beda)}/{int((~indoor).sum())} beda; contoh {', '.join(beda['tower'].head(4))}")
            ind = m[indoor & (m["cluster"] != m["cluster_tracker"])]
            if len(ind):
                rows.append({"cek": "Tracker menaruh site di 'Indoor Non Cluster' (info)", "status": "INFO",
                             "detail": f"{len(ind)} tower; cluster siteref: "
                                       + ", ".join(f"{a}→{b}" for a, b in ind[["tower", "cluster"]].head(3).values)})
        if "operator_tracker" in s:
            op = c.merge(s[["tower", "operator_tracker"]], on="tower")
            op = op[op["operator"].isin(["XL", "SF"]) & op["operator_tracker"].isin(["XL", "SF"])]
            beda = op[op["operator"] != op["operator_tracker"]]
            rows.append({"cek": "Operator dari nama cell = Tracker (info)", "status": "INFO" if len(beda) else "LULUS",
                         "detail": f"{beda['tower'].nunique()} tower beda dari {op['tower'].nunique()} "
                                   "(wajar untuk site pasangan MOCN: cell SF berada di tower XL)"})
    # [F3 perbaikan] W36 vs RAN 5G: W36 menang, selisih dilaporkan
    if lapis and "W36" in lapis and "RAN 5G" in lapis:
        w, r = lapis["W36"], lapis["RAN 5G"]
        if area:                                   # batasi ke tower area yang sama
            tw = set(s["tower"])
            w, r = w[w["tower"].isin(tw)], r[r["tower"].isin(tw)]
        sel = selisih_lapis(w, r)
        rows.append({"cek": "Cell 5G: W36 vs RAN 5G (W36 dipakai)",
                     "status": "LULUS" if not sel["beda_tower"] else "GAGAL",
                     "detail": f"sama {sel['sama']:,} · hanya W36 {len(sel['hanya_utama']):,} · hanya RAN 5G "
                               f"{len(sel['hanya_pendukung']):,} · tower beda {len(sel['beda_tower'])}"
                               + (f" (contoh {', '.join(sel['beda_tower'][:3])})" if sel["beda_tower"] else "")})
    elif lapis is not None and "W36" not in lapis:
        rows.append({"cek": "Cell 5G: W36 vs RAN 5G", "status": "INFO", "detail": "W36 belum dimuat — RAN 5G dipakai apa adanya"})
    # [F3 perbaikan] MOCN date di siteref lama vs Tracker (Tracker yang dipakai)
    if tracker is not None and "mocn_datetime" in c.columns and c["mocn_datetime"].notna().any():
        m = c.dropna(subset=["mocn_datetime"]).groupby("tower")["mocn_datetime"].first()
        m = pd.to_datetime(m, errors="coerce").dropna()
        tr = mocn_datetime(tracker)
        j = pd.DataFrame({"lama": m, "tracker": tr.reindex(m.index)})
        beda = j[(j["tracker"].isna()) | ((j["lama"] - j["tracker"]).abs() > pd.Timedelta(days=1))]
        rows.append({"cek": "MOCN date siteref lama vs Tracker (info)", "status": "INFO" if len(beda) else "LULUS",
                     "detail": f"{len(beda)}/{len(j)} tower beda >1 hari atau tidak ada di Tracker; Tracker yang dipakai"
                               + (f" (contoh {', '.join(beda.index[:3])})" if len(beda) else "")})
    return pd.DataFrame(rows)


def save(cells: pd.DataFrame, sites: pd.DataFrame, folder) -> tuple[Path, Path]:
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    pc, ps = folder / "cells.parquet", folder / "sites.parquet"
    cells.astype({c: "string" for c in cells.columns if cells[c].dtype == object}).to_parquet(pc, index=False)
    sites.astype({c: "string" for c in sites.columns if sites[c].dtype == object}).to_parquet(ps, index=False)
    return pc, ps


# ── jembatan ke ingest arsip (B2) ───────────────────────────────────────────
INGEST_COLS = {"cell": "MOEntity", "tower": "Tower ID", "cluster": "Cluster", "band": "Band",
               "vendor": "Vendor", "system": "System", "txrx": "TxRxMode", "operator": "Operator"}


def ingest_table(cells: pd.DataFrame) -> pd.DataFrame:
    """Siteref F3 (cells.parquet) → tabel yang dikenali ingest.enrich_siteref.
    Kolom entity ditaruh pertama (enrich mencari kolom 'entity'/'cell' pertama).
    Hanya mengisi yang kosong di tarikan — aturan enrich_siteref tetap berlaku."""
    have = [c for c in INGEST_COLS if c in cells.columns]
    out = cells[have].rename(columns=INGEST_COLS)
    out = out[out["MOEntity"].notna()].drop_duplicates("MOEntity")
    return out.astype("string")


def write_ingest_table(folder, dst) -> Path | None:
    """Tulis ulang dst bila cells.parquet lebih baru. None bila siteref F3 belum dibangun."""
    src = Path(folder) / "cells.parquet"
    if not src.exists():
        return None
    dst = Path(dst)
    if not dst.exists() or dst.stat().st_mtime < src.stat().st_mtime:
        dst.parent.mkdir(parents=True, exist_ok=True)
        ingest_table(pd.read_parquet(src)).to_parquet(dst, index=False)
    return dst
