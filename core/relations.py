"""
core/relations.py — cek silang relasi antar sumber data (QC siteref, tab Siteref).

    rows = cek(sumber)   # sumber: dict nama -> DataFrame / set, lihat RELASI
Setiap baris: relasi, n, cocok, persen, contoh tidak cocok.
"""
from __future__ import annotations

import pandas as pd


def _rel(name, a, b, note=""):
    a, b = set(a), set(b)
    miss = sorted(a - b)
    return {"relasi": name, "n": len(a), "cocok": len(a & b),
            "persen": round(len(a & b) / len(a) * 100, 2) if a else None,
            "contoh_tidak_cocok": ", ".join(map(str, miss[:5])), "catatan": note}


def cek(src: dict) -> pd.DataFrame:
    """src kunci opsional: tracker (DataFrame Site ID Final, cluster), rinjani (DataFrame New XL ID,
    HTI Cluster Name), cache (DataFrame index=cell, tower, cluster), ran5g (DataFrame Tower ID,
    Cell Name), cells_lain (dict nama -> set cell), towers_lain (dict nama -> set tower)."""
    out = []
    tr, rj, ca, ran = (src.get(k) for k in ("tracker", "rinjani", "cache", "ran5g"))
    if tr is not None and rj is not None:
        out.append(_rel("Tracker tower → Rinjani", tr["Site ID Final"], rj["New XL ID"]))
        k = tr[["Site ID Final", "New Cluster Name (15/07/25)"]].merge(
            rj[["New XL ID", "HTI Cluster Name"]], left_on="Site ID Final", right_on="New XL ID")
        same = (k["New Cluster Name (15/07/25)"] == k["HTI Cluster Name"])
        out.append({"relasi": "cluster Tracker = Rinjani HTI", "n": len(k), "cocok": int(same.sum()),
                    "persen": round(same.mean() * 100, 2), "contoh_tidak_cocok":
                    ", ".join(k.loc[~same, "Site ID Final"].head(5)), "catatan": ""})
    if ca is not None:
        tw = ca.groupby("tower")["cluster"].first()
        if rj is not None:
            out.append(_rel("siteref cache tower → Rinjani", tw.index, rj["New XL ID"]))
            m = tw.to_frame("c").join(rj.drop_duplicates("New XL ID").set_index("New XL ID")["HTI Cluster Name"],
                                      how="inner")
            same = m["c"] == m["HTI Cluster Name"]
            out.append({"relasi": "cluster cache = Rinjani HTI", "n": len(m), "cocok": int(same.sum()),
                        "persen": round(same.mean() * 100, 2),
                        "contoh_tidak_cocok": ", ".join(m.index[~same][:5]), "catatan": "cache bisa usang"})
        if tr is not None:
            out.append(_rel("siteref cache tower → Tracker", tw.index, tr["Site ID Final"]))
    if ran is not None:
        if rj is not None:
            out.append(_rel("RAN 5G tower → Rinjani", ran["Tower ID"], rj["New XL ID"]))
        tag = ran["NR NE Name"].astype(str).str.extract(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})")[0]
        ok = tag.notna()
        out.append({"relasi": "RAN 5G tag NE = Tower ID", "n": int(ok.sum()),
                    "cocok": int((tag[ok] == ran.loc[ok, "Tower ID"]).sum()),
                    "persen": round((tag[ok] == ran.loc[ok, "Tower ID"]).mean() * 100, 2),
                    "contoh_tidak_cocok": "", "catatan": f"{int((~ok).sum())} NE tanpa tag"})
    ref_cells = set(ca.index) if ca is not None else set()
    ran_cells = set(ran["Cell Name"]) if ran is not None else set()
    for nm, cells in (src.get("cells_lain") or {}).items():
        tgt, lbl = (ran_cells, "RAN 5G") if any(str(c).startswith(("JK5G", "SR5G", "BD5G")) for c in cells) \
            else (ref_cells, "siteref cache")
        out.append(_rel(f"{nm} cell → {lbl}", cells, tgt))
    known = set(rj["New XL ID"]) if rj is not None else set()
    for nm, tws in (src.get("towers_lain") or {}).items():
        out.append(_rel(f"{nm} tower → Rinjani", tws, known,
                        "site baru belum ada di Rinjani" if "Hygiene" in nm else ""))
    return pd.DataFrame(out)
