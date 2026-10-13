"""
core/submission_plan.py — Submission Plan harian (mis. 'Submission Plan 13-Oct ZMG_Compile.xlsx', Sheet1). Tanpa tkinter.

Kunci: 'Site ID XL'. 'Customer Site ID' = Site ID Old di Master Tracker (ID SF lama, mis. ZJKT2_4210 → JAW-JB-KWG-8535).
Posisi kolom bergeser antar hari → semua kolom dicari dari NAMA kepala (spasi/huruf besar diabaikan). Nama ganda
('Hygiene' muncul dua kali) → yang pertama 'Hygiene', berikutnya 'Hygiene (2)'. 'Prio ddmmyy' bertambah tiap hari →
semua disimpan, yang terbaru = 'Prio terbaru'.
Dipakai: Workable multi-hari (daftar site), data hygiene mentah per cluster, TQL/XML per cluster.
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import pandas as pd

from core.runtime import KontrakRusak

#: kolom penting (nama baku → kemungkinan nama di berkas, dibandingkan tanpa spasi & huruf kecil)
KOLOM = {
    "Site ID XL": ["siteidxl"], "Customer Site ID": ["customersiteid"], "Zone": ["zone"], "Cluster Name": ["clustername"],
    "Activities Flow Name": ["activitiesflowname"], "Hygiene": ["hygiene"], "Prio": ["prio"],
    "ZMG Milestone": ["zmgmilestone"], "MileStone": ["milestone"], "PLO": ["plo"], "PLO Workable": ["ploworkable"],
    "Workable by hygiene": ["workablebyhygiene"], "Workable by KPI": ["workablebykpi"], "Last Remark": ["lastremark"],
}
_N = lambda s: re.sub(r"\s+", "", str(s)).lower()  # noqa: E731


def adalah_plan(rows: list[list]) -> int | None:
    """Indeks baris kepala bila tabel ini Submission Plan (Site ID XL + Workable by KPI/hygiene)."""
    for i, r in enumerate(rows[:6]):
        k = {_N(x) for x in r}
        if "siteidxl" in k and ({"workablebykpi", "workablebyhygiene", "zmgmilestone"} & k):
            return i
    return None


def baca(path) -> tuple[pd.DataFrame, dict]:
    """→ (plan: satu baris per site dalam URUTAN berkas, info {sheet, kolom_prio, prio_terbaru, peta_kolom})."""
    from python_calamine import CalamineWorkbook
    p = Path(path)
    wb = CalamineWorkbook.from_path(str(p))
    for sh in wb.sheet_names:
        rows = wb.get_sheet_by_name(sh).to_python()
        hi = adalah_plan(rows)
        if hi is None:
            continue
        kep, lihat = [], {}
        for j, c in enumerate(rows[hi]):
            nm = str(c).strip() or f"kolom_{j + 1}"
            lihat[nm] = lihat.get(nm, 0) + 1
            kep.append(nm if lihat[nm] == 1 else f"{nm} ({lihat[nm]})")
        df = pd.DataFrame(rows[hi + 1:], columns=kep)
        df = df[df[next(c for c in kep if _N(c) == "siteidxl")].astype(str).str.strip().ne("")].copy()
        peta, out = {}, pd.DataFrame(index=df.index)
        for baku, alias in KOLOM.items():
            asli = next((c for c in kep if _N(c) in alias), None)        # nama ganda: yang pertama
            if asli is not None:
                out[baku] = df[asli].astype(str).str.strip().replace({"0.0": "", "nan": ""})
                peta[baku] = asli
        if "Hygiene" in peta and "Hygiene (2)" in df:
            out["Hygiene (2)"] = df["Hygiene (2)"].astype(str).str.strip()
        prio = []
        for c in kep:
            m = re.fullmatch(r"prio\s*(\d{2})(\d{2})(\d{2})", str(c).strip(), re.I)
            if m:
                tgl = datetime(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1)))
                prio.append((tgl, c))
                out[str(c).strip()] = df[c].astype(str).str.strip().replace({"0.0": "", "nan": ""})
        prio.sort()
        if prio:
            out["Prio terbaru"] = out[str(prio[-1][1]).strip()]
        out.insert(0, "Urut", range(1, len(out) + 1))
        info = dict(sheet=sh, berkas=p.name, kolom_prio=[c for _, c in prio],
                    prio_terbaru=str(prio[-1][1]).strip() if prio else "", peta_kolom=peta)
        return out.reset_index(drop=True), info
    raise KontrakRusak(f"{p.name}: tidak ada sheet Submission Plan (kepala 'Site ID XL' + 'Workable by KPI'/'ZMG Milestone')")


def site_cluster(plan: pd.DataFrame) -> dict[str, str]:
    return dict(zip(plan["Site ID XL"], plan.get("Cluster Name", pd.Series([""] * len(plan)))))


def per_cluster(sites: list[str], plan_map: dict[str, str] | None = None,
                peta: pd.DataFrame | None = None) -> dict[str, list[str]]:
    """{cluster: [site…]} untuk TQL/XML per cluster, urutan site dipertahankan. Cluster dari Submission Plan, cadangan
    siteref (tower → cluster), selain itu 'Tanpa cluster'."""
    ref = {}
    if peta is not None and {"tower", "cluster"} <= set(peta.columns):
        ref = peta.dropna(subset=["tower"]).drop_duplicates("tower").set_index("tower")["cluster"].to_dict()
    out: dict[str, list[str]] = {}
    for s in dict.fromkeys(sites):
        c = (plan_map or {}).get(s) or ref.get(s) or "Tanpa cluster"
        out.setdefault(str(c), []).append(s)
    return out


def bandingkan(plan: pd.DataFrame, rem: pd.DataFrame | None = None, tracker: pd.DataFrame | None = None,
               workable: pd.DataFrame | None = None) -> pd.DataFrame:
    """Beda plan vs app per site: ada di remaining SSH? ada di Master Tracker? milestone plan vs SSH Tracker,
    'Workable by KPI' plan vs KPI Status app terbaru. workable = hasil engineering() (kolom Site, KPI Status)."""
    rows = []
    rem_i = rem.drop_duplicates("Site").set_index("Site") if rem is not None and "Site" in rem else None
    trk = set(tracker["Site ID Final"].astype(str)) if tracker is not None else None
    old = dict(zip(tracker["Site ID Old"].astype(str), tracker["Site ID Final"])) if tracker is not None else {}
    wk = workable.drop_duplicates("Site").set_index("Site") if workable is not None else None
    for _, r in plan.iterrows():
        s = r["Site ID XL"]
        cat = []
        di_rem = rem_i is not None and s in rem_i.index
        if rem_i is not None and not di_rem:
            cat.append("tidak ada di remaining SSH")
        di_trk = trk is not None and s in trk
        if trk is not None and not di_trk:
            cust = str(r.get("Customer Site ID", ""))
            jenis = str(r.get("Activities Flow Name", ""))
            cat.append("tidak ada di Master Tracker" + (" (New Site, bukan MOCN — wajar)" if "new" in jenis.lower() else "")
                       + (f"; Customer Site ID {cust} → {old[cust]}" if cust in old else ""))
        ms_plan = str(r.get("ZMG Milestone", ""))
        ms_trk = str(rem_i.at[s, "Milestone"]) if di_rem and "Milestone" in rem_i else ""
        if di_rem and ms_plan and ms_trk and ms_plan.split(".")[0].strip() != ms_trk.split(".")[0].strip():
            from core.ssh_tracker import tahap
            arah = ("plan lebih maju" if tahap(ms_plan) < tahap(ms_trk) else
                    "SSH Tracker lebih maju" if tahap(ms_plan) > tahap(ms_trk) else "tahap setara")
            cat.append(f"milestone beda ({arah}): plan '{ms_plan}' vs SSH Tracker '{ms_trk}'")
        kpi_plan = str(r.get("Workable by KPI", "")).strip()
        kpi_app = str(wk.at[s, "KPI Status"]) if wk is not None and s in wk.index else ""
        if kpi_plan and kpi_app and kpi_plan.upper() != kpi_app.upper():
            cat.append(f"Workable by KPI plan '{kpi_plan}' vs app '{kpi_app}'")
        rows.append({"Urut": r["Urut"], "Site ID XL": s, "Cluster Name": r.get("Cluster Name", ""),
                     "Di remaining SSH": "ya" if di_rem else ("tidak" if rem_i is not None else "?"),
                     "Di Master Tracker": "ya" if di_trk else ("tidak" if trk is not None else "?"),
                     "ZMG Milestone (plan)": ms_plan, "Milestone (SSH Tracker)": ms_trk,
                     "Workable by KPI (plan)": kpi_plan, "KPI Status (app)": kpi_app, "Beda": "; ".join(cat)})
    return pd.DataFrame(rows)


def untuk_plan(plan: pd.DataFrame, workable: pd.DataFrame) -> pd.DataFrame:
    """Sheet 'Untuk Submission Plan': urutan sama dengan plan, siap tempel. workable = hasil engineering()."""
    kol = ["KPI Status H-1", "KPI Status H-2", "KPI Status H-3", "PASS streak", "Stabil", "Failed KPI (value vs threshold)",
           "Priority Class"]
    wk = workable.drop_duplicates("Site").set_index("Site")
    out = plan[["Site ID XL"]].copy()
    for c in kol:
        out[c] = out["Site ID XL"].map(wk[c]) if c in wk else None
    out["Catatan"] = out["Site ID XL"].map(lambda s: "" if s in wk.index else "tidak ada di hasil Workable (bukan remaining SSH?)")
    return out
