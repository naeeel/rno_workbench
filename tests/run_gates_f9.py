#!/usr/bin/env python3
"""tests/run_gates_f9.py — gerbang F9: Workable cell down (semua counter 0 & PRB.DL.Avail = 0) = HOLD (Avail) bukan NO DATA,
Avail dari CSV 4G_Workable_Daily (L.Cell.Unavail.Dur.Sys), sheet Source memuat rentang CSV & tanggal dinilai."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
F9 = ROOT / "tests" / "fixtures" / "f9"
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R = []
q = lambda *a: None  # noqa: E731
TGL = "2026-10-13"
ACUAN = F9 / "Workable_Remaining_SSH_2026-10-13_PRS_fixCellDown.xlsx"


def gate(gid, desc):
    def deco(fn):
        def run():
            t0 = time.monotonic()
            try:
                st, det = fn()
            except Exception as e:  # noqa: BLE001
                import traceback
                st, det = "FAIL", f"{type(e).__name__}: {e} @ {traceback.extract_tb(e.__traceback__)[-1].lineno}"
            R.append((gid, desc, st, f"{det} ({time.monotonic() - t0:.1f}s)"))
        return run
    return deco


def workable(csv_files, pengecualian=None, n_av=3):
    """Alur tab Workable (sumber PRS, remaining SSH): CSV → cell down → run_remaining → riwayat → TDD → label engineering."""
    import pandas as pd
    from core import ssh_tracker as ST, workable_daily as WD, workable_prs as WP
    semua = WP.baca(csv_files, None, log=q)
    t1 = pd.Timestamp(TGL)
    h1 = semua[semua["date"] == t1]
    jendela = semua[(semua["date"] > t1 - pd.Timedelta(days=n_av)) & (semua["date"] <= t1)]
    kecuali = WP.pengecualian_band() if pengecualian is None else pengecualian
    cd = WP.ringkas_cell_down(h1, jendela, TGL, kecuali)
    cd["pengecualian"] = kecuali
    av = WP.avail_long(semua)
    snap = pd.read_parquet(F9 / "tracker_2026-10-14_subset.parquet")
    ssh, _ = ST.read(F9 / "remaining_SSH_14oct_update2.xlsx")
    with WD.aturan(per_band=True, profil="reviewer", avail=True, hari=n_av):
        pb = WP.per_band(h1, log=q)
        h, pb2, _ = WD.run_remaining(Path(tempfile.mkdtemp()) / "k", ssh, TGL, snap, log=q, per_band=pb,
                                     avail=av if len(av) else None, cell_down=cd)
        amb = WD.load_ambang(avail=False)

        def status_hari(d):
            with WD.aturan(avail=False):
                dd = semua[semua["date"] == pd.Timestamp(d)]
                if dd.empty:
                    return None
                return WD.nilai_site(WP.per_band(dd[dd["site"].isin(set(h["Site"]))], log=q), amb) \
                    .set_index("Site")["Status"].astype(str).to_dict()
        h = WD.riwayat_status(h, TGL, status_hari)
        h = WP.tdd_sensitif(h1, h, avail=av if len(av) else None, tanggal=TGL)
    return WD.engineering(h).set_index("Site"), cd, h


@gate("G9.1", "Cell down (Integrity terisi, semua counter 0, PRB.DL.Avail 0) → HOLD (Avail), bukan NO DATA; = acuan fixCellDown 13 Okt")
def g_cell_down():
    import pandas as pd
    from core import workable_daily as WD, workable_prs as WP
    bad = []
    fs = sorted(F9.glob("4G_Workable_Daily_IP*.csv"))
    e, cd, h = workable(fs, pengecualian={})
    ref = pd.read_excel(ACUAN, sheet_name="Priority").set_index("Site")
    pasang = [("KPI Status", "KPI Status"), ("Priority Class", "Priority Class"), ("Avail", "Avail"),
              ("Cell down H-1", "Cell down H-1 (PRB.Avail=0, semua counter 0)"), ("Cell down hari", "Cell down hari (11–13 Okt)"),
              ("KPI Status band aktif", "KPI Status band aktif"), ("SE HB TDD-sensitive", "SE HB TDD-sensitive"),
              ("PASS streak", "PASS streak"), ("KPI Status H-1", "KPI Status H-1"), ("Status (spesifikasi 8 Okt)",
                                                                                    "Status (spesifikasi 8 Okt)")]
    teks = lambda s: s.astype(object).where(s.notna(), "").astype(str).str.replace(r"\.0$", "", regex=True)  # noqa: E731
    if set(e.index) != set(ref.index):
        bad.append(f"site beda: {sorted(set(e.index) ^ set(ref.index))[:5]}")
    for a, b in pasang:
        x, y = teks(e[a].reindex(ref.index)), teks(ref[b])
        if (x != y).any():
            bad.append(f"{a}: {int((x != y).sum())} site beda (mis. {list(x[x != y].index[:3])})")
    # Failed KPI: acuan menghitung selisih dari SE yang sudah dibulatkan (KWG-2080 22,5% vs 22,4% app) → banding tanpa angka %
    norm = lambda s: teks(s).str.replace(r"below [\d.]+%", "below ?", regex=True)  # noqa: E731
    fk = norm(e["Failed KPI (value vs threshold)"].reindex(ref.index)) != norm(ref["Failed KPI (value vs threshold)"])
    if fk.any():
        bad.append(f"Failed KPI: {list(fk[fk].index[:3])}")
    mk = teks(e["Missing KPI"].reindex(ref.index)) != teks(ref["Missing KPI"])
    if mk.any() or e.at["JAW-JB-KWG-0065", "Catatan"] != "tidak ada di CSV PRS — cek objek NE" \
            or e.at["JAW-JB-KWG-0065", "KPI Status"] != "NO DATA" or e["Catatan"].notna().sum() != 1:
        bad.append(f"NO DATA KWG-0065 / Missing KPI: {list(mk[mk].index[:4])}")
    n_hold = int((e["KPI Status"] == "HOLD (Avail)").sum())
    n_nd = int((e["KPI Status"] == "NO DATA").sum())
    rc = pd.read_excel(ACUAN, sheet_name="Cell down")
    sh = cd["sheet"][cd["sheet"]["Site"].isin(set(e.index))]
    kunci = ["Site", "Band", "Cell Name", "Tanggal semua counter = 0", "Jumlah hari (dari 3)"]
    a_ = set(map(tuple, sh[kunci].astype(str).values))
    b_ = set(map(tuple, rc[kunci].astype(str).values))
    if a_ != b_:
        bad.append(f"sheet Cell down: {len(a_)} vs {len(b_)} baris")
    # pengecualian band: TGR-0090 L2300 (satu-satunya band mati) → tidak HOLD, band tidak dinilai
    e2, cd2, _ = workable(fs, pengecualian={("JAW-BT-TGR-0090", "L2300"): "uji"})
    if e2.at["JAW-BT-TGR-0090", "KPI Status"] == "HOLD (Avail)" or "JAW-BT-TGR-0090" in cd2["site"] \
            or "L2300" in str(e2.at["JAW-BT-TGR-0090", "Band"]):
        bad.append(f"pengecualian band: {e2.at['JAW-BT-TGR-0090', 'KPI Status']} {e2.at['JAW-BT-TGR-0090', 'Band']}")
    if WP.pengecualian_band() != {}:
        bad.append("data/workable_band_pengecualian.csv harus kosong secara default")
    pc = e["Priority Class"].value_counts().to_dict()
    return ("PASS", f"CSV 11–13 Okt IP69+IP197: {n_hold} site HOLD (Avail) (cell down H-1), {n_nd} NO DATA (KWG-0065 'tidak ada "
                    f"di CSV PRS — cek objek NE'); per site = acuan (KPI Status, Priority, Avail, Cell down H-1/hari, band aktif, "
                    f"TDD-sensitive, PASS streak); sheet Cell down {len(a_)} cell = acuan; Priority {pc}; pengecualian band "
                    "TGR-0090 L2300 → tidak HOLD") if not bad and (n_hold, n_nd) == (14, 1) else \
        ("FAIL", "; ".join(bad[:4]) or f"HOLD (Avail) {n_hold}, NO DATA {n_nd}")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_cell_down]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
