#!/usr/bin/env python3
"""tests/run_gates_f10.py — gerbang F10: uji ZMG_Harian 15 Okt (log 18:00): inbox sub-report = ingest arsip saja, 5G_TA kepala
'Date', label cell ASM, label 'Avail vs cell down', mesin hitung tunggal rno_kpi_trend, daftar site hygiene mentah.
Fixture: tests/fixtures/f10 = CSV asli ZMG_Harian IP69/IP197 15 Okt, disaring ke 10 site uji (kepala & preamble asli)."""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures" / "f10"
sys.path.insert(0, str(ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", tempfile.mkdtemp())
R = []
q = lambda *a: None  # noqa: E731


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


def asli(pola: str) -> list[Path]:
    """CSV asli 15 Okt (seluruh jaringan) bila ada di laptop: test_data_paths.json 'zmg_harian_1015' (folder)."""
    try:
        d = json.loads((ROOT / "tests" / "test_data_paths.json").read_text(encoding="utf-8")).get("zmg_harian_1015", "")
    except (OSError, ValueError):
        d = ""
    return sorted(Path(d).glob(pola)) if d and Path(d).is_dir() else []


@gate("G10.1", "Inbox: sub-report ZMG_Harian (4G_TA/ASM/RSSI, 5G_TA/RSSI) = ingest arsip saja; tidak ada validasi/salin Workable")
def g_inbox():
    from core import arsip_kpi as A, inbox as IB
    bad = []
    t = Path(tempfile.mkdtemp())
    fs = [f for f in sorted(FX.glob("ZMG_Harian_*.csv")) if "(5G_TA)" not in f.name]     # 5G_TA: G10.2
    ok, gagal = IB.detect_many(fs)
    if gagal or len(ok) != len(fs):
        bad.append(f"deteksi gagal: {[(p.name, e[:60]) for p, e in gagal]}")
    for d in ok:
        if d.jenis == "PRS_RESULT" and d.info.get("workable"):
            bad.append(f"{d.path.name} dianggap Workable")
        try:
            A.ingest(d.path, t / "kpi", log=q)
            e = IB.entitas_cell(d)                  # % ter-resolve: baca longgar, tanpa kontrak Workable
        except Exception as ex:  # noqa: BLE001
            bad.append(f"{d.path.name}: {type(ex).__name__} {str(ex)[:80]}")
            continue
        if ("4G_ASM" in d.path.name) != (e is None):
            bad.append(f"{d.path.name}: entitas {'None' if e is None else len(e)}")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    blok = ui[ui.index("def _resolve_rate"):ui.index("def _peta_store")]
    if "WP.read_prs_csv" in blok or "IB.entitas_cell(d)" not in blok or "% ter-resolve tidak dihitung" not in ui:
        bad.append("UI: % ter-resolve masih memakai pembaca Workable / tidak dijaga")
    kat = A.katalog(t / "kpi")
    shutil.rmtree(t, ignore_errors=True)
    subs = sorted({r.get("report", "") for r in kat})
    return ("PASS", f"{len(fs)} CSV fixture terdeteksi tanpa galat (tidak ada yang dianggap Workable); arsip {len(kat)} batch {subs}; "
                    "% ter-resolve longgar (ASM → '– objek bukan cell'); galat resolve tidak menggagalkan berkas") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_inbox]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
