#!/usr/bin/env python3
"""tests/ui_latency.py — ukur berapa lama event loop Tk terblokir per aksi (heartbeat 20 ms).
Siteref sintetis ~1 juta cell (ukuran W36 nasional) + Master Tracker nyata bila ada di RNO_TEST_DATA.
Cetak 'aksi|ms' per baris; dipakai gerbang G2.10. Butuh layar (xvfb-run di Linux)."""
import os
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
st = tempfile.mkdtemp()
os.environ["RNO_WORKBENCH_STATE"] = st
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from core import siteref_model as SM  # noqa: E402

n = int(os.environ.get("RNO_LAT_CELLS", "980000"))
c = pd.DataFrame({k: None for k in SM.CELL_COLS}, index=range(n))
c["cell"] = [f"JK4G18_MC{i:07d}E_{i % 3 + 1}" for i in range(n)]
c["tower"] = [f"JAW-JB-KWG-{i // 12:05d}" for i in range(n)]
c["tech"], c["band"], c["operator"], c["src"] = "4G", "L1800", "XL", "W36 › x"
c["sector"] = np.arange(n) % 3 + 1
c["cluster"] = [f"H_32.15_CL{(i // 5000) % 20:02d}_Karawang" for i in range(n)]
c = c.astype({k: "string" for k in c.columns if k != "sector"})
SM.save(c, c.drop_duplicates("tower")[["tower", "cluster"]].assign(cluster_src="W36"), Path(st) / "siteref")

import ui.workbench as W  # noqa: E402
t0 = time.time()
app = W.Workbench()
app.update()
sys.__stdout__.write(f"jendela tampil|{(time.time() - t0) * 1000:.0f}\n")
gaps, last = [], [time.perf_counter()]


def hb():
    now = time.perf_counter()
    gaps.append(now - last[0])
    last[0] = now
    app.after(20, hb)


def pump(t):
    e = time.time() + t
    while time.time() < e:
        app.update()
        time.sleep(0.005)


def wait(name):
    pump(0.3)
    s = time.time()
    while app.busy.get(name) and time.time() - s < 600:
        pump(0.1)
    pump(0.3)


def measure(name, fn, job=None):
    pump(0.3)
    gaps.clear()
    last[0] = time.perf_counter()
    fn()
    wait(job) if job else pump(0.5)
    sys.__stdout__.write(f"{name}|{max(gaps) * 1000:.0f}\n")


app.after(20, hb)
measure("muat siteref di latar", lambda: None, "muat siteref")
sys.path.insert(0, str(ROOT / "tests"))
import _testdata as TD  # noqa: E402  — test_data_paths.json → RNO_TEST_DATA
trk = TD.cari("master_tracker")
if trk:
    measure("muat Tracker", lambda: app._tracker_load(trk), "tracker")
    measure("saring cluster Tracker", lambda: app.trk_q.set("Karawang"))
    measure("worklist SSH", app._ssh_worklist, "worklist")
measure("QC siteref", app._siteref_qc, "qc")
measure("ganti 8 tab", lambda: [app.bar.select(k) for k in app.frames])
app.tarik_txt.insert("1.0", "H_32.15_CL01_Karawang")
measure("TQL satu cluster", app._tql, "tql")
app.destroy()
