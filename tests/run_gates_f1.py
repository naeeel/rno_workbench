#!/usr/bin/env python3
"""
tests/run_gates_f1.py — gerbang F1: "golden master identik + reconcile SSH dan KPI lolos".

    python tests/run_gates_f1.py --md     # tulis juga tests/GATE_F1.md
"""
from __future__ import annotations

import io
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))
os.environ.setdefault("RNO_WORKBENCH_STATE", str(ROOT / "tests" / "_state"))
R: list[tuple[str, str, str, str]] = []


def add(gid, desc, status, detail, t0):
    R.append((gid, desc, status, f"{detail} ({time.monotonic() - t0:.1f}s)"))


def g_golden():
    t0 = time.monotonic()
    gdir = ROOT / "tests" / "golden_f1"
    r = subprocess.run([sys.executable, "-W", "ignore", "golden_master.py", "verify", "--all"],
                       cwd=gdir, capture_output=True, text=True, env={**os.environ})
    out = r.stdout + r.stderr
    passed = sum(1 for l in out.splitlines() if l.strip().startswith("PASS —"))
    ok = "SEMUA PASS" in out
    add("G1.1", "golden master identik (mesin app_gui dipindah ke core/legacy/engine_v19)",
        "PASS" if ok else "FAIL", f"{passed} case PASS" if ok else out[-500:], t0)


def g_parity():
    import shutil
    import parity_f1
    t0 = time.monotonic()
    res, tmp = parity_f1.main()
    shutil.rmtree(tmp, ignore_errors=True)
    ids = {"P1": "G1.2", "P2": "G1.3", "P3": "G1.4"}
    for pid, desc, st, det in res:
        add(ids[pid], desc, st, det, t0)


def g_ssh_reconcile():
    t0 = time.monotonic()
    add("G1.5", "rekonsiliasi SSH workable_v2 vs Workable_Status_V2.xlsx", "PENDING",
        "butuh Workable_Status_V2.xlsx (sheet Site List/4GD/4GBH/5GD/5GBH); "
        "tools/rekonsiliasi_ssh.py sudah dipindah", t0)


def g_imports():
    t0 = time.monotonic()
    code = ("import sys,os,importlib; sys.modules['tkinter']=None; sys.path.insert(0,%r)\n"
            "n=0\nfor r,_,fs in os.walk(%r):\n"
            "  for f in fs:\n"
            "    if f.endswith('.py'):\n"
            "      m=os.path.relpath(os.path.join(r,f),%r)[:-3].replace(os.sep,'.').replace('.__init__','')\n"
            "      importlib.import_module(m); n+=1\n"
            "print(n)") % (str(ROOT), str(ROOT / "core"), str(ROOT))
    r = subprocess.run([sys.executable, "-W", "ignore", "-c", code], capture_output=True, text=True,
                       env={**os.environ})
    ok = r.returncode == 0
    add("G1.6", "semua modul core terimpor tanpa tkinter", "PASS" if ok else "FAIL",
        f"{r.stdout.strip()} modul" if ok else r.stderr[-400:], t0)


def g_ui():
    t0 = time.monotonic()
    if not (os.environ.get("DISPLAY") or sys.platform == "win32"):   # Windows tidak punya DISPLAY
        add("G1.7", "tiga jendela app lama terbuka dari ui/legacy", "PENDING",
            "tidak ada display (jalankan dengan xvfb-run atau di Windows)", t0)
        return
    code = ("import sys; sys.path.insert(0,%r)\nimport tkinter as tk\nok=[]\n"
            "for m in ('ui.legacy.app_gui','ui.legacy.app_ssh','ui.legacy.app_kpi_archive'):\n"
            "  mod=__import__(m,fromlist=['App']); w=mod.App(); w.update(); ok.append(w.title()); w.destroy()\n"
            "print('|'.join(ok))") % str(ROOT)
    r = subprocess.run([sys.executable, "-W", "ignore", "-c", code], capture_output=True, text=True,
                       env={**os.environ})
    ok = r.returncode == 0 and r.stdout.count("|") == 2
    add("G1.7", "tiga jendela app lama terbuka dari ui/legacy", "PASS" if ok else "FAIL",
        r.stdout.strip() if ok else r.stderr[-400:], t0)


def main():
    for g in (g_golden, g_parity, g_ssh_reconcile, g_imports, g_ui):
        g()
    w = max(len(d) for _, d, _, _ in R)
    md = io.StringIO()
    for gid, d, st, det in R:
        print(f"{gid}  {st:8} {d:<{w}}  {det}")
        md.write(f"| {gid} | {d} | **{st}** | {det} |\n")
    if "--md" in sys.argv:
        (ROOT / "tests" / "GATE_F1.md").write_text(
            "# Gerbang F1\n\n| ID | Gerbang | Status | Detail |\n|---|---|---|---|\n" + md.getvalue(),
            encoding="utf-8")
    return 1 if any(st == "FAIL" for *_, st, _ in [(a, b, c, d) for a, b, c, d in R]) else 0


if __name__ == "__main__":
    sys.exit(main())
