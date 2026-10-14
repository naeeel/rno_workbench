#!/usr/bin/env python3
"""tests/run_gates_f8.py — gerbang F8: template PRS by NE (bukan custom view OSS), ZMG_Harian (pagi) + Workable (sore),
ekspor PRS zip-CSV / xlsx per sub-report, Average TA, hygiene mentah sesuai grain tarikan, proyeksi tugas nyata."""
from __future__ import annotations

import contextlib
import io
import os
import re
import shutil
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FX = ROOT / "tests" / "fixtures"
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


@gate("G8.1", "Template terjadwal by NE (BYLEVEL, objek kosong → pilih semua NE), BUKAN custom view OSS; prs_view_groups dihapus")
def g_byne():
    import logging
    from core.prs import scheduled as S
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    bad = []
    t = Path(tempfile.mkdtemp())
    with contextlib.redirect_stdout(io.StringIO()):
        ps = S.tulis_semua(t)
    for p in ps:
        x = p.read_text(encoding="utf-8")
        blok = re.findall(r"<objectViewType.*?</checkedObjects>", x, re.S)
        if "BYVIEW" in x or "sView_OSS" in x or not blok or any('viewType="BYLEVEL"' not in b or "<object " in b for b in blok):
            bad.append(p.name)
    contoh = (S.OUT / "ZMG_Harian_IP69.xml").read_text(encoding="utf-8").replace(
        '<objectViewType viewType="BYLEVEL" viewName="0"/>', '<objectViewType viewType="BYVIEW" viewName="OSS"/>', 1)
    if not any("custom view" in m for m in S.periksa(contoh)):
        bad.append("periksa tidak menolak custom view")
    if (ROOT / "data" / "prs_view_groups.json").exists() or hasattr(S, "view_groups"):
        bad.append("prs_view_groups.json / view_groups masih ada")
    disk = sorted((S.OUT).glob("*.xml"))
    if any("BYVIEW" in f.read_text(encoding="utf-8") for f in disk):
        bad.append("data/prs_templates/terjadwal masih memuat BYVIEW")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", f"{len(ps)} XML dibangkitkan + {len(disk)} di data/prs_templates/terjadwal: semua BYLEVEL tanpa objek "
                    "tetap; periksa menolak custom view OSS; prs_view_groups.json tidak ada") if not bad else ("FAIL", "; ".join(bad[:5]))


@gate("G8.2", "Template harian utama: ZMG_Harian IP69/IP197 (5 sub-report, by NE, Yesterday, system counter) = struktur template asli; Workable sore")
def g_harian():
    import logging
    from core.prs import scheduled as S
    logging.getLogger("prs_xml").setLevel(logging.ERROR)
    bad = []
    for ip in ("69", "197"):
        x = (S.OUT / f"ZMG_Harian_IP{ip}.xml").read_text(encoding="utf-8")
        m = S.periksa_harian(x, ip)
        sh = S._sheets(x)
        if m or [(s["nama"], s["grain"], len(s["sys"])) for s in sh] != [
                ("4G_TA", "DAY", 12), ("4G_ASM", "DAY", 8), ("4G_RSSI", "DAY", 3), ("5G_TA", "DAY", 16), ("5G_RSSI", "HOUR", 1)] \
                or "WEB_YESTERDAY" not in x or "USER_COUNTER" in x:
            bad.append(f"IP{ip}: {m or [(s['nama'], s['grain'], len(s['sys'])) for s in sh]}")
    # struktur yang salah harus terdeteksi
    rusak = (S.OUT / "ZMG_Harian_IP69.xml").read_text(encoding="utf-8").replace('colName="Sector equipment ID"', 'colName="X"', 1)
    if not any("4G_ASM" in m for m in S.periksa_harian(rusak, "69")):
        bad.append("perubahan kolom sub-report tidak terdeteksi")
    t = Path(tempfile.mkdtemp())
    ps = S.tulis_harian(t)
    if sorted(p.name for p in ps) != ["4G_Workable_Daily_IP197.xml", "4G_Workable_Daily_IP69.xml",
                                      "ZMG_Harian_IP197.xml", "ZMG_Harian_IP69.xml"]:
        bad.append(f"tulis_harian: {[p.name for p in ps]}")
    w = (t / "4G_Workable_Daily_IP69.xml").read_text(encoding="utf-8")
    if "L.Cell.Unavail.Dur.Sys" not in w or S.periksa(w):
        bad.append("Workable sore tanpa availability / tidak lolos syarat terjadwal")
    ui = (ROOT / "ui" / "workbench.py").read_text(encoding="utf-8")
    if "SC.tulis_semua() if terpisah else SC.tulis_harian()" not in ui:
        bad.append("tombol Template terjadwal tidak memakai tulis_harian")
    shutil.rmtree(t, ignore_errors=True)
    return ("PASS", "ZMG_Harian IP69 & IP197: 4G_TA DAY 12 · 4G_ASM DAY 8 (CellSEqm) · 4G_RSSI DAY 3 · 5G_TA DAY 16 · 5G_RSSI "
                    "HOUR 1, by NE, Yesterday, tanpa user counter, validate_xml bersih, struktur = 4G_TA/4G_ASM_RSSI/"
                    "5G_RSSI_ZMG asli; tombol 'Template terjadwal' = ZMG_Harian + 4G_Workable_Daily (terpisah lama = opsi)") \
        if not bad else ("FAIL", "; ".join(bad[:4]))


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass
    gates = [g_byne, g_harian]
    for g in gates:
        g()
    w = max(len(d) for _, d, _, _ in R)
    for gid, desc, st, det in R:
        print(f"{gid:6} {st:8} {desc:{w}}  {det}")
    sys.exit(1 if any(st == "FAIL" for _, _, st, _ in R) else 0)


if __name__ == "__main__":
    main()
