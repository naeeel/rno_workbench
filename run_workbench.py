#!/usr/bin/env python3
"""Jalankan RNO Workbench (jendela tunggal, 8 tab).

    python run_workbench.py

Cek dependensi dulu; kalau ada yang kurang, tampilkan perintah pip yang tepat (tidak memasang sendiri).
State (arsip, siteref, draf, tinjauan) di folder state/ atau RNO_WORKBENCH_STATE.
"""
import importlib.util
import sys
from pathlib import Path

PERLU = {"pandas": "pandas", "numpy": "numpy", "pyarrow": "pyarrow", "duckdb": "duckdb", "openpyxl": "openpyxl",
         "xlsxwriter": "xlsxwriter", "python_calamine": "python-calamine", "tkinter": None}

if sys.version_info < (3, 11):
    sys.exit(f"Butuh Python 3.11+ (sekarang {sys.version.split()[0]})")
kurang = [m for m in PERLU if importlib.util.find_spec(m) is None]
if kurang:
    pip = [PERLU[m] for m in kurang if PERLU[m]]
    msg = "Modul belum ada: " + ", ".join(kurang)
    if pip:
        msg += f"\n  python -m pip install {' '.join(pip)}\n  (atau: python -m pip install -r requirements.txt)"
    if "tkinter" in kurang:
        msg += "\n  tkinter: pasang ulang Python dari python.org dengan opsi 'tcl/tk and IDLE'"
    sys.exit(msg)

sys.path.insert(0, str(Path(__file__).resolve().parent))
from ui.workbench import main  # noqa: E402

if __name__ == "__main__":
    main()
