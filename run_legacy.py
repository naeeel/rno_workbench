#!/usr/bin/env python3
"""Jalankan app lama dari struktur Workbench (masa transisi sampai F2).

    python run_legacy.py toolkit   # Cluster Siteref Processor (app_gui v19.2)
    python run_legacy.py ssh       # SSH Report
    python run_legacy.py arsip     # Arsip KPI PMOWS
    python run_legacy.py prs       # Template PRS (XML)

State app_gui (settings, storage, logs) ada di state/app_gui, atau di folder
yang ditunjuk RNO_WORKBENCH_STATE. Salin isi folder lama ke sana kalau ingin
meneruskan pengaturan dan Data Library yang sudah ada.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
APPS = {
    "toolkit": ("ui.legacy.app_gui", "main"),
    "ssh": ("ui.legacy.app_ssh", "main"),
    "arsip": ("ui.legacy.app_kpi_archive", "main"),
    "prs": ("ui.prs_xml_tab", "main"),
}
if len(sys.argv) < 2 or sys.argv[1] not in APPS:
    sys.exit(__doc__)
mod, fn = APPS[sys.argv[1]]
import importlib  # noqa: E402
getattr(importlib.import_module(mod), fn)()
