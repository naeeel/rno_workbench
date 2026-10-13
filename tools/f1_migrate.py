#!/usr/bin/env python3
"""
tools/f1_migrate.py — F1: pindahkan kode tiga app lama ke paket Workbench.

Aturan F1 (blueprint): HANYA memindah. Isi fungsi tidak diubah; yang diubah
cuma (1) baris import antar-modul supaya menunjuk paket baru, (2) impor tkinter
dikeluarkan dari modul core, (3) lokasi folder state app_gui. Semua perubahan
lain ditolak oleh golden master dan uji paritas di tests/run_gates_f1.py.

Dijalankan ulang kapan saja (idempoten): menimpa hasil sebelumnya.

    python tools/f1_migrate.py <folder_app_lama>
      <folder_app_lama> berisi arsip_kpi_pmows/, ssh_app/, cluster_siteref_toolkit/
"""
from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

# modul lama -> (sumber relatif, tujuan paket, nama baru)
# Salinan ganda: versi ssh_app dipakai (superset; paritas diuji terhadap versi arsip).
MOVES = {
    # arsip_kpi_pmows
    "pmows_ingest": ("ssh_app/pmows_ingest.py", "core.archive", "ingest"),
    "pmows_query": ("arsip_kpi_pmows/pmows_query.py", "core.archive", "query"),
    "reconcile": ("arsip_kpi_pmows/reconcile.py", "core.archive", "reconcile"),
    "ssv_reader": ("arsip_kpi_pmows/ssv_reader.py", "core.archive", "ssv_reader"),
    "ssv_prep": ("arsip_kpi_pmows/ssv_prep.py", "core.archive", "ssv_prep"),
    "excel_report": ("arsip_kpi_pmows/excel_report.py", "core.reports", "excel_report"),
    "flash_report": ("arsip_kpi_pmows/flash_report.py", "core.reports", "flash_report"),
    "monthly_report": ("arsip_kpi_pmows/monthly_report.py", "core.reports", "monthly_report"),
    "build_indicator_catalog": (None, "core", "catalog"),          # sudah dipindah di F0
    "daily_run": ("arsip_kpi_pmows/daily_run.py", "tools", "daily_run"),
    "mcp_server": ("arsip_kpi_pmows/mcp_server.py", "tools", "mcp_server"),
    "build_template_spec": ("arsip_kpi_pmows/build_template_spec.py", "tools", "build_template_spec"),
    "build_addendum_spec": ("arsip_kpi_pmows/build_addendum_spec.py", "tools", "build_addendum_spec"),
    # ssh (ssh_app = superset arsip)
    "ssh_rules": ("ssh_app/ssh_rules.py", "core.ssh", "rules"),
    "ssh_profile": ("ssh_app/ssh_profile.py", "core.ssh", "profile"),
    "ssh_draft": ("ssh_app/ssh_draft.py", "core.ssh", "draft"),
    "ssh_batch": ("ssh_app/ssh_batch.py", "core.ssh", "batch"),
    "band_map": ("ssh_app/band_map.py", "core.ssh", "band_map"),
    "identitas_sel": ("ssh_app/identitas_sel.py", "core.ssh", "identitas_sel"),
    "siteref_tool": ("ssh_app/siteref_tool.py", "core.ssh", "siteref_tool"),
    "tarikan_5g": ("ssh_app/tarikan_5g.py", "core.ssh", "tarikan_5g"),
    "tql_tool": ("ssh_app/tql_tool.py", "core.ssh", "tql_tool"),
    "workable_status": ("ssh_app/workable_status.py", "core.ssh", "workable_status"),
    "workable_v2": ("ssh_app/workable_v2.py", "core.ssh", "workable_v2"),
    "workable_dari_tarikan": ("ssh_app/workable_dari_tarikan.py", "core.ssh", "workable_dari_tarikan"),
    "rekonsiliasi": ("ssh_app/rekonsiliasi.py", "tools", "rekonsiliasi_ssh"),
    # toolkit
    "prs_4g_generator": ("cluster_siteref_toolkit/prs_4g_generator.py", "core.legacy", "prs_4g_generator"),
    "siteref_check": ("cluster_siteref_toolkit/siteref_check.py", "core.legacy", "siteref_check"),
    "tracker_sync": ("cluster_siteref_toolkit/tools/tracker_sync.py", "core.legacy", "tracker_sync"),
    "export_to_parquet": ("cluster_siteref_toolkit/tools/export_to_parquet.py", "tools", "export_to_parquet"),
    "make_sequence_sheet": ("cluster_siteref_toolkit/tools/make_sequence_sheet.py", "tools", "make_sequence_sheet"),
    "merge_2g_pulls": ("cluster_siteref_toolkit/tools/merge_2g_pulls.py", "tools", "merge_2g_pulls"),
    "reference_profiler": ("cluster_siteref_toolkit/tools/reference_profiler.py", "tools", "reference_profiler"),
    "schema_manifest": ("cluster_siteref_toolkit/tools/schema_manifest.py", "tools", "schema_manifest"),
    # UI lama (tkinter) — dibongkar ulang di F2
    "app_kpi_archive": ("arsip_kpi_pmows/app_kpi_archive.py", "ui.legacy", "app_kpi_archive"),
    "chart_view": ("arsip_kpi_pmows/chart_view.py", "ui.legacy", "chart_view"),
    "chart_canvas_fallback": ("arsip_kpi_pmows/chart_canvas_fallback.py", "ui.legacy", "chart_canvas_fallback"),
    "date_picker": ("ssh_app/date_picker.py", "ui.legacy", "date_picker"),
    "app_ssh": ("ssh_app/app_ssh.py", "ui.legacy", "app_ssh"),
    "ui_app": ("cluster_siteref_toolkit/ui_app.py", "ui.legacy", "ui_app"),
    "ui_prototype_v2": ("cluster_siteref_toolkit/tools/ui_prototype_v2.py", "ui.legacy", "ui_prototype_v2"),
}
# Berkas data yang dibaca relatif terhadap modulnya (Path(__file__).parent) —
# ikut dipindah ke sebelah modulnya supaya perilaku tidak berubah. F2 merutekan ke data/.
DATA_NEXT_TO = {
    "core/ssh": ["ssh_app/kpi_mapping_4g.csv", "ssh_app/profil_ssh_4g_EXP.csv"],
    "ui/legacy": ["ssh_app/kpi_mapping_4g.csv", "ssh_app/profil_ssh_4g_EXP.csv",
                  "arsip_kpi_pmows/indicator_catalog.parquet"],
    "tools": ["ssh_app/kpi_mapping_4g.csv", "ssh_app/profil_ssh_4g_EXP.csv"],
}
TK_RE = re.compile(r"^\s*(import tkinter\b|from tkinter\b)")


def target(name: str, dest_pkg: str) -> tuple[str, str] | None:
    """(paket, nama) untuk modul lama `name`, sadar konteks: `theme` di UI tetap
    versi Tk lengkap, di core versi tanpa tkinter."""
    if name == "theme":
        return ("ui.legacy", "theme") if dest_pkg.startswith("ui") else ("core", "theme")
    if name in MOVES:
        _, pkg, new = MOVES[name]
        return pkg, new
    return None


def rewrite_imports(src: str, dest_pkg: str) -> tuple[str, list[str]]:
    log = []

    def imp(m):
        ind, mod, alias = m.group(1), m.group(2), m.group(3)
        t = target(mod, dest_pkg)
        if not t:
            return m.group(0)
        pkg, new = t
        line = f"{ind}from {pkg} import {new} as {alias or mod}"
        log.append(f"{m.group(0).strip()}  ->  {line.strip()}")
        return line

    def frm(m):
        ind, mod, rest = m.group(1), m.group(2), m.group(3)
        t = target(mod, dest_pkg)
        if not t:
            return m.group(0)
        pkg, new = t
        line = f"{ind}from {pkg}.{new} import {rest}"
        log.append(f"{m.group(0).strip()}  ->  {line.strip()}")
        return line

    src = re.sub(r"^([ \t]*)import ([A-Za-z_][A-Za-z0-9_]*)(?: as ([A-Za-z_][A-Za-z0-9_]*))?[ \t]*$",
                 imp, src, flags=re.M)
    src = re.sub(r"^([ \t]*)from ([A-Za-z_][A-Za-z0-9_]*) import (.+)$", frm, src, flags=re.M)
    return src, log


def write(rel: str, text: str):
    p = ROOT / rel
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding="utf-8")


def ensure_pkgs():
    for d in ["core/archive", "core/ssh", "core/reports", "core/legacy", "ui/legacy", "tools"]:
        (ROOT / d).mkdir(parents=True, exist_ok=True)
        init = ROOT / d / "__init__.py"
        if not init.exists():
            init.write_text("", encoding="utf-8")


def split_theme(old: Path):
    """core/theme.py = warna, font, excel_styles (tanpa tkinter);
    ui/legacy/theme.py = semua itu + apply(root)."""
    src = old.read_text(encoding="utf-8")
    i = src.index("def apply(")
    core = TK_RE.sub("", src[:i])
    core = re.sub(r"^\s*(import tkinter as tk|from tkinter import ttk)\s*$", "", core, flags=re.M)
    hdr = ("# [F1] core/theme.py — dipindah dari ssh_app/theme.py (identik dengan versi arsip),\n"
           "# bagian tanpa tkinter. apply(root) ada di ui/legacy/theme.py.\n")
    write("core/theme.py", hdr + core)
    ui = ("from core.theme import *  # noqa: F401,F403\n"
          "from core.theme import excel_styles  # noqa: F401\n"
          "import tkinter as tk\nfrom tkinter import ttk\n\n\n" + src[i:])
    write("ui/legacy/theme.py", ui)


def split_engine(app_gui: Path):
    """app_gui.py v19.2: baris sebelum `class Win11Button` = mesin (core, tanpa tkinter),
    sisanya = GUI (ui/legacy/app_gui.py) yang mengimpor semua nama mesin."""
    lines = app_gui.read_text(encoding="utf-8").splitlines(keepends=True)
    cut = next(i for i, l in enumerate(lines) if l.startswith("class Win11Button"))
    eng = "".join(lines[:cut])
    eng = re.sub(r"^import tkinter as tk\nfrom tkinter import ttk, filedialog, messagebox\n",
                 "# [F1] impor tkinter dipindah ke ui/legacy/app_gui.py\n", eng, flags=re.M)
    # Folder state (settings, storage, logs) tidak lagi di sebelah file .py ini:
    old_base = ("def get_app_base_dir():\n"
                "    if getattr(sys, 'frozen', False):\n"
                "        return os.path.dirname(sys.executable)\n"
                "    return os.path.dirname(os.path.abspath(__file__))\n")
    new_base = ("def get_app_base_dir():\n"
                "    # [F1] state app_gui dipisah dari kode: RNO_WORKBENCH_STATE atau <repo>/state/app_gui\n"
                "    if getattr(sys, 'frozen', False):\n"
                "        return os.path.dirname(sys.executable)\n"
                "    env = os.environ.get('RNO_WORKBENCH_STATE')\n"
                "    if env:\n"
                "        return env\n"
                "    return os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(\n"
                "        os.path.abspath(__file__)))), 'state', 'app_gui')\n")
    assert old_base in eng, "get_app_base_dir berubah bentuk — periksa manual"
    eng = eng.replace(old_base, new_base)
    hdr = ('# [F1] core/legacy/engine_v19.py — mesin app_gui.py v19.2 (cluster_siteref_toolkit),\n'
           '# dipindah apa adanya tanpa GUI. Dijaga golden master tests/golden_f1.\n')
    write("core/legacy/engine_v19.py", hdr + eng)
    gui = ("# [F1] ui/legacy/app_gui.py — bagian GUI app_gui.py v19.2. Semua nama mesin\n"
           "# (termasuk yang berawalan _) diambil dari core.legacy.engine_v19.\n"
           "import tkinter as tk\nfrom tkinter import ttk, filedialog, messagebox\n"
           "from core.legacy import engine_v19 as _engine\n"
           "globals().update({k: v for k, v in vars(_engine).items() if not k.startswith('__')})\n\n"
           + "".join(lines[cut:]))
    write("ui/legacy/app_gui.py", gui)
    return cut


def main(src_root: Path):
    ensure_pkgs()
    report = []
    split_theme(src_root / "ssh_app/theme.py")
    cut = split_engine(src_root / "cluster_siteref_toolkit/engine/app_gui.py")
    report.append(f"engine_v19: baris 1–{cut} (mesin) | GUI baris {cut + 1}–akhir")
    for old, (rel, pkg, new) in MOVES.items():
        if rel is None:
            continue
        text = (src_root / rel).read_text(encoding="utf-8")
        text, log = rewrite_imports(text, pkg)
        if pkg.startswith("core") and any(TK_RE.match(l) for l in text.splitlines()):
            raise SystemExit(f"{rel}: modul core masih mengimpor tkinter")
        dest = pkg.replace(".", "/") + f"/{new}.py"
        write(dest, f"# [F1] dipindah dari {rel}; hanya baris import yang diubah\n" + text)
        report.append(f"{rel:52} -> {dest}" + (f"  ({len(log)} import ditulis ulang)" if log else ""))
    for d, files in DATA_NEXT_TO.items():
        for f in files:
            shutil.copy(src_root / f, ROOT / d / Path(f).name)
    (ROOT / "state").mkdir(exist_ok=True)
    (ROOT / "tests" / "F1_MIGRATION.txt").write_text("\n".join(report) + "\n", encoding="utf-8")
    print("\n".join(report))


if __name__ == "__main__":
    main(Path(sys.argv[1] if len(sys.argv) > 1 else "."))
