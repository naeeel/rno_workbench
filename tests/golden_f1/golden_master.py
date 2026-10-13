#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
golden_master.py — Characterization harness (Langkah 0) untuk app_gui.py v19.2

Tujuan: membekukan perilaku app SEBELUM refactor, supaya setiap langkah
refactor bisa dibuktikan tidak mengubah output. Bukan unit test — ini
"characterization test": kita tidak menilai output benar atau salah, kita
hanya mengunci bahwa output SESUDAH = output SEBELUM.

Harness ini headless. run_processing() menerima queue.Queue biasa (stdlib),
bukan objek Tkinter, jadi tidak perlu display dan tidak perlu refactor apa pun
untuk menjalankannya.

Cara pakai
----------
    py golden_master.py init                    # bikin golden_cases.json kosong
    py golden_master.py list
    py golden_master.py capture --case cl02_nosplit
    py golden_master.py capture --all
    py golden_master.py verify  --case cl02_nosplit
    py golden_master.py verify  --all

Alur kerja refactor:
    1. capture --all           (di kode ASLI, sekali saja)
    2. refactor satu langkah
    3. verify --all            → harus PASS
    4. commit; ulangi dari 2

PRASYARAT (wajib, kalau tidak semua xlsx akan selalu terlihat berubah):
    Di app_gui.py, fungsi _write_excel(), tepat setelah baris
        wb = xlsxwriter.Workbook(out_path, {'constant_memory': False})
    tambahkan:
        wb.set_properties({'created': datetime(2000, 1, 1)})

    Alasan: xlsxwriter menulis dcterms:created/modified ke docProps/core.xml
    dengan jam sekarang, sehingga dua file berisi data identik punya md5
    berbeda. Ini satu-satunya sumber nondeterminisme di output xlsx
    (mtime entri zip sudah dipaku xlsxwriter ke 1980-01-31).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import queue
import re
import shutil
import sys
import tempfile
import traceback
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
CASES_PATH = HERE / "golden_cases.json"
GOLDEN_DIR = HERE / "golden"

# Jam beku. Semua datetime.now() di app_gui dikunci ke nilai ini selama run,
# karena run_date masuk ke nama file di logs/ (completeness_report_{run_date}.xlsx,
# unmatched_moentity_{run_date}.xlsx, process_log_{run_date}.txt) dan dipakai
# sebagai fallback rentang tanggal saat kolom Time kosong.
FROZEN_NOW = datetime(2000, 1, 1, 12, 0, 0)


# =============================================================================
# IMPORT app_gui
# =============================================================================

def load_app_module(app_path: Path):
    """Import app_gui.py sebagai modul tanpa menjalankan GUI."""
    import importlib.util

    if not app_path.is_file():
        die(f"app_gui.py tidak ditemukan di: {app_path}")

    sys.path.insert(0, str(app_path.parent))
    spec = importlib.util.spec_from_file_location("app_gui_under_test", app_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)   # aman: main() hanya jalan di __main__
    return mod


def freeze_clock(mod) -> None:
    """Kunci datetime.now()/today() di dalam modul app_gui."""

    class _Frozen(datetime):
        @classmethod
        def now(cls, tz=None):
            return FROZEN_NOW

        @classmethod
        def today(cls):
            return FROZEN_NOW

        @classmethod
        def utcnow(cls):
            return FROZEN_NOW

    mod.datetime = _Frozen
    # [F1] Sesudah pemindahan, modul yang diuji bisa berupa adaptor yang
    # meneruskan nama dari modul mesin (core.legacy.engine_v19). Fungsi mesin
    # membaca `datetime` dari global modulnya sendiri, jadi jam juga dibekukan di sana.
    engine = getattr(mod, "_engine", None)
    if engine is not None:
        engine.datetime = _Frozen


# =============================================================================
# PEREKAM PESAN QUEUE
# =============================================================================

class RecordingQueue(queue.Queue):
    """Queue.Queue yang mencatat setiap put(). Kontrak pesan ke UI adalah
    bagian dari perilaku yang kita bekukan, bukan hanya file output."""

    def __init__(self):
        super().__init__()
        self.messages: list[dict] = []

    def put(self, item, *a, **kw):
        if isinstance(item, dict):
            self.messages.append(dict(item))
        super().put(item, *a, **kw)


# =============================================================================
# NORMALISASI
# =============================================================================

# Pola yang HARUS dibuang sebelum dibandingkan, karena berubah tiap run
# tanpa ada perubahan perilaku.
_NOISE = [
    (re.compile(r"\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}"), "<TIMESTAMP>"),
    (re.compile(r"\b\d+\.\d+\s*(detik|second|sec|s)\b", re.I), "<ELAPSED>"),
    (re.compile(r"\bdalam\s+\d+[.,]?\d*\s*(menit|detik)\b", re.I), "<ELAPSED>"),
    # C:\... / D:/... — segmen folder boleh berspasi ("D:\KERJA\testing app\..."); segmen terakhir tidak
    (re.compile(r"[A-Za-z]:[\\/](?:[^\\/\n'\"]*[\\/])*[^\s'\"\\/]*"), "<ABSPATH>"),
    (re.compile(r"/(?:home|mnt|tmp|Users)/[^\s'\"]+"), "<ABSPATH>"),
]


def scrub(text: str) -> str:
    if not isinstance(text, str):
        return text
    for pat, rep in _NOISE:
        text = pat.sub(rep, text)
    return text


_VOLATILE_KEYS = {"elapsed", "elapsed_s", "duration", "durasi", "took"}


def _norm_value(v, key=None):
    """Normalisasi rekursif. Kunci durasi (elapsed, dst.) selalu diganti
    <ELAPSED>: nilainya berubah tiap run meski perilaku identik, jadi tanpa
    ini verify pada kode yang TIDAK diubah pun gagal."""
    if key in _VOLATILE_KEYS:
        return "<ELAPSED>"
    if isinstance(v, dict):
        return {k: _norm_value(x, k) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [_norm_value(x) for x in v]
    if isinstance(v, str):
        # teks galat jaringan bergantung lingkungan (proxy/firewall), bukan perilaku app
        v = re.sub(r"(Gagal mengambil ZMG Tracker sheet) \(.*?\) —", r"\1 (<GALAT_JARINGAN>) —", v)
        return scrub(v)
    if isinstance(v, float):
        return round(v, 4)
    return v


def normalize_messages(messages: list[dict]) -> list[dict]:
    """Bersihkan noise dari pesan queue, pertahankan urutan dan tipe.
    'pct' progress dibiarkan: perubahan pct = perubahan perilaku."""
    return [_norm_value(m) for m in messages]


# =============================================================================
# FINGERPRINT OUTPUT
# =============================================================================

_TEKS = {".txt", ".json", ".csv", ".log", ".tql", ".xml"}


def md5_file(p: Path) -> str:
    """md5 isi. Berkas teks: CRLF→LF dulu — app menulis mode teks, jadi di Windows tiap baris berakhiran CRLF
    sedangkan baseline direkam di Linux (LF). Keluaran app sendiri tidak diubah."""
    if p.suffix.lower() in _TEKS:
        return hashlib.md5(p.read_bytes().replace(b"\r\n", b"\n")).hexdigest()
    h = hashlib.md5()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


OFFLINE_URL = "http://127.0.0.1:9/rno-offline"


def go_offline(mod) -> None:
    """Matikan pengambilan ZMG Tracker (Google Sheet) saat uji: baseline direkam tanpa jaringan (HTTP 403),
    jadi run yang berhasil mengambil sheet akan selalu terlihat berubah. Port 9 lokal ditolak seketika →
    pesan 'Gagal mengambil ZMG Tracker sheet (<GALAT_JARINGAN>)' yang sama dengan baseline.
    Nonaktif bila RNO_OFFLINE=0 atau flag --online."""
    for m in (mod, getattr(mod, "_engine", None)):
        if m is not None and hasattr(m, "ZMG_TRACKER_CSV_URL"):
            m.ZMG_TRACKER_CSV_URL = OFFLINE_URL


def xlsx_content_hash(p: Path) -> str | None:
    """Hash isi sel saja, mengabaikan metadata workbook.

    Dipakai sebagai fallback diagnostik ketika md5 mentah berbeda: kalau
    content-hash SAMA tapi md5 beda, berarti yang berubah cuma metadata
    (biasanya patch set_properties belum dipasang), bukan data.
    """
    try:
        import openpyxl
    except ImportError:
        return None
    try:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        h = hashlib.md5()
        for ws in wb.worksheets:
            h.update(ws.title.encode())
            for row in ws.iter_rows(values_only=True):
                h.update(repr(row).encode())
        wb.close()
        return h.hexdigest()
    except Exception:
        return None


def fingerprint_dir(root: Path) -> dict:
    """Peta relpath -> {md5, size, content_hash?} untuk seluruh isi folder."""
    result = {}
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(root).as_posix()
        entry = {"md5": md5_file(p), "size": p.stat().st_size}
        if p.suffix.lower() == ".xlsx":
            ch = xlsx_content_hash(p)
            if ch:
                entry["content"] = ch
        result[rel] = entry
    return result


# =============================================================================
# FLOW RUNNER
# =============================================================================

def _run_process_csv(mod, case: dict, out_dir: Path, q: RecordingQueue):
    mod.run_processing(
        cache_path=case["cache_path"],
        input_dir=case["input_dir"],
        output_dir=str(out_dir),
        msg_queue=q,
        date_mode=case.get("date_mode", "No Split / Keep Full Input Range"),
        no_split=case.get("no_split", False),
        siteref_mode=case.get("siteref_mode", "snapshot"),
    )


def _run_site_request(mod, case: dict, out_dir: Path, q: RecordingQueue):
    mod.run_site_request_processing(
        cache_path=case["cache_path"],
        input_dir=case["input_dir"],
        output_dir=str(out_dir),
        msg_queue=q,
        **case.get("kwargs", {}),
    )


def _run_tql(mod, case: dict, out_dir: Path, q: RecordingQueue):
    """generate_tql() murni (tanpa msg_queue) + export_tql_txt() ke file."""
    result = mod.generate_tql(
        sites=case["sites"],
        cache_path=case["cache_path"],
    )
    mod.export_tql_txt(result, case["sites"], str(out_dir / "tql_output.txt"))
    # Dict hasil juga dibekukan, bukan cuma file txt-nya.
    (out_dir / "_tql_result.json").write_text(
        json.dumps(result, indent=2, ensure_ascii=False, default=str),
        encoding="utf-8",
    )


def _run_proc5g(mod, case: dict, out_dir: Path, q: RecordingQueue):
    mod.run_5g_processing(
        csv_path_or_list=case["csv"],
        rinjani_path=case["rinjani_path"],
        output_dir=str(out_dir),
        export_level=case.get("export_level", "per_cluster"),
        msg_queue=q,
    )


FLOWS = {
    "process_csv":  _run_process_csv,
    "site_request": _run_site_request,
    "tql":          _run_tql,
    "proc5g":       _run_proc5g,
    # CATATAN — PRS 5G sengaja belum ada di sini.
    # Orkestrasinya tidak punya entry point headless: logikanya tinggal di
    # dalam App._prs_generate() (139 baris di dalam class UI), bukan di fungsi
    # level modul seperti flow lain. Jadi PRS 5G tidak bisa dibekukan tanpa
    # lebih dulu mengekstrak orkestrasinya ke domain/prs5g.py — persis
    # pekerjaan yang mau kita lakukan.
    #
    # Solusi sementara: bekukan di level fungsi murni yang SUDAH ada di level
    # modul (prs_load_master, prs_match_records, prs_write_input_prs_xlsx),
    # lalu setelah orkestrasinya diekstrak, tambahkan flow "prs5g" di sini.
}


def run_case(mod, name: str, case: dict) -> dict:
    flow = case.get("flow", "process_csv")
    if flow not in FLOWS:
        die(f"[{name}] flow '{flow}' belum didukung. Tersedia: {list(FLOWS)}")

    tmp = Path(tempfile.mkdtemp(prefix=f"golden_{name}_"))
    q = RecordingQueue()
    error = None
    try:
        FLOWS[flow](mod, case, tmp, q)
    except Exception:
        error = traceback.format_exc()

    snapshot = {
        "flow": flow,
        "files": fingerprint_dir(tmp),
        "messages": normalize_messages(q.messages),
        "error": scrub(error) if error else None,
    }
    shutil.rmtree(tmp, ignore_errors=True)
    return snapshot


# =============================================================================
# DIFF
# =============================================================================

def diff_snapshots(old: dict, new: dict) -> list[str]:
    problems = []

    if old.get("error") != new.get("error"):
        problems.append("EXCEPTION berubah:")
        problems.append(f"    sebelum: {(old.get('error') or 'None')[:300]}")
        problems.append(f"    sesudah: {(new.get('error') or 'None')[:300]}")

    of, nf = old["files"], new["files"]
    missing = sorted(set(of) - set(nf))
    extra = sorted(set(nf) - set(of))
    for m in missing:
        problems.append(f"FILE HILANG    : {m}")
    for e in extra:
        problems.append(f"FILE BARU      : {e}")

    for k in sorted(set(of) & set(nf)):
        a, b = of[k], nf[k]
        if a["md5"] == b["md5"]:
            continue
        if "content" in a and "content" in b and a["content"] == b["content"]:
            # xlsx: hanya docProps/* (metadata, beda versi xlsxwriter/lingkungan) yang berubah — isi sel identik → lolos
            continue
        else:
            problems.append(
                f"FILE ISI BERUBAH: {k}  "
                f"(size {a['size']:,} → {b['size']:,})"
            )

    om, nm = normalize_messages(old["messages"]), new["messages"]  # golden lama ikut dinormalisasi (aturan scrub baru)
    if len(om) != len(nm):
        problems.append(f"JUMLAH PESAN   : {len(om)} → {len(nm)}")
    for i, (a, b) in enumerate(zip(om, nm)):
        if a != b:
            problems.append(f"PESAN #{i} berubah:")
            problems.append(f"    sebelum: {json.dumps(a, ensure_ascii=False)[:220]}")
            problems.append(f"    sesudah: {json.dumps(b, ensure_ascii=False)[:220]}")
            if len([p for p in problems if p.startswith("PESAN #")]) >= 10:
                problems.append("    ... (dipotong, masih ada perbedaan pesan lain)")
                break

    return problems


# =============================================================================
# CLI
# =============================================================================

TEMPLATE = {
    "_app_path": "app_gui.py",
    "_comment": (
        "Isi path ke data NYATA kamu. Pilih dataset kecil tapi representatif: "
        "1-2 cluster, 2G + 4G XL + 4G SF, 2-3 hari. Simpan datanya di luar git "
        "kalau confidential — harness hanya menyimpan hash, bukan datanya."
    ),
    "cases": {
        "_prioritas": "1-2 = harian (wajib). 3-4 = sesekali (menyusul).",

        "1_process_csv_harian": {
            "flow": "process_csv",
            "cache_path": "D:/GANTI/siteref_cache.json",
            "input_dir": "D:/GANTI/input_2cluster_3hari",
            "date_mode": "No Split / Keep Full Input Range",
            "no_split": False,
            "siteref_mode": "snapshot"
        },
        "2_site_by_request": {
            "flow": "site_request",
            "cache_path": "D:/GANTI/siteref_cache.json",
            "input_dir": "D:/GANTI/input_adhoc",
            "kwargs": {}
        },
        "3_tql": {
            "flow": "tql",
            "cache_path": "D:/GANTI/siteref_cache.json",
            "sites": ["GANTI_SITE_1", "GANTI_SITE_2"]
        },
        "4_proc5g": {
            "flow": "proc5g",
            "csv": "D:/GANTI/5g_trend.csv",
            "rinjani_path": "D:/GANTI/rinjani.xlsx",
            "export_level": "per_cluster"
        }
    }
}


def die(msg: str):
    print(f"\n[ERROR] {msg}\n", file=sys.stderr)
    sys.exit(1)


def load_cases() -> dict:
    if not CASES_PATH.is_file():
        die(f"{CASES_PATH.name} belum ada. Jalankan: py {Path(__file__).name} init")
    return json.loads(CASES_PATH.read_text(encoding="utf-8"))


def cmd_init(_):
    if CASES_PATH.exists():
        die(f"{CASES_PATH.name} sudah ada, tidak ditimpa.")
    CASES_PATH.write_text(
        json.dumps(TEMPLATE, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    print(f"Dibuat: {CASES_PATH}")
    print("Edit path 'D:/GANTI/...' ke data nyata kamu, lalu jalankan: capture --all")


def real_cases(cfg: dict) -> dict:
    """Buang key komentar (diawali '_') dari blok cases."""
    return {k: v for k, v in cfg["cases"].items()
            if not k.startswith("_") and isinstance(v, dict)}


def cmd_list(_):
    cfg = load_cases()
    for name, case in real_cases(cfg).items():
        golden = GOLDEN_DIR / f"{name}.json"
        mark = "captured" if golden.exists() else "BELUM"
        print(f"  {name:<32} flow={case.get('flow','process_csv'):<14} [{mark}]")


def _selected(cfg, args):
    cases = real_cases(cfg)
    if args.all:
        return cases
    if not args.case:
        die("sebutkan --case NAMA atau --all")
    if args.case not in cases:
        die(f"case '{args.case}' tidak ada di {CASES_PATH.name}")
    return {args.case: cases[args.case]}


def _prepare(cfg, online=False):
    app_path = Path(cfg.get("_app_path", "app_gui.py"))
    if not app_path.is_absolute():
        app_path = HERE / app_path
    mod = load_app_module(app_path)
    freeze_clock(mod)
    if not online and os.environ.get("RNO_OFFLINE", "1") != "0":
        go_offline(mod)
        print("[offline] pengambilan ZMG Tracker dimatikan (RNO_OFFLINE=0 atau --online untuk menyalakan)")
    if not hasattr(mod, "run_processing"):
        die("modul termuat tapi run_processing() tidak ditemukan — salah file?")
    return mod


def cmd_capture(args):
    cfg = load_cases()
    mod = _prepare(cfg, args.online)
    GOLDEN_DIR.mkdir(parents=True, exist_ok=True)

    for name, case in _selected(cfg, args).items():
        print(f"\n=== CAPTURE {name} ===")
        snap = run_case(mod, name, case)
        if snap["error"] and not case.get("expect_error"):
            print("  [WARN] run melempar exception. Golden tetap disimpan,")
            print("         tapi pastikan ini memang perilaku yang kamu harapkan:")
            print("         " + snap["error"].strip().splitlines()[-1])
        out = GOLDEN_DIR / f"{name}.json"
        out.write_text(json.dumps(snap, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"  {len(snap['files'])} file, {len(snap['messages'])} pesan → {out.name}")


def cmd_verify(args):
    cfg = load_cases()
    mod = _prepare(cfg, args.online)
    failed = []

    for name, case in _selected(cfg, args).items():
        golden = GOLDEN_DIR / f"{name}.json"
        if not golden.exists():
            print(f"\n=== SKIP {name} (belum di-capture) ===")
            continue
        print(f"\n=== VERIFY {name} ===")
        old = json.loads(golden.read_text(encoding="utf-8"))
        new = run_case(mod, name, case)
        problems = diff_snapshots(old, new)
        if not problems:
            print(f"  PASS — {len(new['files'])} file & "
                  f"{len(new['messages'])} pesan identik.")
        else:
            failed.append(name)
            print(f"  FAIL — {len(problems)} perbedaan:")
            for p in problems:
                print("    " + p)

    print()
    if failed:
        print(f"HASIL: GAGAL pada {len(failed)} case → {', '.join(failed)}")
        sys.exit(1)
    print("HASIL: SEMUA PASS — refactor belum mengubah perilaku.")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("init", help="buat golden_cases.json").set_defaults(fn=cmd_init)
    sub.add_parser("list", help="daftar case").set_defaults(fn=cmd_list)

    for nm, fn, hlp in [("capture", cmd_capture, "rekam golden master"),
                        ("verify", cmd_verify, "bandingkan dengan golden master")]:
        p = sub.add_parser(nm, help=hlp)
        p.add_argument("--case")
        p.add_argument("--all", action="store_true")
        p.add_argument("--online", action="store_true", help="izinkan pengambilan ZMG Tracker (default: offline)")
        p.set_defaults(fn=fn)

    args = ap.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()
