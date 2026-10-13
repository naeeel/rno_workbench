"""
core/siteref_cache.py — satu pintu untuk "Siteref cache" apa pun bentuk berkasnya.

Masalah yang ditutup (uji Windows 7 Okt 2026): pengaturan 'siteref_cache' menunjuk berkas yang
bukan cache JSON (byte 0xDD di posisi 10 = cap waktu header ZIP → xlsx/xlsb/zip). Akibatnya:
  - Cek relasi berhenti dengan UnicodeDecodeError mentah;
  - TQL diam-diam menghasilkan 0 query dan menyebut semua site "tidak ada di siteref"
    (galat muat cache ditelan generate_tql ke daftar warnings yang tidak ditampilkan).

Sekarang:
  sniff(path)      → jenis berkas dari ISINYA (json-cache / json-lain / zip-json / excel / parquet / csv / ?)
  load(path)       → dict cache {_meta, lookup, mo_to_cluster, clusters}; JSON dicoba utf-8, utf-8-sig, cp1252;
                     zip berisi JSON dibuka; siteref tabel (xlsx/xlsb/csv/parquet) dikonversi
  ensure_json(...) → path cache JSON UTF-8 yang pasti terbaca app lama (asli bila sudah benar,
                     selain itu hasil konversi di state/, dibangun ulang bila sumber lebih baru)
  from_cells(...)  → cache dari siteref F3 (cells.parquet), cadangan bila tidak ada cache sama sekali
Galat selalu KontrakRusak dengan nama berkas + jenis yang terdeteksi, bukan traceback.
"""
from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path

import pandas as pd

from core.runtime import KontrakRusak

KUNCI = ("lookup", "mo_to_cluster", "clusters")
_ENC = ("utf-8", "utf-8-sig", "cp1252")


def sniff(path) -> str:
    p = Path(path)
    if not p.exists():
        raise KontrakRusak(f"siteref cache tidak ditemukan: {p}")
    head = p.open("rb").read(8)
    if head[:2] == b"PK":
        try:
            with zipfile.ZipFile(p) as z:
                names = z.namelist()
        except zipfile.BadZipFile:
            return "zip-rusak"
        if any(n.startswith("xl/") for n in names):
            return "excel"
        return "zip-json" if any(n.lower().endswith(".json") for n in names) else "zip-lain"
    if head[:4] == b"PAR1":
        return "parquet"
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "excel-lama"
    if head.lstrip(b"\xef\xbb\xbf \r\n\t")[:1] == b"{":
        return "json"
    return "csv" if p.suffix.lower() in (".csv", ".txt") else "?"


def _json_text(raw: bytes, nama: str) -> dict:
    for enc in _ENC:
        try:
            return json.loads(raw.decode(enc))
        except UnicodeDecodeError:
            continue
        except json.JSONDecodeError as e:
            raise KontrakRusak(f"{nama}: JSON rusak ({e.msg}, baris {e.lineno})") from None
    raise KontrakRusak(f"{nama}: bukan teks UTF-8/cp1252")


def _cek(c: dict, nama: str) -> dict:
    if not isinstance(c, dict) or "lookup" not in c:
        kunci = sorted(c)[:6] if isinstance(c, dict) else type(c).__name__
        raise KontrakRusak(f"{nama}: JSON tapi bukan cache siteref (tidak ada 'lookup'; kunci: {kunci})")
    c.setdefault("mo_to_cluster", {})
    c.setdefault("clusters", {})
    c.setdefault("_meta", {})
    return c


def _short(cluster: str) -> str:
    return re.sub(r"^H_\d{2}\.\d{2}_", "", str(cluster)).replace("_", " ")


def from_table(frame: pd.DataFrame, sumber: str) -> dict:
    """Tabel baku siteref_tool.read_siteref (entity, band, site_id, cluster, …) → cache bentuk app lama."""
    if "site_id" not in frame.columns:
        raise KontrakRusak(f"{sumber}: siteref tabel tanpa kolom Tower/Site ID — TQL dan site_id tidak bisa dibentuk")
    def val(v):
        try:
            if v is None or pd.isna(v):
                return None
        except (TypeError, ValueError):
            pass
        return None if str(v).strip() in ("", "nan", "None", "-", "<NA>", "NaT") else v
    def band(b):
        # cache app lama menyimpan band sebagai angka (1800); siteref F3/W36 menulis 'L1800'.
        # Dibakukan ke angka supaya kolom BAND di Excel harian sama dengan keluaran app lama.
        v = val(b)
        m = re.fullmatch(r"[Ll]?(\d+)(\.0)?", str(v).strip()) if v is not None else None
        return int(m.group(1)) if m else v
    lookup, m2c = {}, {}
    for r in frame.to_dict("records"):
        e = str(r["entity"]).strip()
        lookup[e] = {"tower": val(r.get("site_id")), "system": val(r.get("system")), "txrx": val(r.get("txrxmode")),
                     "vendor": val(r.get("vendor")), "band": band(r.get("band")), "mocn_status": val(r.get("mocn_status")),
                     "mocn_datetime": val(r.get("mocn_datetime")), "old_cluster": val(r.get("cluster_lama"))}
        if val(r.get("cluster")):
            m2c[e] = str(r["cluster"])
    cl = {c: _short(c) for c in sorted(set(m2c.values()))}
    return {"_meta": {"source": sumber, "n_entries": len(lookup), "n_clusters": len(cl), "dikonversi_oleh": "RNO Workbench"},
            "lookup": lookup, "mo_to_cluster": m2c, "clusters": cl}


def from_cells(cells: pd.DataFrame, sumber: str = "siteref F3 (cells.parquet)") -> dict:
    f = cells.rename(columns={"cell": "entity", "tower": "site_id", "txrx": "txrxmode"})
    return from_table(f, sumber)


def load(path) -> dict:
    p = Path(path)
    jenis = sniff(p)
    if jenis == "json":
        return _cek(_json_text(p.read_bytes(), p.name), p.name)
    if jenis == "zip-json":
        with zipfile.ZipFile(p) as z:
            for n in z.namelist():
                if n.lower().endswith(".json"):
                    c = _json_text(z.read(n), f"{p.name}/{n}")
                    if isinstance(c, dict) and "lookup" in c:
                        return _cek(c, n)
        raise KontrakRusak(f"{p.name}: zip berisi JSON tapi tidak ada yang berbentuk cache siteref")
    if jenis == "excel" and _sheet_site_reference(p):
        # Site_Reference_*.xlsx = bahan baku cache toolkit: dibangun dengan mesin app_gui yang sama
        # (kolom posisi 1/2/4/5/6/7/10/20), disimpan sekali di state/ dan dipakai ulang.
        return _cek(_json_text(ensure_json(p, _state()).read_bytes(), p.name), p.name)
    if jenis in ("excel", "parquet", "csv"):
        from core.ssh import siteref_tool
        try:
            frame = siteref_tool.read_siteref(p)
        except (SystemExit, ValueError, KeyError) as e:
            raise KontrakRusak(f"{p.name} ({jenis}) dipilih sebagai Siteref cache, tapi bukan siteref yang dikenali: {e}") from None
        return from_table(frame, p.name)
    raise KontrakRusak(f"{p.name}: jenis '{jenis}' tidak bisa dipakai sebagai Siteref cache "
                       "(yang diterima: cache JSON toolkit, zip berisi cache, atau siteref xlsx/xlsb/csv)")


def ensure_json(path, state_dir) -> Path:
    """Path cache JSON UTF-8 yang terbaca app lama. Berkas asli dipakai apa adanya bila sudah begitu."""
    p = Path(path)
    if sniff(p) == "json":
        try:
            p.read_text(encoding="utf-8")
            return p
        except UnicodeDecodeError:
            pass
    dst = Path(state_dir) / f"siteref_cache_dari_{p.stem}.json"
    if not dst.exists() or dst.stat().st_mtime < p.stat().st_mtime:
        sheet = _sheet_site_reference(p) if sniff(p) == "excel" else None
        if sheet:
            _build_legacy(p, dst)
            return dst
        c = load(p)
        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_text(json.dumps(c, ensure_ascii=False, separators=(",", ":"), default=str), encoding="utf-8")
    return dst


def write(c: dict, dst) -> Path:
    dst = Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(c, ensure_ascii=False, separators=(",", ":"), default=str), encoding="utf-8")
    return dst


def _state() -> Path:
    import os
    return Path(os.environ.get("RNO_WORKBENCH_STATE", Path(__file__).resolve().parent.parent / "state"))


def _sheet_site_reference(p: Path) -> str | None:
    """Nama sheet 'Site Reference' (aturan app_gui: memuat 'site reference' / 'site ref')."""
    try:
        from python_calamine import CalamineWorkbook
        names = CalamineWorkbook.from_path(str(p)).sheet_names
    except Exception:  # noqa: BLE001 — bukan workbook yang bisa dibaca: biar jalur lain yang melapor
        return None
    return next((n for n in names if "site reference" in n.lower() or "site ref" in n.lower()), None)


def _build_legacy(xlsx: Path, dst: Path) -> None:
    """run_build_siteref app_gui v19.2 apa adanya → cache identik dengan tombol Build di app lama."""
    import queue
    from core.legacy import engine_v19 as E
    q: queue.Queue = queue.Queue()
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_suffix(".tmp")
    E.run_build_siteref(str(xlsx), str(tmp), q)
    msgs = []
    while not q.empty():
        msgs.append(q.get())
    err = [m["text"] for m in msgs if m.get("type") == "build_error"]
    if err or not tmp.exists():
        tmp.unlink(missing_ok=True)
        raise KontrakRusak(f"{xlsx.name}: gagal membangun cache — {err[0] if err else 'tidak ada keluaran'}")
    tmp.replace(dst)


F3_JSON = "siteref_cache_dari_F3.json"


def f3_json(state_dir, siteref_dir) -> Path | None:
    """Cache bentuk app lama dari siteref F3, bila sudah ada dan tidak lebih tua dari cells.parquet."""
    src, dst = Path(siteref_dir) / "cells.parquet", Path(state_dir) / F3_JSON
    if src.exists() and dst.exists() and dst.stat().st_mtime >= src.stat().st_mtime:
        return dst
    return None


def build_f3_json_isolated(state_dir, siteref_dir) -> Path:
    """Tulis cache JSON ~1 juta cell di proses terpisah (json.dumps menahan GIL beberapa detik)."""
    import subprocess
    import sys
    src, dst = Path(siteref_dir) / "cells.parquet", Path(state_dir) / F3_JSON
    root = Path(__file__).resolve().parent.parent
    r = subprocess.run([sys.executable, "-m", "core.siteref_cache", str(src), str(dst)], cwd=str(root),
                       capture_output=True, text=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0:
        raise KontrakRusak(f"cache dari siteref F3 gagal: {(r.stderr.strip().splitlines() or ['?'])[-1]}")
    return dst


if __name__ == "__main__":
    import sys
    write(from_cells(pd.read_parquet(sys.argv[1])), sys.argv[2])
