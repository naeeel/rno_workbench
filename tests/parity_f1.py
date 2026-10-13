"""
tests/parity_f1.py — uji paritas salinan ganda yang dilebur di F1.

Versi ssh_app dipilih sebagai versi tunggal (superset). Paritas yang dituntut:
dengan masukan yang dipakai versi arsip (data & profil arsip, tanpa argumen
tambahan), keluaran versi tunggal IDENTIK dengan versi arsip.
"""
from __future__ import annotations

import importlib.util
import io
import contextlib
import shutil
import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
REF = ROOT / "tests" / "golden_f1" / "legacy_ref" / "arsip"
DATA = ROOT / "tests" / "golden_f1" / "data" / "input_kwg1082"
sys.path.insert(0, str(ROOT))


def load_legacy(name: str):
    """Muat modul arsip lama dengan import datarnya sendiri (ssh_rules, theme, ...)."""
    # REF tetap di sys.path: modul lama mengimpor ssh_profile/ssh_rules secara
    # malas di dalam fungsi. Nama datar itu hanya dipakai kode lama, jadi aman.
    if str(REF) not in sys.path:
        sys.path.insert(0, str(REF))
    spec = importlib.util.spec_from_file_location(f"legacy_{name}", REF / f"{name}.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def quiet(fn, *a, **kw):
    with contextlib.redirect_stdout(io.StringIO()):
        return fn(*a, **kw)


def _ingest(mod, archive: Path, files):
    cat = pd.read_parquet(REF / "indicator_catalog.parquet")
    ref = DATA.parent / "siteref_kwg1082.csv"      # turunan siteref cache untuk 34 cell uji
    oks = [quiet(mod.ingest_one, f, cat, archive, ref, "parity", False, False) for f in files]
    return oks


def _partitions(archive: Path) -> dict[str, pd.DataFrame]:
    out = {}
    for p in sorted(archive.rglob("*.parquet")):
        df = pd.read_parquet(p)
        drop = [c for c in df.columns if c in ("batch_id", "ingested_at", "source_file_path")]
        df = df.drop(columns=drop)
        out[p.relative_to(archive).as_posix().split("/batch")[0]] = \
            df.sort_values(list(df.columns)).reset_index(drop=True)
    return out


def parity_ingest(tmp: Path):
    """Berkas XL: identik dengan versi arsip. Berkas SF: perilaku BARU disengaja (F2, temuan F1 #1) —
    versi lama menebak 4G_XL dari nama berkas lalu menolaknya; versi tunggal membaca tech dari header."""
    files = sorted(DATA.glob("*.csv"))
    xl = [f for f in files if not f.stem.endswith("_SF")]
    sf = [f for f in files if f.stem.endswith("_SF")]
    old = load_legacy("pmows_ingest")
    from core.archive import ingest as new
    a, b = tmp / "arch_old", tmp / "arch_new"
    oa, ob = _ingest(old, a, xl), _ingest(new, b, xl)
    pa, pb = _partitions(a), _partitions(b)
    if oa != ob:
        return "FAIL", f"status ingest XL beda {oa} vs {ob}"
    if pa.keys() != pb.keys():
        return "FAIL", f"partisi XL beda {sorted(pa)} vs {sorted(pb)}"
    diff = [k for k in pa if not pa[k].equals(pb[k])]
    if diff:
        return "FAIL", f"isi partisi XL beda: {diff[:3]}"
    _ingest(new, b, sf)
    techs = sorted({k.split("/")[0] for k in _partitions(b)})
    if "tech=4G_SF" not in techs:
        return "FAIL", f"berkas SF tidak masuk partisi 4G_SF: {techs}"
    rows = sum(len(v) for v in pa.values())
    return "PASS", f"XL identik ({len(pa)} partisi, {rows:,} baris); SF kini masuk {techs}", b


BERUBAH_F4 = {"RRC Connected User", "UL Interference L900", "UL Interference Non-L900"}


def parity_draft(tmp: Path, archive: Path):
    """Pemetaan arsip lama tidak punya kolom 'sumber', jadi rute BH (F4 B1) tidak aktif di sini;
    rute BH diuji di G4.8 terhadap PassFail SSV. Semua baris identik dengan versi arsip KECUALI tiga baris yang sengaja diperbaiki di F4:
    RRC Connected User (rata-rata per jam, dulu dijumlah lintas jam) dan UL Interference
    L900 / Non-L900 (difilter band, dulu identik). Perubahan itu diuji nilainya sendiri."""
    old = load_legacy("ssh_draft")
    from core.ssh import draft as new
    args = (archive, REF / "profil_ssh_4g_EXP.csv", REF / "kpi_mapping_4g.csv",
            ("2026-09-27", "2026-09-27"), ("2026-09-29", "2026-09-29"), "JAW-JB-KWG-1082", "4G_XL", "1H")
    bo = quiet(old.build, *args)
    bn = quiet(new.build, *args)
    import re as _re
    # angka dibulatkan 9 digit bermakna: DuckDB menjumlah paralel, digit float terakhir bisa bergeser antar-run
    norm = lambda x: _re.sub(r"-?\d+\.\d+(?:e[-+]?\d+)?", lambda m: f"{float(m.group()):.9g}", repr(x)).replace("legacy_", "")
    if norm(bo[1:]) != norm(bn[1:]):
        return "FAIL", "sektor / daftar belum-dipetakan beda"
    if not bn[1]:
        return "FAIL", "arsip tidak menghasilkan sektor — paritas di atas data kosong tidak bermakna"
    lain = [(a, b) for a, b in zip(bo[0], bn[0]) if a.get("kpi") not in BERUBAH_F4]
    if any(norm(a) != norm(b) for a, b in lain) or len(bo[0]) != len(bn[0]):
        return "FAIL", "baris di luar perbaikan F4 ikut berubah"
    o = {a["kpi"]: a for a in bo[0] if a.get("kpi") in BERUBAH_F4}
    n = {b["kpi"]: b for b in bn[0] if b.get("kpi") in BERUBAH_F4}
    rrc_ok = all(abs(n["RRC Connected User"]["before"][k] - o["RRC Connected User"]["before"][k] / 24) < 1e-9
                 for k in o["RRC Connected User"]["before"])
    l900 = n["UL Interference L900"]["before"] != n["UL Interference Non-L900"]["before"]
    if not (rrc_ok and l900):
        return "FAIL", f"perbaikan F4 tidak sesuai harapan rrc={rrc_ok} l900_beda={l900}"
    baris, sectors, belum = bn
    isi = sum(1 for x in baris if "kategori" not in x and (x.get("before") or x.get("after")))
    return "PASS", (f"{len(lain)} baris identik dengan app lama; 3 baris berubah disengaja (F4): RRC user = Σ/24 jam, "
                    f"UL Interference L900 ≠ Non-L900; {len(sectors)} sektor, {isi} KPI terisi")


def parity_reconcile(archive: Path):
    """Rekonsiliasi KPI (SUM/SUM vs AVG-per-cell) dari arsip yang sama, versi lama vs baru."""
    old = load_legacy("reconcile")
    from core.archive import reconcile as new
    a = quiet(old.compare, archive, "4G_XL", "1H", "2026-09-27", "2026-09-29")
    b = quiet(new.compare, archive, "4G_XL", "1H", "2026-09-27", "2026-09-29")
    if a is None or b is None:
        return "FAIL", "rekonsiliasi gagal"
    import pandas as pd
    try:
        # toleransi 1e-9 relatif: DuckDB menjumlah paralel, urutan penjumlahan float tidak tetap
        pd.testing.assert_frame_equal(a.reset_index(drop=True), b.reset_index(drop=True), check_exact=False, rtol=1e-9)
    except AssertionError as e:
        return "FAIL", f"tabel rekonsiliasi beda: {str(e).splitlines()[0]}"
    if a.empty:
        return "FAIL", "rekonsiliasi kosong — paritas tidak bermakna"
    return "PASS", f"{len(a)} baris rekonsiliasi KPI identik ({a.shape[1]} kolom)"


def main():
    tmp = Path(tempfile.mkdtemp())
    try:
        r1 = parity_ingest(tmp)
        print("P1 ingest   ", r1[0], r1[1])
        if r1[0] == "PASS":
            r2 = parity_draft(tmp, r1[2])
            print("P2 ssh_draft", r2[0], r2[1])
            r3 = parity_reconcile(r1[2])
            print("P3 reconcile", r3[0], r3[1])
        else:
            r2 = r3 = ("SKIP", "")
        return [("P1", "paritas pmows_ingest arsip vs core.archive.ingest", *r1[:2]),
                ("P2", "paritas ssh_draft arsip vs core.ssh.draft", *r2[:2]),
                ("P3", "rekonsiliasi KPI arsip vs core.archive.reconcile", *r3[:2])], tmp
    finally:
        pass


if __name__ == "__main__":
    res, tmp = main()
    shutil.rmtree(tmp, ignore_errors=True)
    sys.exit(1 if any(r[2] == "FAIL" for r in res) else 0)
