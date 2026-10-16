"""
core/ssh/review.py — pendukung alur draf SSH di Workbench (tanpa Tk).

  periksa_jendela   validasi Before/After sebelum membaca arsip (U6)
  tabel_draf        baris KPI × sektor + usulan vonis untuk ditampilkan di app (U3)
  path_draf         nama berkas draf berversi: tidak menimpa draf yang sudah ditinjau (U4)
  simpan_tinjauan   catatan tinjauan RNO, terikat ke berkas draf + sha256-nya (U4/U7)
  daftar_tinjauan   dibaca gerbang G4.5 dari state/review dan tests/review (lama)
  worklist_mocn     daftar site kandidat SSH dari Tracker: MOCN dalam N hari terakhir (U5)
"""
from __future__ import annotations

import hashlib
import json
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

from core.runtime import KontrakRusak
from core.ssh import rules


def _tgl(teks: str, label: str) -> date:
    try:
        return datetime.strptime(teks.strip(), "%Y-%m-%d").date()
    except ValueError:
        raise KontrakRusak(f"{label}: '{teks}' bukan tanggal YYYY-MM-DD") from None


def periksa_jendela(before: str, after: str, hari_ini: date | None = None) -> tuple[tuple, tuple]:
    """'awal:akhir' → ((awal, akhir), (awal, akhir)). Satu tanggal saja = satu hari.
    Menolak: format salah, awal > akhir, Before tidak sebelum After, After di masa depan."""
    out = []
    for label, teks in (("Before", before), ("After", after)):
        if not teks.strip():
            raise KontrakRusak(f"{label} kosong — isi 'YYYY-MM-DD:YYYY-MM-DD' atau pakai 'Isi tanggal dari MOCN'")
        a, _, b = teks.partition(":")
        da, db = _tgl(a, label), _tgl(b or a, label)
        if da > db:
            raise KontrakRusak(f"{label}: awal {da} sesudah akhir {db}")
        out.append((da, db))
    (b0, b1), (a0, a1) = out
    if b1 >= a0:
        raise KontrakRusak(f"Before ({b0}..{b1}) harus selesai sebelum After mulai ({a0})")
    if a1 > (hari_ini or date.today()):
        raise KontrakRusak(f"After berakhir {a1} — di masa depan, data belum ada")
    return tuple(x.isoformat() for x in out[0]), tuple(x.isoformat() for x in out[1])


def tabel_draf(baris: list, sectors: list) -> tuple[list[str], list[tuple]]:
    """Kolom + baris untuk Treeview: KPI, level, ambang, Before/After per sektor (atau SITE),
    vonis usulan (sama dengan write_site_sheet), catatan."""
    lab = [f"S{int(s)}" for s in sectors]
    from core.ssh import vonis_profil as VP
    tamb = VP.tambahan([it["kpi"] for it in baris if "kpi" in it])        # F10-11: vonis profil lain (mis. PIC)
    cols = (["KPI", "Level", "Ambang"] + [f"B {x}" for x in lab] + [f"A {x}" for x in lab]
            + [f"Vonis {p.nama}" for p in tamb] + ["Vonis", "Catatan"])

    def gabung(v, site):
        return v[0] if site else ("NOT PASS" if rules.NOT_PASS in v else rules.PASS if all(x == rules.PASS for x in v)
                                  else "/".join(sorted(set(v))))
    fmt = lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) else f"{v:,.4g}"
    rows = []
    for it in baris:
        if "kategori" in it:
            rows.append((f"── {it['kategori']}", "", "", *[""] * (2 * len(sectors) + len(tamb)), "KATEGORI", ""))
            continue
        if it.get("belum"):
            rows.append((it["kpi"], it.get("level", ""), it.get("ambang_teks", ""), *[""] * (2 * len(sectors) + len(tamb)),
                         "BELUM DIPETAKAN", it.get("catatan", "")))
            continue
        site = it.get("level") == "Site"
        keys = ["SITE"] * len(sectors) if site else list(sectors)
        b = [fmt(it["before"].get(k)) for k in keys]
        a = [fmt(it["after"].get(k)) for k in keys]
        v = [rules.verdict(it["ambang"], it["before"].get(k), it["after"].get(k), it["kpi"]) for k in keys]
        vonis = gabung(v, site)
        vp = [gabung([p.vonis(it["kpi"], it["before"].get(k), it["after"].get(k)) for k in keys], site) for p in tamb]
        rows.append((it["kpi"], it.get("level", ""), it.get("ambang_teks", ""), *b, *a, *vp, vonis, it.get("catatan", "")))
    return cols, rows


def path_draf(folder: Path, site: str, now: datetime | None = None) -> Path:
    return Path(folder) / f"Draf_4G_KPI_{site or 'semua'}_{(now or datetime.now()):%Y%m%d_%H%M%S}.xlsx"


def sha256(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def simpan_tinjauan(folder: Path, rec: dict, berkas_draf: Path | None) -> Path:
    """rec: site, periode, peninjau, status (DITERIMA|REVISI), catatan. Draf diikat lewat path + sha256
    supaya tinjauan tidak berlaku untuk draf lain yang kebetulan bernama sama."""
    if not (rec.get("site") and rec.get("peninjau")):
        raise KontrakRusak("tinjauan perlu Site dan nama peninjau RNO")
    if str(rec.get("status", "")).upper() not in ("DITERIMA", "REVISI"):
        raise KontrakRusak("status tinjauan harus DITERIMA atau REVISI")
    rec = dict(rec, tanggal=datetime.now().strftime("%Y-%m-%d %H:%M"))
    if berkas_draf and Path(berkas_draf).exists():
        rec.update(berkas_draf=Path(berkas_draf).name, sha256_draf=sha256(berkas_draf))
    else:
        rec.setdefault("berkas_draf", "")
        rec["sha256_draf"] = ""
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    p = folder / f"review_{rec['site']}_{datetime.now():%Y%m%d_%H%M%S}.json"
    p.write_text(json.dumps(rec, indent=1, ensure_ascii=False), encoding="utf-8")
    return p


def daftar_tinjauan(*folders) -> list[dict]:
    out = []
    for f in folders:
        for p in sorted(Path(f).glob("*.json")) if Path(f).exists() else []:
            r = json.loads(p.read_text(encoding="utf-8"))
            r["_file"] = str(p)
            out.append(r)
    return sorted(out, key=lambda r: str(r.get("tanggal", "")))


def worklist_mocn(tracker: pd.DataFrame, hari: int = 14, hari_ini: date | None = None,
                  partner: str | None = None) -> pd.DataFrame:
    """Site dengan Actual MOCN dalam `hari` terakhir → kandidat SSH, dengan usulan Before/After
    (H-1 / H+1). After yang belum lewat ditandai 'tunggu'."""
    from core import siteref_model as SM
    today = pd.Timestamp(hari_ini or date.today())
    dt = SM.mocn_datetime(tracker).dropna()
    dt = dt[~dt.index.duplicated()]
    dt = dt[(dt >= today - pd.Timedelta(days=hari)) & (dt <= today + pd.Timedelta(days=1))]
    t = tracker.drop_duplicates("Site ID Final").set_index("Site ID Final")
    rows = []
    for site, w in dt.sort_values(ascending=False).items():
        if partner and "Partners" in t.columns and partner.lower() not in str(t.at[site, "Partners"]).lower():
            continue
        d = w.normalize()
        b, a = d - timedelta(days=1), d + timedelta(days=1)
        g = lambda c: str(t.at[site, c]) if c in t.columns else ""
        rows.append({"site": site, "mocn": w.strftime("%Y-%m-%d %H:%M"), "status": g("MOCN Status"),
                     "operator": g("Operator"), "cluster": g("New Cluster Name (15/07/25)"),
                     "before": f"{b:%Y-%m-%d}", "after": f"{a:%Y-%m-%d}",   # satu hari; periksa_jendela menerima
                     "siap": "siap" if a < today else "tunggu"})
    return pd.DataFrame(rows, columns=["site", "mocn", "status", "operator", "cluster", "before", "after", "siap"])
