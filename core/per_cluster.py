"""
core/per_cluster.py — TQL PMOWS / XML PRS satu berkas per cluster (F6 F). Tanpa tkinter.

Kelompok cluster: submission_plan.per_cluster (Cluster Name di Submission Plan, cadangan siteref, lalu 'Tanpa cluster').
TQL  : <out>/<cluster>.txt (blok 2G / 4G XL / 4G SF, maks 64 kriteria per query — sama dengan TQL biasa).
XML  : tetap dipecah per IP (server PRS beda) → <out>/<cluster>_IP69_<n>s_<mmddHHMMSS>.xml; nama report di PRS = nama
       berkas, jadi tetap unik per pembuatan.
"""
from __future__ import annotations

from pathlib import Path

from core.runtime import DataTidakAda


def tql(grup: dict[str, list[str]], cache, out_dir, log=print) -> list[dict]:
    """→ [{cluster, berkas, site, cocok, tidak_cocok, n_2g, n_xl, n_sf}]"""
    from core import query_gen as Q
    from core.hygiene_mentah import nama_berkas
    from core.legacy import engine_v19 as E
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    hasil = []
    for c, ss in grup.items():
        r = E.generate_tql(ss, str(cache))
        r, _, _ = Q.sf_only(r)
        p = out_dir / f"{nama_berkas(c)}.txt"
        n = Q.write_split(r, p)
        um = list(r.get("sites_unmatched", []))
        hasil.append(dict(cluster=c, berkas=p, site=len(ss), cocok=len(ss) - len(um), tidak_cocok=um,
                          n_2g=len(n["tql_2g"]), n_xl=len(n["tql_4g_xl"]), n_sf=len(n["tql_4g_sf"])))
        log(f"TQL cluster {c} → {p.name} · {len(ss) - len(um)}/{len(ss)} site · 2G {len(n['tql_2g'])}, "
            f"4G XL {len(n['tql_4g_xl'])}, 4G SF {len(n['tql_4g_sf'])} query"
            + (f" · tidak ada di siteref: {', '.join(um)}" if um else ""))
    return hasil


def xml(preset: str, grup: dict[str, list[str]], exports, out_dir, begin: str, end: str, annotate=None,
        log=print, warn=None) -> list[Path]:
    from core.prs import presets as P
    warn = warn or log
    written = []
    for c, ss in grup.items():
        try:
            w, _ = P.run(preset, ss, exports, out_dir, begin, end, label=c, annotate=annotate)
            written += w
            log(f"XML PRS cluster {c}: {len(ss)} site → {', '.join(x.name for x in w)}")
        except DataTidakAda as e:
            warn(f"XML PRS cluster {c} ({len(ss)} site): {e}")
    if not written:
        raise DataTidakAda("tidak ada XML per cluster yang dibuat (tidak satu pun site ditemukan di whole-network)")
    return written
