"""
core/resolver.py — satu Resolver identitas (F3).

    r = Resolver(cells)                 # cells = DataFrame dari siteref_model.build_cells
    ref = r.resolve("JK4G18_4457330E_4")
    ref.tower, ref.sector, ref.band, ref.tech, ref.operator, ref.cluster, ref.via

Urutan: (1) indeks cells (siteref tunggal) → (2) pola nama. Pola nama hanya
mengisi apa yang bisa dibaca pasti dari nama (tech, band, sektor), TIDAK
pernah menebak tower atau cluster. `via` mencatat jalurnya supaya % ter-resolve
per batch bisa dihitung jujur.

Sektor: dua fungsi lama (`rules.sector_of` → 1, `engine.derive_sector` → 'Sector 1')
terbukti sama nilainya pada 70.459/70.459 cell siteref cache; Resolver memakai
bentuk angka.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

import pandas as pd

from core.ssh.rules import sector_of

TAG = re.compile(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})")
BAND_CODE = {"09": "L900", "18": "L1800", "21": "L2100", "23": "L2300", "85": "L850", "07": "L700",
             "26": "L2600"}
NR_BAND = {"23": "n40", "26": "n41", "35": "n78", "18": "n3"}


@dataclass
class CellRef:
    entity: str
    tower: str | None = None
    tech: str | None = None
    band: str | None = None
    sector: int | None = None
    operator: str | None = None
    cluster: str | None = None
    via: str = "tidak"          # indeks | pola | tidak

    @property
    def resolved(self) -> bool:
        return self.tower is not None


def parse_name(name: str) -> dict:
    """Atribut yang pasti dari pola nama saja."""
    n = str(name).strip()
    out: dict = {}
    m = re.match(r"^[A-Z]{2}(\d)G(\d{2})_", n)
    if m:
        out["tech"] = f"{m.group(1)}G"
        out["band"] = (NR_BAND if m.group(1) == "5" else BAND_CODE).get(m.group(2))
    elif re.match(r"^2G[A-Z]{2}_", n) or re.match(r"^[A-Z]{2}\d{5}$", n):
        out["tech"] = "2G"
    elif n.startswith("Z") or re.match(r"^N[A-Z]{3}", n):
        # SF ZTE: ZJKT2DM6827-xx / ZJKT_5714-22, dan penamaan lama NJKT_1798-xx / NJKTTM…
        out["tech"], out["operator"] = "4G", "SF"
    if n.startswith(("JK", "BD", "SR", "PL", "2G")):
        out.setdefault("operator", "XL")
    s = sector_of(n)
    if s not in (None, ""):
        try:
            out["sector"] = int(s)
        except ValueError:
            pass
    return out


def tower_from_ne(ne_name: str) -> str | None:
    m = TAG.search(str(ne_name))
    return m.group(1) if m else None


class Resolver:
    def __init__(self, cells: pd.DataFrame | None = None):
        self._idx = {}
        if cells is not None and len(cells):
            cols = [c for c in ("tower", "tech", "band", "sector", "operator", "cluster") if c in cells.columns]
            self._idx = cells.set_index("cell")[cols].to_dict("index")

    def resolve(self, entity: str) -> CellRef:
        e = str(entity).strip()
        rec = self._idx.get(e)
        if rec:
            v = {k: (None if pd.isna(x) else x) for k, x in rec.items()}
            if v.get("sector") is not None:
                v["sector"] = int(v["sector"])
            return CellRef(e, **v, via="indeks")
        p = parse_name(e)
        return CellRef(e, **p, via="pola" if p else "tidak")

    def rate(self, entities) -> dict:
        """% ter-resolve untuk satu batch: berapa entity mendapat tower dari indeks."""
        ents = pd.Series(list(entities)).dropna().astype(str).unique()
        via = pd.Series([self.resolve(e).via for e in ents]).value_counts().to_dict()
        n = len(ents)
        return {"entity": n, "indeks": via.get("indeks", 0), "pola": via.get("pola", 0), "tidak": via.get("tidak", 0),
                "persen": round(via.get("indeks", 0) / n * 100, 2) if n else None}
