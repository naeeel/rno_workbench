"""core/query_gen.py — pembangkit query/template (fasad F1): TQL, template PRS."""
from core.legacy.engine_v19 import generate_tql, export_tql_txt  # noqa: F401
from core.ssh import tql_tool  # noqa: F401
from core.legacy import prs_4g_generator  # noqa: F401
from core.prs import xml_builder as prs_xml  # noqa: F401  — template XML PRS (sesi 30 Sep–2 Okt)


# ── [F4] TQL dipecah per 64 kriteria (batas filter PMOWS) ──────────────────
import re as _re

PMOWS_MAX_CRITERIA = 64


def _criteria(tql: str) -> list[str]:
    """Pecah satu blok TQL hasil generate_tql jadi daftar kriteria."""
    if not tql or not tql.strip():
        return []
    m = _re.match(r'^(".*?")\s+in\s+\((.*)\)\s*$', tql.strip(), flags=_re.S)
    if m:                                    # bentuk 2G: "[MSC]MO Entity Name" in ('A','B',...)
        col, vals = m.group(1), _re.findall(r"'([^']*)'", m.group(2))
        return [f"{col} in ('{v}')" for v in vals]
    return [p.strip() for p in _re.split(r"\s+or\s*\n?", tql.strip()) if p.strip()]


def _join(items: list[str]) -> str:
    m = [_re.match(r'^(".*?") in \(\'(.*)\'\)$', x) for x in items]
    if items and all(m):                     # satukan kembali bentuk 'in (...)'
        return f"{m[0].group(1)} in (" + ",".join(f"'{x.group(2)}'" for x in m) + ")"
    return " or\n".join(items)


def split_tql(result: dict, limit: int = PMOWS_MAX_CRITERIA) -> dict[str, list[str]]:
    """Dari hasil engine.generate_tql: tiap blok (2G, 4G XL, 4G SF) dipecah menjadi
    beberapa query dengan paling banyak `limit` kriteria. Isi kriteria tidak diubah."""
    out = {}
    for key in ("tql_2g", "tql_4g_xl", "tql_4g_sf"):
        crit = _criteria(result.get(key, ""))
        out[key] = [_join(crit[i:i + limit]) for i in range(0, len(crit), limit)]
    return out


def write_split(result: dict, path, limit: int = PMOWS_MAX_CRITERIA) -> dict:
    blocks = split_tql(result, limit)
    lines = []
    for key, label in (("tql_2g", "2G"), ("tql_4g_xl", "4G XL"), ("tql_4g_sf", "4G SF")):
        bl = blocks[key]
        for i, b in enumerate(bl, 1):
            n = len(_criteria(b))
            lines += [f"=== {label} — query {i}/{len(bl)} ({n} kriteria) ===", b, ""]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return {k: [len(_criteria(b)) for b in v] for k, v in blocks.items()}


# ── [F4] blok 4G SF hanya cell SF (8 Okt 2026) ──────────────────────────────
def sf_only(result: dict) -> tuple[dict, int, int]:
    """Mesin lama menaruh SEMUA cell 4G di blok SF (nama lengkap per cell). Cell yang punya parent XL
    (mis. BD4G18_4511288E_4 → 4511288E) sudah tercakup blok 4G XL ('MO Entity ID contains 4511288E'
    menarik semua child-nya), jadi di blok SF hanya disisakan cell tanpa parent XL — cell bernama SF
    (ZJKT2DM6827-11, NJKTLEZ_…). Mesin lama TIDAK diubah (golden master app_gui tetap identik).
    Kembalikan (hasil baru, jumlah cell SF tersisa, jumlah cell XL yang dibuang dari blok SF)."""
    from core.legacy.engine_v19 import extract_base_entity
    crit = _criteria(result.get("tql_4g_sf", ""))
    keep, drop = [], 0
    for c in crit:
        m = _re.search(r"contains\s+'([^']*)'", c)
        name = m.group(1) if m else ""
        if name and extract_base_entity(name)[0]:
            drop += 1
        else:
            keep.append(c)
    # Cell SF bernama <parent>-<sektor> (ZJKT2DM6827-11, -12, …) diringkas jadi satu kriteria per parent
    # 'contains ZJKT2DM6827-' — tanda '-' di ujung mencegah ikut tertariknya parent lain yang lebih panjang.
    col = '"[4G Cell FDD_SF]MO Entity Name"'
    parents, sisa = [], []
    for c in keep:
        m = _re.search(r"contains\s+'([^']*)'", c)
        p = _re.match(r"^(.+-)\d{1,2}$", m.group(1)) if m else None
        if p:
            if p.group(1) not in parents:
                parents.append(p.group(1))
        else:
            sisa.append(c)
    crit2 = [f"{col} contains '{x}'" for x in parents] + sisa
    out = dict(result, tql_4g_sf=" or\n".join(crit2))
    return out, len(keep), drop
