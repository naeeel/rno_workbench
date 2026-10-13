"""
core/catalog.py — katalog indikator PMOWS (dipindah dari arsip_kpi_pmows/build_indicator_catalog.py).

Fungsi pembangun (build, read_zip, parse_tables, split_role, ...) TIDAK diubah
(aturan F1: pindah dulu, refactor sesudah gerbang). Tambahan F0 ada di bagian
bawah: load(), techs(), detect_tech(kolom), family(kode).
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# Pemetaan nama file zip -> teknologi. Tambahkan 5G di sini saat mapping-nya ada.
# --------------------------------------------------------------------------
TECH_PATTERNS: list[tuple[str, str]] = [
    (r"2G_Cell", "2G"),
    (r"4G_FDD_SF", "4G_SF"),
    (r"4G_FDD", "4G_XL"),
    (r"5G", "5G"),
]

MODEL_PATTERNS: list[tuple[str, str]] = [
    (r"^KPI_", "KPI"),
    (r"^MPI_", "MPI"),
]

# Urutan granularitas dari paling halus ke paling kasar.
AGG_ORDER = ["15m", "1H", "1d", "1W", "1M", "1Q", "1Y"]

# Dugaan retensi berdasarkan suffix nama tabel (t_mpp_<id>_<suffix>_<hash>_0).
# BELUM dikonfirmasi ke admin PMOWS - lihat catatan di README.
RETENTION_HINT = {"1d": "~1 hari", "1w": "~1 minggu", "1m": "~1 bulan", "1y": "~1 tahun"}

# Akhiran nama indikator -> peran dalam perhitungan.
ROLE_SUFFIXES: list[tuple[str, str]] = [
    (r"_Num$", "NUM"),
    (r"_Num_AVG$", "NUM"),
    (r"_Den$", "DEN"),
    (r"_Denom$", "DEN"),
    (r"_KPI$", "KPI"),
    (r"_MPI$", "MPI"),
]


def detect(name: str, patterns: list[tuple[str, str]], default: str) -> str:
    for pattern, value in patterns:
        if re.search(pattern, name):
            return value
    return default


def clean_name(raw: str) -> str:
    """Normalisasi nama indikator: buang NBSP dan spasi ganda."""
    return re.sub(r"\s+", " ", str(raw).replace("\xa0", " ")).strip()


def split_role(name: str) -> tuple[str, str]:
    """
    Pisahkan nama indikator jadi (metrik dasar, peran).

    Akhiran model (_KPI / _MPI) dibuang LEBIH DULU, baru akhiran peran.
    Tanpa urutan ini, '4G_Average TA Num_MPI' akan terbaca perannya MPI
    dan metrik dasarnya '4G_Average TA Num' — sehingga tidak pernah
    berpasangan dengan '4G_Average TA Den_MPI'.
    """
    stem = name
    model_suffix = None
    match = re.search(r"_(KPI|MPI)$", stem)
    if match:
        model_suffix = match.group(1)
        stem = stem[: match.start()].strip()

    # Pemisahnya bisa '_' atau spasi, dan boleh ada pembeda di belakang:
    #   '4G_Average TA Num'           -> ('4G_Average TA', NUM)
    #   '4G_UL RSSI_Denom'            -> ('4G_UL RSSI', DEN)
    #   '4G_Cell_VoLTE CSSR_Num 1'    -> ('4G_Cell_VoLTE CSSR 1', NUM)
    #   'RRC User ..._Num_AVG'        -> ('RRC User ... AVG', NUM)
    # 'DeNum' adalah ejaan asli PMOWS untuk denominator (mis.
    # 'S1 Success rate_DeNum'). Tanpa dicantumkan di sini, kolom itu terbaca
    # sebagai nilai skalar dan pasangannya tidak pernah ketemu.
    role_match = re.search(
        r"[_ ](Num|Den|Denom|DeNum|Numerator|Denominator)(?:[_ ](AVG|V?\d+))?\s*$", stem, flags=re.I
    )
    if role_match:
        base = stem[: role_match.start()].strip()
        qualifier = role_match.group(2)
        if qualifier:
            base = f"{base} {qualifier}"
        role = "NUM" if role_match.group(1).lower() in ("num", "numerator") else "DEN"
        return base, role

    return stem, model_suffix or "VALUE"


def read_zip(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Ambil dua CSV di dalam satu zip export."""
    indicators = tables = None
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            if not member.lower().endswith(".csv"):
                continue
            with archive.open(member) as handle:
                frame = pd.read_csv(handle, encoding="utf-8-sig")
            if "Indicator Name" in frame.columns:
                indicators = frame
            elif "Big Data Model Name" in frame.columns:
                tables = frame
    if indicators is None or tables is None:
        raise ValueError(f"{path.name}: struktur zip tidak dikenali")
    return indicators, tables


def parse_tables(tables: pd.DataFrame) -> pd.DataFrame:
    """Ubah file tabel jadi baris (indicator_code, agg, table_name, retensi)."""
    rows: list[dict] = []
    for _, record in tables.iterrows():
        agg = re.search(r"'([^']+)'", str(record["Aggregation"]))
        if not agg:
            continue
        table_name = str(record["Table Name"])
        suffix = re.search(r"_(\d+[a-z])_", table_name)
        codes = {
            token
            for token in str(record["Properties"]).split("|")
            if token.startswith("ind_") and not token.endswith(("_expt", "_recv"))
        }
        for code in codes:
            rows.append(
                {
                    "indicator_code": code,
                    "agg": agg.group(1),
                    "table_name": table_name,
                    "retention_hint": RETENTION_HINT.get(
                        suffix.group(1) if suffix else "", "?"
                    ),
                }
            )
    return pd.DataFrame(rows)


def build(zip_dir: Path) -> pd.DataFrame:
    catalog: list[pd.DataFrame] = []

    zips = sorted(zip_dir.glob("*.zip"))
    if not zips:
        raise SystemExit(f"Tidak ada file zip di {zip_dir}")

    for zip_path in zips:
        stem = zip_path.stem
        tech = detect(stem, TECH_PATTERNS, "UNKNOWN")
        model = detect(stem, MODEL_PATTERNS, "UNKNOWN")
        if tech == "UNKNOWN" or model == "UNKNOWN":
            print(f"  ! dilewati (tidak dikenali): {zip_path.name}")
            continue

        indicators, tables = read_zip(zip_path)
        placement = parse_tables(tables)

        # Hanya indikator yang benar-benar punya tabel di model ini yang dicatat.
        # Daftar indikator identik antara zip KPI dan MPI; tabelnya yang membedakan.
        indicators = indicators.rename(
            columns={
                "Indicator Big Data Model Name": "indicator_code",
                "Indicator Name": "indicator_name",
                "Indicator Set": "indicator_set",
                "Indicator Code": "indicator_long_code",
                "Mo Type Name": "mo_type",
                "Mo Type Code": "mo_type_code",
            }
        )
        merged = indicators.merge(placement, on="indicator_code", how="inner")
        if merged.empty:
            continue

        merged["indicator_name"] = merged["indicator_name"].map(clean_name)
        merged["tech"] = tech
        merged["model_type"] = model
        catalog.append(merged)

    if not catalog:
        raise SystemExit("Tidak ada data yang berhasil dibaca.")

    frame = pd.concat(catalog, ignore_index=True)

    # Satu baris per (tech, model, indicator); level agregasi digabung jadi satu kolom.
    grouped = (
        frame.groupby(
            [
                "tech",
                "model_type",
                "mo_type",
                "indicator_set",
                "indicator_name",
                "indicator_code",
            ],
            as_index=False,
        )
        .agg(
            agg_levels=("agg", lambda s: sorted(set(s), key=_agg_key)),
            retention_hint=("retention_hint", lambda s: s.mode().iat[0]),
        )
    )

    hourly = (
        frame[frame["agg"] == "1H"][["indicator_code", "model_type", "table_name"]]
        .drop_duplicates()
        .groupby(["indicator_code", "model_type"], as_index=False)
        .agg(table_1h=("table_name", lambda s: sorted(set(s))))
    )
    grouped = grouped.merge(hourly, on=["indicator_code", "model_type"], how="left")

    grouped["has_1h"] = grouped["agg_levels"].apply(lambda levels: "1H" in levels)
    grouped["has_15m"] = grouped["agg_levels"].apply(lambda levels: "15m" in levels)
    grouped["is_plmn"] = grouped["indicator_name"].str.contains(
        "PLMN", case=False, na=False
    )
    grouped[["base_metric", "role"]] = grouped["indicator_name"].apply(
        lambda name: pd.Series(split_role(name))
    )
    grouped["agg_levels"] = grouped["agg_levels"].apply(",".join)
    grouped["table_1h"] = grouped["table_1h"].apply(
        lambda value: ",".join(value) if isinstance(value, list) else ""
    )

    return grouped.sort_values(
        ["tech", "model_type", "indicator_set", "indicator_name"]
    ).reset_index(drop=True)


def _agg_key(level: str) -> int:
    return AGG_ORDER.index(level) if level in AGG_ORDER else 99




# ════════════════════════════════════════════════════════════════════════════
#  Tambahan F0: akses katalog dari kode lain
# ════════════════════════════════════════════════════════════════════════════
EXPECTED_TECHS = ("2G", "4G_XL", "4G_SF", "5G")
DEFAULT_PATH = Path(__file__).resolve().parent.parent / "data" / "indicator_catalog.parquet"
_CACHE: dict[str, pd.DataFrame] = {}


def load(path: Path | str | None = None) -> pd.DataFrame:
    """Baca katalog (parquet); dicache per path."""
    p = Path(path or DEFAULT_PATH)
    key = str(p.resolve())
    if key not in _CACHE:
        if not p.exists():
            from core.runtime import DataTidakAda
            raise DataTidakAda(f"katalog indikator tidak ada: {p}")
        df = pd.read_parquet(p)
        df["_norm"] = df["indicator_name"].map(lambda s: clean_name(s).lower())
        _CACHE[key] = df
    return _CACHE[key]


def techs(df: pd.DataFrame | None = None) -> dict[str, int]:
    df = load() if df is None else df
    return df["tech"].value_counts().to_dict()


def detect_tech(columns, df: pd.DataFrame | None = None, min_hits: int = 3) -> tuple[str | None, str]:
    """Tebak teknologi file tarikan dari nama kolomnya (bukan dari nama file).
    Kembalikan (tech, alasan). None bila tidak meyakinkan atau seri."""
    df = load() if df is None else df
    cols = {clean_name(c).lower() for c in columns if str(c).strip()}
    hits = {t: len(cols & set(g["_norm"])) for t, g in df.groupby("tech")}
    ranked = sorted(hits.items(), key=lambda kv: -kv[1])
    if not ranked or ranked[0][1] < min_hits:
        return None, f"kecocokan kolom terlalu sedikit ({ranked[:3]})"
    if len(ranked) > 1 and ranked[1][1] == ranked[0][1]:
        return None, f"seri antara {ranked[0][0]} dan {ranked[1][0]} ({ranked[0][1]} kolom)"
    t, n = ranked[0]
    return t, f"{n}/{len(cols)} kolom cocok ke katalog {t}; berikutnya {ranked[1] if len(ranked) > 1 else '-'}"


def family(code_or_name: str, df: pd.DataFrame | None = None) -> pd.DataFrame:
    """Semua indikator satu keluarga (metrik dasar sama: KPI + NUM + DEN), dicari
    lewat indicator_code atau nama."""
    df = load() if df is None else df
    hit = df[(df["indicator_code"] == code_or_name) | (df["_norm"] == clean_name(code_or_name).lower())]
    if hit.empty:
        return hit
    keys = set(zip(hit["tech"], hit["base_metric"]))
    m = df[[(t, b) in keys for t, b in zip(df["tech"], df["base_metric"])]]
    return m.drop(columns="_norm").sort_values(["tech", "role", "indicator_name"])


def add_observed(tech: str, names, source: str, mo_type: str = "observed", base: pd.DataFrame | None = None) -> pd.DataFrame:
    """[F4] Tambah indikator yang TERLIHAT di tarikan nyata tapi tidak ada di katalog resmi
    (mis. 5G level sel '5G_*' — katalog resmi hanya memuat 20 indikator PLMN).
    Baris diberi model_type='OBSERVED' dan indicator_set=sumber, supaya asalnya jelas."""
    base = load().drop(columns="_norm") if base is None else base
    have = set(zip(base["tech"], base["indicator_name"]))
    ident = re.compile(r"^(Time|MOEntity|TowerID|Tower|Band|Vendor|System|Operator|TxRxMode|Kecamatan|Cell Info|Cluster)$",
                       re.I)
    rows = []
    for n in dict.fromkeys(str(x).strip() for x in names):
        if not n or ident.match(n) or n.startswith("(") or (tech, n) in have:
            continue
        b, role = split_role(n)
        rows.append({"tech": tech, "model_type": "OBSERVED", "mo_type": mo_type, "indicator_set": source,
                     "indicator_name": n, "indicator_code": "", "agg_levels": "", "retention_hint": "",
                     "table_1h": "", "has_1h": True, "has_15m": False, "is_plmn": "PLMN" in n.upper(),
                     "base_metric": b, "role": role})
    out = pd.concat([base, pd.DataFrame(rows)], ignore_index=True) if rows else base
    return out.sort_values(["tech", "model_type", "indicator_set", "indicator_name"]).reset_index(drop=True)


def _canonical_zip_name(path: Path) -> str | None:
    """Nama baku 'KPI_<mo>.zip' / 'MPI_<mo>.zip' dari ISI zip, bukan nama berkas.
    Ekspor PMOWS tidak selalu diberi awalan KPI_/MPI_ (mis. '5G_DUCell_Operator_...zip'
    ternyata model MPI) dan sering diberi awalan angka dari browser."""
    indicators, tables = read_zip(path)
    model = str(tables["Model Type"].dropna().iloc[0]).strip().upper()
    mo = str(indicators["Mo Type Name"].dropna().iloc[0]).strip()
    tech = detect(mo.replace(" ", "_"), TECH_PATTERNS, "UNKNOWN")
    if tech == "UNKNOWN" and mo.upper().startswith("5G"):
        tech = "5G"
    if model not in ("KPI", "MPI") or tech == "UNKNOWN":
        return None
    tag = {"2G": "2G_Cell", "4G_SF": "4G_FDD_SF", "4G_XL": "4G_FDD", "5G": ""}[tech]
    mo_slug = re.sub(r"[^A-Za-z0-9]+", "_", mo)
    return f"{model}_{tag + '_' if tag else ''}{mo_slug}.zip"


def add_zips(zip_paths, base: pd.DataFrame | None = None) -> pd.DataFrame:
    """Tambah/ganti teknologi di katalog dari zip mapping PMOWS, tanpa perlu
    zip teknologi lain. Tech yang ada di zip baru menggantikan baris lamanya."""
    import shutil
    import tempfile
    base = load().drop(columns="_norm") if base is None else base
    with tempfile.TemporaryDirectory() as tmp:
        for z in map(Path, zip_paths):
            name = _canonical_zip_name(z)
            if name is None:
                raise ValueError(f"{z.name}: model/tech tidak dikenali dari isi zip")
            shutil.copy(z, Path(tmp) / name)
        new = build(Path(tmp))
    keep = base[~base["tech"].isin(new["tech"].unique())]
    out = pd.concat([keep, new], ignore_index=True)
    return out.sort_values(["tech", "model_type", "indicator_set", "indicator_name"]).reset_index(drop=True)


def main() -> None:
    zip_dir = Path(sys.argv[1] if len(sys.argv) > 1 else ".")
    out_dir = Path(sys.argv[2] if len(sys.argv) > 2 else ".")
    out_dir.mkdir(parents=True, exist_ok=True)

    catalog = build(zip_dir)
    catalog.to_parquet(out_dir / "indicator_catalog.parquet", index=False)
    catalog.to_csv(out_dir / "indicator_catalog.csv", index=False)

    print(f"\nKatalog: {len(catalog)} baris -> {out_dir}")
    print("\nIndikator per teknologi dan model:")
    print(
        catalog.pivot_table(
            index="tech", columns="model_type", values="indicator_code", aggfunc="count"
        )
        .fillna(0)
        .astype(int)
        .to_string()
    )
    print("\nTersedia di level 1H:")
    print(
        catalog[catalog["has_1h"]]
        .groupby(["tech", "model_type"])
        .size()
        .to_string()
    )
    print("\nPasangan Num/Den yang lengkap (siap jadi rasio):")
    pairs = (
        catalog[catalog["role"].isin(["NUM", "DEN"])]
        .groupby(["tech", "base_metric"])["role"]
        .nunique()
    )
    print(pairs[pairs == 2].groupby("tech").size().to_string())
    print("\nIndikator PLMN:")
    plmn = catalog[catalog["is_plmn"]]
    print(
        plmn.groupby(["tech", "model_type"]).size().to_string()
        if len(plmn)
        else "  (tidak ada)"
    )


if __name__ == "__main__":
    main()
