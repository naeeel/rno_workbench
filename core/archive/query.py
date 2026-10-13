# [F1] dipindah dari arsip_kpi_pmows/pmows_query.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
pmows_query.py — Lapis 2: query, rollup, dan ekspor
====================================================

Membaca arsip Parquet hasil pmows_ingest.py. Tidak pernah menulis ke arsip.

Aturan agregasi yang dipakai di sini (dan alasannya):

  rasio  = SUM(Num) / SUM(Den)        <- BUKAN AVG(rasio per cell).
           Rata-rata dari persentase per cell memberi bobot sama pada cell
           bertrafik besar dan kecil, jadi hasilnya salah begitu digabung
           ke level site/cluster/hari.
  counter= SUM(nilai)                 <- payload, trafik, attempt
  KPI jadi = tidak diagregasi         <- indikator model KPI sudah berupa
           rasio; dipakai hanya untuk validasi silang di level yang sama.

Subperintah:
    check    laporan cakupan & lubang tanggal
    catalog  metrik apa saja yang tersedia di arsip
    metric   tarik satu metrik (hourly / daily)
    bh       profil busy hour 24 jam
    export   tulis hasil ke xlsx (template chart dipertahankan)
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import duckdb

ARCHIVE_GLOB = "{archive}/**/*.parquet"


# Skema arsip. Dipakai untuk membuat view kosong saat arsip belum berisi,
# supaya semua query mengembalikan 0 baris alih-alih melempar IOException.
ARCHIVE_SCHEMA = [
    ("date", "DATE"), ("tech", "VARCHAR"), ("grain", "VARCHAR"),
    ("time", "TIMESTAMP"), ("hour", "TINYINT"), ("day_complete", "BOOLEAN"),
    ("entity", "VARCHAR"), ("site_id", "VARCHAR"), ("cluster", "VARCHAR"),
    ("band", "VARCHAR"), ("operator", "VARCHAR"), ("vendor", "VARCHAR"),
    ("system", "VARCHAR"), ("txrx_mode", "VARCHAR"),
    ("indicator_code", "VARCHAR"), ("indicator_name", "VARCHAR"),
    ("base_metric", "VARCHAR"), ("role", "VARCHAR"), ("model_type", "VARCHAR"),
    ("value", "DOUBLE"), ("source", "VARCHAR"), ("batch_id", "VARCHAR"),
    ("ingested_at", "TIMESTAMP"), ("msc", "VARCHAR"), ("site_source", "VARCHAR"),
]


def archive_is_empty(archive: Path) -> bool:
    """True kalau belum ada satu pun file Parquet di arsip."""
    return not any(archive.rglob("*.parquet")) if archive.exists() else True


def connect(archive: Path) -> duckdb.DuckDBPyConnection:
    """
    Buka koneksi dengan view `obs` di atas arsip.

    Arsip yang masih kosong bukan error — itu keadaan normal sebelum ingest
    pertama. read_parquet melempar IOException kalau tidak ada file yang
    cocok, jadi untuk kasus itu dibuat view kosong berskema sama.
    """
    connection = duckdb.connect()
    if archive_is_empty(archive):
        columns = ", ".join(f"CAST(NULL AS {kind}) AS {name}"
                            for name, kind in ARCHIVE_SCHEMA)
        connection.execute(f"CREATE VIEW obs AS SELECT {columns} WHERE FALSE")
        return connection

    connection.execute(
        f"""
        CREATE VIEW obs AS
        SELECT * FROM read_parquet('{ARCHIVE_GLOB.format(archive=archive.as_posix())}',
                                   hive_partitioning = 1, union_by_name = true)
        """
    )
    return connection


def where_clause(args) -> tuple[str, list]:
    clauses, params = ["tech = ?"], [args.tech]
    # grain WAJIB difilter: 1H, 1d, dan BH memuat baris untuk tanggal yang sama.
    # Tanpa filter, satu hari akan dihitung tiga kali.
    clauses.append("grain = ?")
    params.append(getattr(args, "grain", None) or "1H")
    if getattr(args, "start", None):
        clauses.append("date >= ?")
        params.append(args.start)
    if getattr(args, "end", None):
        clauses.append("date <= ?")
        params.append(args.end)
    if getattr(args, "site", None):
        # Cocok sebagian, seperti kotak filter di Excel: mengetik "4451" atau
        # "BGR" sudah menyaring. Kalau harus sama persis, pengguna yang
        # mengetik sebagian akan mendapat nol baris tanpa tahu sebabnya.
        clauses.append("site_id ILIKE '%' || ? || '%'")
        params.append(args.site)
    if getattr(args, "band", None):
        clauses.append("CAST(band AS VARCHAR) = ?")
        params.append(str(args.band))
    if getattr(args, "cluster", None):
        # Cocok sebagian, sama seperti site_id.
        clauses.append("cluster ILIKE '%' || ? || '%'")
        params.append(args.cluster)
    return " AND ".join(clauses), params


# ---------------------------------------------------------------------------
# Inti: satu metrik -> satu deret waktu
# ---------------------------------------------------------------------------

METRIC_SQL = """
WITH filtered AS (
    SELECT * FROM obs WHERE {where} AND base_metric = ?
),
pivoted AS (
    SELECT {bucket} AS bucket, {group_expr}
           SUM(CASE WHEN role = 'NUM' THEN value END) AS num,
           SUM(CASE WHEN role = 'DEN' THEN value END) AS den,
           SUM(CASE WHEN role NOT IN ('NUM','DEN') THEN value END)  AS scalar_sum,
           AVG(CASE WHEN role NOT IN ('NUM','DEN') THEN value END)  AS scalar_avg,
           COUNT(DISTINCT entity)                     AS cells,
           COUNT(value)                               AS observations,
           BOOL_AND(CAST(day_complete AS BOOLEAN) OR grain <> '1H')   AS complete,
           STRING_AGG(DISTINCT source, '+')                           AS src_agg
    FROM filtered
    GROUP BY ALL
)
SELECT bucket, {group_cols}
       CASE WHEN den > 0 THEN num / den ELSE {scalar} END AS value,
       num, den, cells, observations,
       CASE WHEN complete THEN '' ELSE 'PARSIAL' END AS status{source_col}
FROM pivoted
ORDER BY bucket, {group_cols_order}
"""


# Metrik yang namanya berbau rasio tapi tidak punya pasangan Num/Den.
# Untuk ini SUM hampir pasti salah; peringatkan, jangan diam-diam menjumlahkan.
RATIO_LIKE = re.compile(r"rate|ratio|_NAV|RSSI|CQI|%|availab", re.I)


def warn_if_ratio_like(args, frame) -> None:
    """Peringatkan hanya kalau pasangan Num/Den memang tidak ada di arsip."""
    has_den = "den" in frame.columns and frame["den"].notna().any()
    if not has_den and getattr(args, "agg", "sum") == "sum" and RATIO_LIKE.search(args.metric):
        print(f"  ! '{args.metric}' terlihat seperti rasio tapi tidak punya Num/Den "
              f"di arsip. Nilai di bawah adalah PENJUMLAHAN. Pakai --agg avg bila "
              f"yang dimaksud rata-rata, atau tarik pasangan Num/Den-nya dari model MPI.\n")


def run_metric(connection, args, bucket: str) -> duckdb.DuckDBPyRelation:
    where, params = where_clause(args)
    group_by = args.by or []
    group_expr = "".join(f"{column}," for column in group_by)
    group_cols = "".join(f"{column}," for column in group_by)
    order = ", ".join(group_by) if group_by else "1"

    scalar = "scalar_avg" if getattr(args, "agg", "sum") == "avg" else "scalar_sum"
    # Kalau pengguna sudah mengelompokkan per source, jangan tambahkan kolom
    # agregat source lagi — hasilnya dua kolom bernama sama.
    source_col = "" if "source" in group_by else ", src_agg AS source"
    sql = METRIC_SQL.format(
        where=where, bucket=bucket, group_expr=group_expr,
        group_cols=group_cols, group_cols_order=order, scalar=scalar,
        source_col=source_col,
    )
    return connection.execute(sql, [*params, args.metric])


# ---------------------------------------------------------------------------
# Subperintah
# ---------------------------------------------------------------------------


def cmd_check(connection, args) -> None:
    print("Cakupan arsip per teknologi dan tanggal\n")
    connection.execute(
        """
        SELECT tech, grain, date,
               COUNT(DISTINCT entity)       AS cells,
               COUNT(DISTINCT hour)         AS hours,
               COUNT(DISTINCT indicator_code) AS indicators,
               COUNT(value)                 AS values_present,
               CASE WHEN ANY_VALUE(grain) <> '1H' THEN ''
                    WHEN BOOL_AND(CAST(day_complete AS BOOLEAN)) THEN ''
                    ELSE 'PARSIAL' END AS status,
               STRING_AGG(DISTINCT source, '+') AS source,
               MAX(ingested_at)             AS last_ingest
        FROM obs GROUP BY tech, grain, date ORDER BY tech, grain, date
        """
    ).df().pipe(lambda d: print(d.to_string(index=False)))

    print("\nLubang tanggal (hari tanpa data di antara tanggal pertama dan terakhir):")
    gaps = connection.execute(
        """
        WITH bounds AS (SELECT tech, grain, MIN(date) lo, MAX(date) hi FROM obs GROUP BY tech, grain),
        calendar AS (
            SELECT b.tech, b.grain,
                   UNNEST(generate_series(b.lo, b.hi, INTERVAL 1 DAY))::DATE AS date
            FROM bounds b
        )
        SELECT c.tech, c.grain, c.date FROM calendar c
        LEFT JOIN (SELECT DISTINCT tech, grain, date FROM obs) o
               ON o.tech = c.tech AND o.grain = c.grain AND o.date = c.date
        WHERE o.date IS NULL ORDER BY c.tech, c.grain, c.date
        """
    ).df()
    print("  (tidak ada)" if gaps.empty else gaps.to_string(index=False))

    print("\nJam yang tidak lengkap (bukan 24 jam):")
    partial = connection.execute(
        """
        SELECT tech, grain, date, COUNT(DISTINCT hour) AS hours FROM obs
        GROUP BY tech, date HAVING COUNT(DISTINCT hour) <> 24 ORDER BY tech, date
        """
    ).df()
    print("  (tidak ada)" if partial.empty else partial.to_string(index=False))

    ledger = Path(args.archive) / "_ledger.jsonl"
    if ledger.exists():
        records = [json.loads(line) for line in ledger.read_text().splitlines()]
        rejected = [r for r in records if r.get("status") == "rejected"]
        print(f"\nLedger: {len(records)} entri, {len(rejected)} ditolak")
        for record in rejected[-5:]:
            print(f"  ! {record['file']}: {record['reason']}")


def cmd_catalog(connection, args) -> None:
    connection.execute(
        """
        SELECT tech, grain, base_metric,
               STRING_AGG(DISTINCT role, '+' ORDER BY role) AS roles,
               CASE WHEN BOOL_OR(role='NUM') AND BOOL_OR(role='DEN')
                    THEN 'rasio' ELSE 'counter' END AS jenis,
               COUNT(value) AS values_present
        FROM obs GROUP BY tech, grain, base_metric
        HAVING COUNT(value) > 0 ORDER BY tech, grain, base_metric
        """
    ).df().pipe(lambda d: print(d.to_string(index=False)))


def cmd_metric(connection, args) -> None:
    bucket = "date" if args.level == "daily" else "time"
    result = run_metric(connection, args, bucket).df()
    if result.empty:
        print("Tidak ada data. Cek nama metrik dengan subperintah 'catalog'.")
        return
    warn_if_ratio_like(args, result)
    print(result.to_string(index=False))
    if args.out:
        write_output(result, Path(args.out), args.sheet)


def cmd_bh(connection, args) -> None:
    result = run_metric(connection, args, "hour").df()
    if result.empty:
        print("Tidak ada data.")
        return
    warn_if_ratio_like(args, result)
    print(result.to_string(index=False))
    peak = result.loc[result["value"].idxmax()]
    print(f"\nBusy hour: jam {int(peak['bucket']):02d}:00  nilai={peak['value']:,.2f}")
    if args.out:
        write_output(result, Path(args.out), args.sheet)


def write_output(frame, path: Path, sheet: str) -> None:
    """
    Tulis ke xlsx lewat ekstensi excel DuckDB dengan mode 'replace': posisi
    sheet, id internal, dan path-nya dipertahankan, sehingga chart, defined
    name, dan pivot cache di workbook template tetap valid.
    """
    if path.suffix.lower() != ".xlsx":
        frame.to_csv(path, index=False)
        print(f"\n-> {path}")
        return

    connection = duckdb.connect()
    try:
        connection.execute("INSTALL excel; LOAD excel;")
        connection.register("result", frame)
        mode = "replace" if path.exists() else "create"
        connection.execute(
            f"COPY result TO '{path.as_posix()}' "
            f"(FORMAT xlsx, HEADER true, SHEET '{sheet}', MODE '{mode}')"
        )
        print(f"\n-> {path} (sheet '{sheet}', mode {mode})")
    except Exception as error:
        fallback = path.with_suffix(".csv")
        frame.to_csv(fallback, index=False)
        print(f"\n! ekstensi excel tidak tersedia ({str(error)[:80]})")
        print(f"-> jatuh ke {fallback}. Jalankan 'INSTALL excel;' sekali "
              f"di komputer yang punya akses internet.")
    finally:
        connection.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Query arsip PMOWS")
    parser.add_argument("--archive", default="./archive")
    subparsers = parser.add_subparsers(dest="command", required=True)

    subparsers.add_parser("check")
    subparsers.add_parser("catalog")

    for name in ("metric", "bh"):
        sub = subparsers.add_parser(name)
        sub.add_argument("--tech", required=True)
        sub.add_argument("--metric", required=True)
        sub.add_argument("--start"), sub.add_argument("--end")
        sub.add_argument("--site"), sub.add_argument("--band")
        sub.add_argument("--by", nargs="*", default=[],
                         help="kolom pengelompokan, mis. site_id band entity")
        sub.add_argument("--out"), sub.add_argument("--sheet", default="DATA")
        sub.add_argument("--grain", choices=["1H", "1d", "BH"], default="1H",
                         help="granularitas sumber; default 1H")
        sub.add_argument("--agg", choices=["sum", "avg"], default="sum",
                         help="cara agregasi metrik tanpa pasangan Num/Den")
        if name == "metric":
            sub.add_argument("--level", choices=["hourly", "daily"], default="daily")

    args = parser.parse_args()
    connection = connect(Path(args.archive))
    {"check": cmd_check, "catalog": cmd_catalog,
     "metric": cmd_metric, "bh": cmd_bh}[args.command](connection, args)


if __name__ == "__main__":
    main()
