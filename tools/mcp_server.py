# [F1] dipindah dari arsip_kpi_pmows/mcp_server.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
mcp_server.py — arsip KPI PMOWS sebagai MCP server (stdio)
===========================================================

Membuka arsip Parquet yang sama dengan app_kpi_archive.py, tapi lewat
Model Context Protocol supaya bisa ditanya dengan bahasa biasa alih-alih
mengisi dropdown.

Semua tool BACA SAJA, kecuali `kpi_build_report` yang menulis satu file
Excel ke folder output. Tidak ada tool untuk ingest, menulis arsip, atau
menghapus apa pun — jalur itu tetap lewat GUI, di mana validasi dan ledger
berjalan penuh.

Jalankan:
    ARCHIVE=/path/ke/archive python mcp_server.py

Daftarkan di klien MCP (contoh konfigurasi stdio):
    {
      "command": "python",
      "args": ["D:/.../mcp_server.py"],
      "env": {"ARCHIVE": "D:/.../archive", "OUTPUT": "D:/.../output"}
    }
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Annotated, Any, Literal

from mcp.server import MCPServer
from mcp.types import ToolAnnotations
from pydantic import Field

import sys

APP_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(APP_DIR))

try:  # backend string Arrow pandas bisa crash di thread; matikan seperti di GUI
    import pandas as _pd

    _pd.set_option("future.infer_string", False)
except Exception:
    pass

ARCHIVE = Path(os.environ.get("ARCHIVE", APP_DIR / "archive"))
OUTPUT = Path(os.environ.get("OUTPUT", APP_DIR / "output"))
ROW_LIMIT = 500  # potong hasil besar; agen tidak perlu ribuan baris sekaligus

server = MCPServer(
    name="pmows-kpi-archive",
    title="Arsip KPI PMOWS",
    version="0.1.0",
    instructions=(
        "Arsip KPI radio (2G / 4G XL / 4G SF / 5G) hasil tarikan PMOWS, disimpan "
        "sebagai Parquet per teknologi, granularitas, dan tanggal.\n\n"
        "ALUR YANG DISARANKAN: panggil kpi_scope dulu untuk tahu teknologi, "
        "granularitas, dan rentang tanggal yang tersedia; lalu kpi_metrics untuk "
        "nama metrik yang sah; baru kpi_query.\n\n"
        "GRANULARITAS (grain): '1H' data per jam, '1d' data harian, 'BH' satu baris "
        "per sel per hari pada jam tersibuk. Ketiganya memuat baris untuk tanggal "
        "yang sama, jadi grain HARUS dipilih — jangan menggabungkannya.\n\n"
        "CARA ANGKA DIHITUNG: metrik rasio dihitung SUM(Num)/SUM(Den) pada tiap "
        "titik waktu, bukan rata-rata persentase per sel. Jangan merata-ratakan "
        "kembali kolom value hasil query untuk mendapat angka periode yang lebih "
        "panjang — jalankan query ulang dengan rentang yang diinginkan.\n\n"
        "HARI PARSIAL: kolom status berisi 'PARSIAL' untuk hari yang belum penuh "
        "24 jam. Hari seperti itu selalu tampak seperti penurunan tajam; jangan "
        "dipakai sebagai pembanding tren."
    ),
)


# ---------------------------------------------------------------------------
# Utilitas
# ---------------------------------------------------------------------------
def _connect():
    from core.archive import query as pq

    return pq.connect(ARCHIVE)


def _empty_archive_hint() -> dict[str, Any]:
    return {
        "error": "arsip_kosong",
        "message": f"Tidak ada file Parquet di {ARCHIVE}.",
        "next_step": "Masukkan tarikan PMOWS lewat tab Data di app_kpi_archive.py, "
                     "atau setel variabel lingkungan ARCHIVE ke folder yang benar.",
    }


def _frame_to_rows(frame, limit: int = ROW_LIMIT) -> dict[str, Any]:
    total = len(frame)
    trimmed = frame.head(limit)
    rows = [
        {key: (None if value != value else value) if isinstance(value, float) else
         (str(value) if hasattr(value, "isoformat") else value)
         for key, value in record.items()}
        for record in trimmed.to_dict("records")
    ]
    payload: dict[str, Any] = {"row_count": total, "rows": rows}
    if total > limit:
        payload["truncated"] = True
        payload["note"] = (f"Ditampilkan {limit} dari {total} baris. Persempit "
                           f"rentang tanggal, atau pakai group_by yang lebih kasar.")
    return payload


class _Args:
    pass


# ---------------------------------------------------------------------------
# Tool
# ---------------------------------------------------------------------------
@server.tool(
    name="kpi_scope",
    description=(
        "Daftar isi arsip: teknologi, granularitas (1H/1d/BH), rentang tanggal, dan "
        "jumlah hari per kombinasi. Panggil ini LEBIH DULU sebelum kpi_query supaya "
        "tidak menanyakan kombinasi yang tidak ada isinya."
    ),
    annotations=ToolAnnotations(readOnlyHint=True, destructiveHint=False,
                                idempotentHint=True, openWorldHint=False),
)
def kpi_scope() -> dict[str, Any]:
    from core.archive import query as pq

    if pq.archive_is_empty(ARCHIVE):
        return _empty_archive_hint()
    connection = _connect()
    try:
        frame = connection.execute("""
            SELECT tech, grain,
                   MIN(date)::VARCHAR         AS first_date,
                   MAX(date)::VARCHAR         AS last_date,
                   COUNT(DISTINCT date)       AS days,
                   COUNT(DISTINCT entity)     AS cells,
                   STRING_AGG(DISTINCT source, '+') AS sources
            FROM obs GROUP BY tech, grain ORDER BY tech, grain
        """).df()
    finally:
        connection.close()
    return {"archive": str(ARCHIVE), **_frame_to_rows(frame)}


@server.tool(
    name="kpi_metrics",
    description=(
        "Nama metrik yang sah untuk satu teknologi dan granularitas, beserta "
        "jenisnya: 'rasio' (punya Num dan Den, dihitung SUM/SUM) atau 'skalar' "
        "(dijumlah atau dirata-rata). Pakai nilai kolom metric persis seperti "
        "tertulis saat memanggil kpi_query."
    ),
    annotations=ToolAnnotations(readOnlyHint=True, destructiveHint=False,
                                idempotentHint=True, openWorldHint=False),
)
def kpi_metrics(
    tech: Annotated[str, Field(description="Teknologi, mis. '4G_XL', '4G_SF', '2G', '5G'")],
    grain: Annotated[Literal["1H", "1d", "BH"], Field(description="Granularitas sumber")] = "1H",
    contains: Annotated[str | None, Field(
        description="Saring nama metrik yang memuat teks ini, mis. 'Payload'")] = None,
) -> dict[str, Any]:
    from core.archive import query as pq

    if pq.archive_is_empty(ARCHIVE):
        return _empty_archive_hint()
    connection = _connect()
    try:
        frame = connection.execute("""
            SELECT base_metric AS metric,
                   CASE WHEN BOOL_OR(role = 'NUM') AND BOOL_OR(role = 'DEN')
                        THEN 'rasio' ELSE 'skalar' END AS kind,
                   COUNT(value) AS values_present
            FROM obs
            WHERE tech = ? AND grain = ? AND value IS NOT NULL
            GROUP BY base_metric ORDER BY base_metric
        """, [tech, grain]).df()
    finally:
        connection.close()

    if contains:
        frame = frame[frame["metric"].str.contains(contains, case=False, na=False)]
    if frame.empty:
        return {
            "error": "tidak_ada_metrik",
            "message": f"Tidak ada metrik untuk tech={tech} grain={grain}"
                       + (f" yang memuat '{contains}'" if contains else "") + ".",
            "next_step": "Panggil kpi_scope untuk melihat kombinasi tech dan grain "
                         "yang benar-benar ada di arsip.",
        }
    return _frame_to_rows(frame, limit=1000)


@server.tool(
    name="kpi_query",
    description=(
        "Deret waktu satu metrik. bucket='date' memberi satu baris per tanggal, "
        "'time' satu baris per jam, 'hour' profil 24 jam (0-23) untuk seluruh "
        "rentang. bucket 'time' dan 'hour' hanya masuk akal dengan grain '1H'. "
        "Metrik rasio dikembalikan sebagai SUM(num)/SUM(den); kolom num dan den "
        "ikut disertakan supaya bisa diagregasi ulang dengan benar."
    ),
    annotations=ToolAnnotations(readOnlyHint=True, destructiveHint=False,
                                idempotentHint=True, openWorldHint=False),
)
def kpi_query(
    tech: Annotated[str, Field(description="Teknologi, mis. '4G_XL'")],
    metric: Annotated[str, Field(
        description="Nama metrik persis dari kpi_metrics, mis. '4G_Total Payload GB'")],
    grain: Annotated[Literal["1H", "1d", "BH"], Field(
        description="Granularitas sumber")] = "1H",
    bucket: Annotated[Literal["date", "time", "hour"], Field(
        description="Sumbu waktu hasil")] = "date",
    start: Annotated[str | None, Field(description="Tanggal awal YYYY-MM-DD")] = None,
    end: Annotated[str | None, Field(description="Tanggal akhir YYYY-MM-DD")] = None,
    site_id: Annotated[str | None, Field(description="Saring satu site")] = None,
    band: Annotated[str | None, Field(description="Saring satu band, mis. '1800'")] = None,
    group_by: Annotated[list[str] | None, Field(
        description="Pecah jadi beberapa seri: site_id, band, entity, operator")] = None,
    agg: Annotated[Literal["sum", "avg"], Field(
        description="Cara agregasi metrik skalar tanpa Num/Den")] = "sum",
) -> dict[str, Any]:
    from core.archive import query as pq

    if pq.archive_is_empty(ARCHIVE):
        return _empty_archive_hint()

    args = _Args()
    args.tech, args.grain, args.metric = tech, grain, metric
    args.start, args.end = start, end
    args.site, args.band = site_id, band
    args.by = group_by or []
    args.agg = agg

    connection = _connect()
    try:
        frame = pq.run_metric(connection, args, bucket).df()
        if frame.empty:
            available = connection.execute(
                "SELECT DISTINCT grain FROM obs WHERE tech = ? ORDER BY grain",
                [tech]).df()["grain"].tolist()
            return {
                "error": "tidak_ada_data",
                "message": f"Tidak ada baris untuk tech={tech} grain={grain} "
                           f"metric='{metric}' pada {start} .. {end}.",
                "grains_available_for_tech": available,
                "next_step": "Periksa nama metrik lewat kpi_metrics, dan rentang "
                             "tanggal lewat kpi_scope. Untuk bucket 'time' atau "
                             "'hour', grain harus '1H'.",
            }
    finally:
        connection.close()

    partial = int((frame["status"].astype(str).str.strip() != "").sum()) \
        if "status" in frame.columns else 0
    is_ratio = "den" in frame.columns and frame["den"].notna().any()

    payload = _frame_to_rows(frame)
    payload["metric"] = metric
    payload["kind"] = "rasio" if is_ratio else "skalar"
    payload["aggregation"] = ("SUM(num)/SUM(den) per titik waktu" if is_ratio
                              else f"{agg.upper()} nilai per titik waktu")
    if partial:
        payload["partial_buckets"] = partial
        payload["warning"] = (f"{partial} titik waktu berasal dari hari yang belum "
                              f"penuh 24 jam (status='PARSIAL'). Titik itu selalu "
                              f"tampak lebih rendah; jangan dipakai sebagai "
                              f"pembanding tren.")
    if bucket == "hour" and not frame.empty:
        peak = frame.loc[frame["value"].idxmax()]
        payload["peak_hour"] = int(peak["bucket"])
        payload["peak_value"] = float(peak["value"])
    return payload


@server.tool(
    name="kpi_coverage",
    description=(
        "Pemeriksaan integritas: cakupan per teknologi, granularitas, dan tanggal; "
        "tanggal yang bolong; hari yang belum penuh 24 jam; dan file yang ditolak "
        "saat ingest. Pakai ini untuk menjawab 'apakah datanya lengkap' sebelum "
        "menyimpulkan sesuatu dari angka."
    ),
    annotations=ToolAnnotations(readOnlyHint=True, destructiveHint=False,
                                idempotentHint=True, openWorldHint=False),
)
def kpi_coverage(
    tech: Annotated[str | None, Field(description="Batasi ke satu teknologi")] = None,
) -> dict[str, Any]:
    import json

    from core.archive import query as pq

    if pq.archive_is_empty(ARCHIVE):
        return _empty_archive_hint()

    where, params = ("WHERE tech = ?", [tech]) if tech else ("", [])
    connection = _connect()
    try:
        coverage = connection.execute(f"""
            SELECT tech, grain, date::VARCHAR AS date,
                   COUNT(DISTINCT entity)         AS cells,
                   COUNT(DISTINCT hour)           AS hours,
                   COUNT(DISTINCT indicator_code) AS indicators,
                   CASE WHEN ANY_VALUE(grain) <> '1H' THEN ''
                        WHEN BOOL_AND(CAST(day_complete AS BOOLEAN)) THEN ''
                        ELSE 'PARSIAL' END        AS status,
                   STRING_AGG(DISTINCT source, '+') AS source
            FROM obs {where}
            GROUP BY tech, grain, date ORDER BY tech, grain, date
        """, params).df()
        gaps = connection.execute(f"""
            WITH bounds AS (SELECT tech, grain, MIN(date) lo, MAX(date) hi
                            FROM obs {where} GROUP BY tech, grain),
            calendar AS (SELECT b.tech, b.grain,
                                UNNEST(generate_series(b.lo, b.hi, INTERVAL 1 DAY))::DATE AS date
                         FROM bounds b)
            SELECT c.tech, c.grain, c.date::VARCHAR AS date FROM calendar c
            LEFT JOIN (SELECT DISTINCT tech, grain, date FROM obs) o
                   ON o.tech = c.tech AND o.grain = c.grain AND o.date = c.date
            WHERE o.date IS NULL ORDER BY 1, 2, 3
        """, params).df()
    finally:
        connection.close()

    result: dict[str, Any] = {
        "coverage": _frame_to_rows(coverage)["rows"],
        "coverage_row_count": len(coverage),
        "missing_dates": gaps.to_dict("records"),
        "partial_days": coverage[coverage["status"] == "PARSIAL"][
            ["tech", "grain", "date", "hours"]].to_dict("records"),
    }

    ledger = ARCHIVE / "_ledger.jsonl"
    if ledger.exists():
        records = [json.loads(line) for line in
                   ledger.read_text(encoding="utf-8").splitlines()]
        rejected = [{"file": r.get("file"), "reason": r.get("reason")}
                    for r in records if r.get("status") == "rejected"]
        result["ingest_entries"] = len(records)
        result["rejected_files"] = rejected[-20:]
    return result


@server.tool(
    name="kpi_build_report",
    description=(
        "Tulis satu workbook Excel berisi chart: sheet Ringkasan (cakupan dan "
        "aturan agregasi), satu sheet data per metrik, dan sheet Chart. Satu-satunya "
        "tool di server ini yang menulis file; tidak menyentuh arsip."
    ),
    annotations=ToolAnnotations(readOnlyHint=False, destructiveHint=False,
                                idempotentHint=False, openWorldHint=False),
)
def kpi_build_report(
    tech: Annotated[str, Field(description="Teknologi, mis. '4G_XL'")],
    metrics: Annotated[list[str], Field(
        description="Satu atau lebih nama metrik dari kpi_metrics")],
    filename: Annotated[str, Field(
        description="Nama file keluaran, mis. 'KPI_Bogor_Agustus.xlsx'")],
    grain: Annotated[Literal["1H", "1d", "BH"], Field()] = "1H",
    bucket: Annotated[Literal["date", "time", "hour"], Field()] = "date",
    start: Annotated[str | None, Field(description="YYYY-MM-DD")] = None,
    end: Annotated[str | None, Field(description="YYYY-MM-DD")] = None,
    site_id: Annotated[str | None, Field()] = None,
    band: Annotated[str | None, Field()] = None,
    group_by: Annotated[list[str] | None, Field(
        description="Pecah tiap chart jadi beberapa seri, mis. ['band']")] = None,
    agg: Annotated[Literal["sum", "avg"], Field()] = "sum",
) -> dict[str, Any]:
    from core.reports import excel_report as excel_report
    from core.archive import query as pq

    if pq.archive_is_empty(ARCHIVE):
        return _empty_archive_hint()
    if not metrics:
        return {"error": "metrics_kosong",
                "message": "Sebutkan minimal satu metrik.",
                "next_step": "Panggil kpi_metrics untuk daftar nama yang sah."}

    # Nama file dipaksa polos: tool ini menerima teks dari agen, dan komponen
    # path di dalamnya tidak boleh bisa menulis ke luar folder output.
    safe_name = Path(filename).name
    if not safe_name.lower().endswith(".xlsx"):
        safe_name += ".xlsx"
    target = OUTPUT / safe_name

    group_by = group_by or []
    results: dict[str, Any] = {}
    connection = _connect()
    try:
        for metric in metrics:
            args = _Args()
            args.tech, args.grain, args.metric = tech, grain, metric
            args.start, args.end = start, end
            args.site, args.band = site_id, band
            args.by, args.agg = group_by, agg
            results[metric] = pq.run_metric(connection, args, bucket).df()
    finally:
        connection.close()

    empty = [name for name, frame in results.items() if frame.empty]
    if len(empty) == len(metrics):
        return {"error": "tidak_ada_data",
                "message": "Semua metrik kosong untuk cakupan itu; workbook tidak dibuat.",
                "next_step": "Periksa rentang tanggal lewat kpi_scope dan nama metrik "
                             "lewat kpi_metrics."}

    meta = {
        "title": f"KPI {tech}", "tech": tech, "grain": grain,
        "view": {"date": "Per tanggal", "time": "Per jam",
                 "hour": "Profil 24 jam"}[bucket],
        "start": start, "end": end, "site": site_id, "band": band,
        "by": group_by, "agg": agg, "bucket": bucket,
    }
    path = excel_report.build_report(results, target, meta)
    return {
        "path": str(path),
        "metrics_written": [name for name in metrics if name not in empty],
        "metrics_empty": empty,
        "note": "Sheet Ringkasan memuat cakupan, aturan agregasi, dan jumlah hari "
                "PARSIAL per metrik.",
    }


if __name__ == "__main__":
    OUTPUT.mkdir(parents=True, exist_ok=True)
    server.run(transport="stdio")
