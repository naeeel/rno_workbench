"""
core/hygiene_mentah.py — data hygiene MENTAH per cluster dari arsip KPI (state/kpi, source=PRS). Tanpa tkinter.

BUKAN Hygiene Report Excel format RNO: tanpa PASS/FAIL, tanpa ringkasan — kolom seperti hasil report PRS, ditambah
'Tower ID' dan 'Cluster' di depan. Satu Excel per cluster (cluster dari Submission Plan, cadangan siteref), hanya site
di plan/daftar. Sumber (template terjadwal, core/prs/scheduled.py HYGIENE + 4G_KPI_Hourly_Core):
    4G_TA       4G harian      L.RA.TA.UE.Index0–11      (4G_TA_Daily atau 4G_KPI_Daily — counter sama)
    4G_ASM_BH   4G_SEQ per jam L.CellSectorEQUIP.UL.RSSI.Avg.Ant0–7, jam = BH cell 4G yang sama (L.Traffic.User.Avg)
    4G_RSSI_BH  4G per jam     L.UL.Interference.Avg pada BH (L.Traffic.User.Avg, 4G_KPI_Hourly_Core)
    5G_TA       5G harian      N.RA.TA.UE.Index0–15
    5G_RSSI_BH  5G per jam     N.UL.NI.Avg pada BH (N.User.RRCConn.Avg)
BH per cell per hari = jam dengan user terbanyak; kolom bh_driver = counter penentunya. Arsip hourly umur > 30 hari
sudah diringkas ke BH oleh kompaksi (jam yang sama), jadi hasilnya tetap sama.
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from core.runtime import DataTidakAda

TA4 = [f"L.RA.TA.UE.Index{i}" for i in range(12)]
TA5 = [f"N.RA.TA.UE.Index{i}" for i in range(16)]
ASM = [f"L.CellSectorEQUIP.UL.RSSI.Avg.Ant{i}" for i in range(8)]
DRV4, DRV5 = "L.Traffic.User.Avg", "N.User.RRCConn.Avg"

#: sheet → (tech, grain, counter, penentu BH: None = harian, nama counter = di view yang sama, "4G" = BH cell 4G)
SHEETS = {
    "4G_TA": ("4G", "1d", TA4, None),
    "4G_ASM_BH": ("4G_SEQ", "1h", ASM, "4G"),
    "4G_RSSI_BH": ("4G", "1h", ["L.UL.Interference.Avg"], DRV4),
    "5G_TA": ("5G", "1d", TA5, None),
    "5G_RSSI_BH": ("5G", "1h", ["N.UL.NI.Avg"], DRV5),
}
#: nama kolom identitas arsip → nama kolom hasil PRS
NAMA_PRS = {
    "4G": {"ne": "eNodeB Name", "mode": "Cell FDD TDD Indication", "cell": "Cell Name", "local_cell": "LocalCell Id",
           "ne_func": "eNodeB Function Name", "integrity": "Integrity"},
    "5G": {"ne": "gNodeB Name", "cell": "Cell Name", "local_cell": "NR Cell ID", "ne_func": "gNodeB Function Name",
           "integrity": "Integrity"},
    "4G_SEQ": {"ne": "eNodeB Name", "lc_id": "Local cell ID", "sector_equipment_id": "Sector equipment ID",
               "enodeb_id_configured_with_sector_equipment": "eNodeB ID Configured with Sector Equipment",
               "integrity": "Integrity"},
}


def _q(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def nama_berkas(cluster: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(cluster)).strip("_") or "Tanpa_cluster"


def ambil(kpi_root, dari: str, sampai: str, sites: list[str], peta: pd.DataFrame | None = None,
          log=print) -> dict[str, pd.DataFrame]:
    """→ {sheet: DataFrame} (kolom: Tower ID, kolom PRS…, counter…, [bh_driver]); hanya tower di `sites`."""
    import duckdb
    from core import arsip_kpi as A
    out: dict[str, pd.DataFrame] = {}
    con = duckdb.connect()
    try:
        pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str)})
        con.register("peta_df", pk[["cell", "tower"]].drop_duplicates("cell"))
        con.register("situs", pd.DataFrame({"tower": sorted(set(sites))}))
        ada: dict[tuple, list[str]] = {}
        for nama, (tech, grain, cnt, drv) in SHEETS.items():
            v = f"v_{tech}_{grain}".replace("-", "_")
            if (tech, grain) not in ada:
                try:
                    ada[(tech, grain)] = A.view(con, kpi_root, tech, grain, v, "PRS")
                except FileNotFoundError:
                    ada[(tech, grain)] = []
            kol = ada[(tech, grain)]
            pakai = [c for c in cnt if c in kol]
            if not pakai:
                log(f"hygiene mentah {nama}: belum ada di arsip ({tech} {grain}: {', '.join(cnt[:2])}… — jadwalkan "
                    f"template {'4G_KPI_Hourly_Core' if nama == '4G_RSSI_BH' else nama.replace('_BH', '')}"
                    f"{'_Daily' if grain == '1d' else '_Hourly' if nama != '4G_RSSI_BH' else ''})")
                continue
            idk = [r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {v}").fetchall()]
            ident = [c for c in NAMA_PRS[tech] if c in idk]
            tgl = f"date >= DATE '{dari}' AND date <= DATE '{sampai}'"
            tgl_s = f"s.date >= DATE '{dari}' AND s.date <= DATE '{sampai}'"
            if tech == "4G_SEQ":
                # tower: tag #TOWER# di nama eNodeB; cadangan tower cell 4G di eNodeB yang sama
                if not ada.get(("4G", "1h")) and ("4G", "1h") not in ada:
                    try:
                        ada[("4G", "1h")] = A.view(con, kpi_root, "4G", "1h", "v_4G_1h", "PRS")
                    except FileNotFoundError:
                        ada[("4G", "1h")] = []
                ada4 = bool(ada.get(("4G", "1h")))
                ne_t = (f"(SELECT ne, ANY_VALUE(COALESCE(m.tower, p.site)) AS t4 FROM v_4G_1h p "
                        f"LEFT JOIN peta_df m ON m.cell = p.cell GROUP BY ne)") if ada4 else \
                    "(SELECT NULL::VARCHAR AS ne, NULL::VARCHAR AS t4 WHERE false)"
                tower = "COALESCE(s.site, n.t4)"
                base = f"SELECT {tower} AS tower, s.* FROM {v} s LEFT JOIN {ne_t} n ON n.ne = s.ne WHERE {tgl_s}"
            else:
                tower = "COALESCE(m.tower, s.site)"
                base = f"SELECT {tower} AS tower, s.* FROM {v} s LEFT JOIN peta_df m ON m.cell = s.cell WHERE {tgl_s}"
            base = f"SELECT b.* FROM ({base}) b JOIN situs USING (tower)"
            sel_c = ", ".join(_q(c) for c in pakai)
            sel_i = ", ".join(f"{_q(c)}" for c in ident)
            if drv is None:
                sql = f"SELECT tower, waktu, {sel_i}, {sel_c} FROM ({base}) ORDER BY tower, ne, local_cell, waktu"
            elif drv == "4G":
                if not ada4 or DRV4 not in ada.get(("4G", "1h"), []):
                    log(f"hygiene mentah {nama}: BH butuh {DRV4} per jam (4G_KPI_Hourly_Core) — belum ada di arsip")
                    continue
                sql = (f"WITH t AS ({base}), b AS (SELECT ne, local_cell AS lc, date, arg_max(waktu, {_q(DRV4)}) AS bh, "
                       f"max({_q(DRV4)}) AS drv FROM v_4G_1h WHERE {tgl} AND {_q(DRV4)} IS NOT NULL "
                       f"GROUP BY ne, local_cell, date) "
                       f"SELECT t.tower, t.waktu, {', '.join('t.' + _q(c) for c in ident)}, "
                       f"{', '.join('t.' + _q(c) for c in pakai)}, b.drv AS {_q(DRV4 + ' (cell 4G)')}, "
                       f"'{DRV4} (cell 4G)' AS bh_driver "
                       f"FROM t JOIN b ON b.ne = t.ne AND b.lc = CAST(t.lc_id AS VARCHAR) AND b.date = t.date "
                       f"AND b.bh = t.waktu ORDER BY t.tower, t.ne, t.local_cell, t.waktu")
            else:
                if drv not in kol:
                    log(f"hygiene mentah {nama}: penentu BH {drv} tidak ada di arsip {tech} {grain}")
                    continue
                sql = (f"WITH t AS ({base}), b AS (SELECT ne, local_cell, date, arg_max(waktu, {_q(drv)}) AS bh "
                       f"FROM t WHERE {_q(drv)} IS NOT NULL GROUP BY ne, local_cell, date) "
                       f"SELECT t.tower, t.waktu, {', '.join('t.' + _q(c) for c in ident)}, "
                       f"{', '.join('t.' + _q(c) for c in pakai)}, t.{_q(drv)}, '{drv}' AS bh_driver "
                       f"FROM t JOIN b ON b.ne = t.ne AND b.local_cell = t.local_cell AND b.date = t.date "
                       f"AND b.bh = t.waktu ORDER BY t.tower, t.ne, t.local_cell, t.waktu")
            df = con.execute(sql).df()
            waktu = "Date" if grain == "1d" else "Start Time"
            df = df.rename(columns={"tower": "Tower ID", "waktu": waktu, **NAMA_PRS[tech]})
            out[nama] = df
            hilang = [c for c in cnt if c not in kol]
            log(f"hygiene mentah {nama}: {len(df):,} baris, {df['Tower ID'].nunique()} site"
                + (f" · counter belum ada: {', '.join(hilang)}" if hilang else ""))
    finally:
        con.close()
    return out


def ekspor(kpi_root, dari: str, sampai: str, site_cluster: dict[str, str], out_dir, peta: pd.DataFrame | None = None,
           log=print) -> tuple[list[Path], pd.DataFrame]:
    """Satu Excel per cluster. site_cluster = {Tower ID: cluster} (Submission Plan; '' → cluster siteref).
    → (berkas, tabel site tanpa data per sheet)."""
    if not site_cluster:
        raise DataTidakAda("daftar site kosong — muat Submission Plan atau isi daftar site di tab Tarik")
    cl_ref = {}
    if peta is not None and "cluster" in peta:
        cl_ref = peta.dropna(subset=["tower"]).drop_duplicates("tower").set_index("tower")["cluster"].to_dict()
    cl = {s: (c or cl_ref.get(s) or "Tanpa cluster") for s, c in site_cluster.items()}
    data = ambil(kpi_root, dari, sampai, list(cl), peta, log)
    if not data:
        raise DataTidakAda(f"arsip KPI belum punya data hygiene mentah untuk {dari}..{sampai} — jadwalkan template "
                           "4G_TA_Daily / 4G_ASM_Hourly / 5G_TA_Daily / 5G_RSSI_Hourly (+ 4G_KPI_Hourly_Core) dan "
                           "masukkan hasilnya lewat inbox")
    for nm, df in data.items():
        df.insert(1, "Cluster", df["Tower ID"].map(cl))
    tanpa = pd.DataFrame([{"Tower ID": s, "Cluster": c,
                           **{nm: ("ada" if nm in data and (data[nm]["Tower ID"] == s).any() else "tidak ada data")
                              for nm in SHEETS}} for s, c in cl.items()])
    tanpa["Tanpa data"] = tanpa[list(SHEETS)].eq("tidak ada data").sum(axis=1)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    rentang = dari if dari == sampai else f"{dari}_{sampai}"
    files = []
    for c in sorted(set(cl.values())):
        p = out_dir / f"Hygiene_Mentah_{nama_berkas(c)}_{rentang}.xlsx"
        sh = {nm: df[df["Cluster"] == c] for nm, df in data.items()}
        t = tanpa[tanpa["Cluster"] == c]
        _tulis(p, sh, t[t["Tanpa data"] > 0], c, dari, sampai)
        files.append(p)
        n0 = int((t["Tanpa data"] == len(SHEETS)).sum())
        log(f"hygiene mentah {c}: {len(t)} site, {sum(len(x) for x in sh.values()):,} baris → {p.name}"
            + (f" · {n0} site tanpa data sama sekali" if n0 else ""))
    return files, tanpa


def _tulis(path: Path, sheets: dict[str, pd.DataFrame], tanpa: pd.DataFrame, cluster: str, dari: str, sampai: str):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill, head_font = PatternFill("solid", fgColor="1F3864"), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    wb = Workbook()
    wb.remove(wb.active)
    for nm in SHEETS:
        df = sheets.get(nm)
        ws = wb.create_sheet(nm)
        if df is None:
            ws.append([f"{nm}: belum ada di arsip KPI untuk {dari}..{sampai}"])
            continue
        ws.append(list(df.columns))
        for c in ws[1]:
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for row in df.itertuples(index=False):
            ws.append([None if (not isinstance(v, str) and pd.isna(v)) else
                       (v.to_pydatetime() if hasattr(v, "to_pydatetime") else v) for v in row])
        for i, c in enumerate(df.columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(10, min(len(str(c)) + 2, 26))
        ws.freeze_panes = "C2"
        if len(df):
            ws.auto_filter.ref = ws.dimensions
    ws = wb.create_sheet("Site tanpa data")
    ws.append(list(tanpa.columns))
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    for row in tanpa.itertuples(index=False):
        ws.append(list(row))
    ws.column_dimensions["A"].width = 18
    sm = wb.create_sheet("Source")
    for a, b in (("Cluster", cluster), ("Tanggal", f"{dari} s/d {sampai}"),
                 ("Isi", "data mentah dari arsip KPI (PRS) — tanpa PASS/FAIL; bukan Hygiene Report format RNO"),
                 ("BH", "per cell per hari = jam dengan user terbanyak; kolom bh_driver = penentunya "
                        f"({DRV4} untuk 4G RSSI, {DRV4} cell 4G yang sama untuk ASM, {DRV5} untuk 5G RSSI)"),
                 ("Site", "hanya site di Submission Plan / daftar; cluster dari plan, cadangan siteref")):
        sm.append([a, b])
    sm.column_dimensions["A"].width, sm.column_dimensions["B"].width = 12, 120
    wb.save(path)
