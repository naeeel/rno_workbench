"""
core/request.py — Request RNO dari arsip lokal (F5 langkah 4). Tanpa tkinter.

Masukan : site/cluster (teks bebas; cluster H_… diurai lewat siteref), opsi neighbor (radius km, butuh koordinat),
          KPI (preset / kustom dari data/kpi_map_pmows_prs.csv), rentang tanggal, grain (1d/1h), level (cell/site/cluster).
Keluaran: SATU Excel — Data · Ringkasan · Num_Den · Source & formula · Cakupan — dan baris riwayat (state/request).

Sumber per KPI dari kolom status kpi_map: ok/kira → arsip PRS (Parquet); tidak/belum → arsip PMOWS (bila ada);
selain itu dicatat sebagai "harus ditarik". cell → site/cluster lewat siteref F3 (cells.parquet), cadangan tag #TOWER#
di nama NE. Agregasi selalu ΣNum/ΣDen pada level & periode yang diminta (bukan rata-rata rasio).
"""
from __future__ import annotations

import csv
import getpass
import json
import math
import re
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from core.runtime import DataTidakAda, KontrakRusak

ROOT = Path(__file__).resolve().parent.parent
KPI_MAP = ROOT / "data" / "kpi_map_pmows_prs.csv"
TOKEN = re.compile(r"\b[LN]\.[A-Za-z0-9_.\-]+")
LEVEL = ("cell", "site", "cluster")

#: preset KPI (nama = kolom kpi_pmows di kpi_map)
PRESET = {
    "Workable": ["CQI", "Spectral Efficiency DL V2", "Rank2 Rate", "QPSK Rate"],
    "Trend Macro": ["Total Payload GB", "DL User Throughput", "UL User Throughput", "PDCP Cell Throughput DL",
                    "Connected User", "ERAB Drop Rate", "HO Success Rate Inter+Intra Freq", "Session Setup SR A",
                    "Session Setup SR B", "Session Setup SR C", "CQI", "Spectral Efficiency DL V2", "Rank2 Rate",
                    "QPSK Rate", "UL RSSI", "NAV"],
    "TA": ["Average TA (benar)", "Average TA (meniru server)"],
    "ASM/RSSI": ["UL RSSI", "LRSSI"],
}


@dataclass
class Permintaan:
    sites: list[str]
    kpi: list[str]
    dari: str
    sampai: str
    grain: str = "1d"
    level: str = "site"
    neighbor_km: float = 0.0
    peminta: str = ""
    catatan: str = ""
    tdd: float = 0.66
    waktu: str = field(default_factory=lambda: f"{datetime.now():%Y-%m-%d %H:%M:%S}")


def kpi_map(path=KPI_MAP) -> dict[str, dict]:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return {r["kpi_pmows"]: r for r in csv.DictReader(f)}


def _q(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def kompilasi(expr: str, kolom: set[str], grain: str, tdd: float) -> tuple[str | None, list[str]]:
    """Rumus kpi_map → ekspresi SQL per baris. → (sql | None bila ada counter yang tidak diarsip, counter hilang)."""
    if not expr.strip():
        return None, []
    hilang = [t for t in TOKEN.findall(expr) if t not in kolom]
    if hilang:
        return None, hilang
    sql = TOKEN.sub(lambda m: _q(m.group(0)), expr)
    sql = re.sub(r"\bPERIODE\b", "86400" if grain == "1d" else "3600", sql)
    sql = re.sub(r"\bF_TDD\b", f"(CASE WHEN mode = 'TDD' THEN {tdd} ELSE 1 END)", sql)
    return f"({sql})", []


# ── lingkup ──────────────────────────────────────────────────────────────────
def urai_site(teks, cells=None) -> tuple[list[str], list[str]]:
    """Teks bebas (spasi/koma/baris) → Tower ID; token H_… = cluster (diurai lewat siteref cells). → (site, catatan)."""
    toks = [t for t in re.split(r"[\s,;]+", teks if isinstance(teks, str) else " ".join(teks)) if t]
    out, cat = [], []
    for t in toks:
        if t.upper().startswith("H_"):
            if cells is None:
                cat.append(f"{t}: cluster butuh siteref (tab Siteref)")
                continue
            got = sorted(cells.loc[cells["cluster"].astype(str).str.upper() == t.upper(), "tower"].dropna().unique())
            cat.append(f"cluster {t} → {len(got)} site")
            out += got
        else:
            out.append(t.upper())
    return list(dict.fromkeys(out)), cat


def koordinat(path, state_dir) -> "pd.DataFrame | None":
    """tower, lat, lon (+ sumber) dari satu atau beberapa berkas referensi dipisah ';' — berkas pertama didahulukan per
    tower. Disarankan (13 Okt): JaboSeq.xlsx (Site ID XL/Lat/Long, 99% site Tracker) ; Rinjani cache CSV.
    Complete_Site_Ref_All_Cluster.xlsx TIDAK disarankan: lat/long hanya terisi 260 dari 66.924 baris. Cache parquet di state."""
    import pandas as pd
    daftar = [x.strip().strip('"') for x in str(path or "").split(";") if x.strip()]
    if len(daftar) > 1:
        parts = [k.assign(sumber=Path(p).name) for p in daftar if (k := koordinat(p, state_dir)) is not None]
        return pd.concat(parts).drop_duplicates("tower", keep="first") if parts else None
    if not daftar or not Path(daftar[0]).exists():
        return None
    p = Path(daftar[0])
    cache = Path(state_dir) / f"koordinat_{p.stem}.parquet"
    if cache.exists() and cache.stat().st_mtime >= p.stat().st_mtime:
        return pd.read_parquet(cache)
    if p.suffix.lower() in (".xlsx", ".xlsb", ".xls"):
        from python_calamine import CalamineWorkbook
        rows = CalamineWorkbook.from_path(str(p)).get_sheet_by_index(0).to_python()
        df = pd.DataFrame(rows[1:], columns=[str(c).strip() for c in rows[0]])
    else:
        df = pd.read_csv(p, dtype=str)
    low = {c.lower(): c for c in df.columns}
    t = next((low[c] for c in ("final towerid", "tower id", "towerid", "tower", "site id xl", "site id", "siteid")
              if c in low), None)
    la = next((low[c] for c in ("latitude", "lat") if c in low), None)
    lo = next((low[c] for c in ("longitude", "long", "lon") if c in low), None)
    if not (t and la and lo):
        raise KontrakRusak(f"{p.name}: kolom Tower/Latitude/Longitude tidak ditemukan")
    k = pd.DataFrame({"tower": df[t].astype(str).str.strip(), "lat": pd.to_numeric(df[la], errors="coerce"),
                      "lon": pd.to_numeric(df[lo], errors="coerce")}).dropna()
    k = k[k["lat"].between(-11.5, 6.5) & k["lon"].between(94, 141.5)]          # wilayah Indonesia; 0/kosong dibuang
    k = k.groupby("tower", as_index=False)[["lat", "lon"]].median()
    cache.parent.mkdir(parents=True, exist_ok=True)
    k.to_parquet(cache, index=False)
    return k


def neighbor(sites: list[str], koord, km: float) -> tuple[list[str], list[str]]:
    """Site lain dalam radius km dari tiap site (haversine). → (tambahan, catatan)."""
    if koord is None:
        return [], ["neighbor: koordinat site belum diatur (Pengaturan → koordinat_site, mis. Complete_Site_Ref_All_Cluster.xlsx)"]
    k = koord.set_index("tower")
    pusat = [s for s in sites if s in k.index]
    tanpa = [s for s in sites if s not in k.index]
    tambah: dict[str, None] = {}
    for s in pusat:
        la, lo = math.radians(k.at[s, "lat"]), math.radians(k.at[s, "lon"])
        d = 6371 * 2 * ((((k["lat"].map(math.radians) - la) / 2).map(math.sin) ** 2
                         + math.cos(la) * k["lat"].map(math.radians).map(math.cos)
                         * (((k["lon"].map(math.radians) - lo) / 2).map(math.sin) ** 2)).map(math.sqrt).map(math.asin))
        for t in d[(d <= km) & (d.index != s)].index:
            if t not in sites:
                tambah.setdefault(t)
    cat = [f"neighbor ≤ {km:g} km: +{len(tambah)} site"] + ([f"tanpa koordinat: {', '.join(tanpa)}"] if tanpa else [])
    return list(tambah), cat


# ── hitung ───────────────────────────────────────────────────────────────────
def hitung(req: Permintaan, kpi_root, cells=None, pmows_archive=None, log=print) -> dict:
    """→ dict(data, ringkasan, numden, sumber, cakupan, info). Semua DataFrame; tidak menulis berkas.
    F7-12: pmows_archive tidak dibaca (PMOWS dari store bersama sejak F5); dibiarkan demi kompatibilitas pemanggil."""
    import duckdb
    import pandas as pd
    from core import arsip_kpi as A
    if req.level not in LEVEL:
        raise KontrakRusak(f"level harus salah satu {LEVEL}")
    d0, d1 = date.fromisoformat(req.dari), date.fromisoformat(req.sampai)
    if d1 < d0:
        raise KontrakRusak("tanggal 'sampai' sebelum 'dari'")
    if not req.sites:
        raise DataTidakAda("daftar site kosong")
    km = kpi_map()
    tak_dikenal = [k for k in req.kpi if k not in km]
    if tak_dikenal:
        raise KontrakRusak(f"KPI tidak ada di kpi_map: {tak_dikenal}")
    con = duckdb.connect()
    sumber_rows, cak = [], []
    try:
        cnt = A.view(con, kpi_root, "4G", req.grain)
    except FileNotFoundError:
        cnt = []
        cak.append(("arsip PRS", f"4G {req.grain} kosong — Proses inbox dulu (hasil scheduled report PRS)"))
    kolom = set(cnt)
    if cells is not None:
        peta = cells[["cell", "tower", "cluster"]].dropna(subset=["cell"]).drop_duplicates("cell")
    else:
        peta = pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str), "cluster": pd.Series(dtype=str)})
    con.register("peta_df", peta)
    con.execute("CREATE TEMP TABLE peta AS SELECT * FROM peta_df")
    con.register("site_df", pd.DataFrame({"tower": req.sites}))
    periode = "date" if req.grain == "1d" else "waktu"
    kunci = {"cell": ["tower", "cell", "ne", "local_cell"], "site": ["tower"], "cluster": ["cluster"]}[req.level]
    pilih_sel, num_den = [], []
    pm_kol = _lingkup_pmows(con, kpi_root, "4G_XL", req.grain, d0, d1, "lingkup_pm")
    for nama in req.kpi:
        r = km[nama]
        st = r["status"]
        if st not in ("ok", "kira"):
            sumber_rows.append(dict(KPI=nama, Sumber="PMOWS", Status=st, Num=r["num_expr"], Den=r["den_expr"],
                                    Skala=r["skala"], Agregasi=r["agregasi"], Kolom_PMOWS=r["kolom_pmows"], Catatan=r["catatan"]))
            continue
        num, h1 = kompilasi(r["num_expr"], kolom, req.grain, req.tdd)
        den, h2 = kompilasi(r["den_expr"], kolom, req.grain, req.tdd) if r["den_expr"].strip() else ("1", [])
        if num is None or den is None:
            hilang = sorted(set(h1 + h2))
            if pm_kol and _pm_expr(r["kolom_pmows"], pm_kol, r) is not None:   # PRS belum ada → cadangan PMOWS
                sumber_rows.append(dict(KPI=nama, Sumber="PMOWS", Status=st, Num=r["num_expr"], Den=r["den_expr"],
                                        Skala=r["skala"], Agregasi=r["agregasi"], Kolom_PMOWS=r["kolom_pmows"],
                                        Catatan="", _pre=f"PRS belum diarsip ({req.grain}: {', '.join(hilang[:3])}"
                                                         f"{' …' if len(hilang) > 3 else ''}) → cadangan "))
                continue
            sumber_rows.append(dict(KPI=nama, Sumber="—", Status=st, Num=r["num_expr"], Den=r["den_expr"], Skala=r["skala"],
                                    Agregasi=r["agregasi"], Kolom_PMOWS=r["kolom_pmows"],
                                    Catatan=f"counter belum diarsip ({req.grain}): {', '.join(hilang[:6])}"
                                            f"{' …' if len(hilang) > 6 else ''} → tarik PRS 4G_KPI_Daily/Hourly_Core"))
            continue
        sk = float(r["skala"] or 1)
        n, dn = f"{nama}__num", f"{nama}__den"
        ag = r["agregasi"]
        if ag == "rasio":
            pilih_sel += [f"SUM({num}) AS {_q(n)}", f"SUM({den}) AS {_q(dn)}",
                          f"SUM({num}) / NULLIF(SUM({den}), 0) * {sk} AS {_q(nama)}"]
            num_den += [n, dn]
        elif ag == "rata":
            pilih_sel += [f"AVG({num}) * {sk} AS {_q(nama)}"]
        else:                                           # jumlah / rata_waktu_jumlah_cell / maks_waktu_jumlah_cell: Σ cell per periode
            pilih_sel += [f"SUM({num}) * {sk} AS {_q(nama)}"]
        sumber_rows.append(dict(KPI=nama, Sumber="PRS", Status=st, Num=r["num_expr"], Den=r["den_expr"] or "—",
                                Skala=r["skala"], Agregasi=ag, Kolom_PMOWS=r["kolom_pmows"], Catatan=r["catatan"]))
    data = pd.DataFrame()
    if cnt and pilih_sel:
        con.execute("CREATE TEMP TABLE site_req AS SELECT * FROM site_df")
        base = (f"SELECT p.* EXCLUDE (site), COALESCE(m.tower, p.site) AS tower, m.cluster AS cluster FROM prs p "
                f"LEFT JOIN peta m ON m.cell = p.cell WHERE p.date BETWEEN DATE '{d0}' AND DATE '{d1}'")
        con.execute(f"CREATE TEMP VIEW lingkup AS SELECT * FROM ({base}) WHERE tower IN (SELECT tower FROM site_req)")
        g = ", ".join([periode] + kunci)
        data = con.execute(f"SELECT {g}, COUNT(DISTINCT (ne, local_cell)) AS n_cell, MIN(integrity) AS integrity_min, "
                           f"{', '.join(pilih_sel)} FROM lingkup GROUP BY {g} ORDER BY {g}").df()
        # cakupan per tanggal & site yang tidak ada di arsip
        per_tgl = con.execute("SELECT date, COUNT(DISTINCT tower), COUNT(DISTINCT (ne, local_cell)), "
                              "COUNT(*) FILTER (WHERE integrity < 1) FROM lingkup GROUP BY date ORDER BY date").fetchall()
        ada = {d: (s, c, k) for d, s, c, k in per_tgl}
        site_ada = {r[0] for r in con.execute("SELECT DISTINCT tower FROM lingkup").fetchall()}
        tdk = [s for s in req.sites if s not in site_ada]
        if tdk:
            cak.append(("site tanpa data PRS", f"{len(tdk)}: {', '.join(tdk[:30])}{' …' if len(tdk) > 30 else ''} → cek "
                        "whole-network (site di IP lain / belum on-air / Ericsson → PMOWS)"))
        for i in range((d1 - d0).days + 1):
            d = d0 + timedelta(days=i)
            if d not in ada:
                umur = (date.today() - d).days
                cak.append((f"{d}", "kosong → " + ("unduh hasil scheduled report PRS (masih di server ≤30 hari)" if umur <= 30
                                                   else "tarik PRS cepat (preset, tanggal ini) atau PMOWS") +
                            (" · hourly di luar area kerja/90 hari: on-demand" if req.grain == "1h" else "")))
            else:
                s, c, k = ada[d]
                if s < len(req.sites) - len(tdk) or k:
                    cak.append((f"{d}", f"partial: {s}/{len(req.sites)} site, {c} cell" + (f", Integrity<100% {k} baris" if k else "")))
    # ── PMOWS (store bersama source=PMOWS): KPI berstatus tidak/belum + pembanding KPI 'ok' + 2G ──────────────
    kunci_pm = {"cell": ["tower", "cell"], "site": ["tower"], "cluster": ["cluster"]}[req.level]
    if "site_req" not in {r[0] for r in con.execute("SELECT table_name FROM duckdb_tables()").fetchall()}:
        con.execute("CREATE TEMP TABLE site_req AS SELECT * FROM site_df")
    pm_sel, pm_numden, pm_kpi = [], [], []
    pembanding = {}
    for sr in sumber_rows:
        nama, r = sr["KPI"], km[sr["KPI"]]
        ex = _pm_expr(r["kolom_pmows"], pm_kol, r) if pm_kol else None
        if sr["Sumber"] == "PMOWS":
            if ex is None:
                sr["Catatan"] = (f"tidak ada di arsip PMOWS ({req.grain}) → tarik PMOWS 4G XL kolom {r['kolom_pmows']}"
                                 if r["kolom_pmows"] else "belum ada sumber")
                continue
            n, dn = f"{nama}__num", f"{nama}__den"
            pm_sel += ex["sel"](nama, n, dn)
            pm_numden += [n, dn] if ex["rasio"] else []
            pm_kpi.append(nama)
            sr["Catatan"] = (sr.pop("_pre", "") + f"arsip PMOWS 4G XL: {ex['ket']}"
                             + (f" · {r['catatan']}" if r["catatan"] else ""))
        elif sr["Sumber"] == "PRS" and sr["Status"] == "ok" and ex is not None:
            pembanding[nama] = ex
    pm_data = pd.DataFrame()
    if pm_kol and pm_sel:
        g = ", ".join([periode] + kunci_pm)
        pm_data = con.execute(f"SELECT {g}, {', '.join(pm_sel)} FROM lingkup_pm GROUP BY {g} ORDER BY {g}").df()
        if len(data):
            data = data.merge(pm_data, on=[periode] + kunci_pm, how="outer")
        else:
            data = pm_data
        num_den += pm_numden
    for s in sumber_rows:
        s.pop("_pre", None)
    if len(pm_data):                                     # site tanpa data di PRS maupun PMOWS
        ada_pm = set(con.execute("SELECT DISTINCT tower FROM lingkup_pm").df()["tower"].dropna())
        ada_prs = set(data["tower"].dropna()) if "tower" in data else set()
        kosong = [x for x in req.sites if x not in ada_pm | ada_prs]
        cak[:] = [c for c in cak if c[0] != "site tanpa data PRS"]
        if kosong:
            cak.append(("site tanpa data (PRS & PMOWS)", f"{len(kosong)}: {', '.join(kosong[:30])} → cek whole-network / "
                        "tarik PMOWS (site SF: tarikan 4G SF belum dipetakan ke kpi_map)"))
    pm_tanpa = [s["Kolom_PMOWS"] for s in sumber_rows if s["Sumber"] == "PMOWS" and s["KPI"] not in pm_kpi and s["Kolom_PMOWS"]]
    if pm_tanpa:
        cak.append(("KPI dari PMOWS", "tidak ada di arsip PMOWS → tarik PMOWS 4G XL (Day/Hourly) kolom: " + "; ".join(pm_tanpa)))
    # KPI 'ok' yang ada di dua sumber: PRS dipakai, selisih ke PMOWS (seluruh lingkup, ΣNum/ΣDen) di sheet Source
    for nama, ex in pembanding.items():
        sr = next(s for s in sumber_rows if s["KPI"] == nama)
        try:
            v_pm = con.execute(f"SELECT {ex['total']} FROM lingkup_pm").fetchone()[0]
        except duckdb.Error:
            continue
        r = km[nama]
        if r["agregasi"] == "rasio" and f"{nama}__num" in data:
            dsum = data[f"{nama}__den"].sum()
            v_prs = data[f"{nama}__num"].sum() / dsum * float(r["skala"] or 1) if dsum else None
        else:
            v_prs = data[nama].sum() if nama in data and r["agregasi"] == "jumlah" else (
                data[nama].mean() if nama in data else None)
        sr.update({"PRS (lingkup)": v_prs, "PMOWS (lingkup)": v_pm,
                   "Selisih PRS vs PMOWS %": ((v_prs - v_pm) / v_pm * 100) if v_prs is not None and v_pm else None})
    # 2G hanya dari PMOWS
    data2g = _pm_generik(con, kpi_root, "2G", req.grain, d0, d1, periode, kunci_pm)
    if data2g is not None and len(data2g):
        cak.append(("2G", f"dari arsip PMOWS: {len(data2g)} baris (sheet 'Data 2G (PMOWS)')"))
    ringkas = pd.DataFrame()
    if len(data):
        rk = []
        kg = kunci if all(k in data for k in kunci) else kunci_pm
        for key, part in data.groupby(kg, dropna=False):
            row = dict(zip(kg, key if isinstance(key, tuple) else (key,)))
            row["periode"] = f"{req.dari} s/d {req.sampai}"
            row["n_periode"] = part[periode].nunique()
            for sr in sumber_rows:
                nm = sr["KPI"]
                if sr["Sumber"] not in ("PRS", "PMOWS") or nm not in part:
                    continue
                ag = km[nm]["agregasi"]
                if f"{nm}__num" in part:
                    den = part[f"{nm}__den"].sum()
                    row[nm] = part[f"{nm}__num"].sum() / den * float(km[nm]["skala"] or 1) if den else None
                elif ag in ("jumlah",):
                    row[nm] = part[nm].sum()
                elif ag == "maks_waktu_jumlah_cell":
                    row[nm] = part.groupby(periode)[nm].sum().max()
                else:
                    row[nm] = part.groupby(periode)[nm].sum().mean() if ag == "rata_waktu_jumlah_cell" else part[nm].mean()
            rk.append(row)
        ringkas = pd.DataFrame(rk)
        a, b = "Average TA (benar)", "Average TA (meniru server)"
        if a in ringkas and b in ringkas:
            ringkas["selisih TA server vs benar %"] = (ringkas[b] - ringkas[a]) / ringkas[a] * 100
    con.close()
    numden = data[[c for c in data.columns if c in [periode] + kunci + kunci_pm + ["n_cell"] + num_den]] \
        if len(data) else pd.DataFrame()
    data_out = data.drop(columns=[c for c in num_den if c in data]) if len(data) else data
    # kolom Sumber per KPI: nama kolom diberi label sumber, mis. 'CQI [PRS]', 'VoLTE Traffic (Erl) [PMOWS]'
    label = {s["KPI"]: f"{s['KPI']} [{s['Sumber']}]" for s in sumber_rows if s["Sumber"] in ("PRS", "PMOWS")}
    data_out = data_out.rename(columns=label)
    ringkas = ringkas.rename(columns=label)
    if not len(data):
        cak.insert(0, ("hasil", "tidak ada baris untuk site & tanggal ini"))
    return dict(data=data_out, ringkasan=ringkas, numden=numden, sumber=pd.DataFrame(sumber_rows),
                cakupan=pd.DataFrame(cak, columns=["Butir", "Keterangan"]), info=asdict(req),
                data2g=data2g if data2g is not None else pd.DataFrame())


def _lingkup_pmows(con, kpi_root, tech: str, grain: str, d0, d1, nama: str) -> set[str] | None:
    """View `<nama>`: baris arsip PMOWS dalam rentang & daftar site (tower = siteref, cadangan kolom MSC). → kolom
    indikator yang ada, atau None bila arsip PMOWS tech/grain itu kosong."""
    from core import arsip_kpi as A
    try:
        ind = A.view(con, kpi_root, tech, grain, f"{nama}_v", "PMOWS")
    except FileNotFoundError:
        return None
    kol = {r[0] for r in con.execute(f"DESCRIBE SELECT * FROM {nama}_v").fetchall()}
    buang = [c for c in ("site", "cluster") if c in kol]
    ex = f" EXCLUDE ({', '.join(buang)})" if buang else ""
    site = "p.site" if "site" in kol else "NULL::VARCHAR"
    cell = "" if "cell" in kol else ", p.ne AS cell"           # store PMOWS: cell = MOEntity = ne
    con.execute(f"""CREATE OR REPLACE TEMP VIEW {nama} AS SELECT * FROM (
        SELECT p.*{ex}{cell}, COALESCE(m.tower, {site}) AS tower, m.cluster AS cluster FROM {nama}_v p
        LEFT JOIN peta m ON m.cell = p.ne WHERE p.date BETWEEN DATE '{d0}' AND DATE '{d1}')
        WHERE tower IN (SELECT tower FROM site_df)""")
    return set(ind)


def _pm_expr(kolom_pmows: str, ada: set[str], r: dict) -> dict | None:
    """Kolom PMOWS kpi_map (nama dinormalisasi seperti arsip) → cara agregasi. None bila kolom tidak diarsip."""
    from core.archive.ingest import normalize_indicator_name
    cols = [normalize_indicator_name(c) for c in kolom_pmows.split("|") if c.strip()]
    cols = [c for c in cols if c in ada]
    if not cols:
        return None
    num = next((c for c in cols if re.search(r"num|nom", c, re.I) and not re.search(r"denom", c, re.I)), None)
    den = next((c for c in cols if re.search(r"den", c, re.I)), None)
    kpi = next((c for c in cols if c not in (num, den)), None)
    sk = float(r["skala"] or 1)
    if num and den:
        return dict(rasio=True, ket=f"Σ{num} / Σ{den} × {sk:g}",
                    total=f"SUM({_q(num)}) / NULLIF(SUM({_q(den)}), 0) * {sk}",
                    sel=lambda nama, n, dn: [f"SUM({_q(num)}) AS {_q(n)}", f"SUM({_q(den)}) AS {_q(dn)}",
                                             f"SUM({_q(num)}) / NULLIF(SUM({_q(den)}), 0) * {sk} AS {_q(nama)}"])
    c = kpi or num or den
    fn = "SUM" if r["agregasi"] in ("jumlah", "rata_waktu_jumlah_cell", "maks_waktu_jumlah_cell") else "AVG"
    return dict(rasio=False, ket=f"{fn}({c})" + (" — rata-rata KPI PMOWS, bukan ΣNum/ΣDen" if fn == "AVG" else ""),
                total=f"{fn}({_q(c)})", sel=lambda nama, n, dn: [f"{fn}({_q(c)}) AS {_q(nama)}"])


def _pm_generik(con, kpi_root, tech, grain, d0, d1, periode, kunci_pm):
    """Semua indikator arsip PMOWS tech (mis. 2G): pasangan X_Num/X_Den → ΣNum/ΣDen, sisanya rata-rata."""
    kol = _lingkup_pmows(con, kpi_root, tech, grain, d0, d1, f"lingkup_{tech.lower()}")
    if not kol:
        return None
    sel, pakai = [], set()
    for c in sorted(kol):
        m = re.match(r"^(.*?)[_ ]?(Num|Nom)$", c, re.I)
        if m:
            den = next((d for d in kol if re.match(re.escape(m.group(1)) + r"[_ ]?(Den|Denom)$", d, re.I)), None)
            if den:
                sel.append(f"SUM({_q(c)}) / NULLIF(SUM({_q(den)}), 0) AS {_q(m.group(1).rstrip('_ ') + ' (ΣNum/ΣDen)')}")
                pakai |= {c, den}
    sel += [f"AVG({_q(c)}) AS {_q(c)}" for c in sorted(kol - pakai)]
    g = ", ".join([periode] + kunci_pm)
    return con.execute(f"SELECT {g}, COUNT(DISTINCT cell) AS n_cell, {', '.join(sel)} FROM lingkup_{tech.lower()} "
                       f"GROUP BY {g} ORDER BY {g}").df()


def tulis(hasil: dict, out: Path) -> Path:
    """Satu Excel untuk RNO: Data (· Data 2G (PMOWS)) · Ringkasan · Num_Den · Source & formula · Cakupan.
    Kolom KPI di Data/Ringkasan berlabel sumber: 'CQI [PRS]', 'VoLTE Traffic (Erl) [PMOWS]'."""
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill, head_font = PatternFill("solid", fgColor="1F3864"), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    body = Font(name="Arial", size=10)
    wb = Workbook()
    first = True
    info = hasil["info"]
    lembar = [("Data", "data"), ("Ringkasan", "ringkasan"), ("Num_Den", "numden"), ("Source & formula", "sumber"),
              ("Cakupan", "cakupan")]
    if hasil.get("data2g") is not None and len(hasil["data2g"]):
        lembar.insert(1, ("Data 2G (PMOWS)", "data2g"))
    for nama, key in lembar:
        ws = wb.active if first else wb.create_sheet(nama)
        ws.title = nama
        first = False
        df = hasil[key]
        if nama == "Source & formula":
            ws.append(["Request", f"{info['peminta'] or '-'} · {info['waktu']} · {len(info['sites'])} site · "
                                  f"{info['dari']} s/d {info['sampai']} · {info['grain']} · level {info['level']}"
                                  + (f" · neighbor {info['neighbor_km']:g} km" if info['neighbor_km'] else "")])
            ws.append(["Agregasi", "ΣNum/ΣDen pada level & periode yang diminta (bukan rata-rata rasio); cell → site/cluster "
                                   "lewat siteref F3; SE V2 TDD: Den × faktor " + f"{info['tdd']:g} (perkiraan)"])
            ws.append([])
        r0 = ws.max_row + (0 if ws.max_row > 1 or ws.cell(1, 1).value else -1) + 1
        if df is None or not len(df):
            ws.cell(r0, 1, "(kosong)")
            continue
        for j, c in enumerate(df.columns, 1):
            x = ws.cell(r0, j, str(c))
            x.fill, x.font = head_fill, head_font
            x.alignment = Alignment(wrap_text=True, vertical="center")
        for i, row in enumerate(df.itertuples(index=False), r0 + 1):
            for j, v in enumerate(row, 1):
                if v is not None and not isinstance(v, str) and pd.isna(v):
                    v = None
                elif hasattr(v, "to_pydatetime"):
                    v = v.to_pydatetime()
                c = ws.cell(i, j, v)
                c.font = body
                if isinstance(v, float):
                    c.number_format = "0.000"
        for j, c in enumerate(df.columns, 1):
            ws.column_dimensions[get_column_letter(j)].width = max(10, min(len(str(c)) + 2, 48 if nama != "Cakupan" else 120))
        ws.freeze_panes = ws.cell(r0 + 1, 2)
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def catat_riwayat(state_dir, req: Permintaan, out: Path, baris: int) -> None:
    p = Path(state_dir) / "request" / "riwayat.jsonl"
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("a", encoding="utf-8") as f:
        f.write(json.dumps({**asdict(req), "berkas": str(out), "baris": baris,
                            "user": getpass.getuser()}, ensure_ascii=False) + "\n")


def riwayat(state_dir) -> list[dict]:
    p = Path(state_dir) / "request" / "riwayat.jsonl"
    if not p.exists():
        return []
    out = []
    for line in p.read_text(encoding="utf-8").splitlines():
        try:
            out.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return out


def dari_riwayat(r: dict) -> Permintaan:
    keys = Permintaan.__dataclass_fields__.keys()
    return Permintaan(**{k: v for k, v in r.items() if k in keys and k != "waktu"})
