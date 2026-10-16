# [F1] dipindah dari ssh_app/ssh_draft.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
ssh_draft.py — susun draf sheet "4G KPI" laporan SSH dari arsip
================================================================

Tujuannya BUKAN menghasilkan laporan jadi. Tujuannya memangkas pekerjaan:
mengisi angka Before/After per sektor, mengusulkan vonis, dan menandai
dengan jelas mana yang belum bisa diisi — supaya penyusun laporan tinggal
memeriksa dan memutuskan, bukan menghitung ulang dari nol.

Tiga hal yang sengaja TIDAK dipatok di kode:

1. Daftar KPI, ambang, dan level evaluasi dibaca dari LAPORAN CONTOH yang
   diberikan, bukan ditulis di sini. Laporan berganti versi dan barisnya
   bisa bertambah; daftar yang dipatok akan diam-diam ketinggalan.
2. Pemetaan KPI ke kolom PMOWS dibaca dari `kpi_mapping_4g.csv` yang bisa
   disunting tanpa menyentuh kode. Baris yang kolomnya kosong dilaporkan
   sebagai "belum dipetakan", bukan dilewati diam-diam.
3. Vonis yang dihasilkan berstatus USULAN. Pada laporan 12JKU0044, 33 dari
   199 sel vonisnya tidak mengikuti ambang yang tertulis di laporan itu
   sendiri — sebagian memang keputusan manusia. Draf ini menyediakan kolom
   Override dan Alasan, bukan memaksa angkanya cocok.

Pemakaian:
    python ssh_draft.py --archive ./archive --contoh laporan_lama.xlsx \\
           --before 2026-01-01:2026-01-07 --after 2026-01-09:2026-01-15 \\
           --site JAW-JK-CKG-0450 --out Draf_4G_KPI.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
from datetime import datetime
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.ssh import band_map as band_map
from core.ssh import rules as rules

from core import theme as T

_S = T.excel_styles()
FONT_NAME = T.XL_FONT
HEAD_FILL = _S["head_fill"]
HEAD_FONT = _S["head_font"]
BODY_FONT = _S["body"]
TITLE_FONT = _S["title"]
SUB_FONT = _S["sub"]
NOTE_FONT = _S["note"]
GOOD_FILL = _S["good"]
WARN_FILL = _S["warn"]
BAD_FILL = _S["bad"]
INFO_FILL = _S["neutral"]
CAT_FILL = _S["band"]

CATEGORIES = {"accessibility", "retainability", "mobility", "quality", "integrity"}

# Ambang Improve dibandingkan pada AGREGAT sektor, bukan per cell. Diuji pada
# 12JKU0044: memakai agregat memperbaiki 8 dari 19 ketidakcocokan, karena
# sektor yang dipecah beam otomatis terlihat memburuk kalau dinilai per beam.
IMPROVE_ON_SECTOR = True


def read_layout(path: Path, sheet: str = "4G KPI") -> list[dict]:
    """
    Ambil kerangka KPI dari PROFIL (.csv) atau langsung dari laporan (.xlsx).

    Profil lebih disukai: laporan SSH berukuran ratusan MB dan membukanya
    memakan waktu lama padahal yang diambil cuma 34 baris. Profil dibuat
    sekali lewat ssh_profile.py, lalu dipakai berulang — dan ambangnya bisa
    disunting di sana tanpa menyentuh kode.
    """
    if path.suffix.lower() == ".csv":
        from core.ssh import profile as ssh_profile

        layout: list[dict] = []
        for entry in ssh_profile.read_profile(path):
            if entry["jenis"] == "kategori":
                layout.append({"kategori": entry["kpi"]})
                continue
            layout.append({
                "kpi": entry["kpi"],
                "level": entry["level"] or "Sector",
                "ambang_teks": entry["ambang"],
                "ambang": rules.parse_threshold(entry["ambang"]),
            })
        return layout
    return _read_layout_from_report(path, sheet)


def _read_layout_from_report(path: Path, sheet: str = "4G KPI") -> list[dict]:
    """
    Ambil daftar KPI, level evaluasi, dan ambang dari laporan contoh.

    Baris kategori (Accessibility, Quality, dst) dikenali dari kolom ambang
    yang kosong — bukan dari daftar nama yang dipatok, supaya kategori baru
    ikut terbaca.
    """
    book = load_workbook(path, read_only=True, data_only=True)
    sheet_obj = book[sheet]
    rows = list(sheet_obj.iter_rows(min_row=1, max_row=60, max_col=4,
                                    values_only=True))
    layout: list[dict] = []
    for row in rows[3:]:
        name = (str(row[1]).strip() if row[1] else "")
        if not name:
            continue
        level = (str(row[2]).strip() if row[2] else "")
        threshold = row[3]
        if not level and not threshold:
            if name.lower() in CATEGORIES or len(name.split()) <= 2:
                layout.append({"kategori": name})
            continue
        layout.append({
            "kpi": name,
            "level": "Site" if level.lower().startswith("site") else "Sector",
            "ambang_teks": threshold,
            "ambang": rules.parse_threshold(threshold),
        })
    book.close()
    return layout


def read_mapping(path: Path) -> dict[str, dict]:
    mapping = {}
    with path.open(encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            mapping[row["kpi_laporan"].strip()] = {
                "num": (row.get("num") or "").strip(),
                "den": (row.get("den") or "").strip(),
                "skala": float(row.get("skala") or 1),
                "sumber": (row.get("sumber") or "").strip().upper(),
                "rumus": (row.get("rumus") or "").strip(),
                "catatan": (row.get("catatan") or "").strip(),
            }
    return mapping


def fetch(archive: Path, tech: str, grain: str, window: tuple[str, str],
          site: str | None, cut_ssv: bool = False) -> pd.DataFrame:
    """Ambil arsip per (entity, indicator_name) untuk satu jendela waktu."""
    connection = duckdb.connect()
    try:
        connection.execute(
            f"""
            CREATE VIEW obs AS
            SELECT * FROM read_parquet('{archive.as_posix()}/**/*.parquet',
                                       hive_partitioning = 1, union_by_name = true)
            """
        )
        # [F4] site boleh daftar (tower + site pasangan): SSV mengatribusikan cell site pasangan
        # (mis. SF CBI-8639) ke Final TowerID site KEEP (CBI-0362).
        sites = [x.strip() for x in str(site).replace("+", "|").split("|") if x.strip()] if site else []
        clause = ("AND (" + " OR ".join(["site_id ILIKE '%' || ? || '%'"] * len(sites)) + ")") if sites else ""
        params = [tech, grain, window[0], window[1]] + sites
        if cut_ssv:
            # [F4 B1] tiru SSV PassFail: SUMIFS(Date, "<=" & Stop) dengan Stop = tanggal 00:00,
            # sehingga baris BH hari terakhir (jam sibuk > 00:00) tidak ikut terhitung.
            clause += " AND time <= CAST(? AS TIMESTAMP)"
            params.append(window[1])
        return connection.execute(f"""
            SELECT entity, indicator_name,
                   ANY_VALUE(CAST(band AS VARCHAR)) AS band,
                   SUM(value) AS total,
                   COUNT(DISTINCT time) AS n_jam
            FROM obs
            WHERE tech = ? AND grain = ?
              AND date >= CAST(? AS DATE) AND date <= CAST(? AS DATE)
              {clause}
            GROUP BY entity, indicator_name
        """, params).df()
    finally:
        connection.close()


#: grain arsip lama → grain store bersama (BH PMOWS tidak dimigrasi → tetap arsip lama)
GRAIN_STORE = {"1H": "1h", "1h": "1h", "1d": "1d", "1D": "1d", "BH": "bh"}   # F7-13: BH di store bersama


def grain_tersedia(archive, kpi_root, tech: str) -> tuple[set, str]:
    """[F7-11] Grain draf yang tersedia untuk tech ini → ({'1d', '1H', 'BH'…}, sumber). Store bersama dulu (1h → '1H'),
    arsip PMOWS lama cadangan transisi (grain BH hanya ada di sana sampai grain BH dimigrasi)."""
    ada, sumber = set(), []
    if kpi_root:
        r = Path(kpi_root) / "source=PMOWS" / f"tech={tech}"
        s = {p.name.split("=")[1] for p in r.glob("grain=*") if any(p.rglob("*.parquet"))}
        if s:
            ada |= {{"1h": "1H", "bh": "BH"}.get(g, g) for g in s}
            sumber.append("store bersama")
    if archive:
        lama = {p.name.split("=")[1] for p in Path(archive).glob(f"tech={tech}/grain=*")}
        if lama - ada:
            sumber.append("arsip PMOWS lama")
        ada |= lama
    return ada, " + ".join(sumber) or "-"


def pilih_grain(archive, kpi_root, tech: str) -> tuple[str, list, str]:
    """grain otomatis draf: 1d bila ada, lalu 1H, lalu grain lain selain BH; default 1d."""
    ada, sumber = grain_tersedia(archive, kpi_root, tech)
    g = "1d" if "1d" in ada else ("1H" if "1H" in ada else next(iter(sorted(ada - {"BH"})), "1d"))
    return g, sorted(ada), sumber


def ada_store(kpi_root, tech: str, grain: str, window: tuple[str, str]) -> bool:
    """[F6 A2] Store bersama (source=PMOWS) punya data tech/grain ini untuk SEMUA tanggal di jendela?"""
    g = GRAIN_STORE.get(grain)
    if not kpi_root or not g:
        return False
    r = Path(kpi_root) / "source=PMOWS" / f"tech={tech}" / f"grain={g}"
    if not r.exists():
        return False
    for d in pd.date_range(window[0], window[1]).strftime("%Y-%m-%d"):
        if not (any((r / f"date={d}").glob("*.parquet")) or any((r / f"month={d[:7]}").glob("*.parquet"))):
            return False
    return True


def fetch_store(kpi_root, tech: str, grain: str, window: tuple[str, str], site: str | None,
                cut_ssv: bool = False, peta: pd.DataFrame | None = None) -> pd.DataFrame:
    """[F6 A2] Sama dengan fetch() tetapi dari store bersama (PMOWS format lebar, batch terbaru menang).
    Saring site = siteref (cell → tower, seperti site_id arsip lama yang diisi dari siteref saat ingest), cadangan
    kolom site store (MSC tarikan). Jam dengan nilai kosong tetap dihitung di n_jam (= arsip lama)."""
    from core import arsip_kpi as A
    g = GRAIN_STORE[grain]
    con = duckdb.connect()
    try:
        cnt = A.view(con, kpi_root, tech, g, "pm", "PMOWS")
        ada = {r[0] for r in con.execute("DESCRIBE SELECT * FROM pm").fetchall()}
        pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str)})
        con.register("peta_df", pk[["cell", "tower"]].drop_duplicates("cell"))
        sites = [x.strip() for x in str(site).replace("+", "|").split("|") if x.strip()] if site else []
        kol_site = "COALESCE(m.tower, NULLIF(CAST(p.site AS VARCHAR), ''))" if "site" in ada else "m.tower"
        clause = ("AND (" + " OR ".join([f"{kol_site} ILIKE '%' || ? || '%'"] * len(sites)) + ")") if sites else ""
        params = [window[0], window[1]] + sites
        if cut_ssv:
            clause += " AND p.waktu <= CAST(? AS TIMESTAMP)"
            params.append(window[1])
        band = "CAST(p.band AS VARCHAR)" if "band" in ada else "NULL::VARCHAR"
        q = ", ".join('"' + c.replace('"', '""') + '"' for c in cnt)
        qp = ", ".join('p."' + c.replace('"', '""') + '"' for c in cnt)
        return con.execute(f"""
            SELECT entity, indicator_name, ANY_VALUE(band) AS band, SUM(value) AS total, COUNT(DISTINCT waktu) AS n_jam
            FROM (SELECT p.cell AS entity, p.waktu AS waktu, {band} AS band, {qp}
                  FROM pm p LEFT JOIN peta_df m ON m.cell = p.cell
                  WHERE p.date >= CAST(? AS DATE) AND p.date <= CAST(? AS DATE) {clause})
                 UNPIVOT INCLUDE NULLS (value FOR indicator_name IN ({q}))
            GROUP BY entity, indicator_name
        """, params).df()
    finally:
        con.close()


def fetch_prs(archive_prs: Path, window: tuple[str, str], site: str | None) -> pd.DataFrame:
    """[F4] Counter PRS (arsip source=PRS) dalam bentuk yang sama dengan fetch(): entity, indicator_name, total, n_jam."""
    files = sorted(Path(archive_prs).glob("source=PRS/tech=4G/ip=*/date=*/*.parquet")) if archive_prs else []
    files = [f for f in files if window[0] <= f.parent.name[5:] <= window[1]]
    if not files:
        return pd.DataFrame(columns=["entity", "indicator_name", "band", "total", "n_jam"])
    d = pd.concat((pd.read_parquet(f) for f in files), ignore_index=True)
    if site:
        sites = [x.strip() for x in str(site).replace("+", "|").split("|") if x.strip()]
        d = d[d["site_id"].isin(sites)]
    d = d.drop_duplicates(["time", "entity", "indicator_name"], keep="last")
    g = d.groupby(["entity", "indicator_name"])
    return pd.DataFrame({"total": g["value"].sum(), "n_jam": g["time"].nunique()}).reset_index().assign(band=None)


_REF = re.compile(r"\{([^{}]+)\}")


def by_formula(frame: pd.DataFrame, rumus: str, band_category=None, band_lookup=None) -> dict:
    """[F4] KPI berumus (mis. VoLTE CSSR bertahap, HOSR PRS): {nama indikator} diganti Σ nilainya per
    sektor/SITE, lalu ekspresi aritmetika dievaluasi. Hanya + - * / ( ) angka yang diizinkan."""
    names = _REF.findall(rumus)
    if frame.empty or not names:
        return {}
    sub = frame[frame["indicator_name"].isin(names)].copy()
    if band_category is not None and not sub.empty:
        bm = sub["entity"].map(band_lookup) if band_lookup else sub["band"]
        sub = sub[bm.map(band_map.category_of) == band_category]
    if sub.empty:
        return {}
    sub["sektor"] = sub["entity"].map(rules.sector_of)
    out = {}
    for key, grp in list(sub.groupby("sektor")) + [("SITE", sub)]:
        tot = grp.groupby("indicator_name")["total"].sum()
        if any(n not in tot.index for n in names):
            continue
        expr = _REF.sub(lambda m: repr(float(tot[m.group(1)])), rumus)
        if not re.fullmatch(r"[\d.eE+\-*/() ]+", expr):
            raise ValueError(f"rumus tidak aman: {rumus}")
        try:
            v = eval(expr, {"__builtins__": {}}, {})  # noqa: S307 — hanya angka & operator (dicek di atas)
        except ZeroDivisionError:
            continue
        out[key] = float(v)
    return out


_VOLUME = re.compile(r"payload|traffic|volume|_GB|\(GB\)", re.I)


def _is_volume(name: str) -> bool:
    return bool(_VOLUME.search(name or "")) and not re.search(r"user", name or "", re.I)


def by_sector(frame: pd.DataFrame, num: str, den: str, scale: float,
              band_category: str | None = None,
              band_lookup: dict | None = None, ssv: bool = False) -> dict:
    """
    Hitung nilai per sektor. Sektor diambil dari digit terakhir Cell ID —
    pola yang sama dipakai sheet Source workbook CCH untuk memisahkan CID.

    `band_category` (LOWBAND/MIDBAND_18/MIDBAND_21/HIGHBAND), kalau diisi,
    membatasi perhitungan hanya ke cell yang bandnya masuk kategori itu.
    Band diambil dari `band_lookup` (pemetaan Cellname -> band dari siteref,
    lihat siteref_tool.py) kalau ada; kalau tidak, dari kolom `band` di
    arsip. Siteref didahulukan karena tarikan PMOWS sering tidak membawa
    kolom band yang terisi.

    Mengembalikan {nomor sektor: nilai} plus kunci 'SITE' untuk agregat
    seluruh site, karena sebagian KPI dievaluasi di level site.
    """
    if frame.empty or not num:
        return {}
    wanted = {num} | ({den} if den else set())
    subset = frame[frame["indicator_name"].isin(wanted)].copy()
    band_mentah = subset["entity"].map(band_lookup) if band_lookup else subset["band"]
    if band_category in ("L900", "NON_L900"):
        # [F4 perbaikan] baris 'UL Interference L900' / 'Non-L900' dulu tidak difilter
        # sehingga keduanya bernilai identik (site tanpa L900 pun terisi di baris L900).
        is900 = band_mentah.astype(str).str.contains("900", na=False)
        subset = subset[is900 if band_category == "L900" else ~is900]
    elif band_category is not None:
        subset = subset[band_mentah.map(band_map.category_of) == band_category]
    if subset.empty:
        return {}
    subset["sektor"] = subset["entity"].map(rules.sector_of)

    result: dict = {}
    groups = list(subset.groupby("sektor")) + [("SITE", subset)]
    for key, group in groups:
        numerator = group.loc[group["indicator_name"] == num, "total"].sum()
        if den:
            denominator = group.loc[group["indicator_name"] == den, "total"].sum()
            value = (numerator / denominator * scale) if denominator else None
        elif _is_volume(num):
            value = numerator          # volume (payload/traffic): dijumlahkan
        else:
            # [F4 perbaikan] KPI jadi non-volume (mis. jumlah user) dulu dijumlahkan
            # lintas jam → RRC Connected User site = Σ rata-rata per jam. Sekarang:
            # rata-rata per jam dari jumlah semua cell grup (Σ nilai / jumlah jam).
            jam = group.loc[group["indicator_name"] == num, "n_jam"].max() if "n_jam" in group else None
            # versi SSV (PassFail) menjumlahkan tanpa membagi jumlah hari/jam
            value = numerator if ssv else ((numerator / jam) if jam else numerator)
        if value is not None and value == value:
            result[key] = float(value)
    return result


def build(archive: Path, sample: Path, mapping_path: Path, before: tuple,
          after: tuple, site: str | None, tech: str, grain: str,
          should_cancel=None, band_lookup: dict | None = None, archive_prs: Path | None = None,
          kpi_root: Path | None = None, peta: pd.DataFrame | None = None, log=None) -> tuple:
    """
    `band_lookup` adalah pemetaan Cellname -> band dari siteref (lihat
    siteref_tool.band_lookup). Dipakai memisahkan KPI per band. Kalau tidak
    diberikan, band diambil dari kolom `band` di arsip — yang sering kosong
    kalau tarikan PMOWS-nya tidak memuatnya.
    [F6 A2] `kpi_root`: Before/After dibaca dari store bersama bila kedua jendela lengkap di sana; selain itu arsip
    PMOWS lama (masih ditulis ganda selama transisi). F7-13: BH juga dari store (grain bh) bila jendelanya lengkap.
    """
    layout = read_layout(sample)
    mapping = read_mapping(mapping_path)

    pakai_store = all(ada_store(kpi_root, tech, grain, w) for w in (before, after))
    ambil = (lambda w: fetch_store(kpi_root, tech, grain, w, site, peta=peta)) if pakai_store \
        else (lambda w: fetch(archive, tech, grain, w, site))
    if log:
        log(f"draf SSH {tech} {grain}: Before/After dari " + ("store bersama (state/kpi)" if pakai_store else
                                                            "arsip PMOWS lama (jendela belum lengkap di store bersama)"))
    before_frame = ambil(before)
    after_frame = ambil(after)
    if pakai_store and before_frame.empty and after_frame.empty:
        # site tidak terpetakan di store (mis. siteref belum dibangun → cell XL tanpa tower) → arsip lama (site_id dari
        # siteref saat ingest) selama masa transisi
        before_frame = fetch(archive, tech, grain, before, site)
        after_frame = fetch(archive, tech, grain, after, site)
        if log:
            log(f"draf SSH {tech}: store bersama tidak punya baris untuk {site} (siteref belum dimuat? cell → tower dari "
                "siteref) → arsip PMOWS lama")
    # [F4 B1] KPI bersumber BH (SSV: RRC User, User/Cell Throughput) diambil dari tarikan BH PMOWS
    # (template RAN_4G_Connected_User) — jendela penuh, plus versi SSV sebagai pembanding.
    def _safe(*a, **k):
        try:
            return fetch(*a, **k)
        except Exception:  # noqa: BLE001 — arsip tanpa partisi BH
            return pd.DataFrame()
    # F7-13: BH dari store bersama bila kedua jendela lengkap di sana (grain bh), selain itu arsip lama (transisi)
    bh_store = all(ada_store(kpi_root, tech, "BH", w) for w in (before, after))
    ambil_bh = (lambda w, ssv=False: fetch_store(kpi_root, tech, "BH", w, site, cut_ssv=ssv, peta=peta)) if bh_store         else (lambda w, ssv=False: _safe(archive, tech, "BH", w, site, cut_ssv=ssv))
    if log:
        log(f"draf SSH {tech} BH: dari " + ("store bersama" if bh_store else "arsip PMOWS lama (BH belum lengkap di store)"))
    bh = {"before": ambil_bh(before), "after": ambil_bh(after),
          "before_ssv": ambil_bh(before, True), "after_ssv": ambil_bh(after, True)}

    sectors = sorted(
        {s for s in before_frame["entity"].map(rules.sector_of).dropna()} |
        {s for s in after_frame["entity"].map(rules.sector_of).dropna()}
    ) if not (before_frame.empty and after_frame.empty) else []

    baris = []
    belum_dipetakan = []
    for item in layout:
        # Diperiksa di sela KPI: tiap KPI adalah beberapa agregasi terpisah,
        # jadi ini titik henti yang wajar tanpa meninggalkan hasil separuh.
        if should_cancel is not None and should_cancel():
            print("[DIBATALKAN] sisa KPI tidak diproses.")
            break
        if "kategori" in item:
            baris.append({"kategori": item["kategori"]})
            continue

        name = item["kpi"]
        info = mapping.get(name)
        if not info or not (info["num"] or info.get("rumus")):
            belum_dipetakan.append(name)
            baris.append({
                "kpi": name, "level": item["level"],
                "ambang_teks": item["ambang_teks"], "ambang": item["ambang"],
                "belum": True,
                "catatan": (info or {}).get("catatan", "belum ada di tabel pemetaan"),
            })
            continue

        kategori_band = band_map.band_of_kpi_name(name)
        if re.search(r"non[- ]?l900", name, re.I):
            kategori_band = "NON_L900"
        elif re.search(r"\bL900\b", name):
            kategori_band = "L900"
        extra = {}
        if info.get("rumus"):
            if info.get("sumber") == "PRS":
                fb, fa = fetch_prs(archive_prs, before, site), fetch_prs(archive_prs, after, site)
                kosong = "butuh tarikan PRS (template 4G_SSH_HO_Rank4) di arsip PRS"
            elif info.get("sumber") == "BH" and grain != "BH":
                fb, fa = bh["before"], bh["after"]
                kosong = "butuh tarikan BH PMOWS (template RAN_4G_Connected_User)"
            else:
                fb, fa, kosong = before_frame, after_frame, ""
            b_values, a_values = by_formula(fb, info["rumus"], kategori_band, band_lookup), \
                by_formula(fa, info["rumus"], kategori_band, band_lookup)
            cat = info["catatan"]
            if not b_values and not a_values and kosong:
                cat = kosong + (f" — {cat}" if cat else "")
            baris.append({"kpi": name, "level": item["level"], "ambang_teks": item["ambang_teks"],
                          "ambang": item["ambang"], "before": b_values, "after": a_values, "belum": False,
                          "catatan": cat, "sumber": info.get("sumber")})
            continue
        if info.get("sumber") == "BH" and grain != "BH":
            if bh["before"].empty and bh["after"].empty:
                baris.append({"kpi": name, "level": item["level"], "ambang_teks": item["ambang_teks"],
                              "ambang": item["ambang"], "before": {}, "after": {}, "belum": False,
                              "catatan": "butuh tarikan BH PMOWS (template RAN_4G_Connected_User) — "
                                         "tidak dihitung dari semua jam"})
                continue
            b_values = by_sector(bh["before"], info["num"], info["den"], info["skala"], kategori_band, band_lookup)
            a_values = by_sector(bh["after"], info["num"], info["den"], info["skala"], kategori_band, band_lookup)
            extra = {"before_ssv": by_sector(bh["before_ssv"], info["num"], info["den"], info["skala"],
                                             kategori_band, band_lookup, ssv=True),
                     "after_ssv": by_sector(bh["after_ssv"], info["num"], info["den"], info["skala"],
                                            kategori_band, band_lookup, ssv=True), "sumber": "BH"}
        else:
            b_values = by_sector(before_frame, info["num"], info["den"], info["skala"],
                                 kategori_band, band_lookup)
            a_values = by_sector(after_frame, info["num"], info["den"], info["skala"],
                                 kategori_band, band_lookup)
        catatan = info["catatan"]
        if extra:
            fmt = lambda d: "-" if d.get("SITE") is None else f"{d['SITE']:.4g}"
            catatan = (f"BH jendela penuh · versi SSV (baris BH hari terakhir tidak terhitung): Before {fmt(extra['before_ssv'])}, "
                       f"After {fmt(extra['after_ssv'])}" + (f" — {catatan}" if catatan else ""))
        if not b_values and not a_values:
            # Dipetakan, tapi kolomnya memang tidak ada di arsip — beda
            # sebabnya dari "belum dipetakan", dan tindak lanjutnya juga beda.
            # Untuk KPI per-band, ini juga terjadi wajar kalau site itu
            # memang tidak punya cell di band tersebut.
            sebab = (f"tidak ada cell band {kategori_band} di site ini"
                    if kategori_band else
                    f"kolom '{info['num']}' tidak ada di arsip untuk cakupan ini")
            catatan = sebab + (f" — {catatan}" if catatan else "")
        baris.append({
            "kpi": name, "level": item["level"],
            "ambang_teks": item["ambang_teks"], "ambang": item["ambang"],
            "before": b_values, "after": a_values, "belum": False,
            "catatan": catatan, **extra,
        })

    return baris, sectors, belum_dipetakan


def write_site_sheet(book: Workbook, sheet_name: str, baris: list, sectors: list,
                     meta: dict, profil: list | None = None) -> dict:
    """
    Tulis satu sheet draf "4G KPI" untuk satu site ke dalam Workbook yang
    sudah ada. Dipisah dari write() supaya bisa dipanggil berulang per site
    ke satu file gabungan (lihat ssh_batch.py).
    F10-11: vonis berdampingan — 'Vonis S1..' = ambang laporan (seperti sebelumnya, dasar hitungan); tiap profil tambahan
    (core/ssh/vonis_profil: 'PIC' = ambang toleransi reviewer Workable, profil lain dari data/ssh_vonis/*.csv) mendapat
    kolom 'Ambang <profil>' + 'Vonis <profil> S1..'. Baris 4: ringkasan KPI×sektor PASS di profil tapi NOT PASS di laporan.
    """
    from core.ssh import vonis_profil as VP
    if profil is None:
        profil = VP.tambahan([b["kpi"] for b in baris if "kpi" in b])
    sheet = book.create_sheet(sheet_name[:31])

    sheet["A1"] = "DRAF — bukan laporan final"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = (f"{meta['site'] or 'semua site'} · Before {meta['before'][0]}..{meta['before'][1]}"
                   f" · After {meta['after'][0]}..{meta['after'][1]}"
                   f" · dibuat {datetime.now():%Y-%m-%d %H:%M}")
    sheet["A2"].font = NOTE_FONT
    sheet["A3"] = ("Kolom Vonis berisi USULAN dari ambang tertulis. Pada laporan "
                   "contoh, 33 dari 199 sel tidak mengikuti ambangnya sendiri — "
                   "sebagian memang keputusan manusia. Pakai kolom Override bila perlu.")
    sheet["A3"].font = Font(name=FONT_NAME, italic=True, size=9, color="C00000")

    label = [f"S{int(s)}" for s in sectors]
    head = (["KPI", "Level", "Ambang"]
            + [f"Before {x}" for x in label]
            + [f"After {x}" for x in label]
            + [f"Vonis {x}" for x in label]
            + [h for p in profil for h in [f"Ambang {p.nama}"] + [f"Vonis {p.nama} {x}" for x in label]]
            + ["Override", "Alasan override", "Catatan pemetaan"])
    beda = {p.nama: 0 for p in profil}            # KPI×sektor PASS di profil tapi NOT PASS di laporan
    dinilai = {p.nama: 0 for p in profil}
    start = 5
    for index, text in enumerate(head, start=1):
        cell = sheet.cell(start, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="bottom")

    row = start + 1
    counts = {rules.PASS: 0, rules.NOT_PASS: 0, rules.INFO: 0, "belum": 0}
    for item in baris:
        if "kategori" in item:
            cell = sheet.cell(row, 1, item["kategori"])
            cell.font = Font(name=FONT_NAME, bold=True, size=10)
            for column in range(1, len(head) + 1):
                sheet.cell(row, column).fill = CAT_FILL
            row += 1
            continue

        sheet.cell(row, 1, item["kpi"]).font = BODY_FONT
        sheet.cell(row, 2, item["level"]).font = BODY_FONT
        sheet.cell(row, 3, item["ambang_teks"]).font = BODY_FONT

        if item["belum"]:
            counts["belum"] += 1
            cell = sheet.cell(row, 4, "BELUM DIPETAKAN")
            cell.font = BODY_FONT
            for column in range(1, len(head) + 1):
                sheet.cell(row, column).fill = WARN_FILL
            sheet.cell(row, len(head), item["catatan"]).font = NOTE_FONT
            row += 1
            continue

        site_level = item["level"] == "Site"
        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            value = item["before"].get(key)
            cell = sheet.cell(row, 4 + offset, value)
            cell.font = BODY_FONT
            cell.number_format = "#,##0.0000"
        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            value = item["after"].get(key)
            cell = sheet.cell(row, 4 + len(sectors) + offset, value)
            cell.font = BODY_FONT
            cell.number_format = "#,##0.0000"

        for offset, sector in enumerate(sectors):
            key = "SITE" if site_level else sector
            before_value = item["before"].get(key)
            after_value = item["after"].get(key)
            hasil = rules.verdict(item["ambang"], before_value, after_value,
                                  item["kpi"])
            column = 4 + 2 * len(sectors) + offset
            cell = sheet.cell(row, column, hasil)
            cell.font = BODY_FONT
            if hasil == rules.PASS:
                cell.fill = GOOD_FILL
                counts[rules.PASS] += 1
            elif hasil == rules.NOT_PASS:
                cell.fill = BAD_FILL
                counts[rules.NOT_PASS] += 1
            else:
                cell.fill = INFO_FILL
                counts[rules.INFO] = counts.get(rules.INFO, 0) + 1

        col = 4 + 3 * len(sectors)
        for p in profil:                                   # F10-11: vonis profil tambahan berdampingan
            sheet.cell(row, col, p.teks(item["kpi"])).font = BODY_FONT
            for offset, sector in enumerate(sectors):
                key = "SITE" if site_level else sector
                b_, a_ = item["before"].get(key), item["after"].get(key)
                v = p.vonis(item["kpi"], b_, a_)
                cell = sheet.cell(row, col + 1 + offset, v)
                cell.font = BODY_FONT
                cell.fill = GOOD_FILL if v == rules.PASS else BAD_FILL if v == rules.NOT_PASS else INFO_FILL
                if v in (rules.PASS, rules.NOT_PASS):
                    dinilai[p.nama] += 1
                    if v == rules.PASS and rules.verdict(item["ambang"], b_, a_, item["kpi"]) == rules.NOT_PASS:
                        beda[p.nama] += 1
            col += 1 + len(sectors)

        sheet.cell(row, len(head), item["catatan"]).font = NOTE_FONT
        row += 1

    if profil:
        sheet["A4"] = " · ".join(f"{beda[p.nama]} KPI×sektor PASS di {p.nama} tapi NOT PASS di laporan "
                                 f"(dari {dinilai[p.nama]} KPI×sektor yang punya ambang {p.nama}; ambang {p.sumber})"
                                 for p in profil) + " · '-' = KPI tanpa ambang di profil itu"
        sheet["A4"].font = Font(name=FONT_NAME, bold=True, size=10)
        counts["beda_profil"] = dict(beda)
    widths = ([40, 9, 13] + [13] * (3 * len(sectors))
              + [w for _ in profil for w in [11] + [13] * len(sectors)] + [12, 26, 46])
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = sheet.cell(start + 1, 4)
    return counts


def write(baris: list, sectors: list, belum: list, out: Path, meta: dict) -> Path:
    book = Workbook()
    book.remove(book.active)
    counts = write_site_sheet(book, "Draf 4G KPI", baris, sectors, meta)

    # Sheet kedua: apa yang belum bisa diisi, supaya tidak tersembunyi
    todo = book.create_sheet("Belum bisa diisi")
    todo["A1"] = "KPI yang belum bisa dihitung"
    todo["A1"].font = TITLE_FONT
    todo["A2"] = ("Bukan berarti datanya tidak ada — berarti pemetaan ke kolom "
                  "PMOWS belum diketahui. Lengkapi di kpi_mapping_4g.csv, "
                  "lalu jalankan ulang.")
    todo["A2"].font = NOTE_FONT
    for index, text in enumerate(["KPI", "Catatan"], start=1):
        cell = todo.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, item in enumerate(
            [b for b in baris if b.get("belum")], start=5):
        todo.cell(offset, 1, item["kpi"]).font = BODY_FONT
        cell = todo.cell(offset, 2, item["catatan"])
        cell.font = BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        for column in (1, 2):
            todo.cell(offset, column).fill = WARN_FILL
    todo.column_dimensions["A"].width = 40
    todo.column_dimensions["B"].width = 80

    out.parent.mkdir(parents=True, exist_ok=True)
    book.save(out)
    return out, counts


def parse_window(text: str) -> tuple[str, str]:
    parts = text.split(":")
    if len(parts) != 2:
        raise SystemExit(f"Rentang harus AWAL:AKHIR, bukan '{text}'")
    return parts[0].strip(), parts[1].strip()


def main() -> None:
    here = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Susun draf sheet 4G KPI laporan SSH")
    parser.add_argument("--archive", required=True)
    parser.add_argument("--contoh", required=True, metavar="PROFIL_ATAU_LAPORAN",
                        help="profil .csv (disarankan) atau laporan SSH .xlsx")
    parser.add_argument("--mapping", default=str(here / "kpi_mapping_4g.csv"))
    parser.add_argument("--before", required=True, metavar="AWAL:AKHIR")
    parser.add_argument("--after", required=True, metavar="AWAL:AKHIR")
    parser.add_argument("--site", default=None)
    parser.add_argument("--tech", default="4G_XL")
    parser.add_argument("--grain", default="1d")
    parser.add_argument("--out", default="Draf_4G_KPI.xlsx")
    args = parser.parse_args()

    before = parse_window(args.before)
    after = parse_window(args.after)

    baris, sectors, belum = build(
        Path(args.archive), Path(args.contoh), Path(args.mapping),
        before, after, args.site, args.tech, args.grain)

    if not sectors:
        print("Tidak ada data di arsip untuk cakupan itu.")
        print("Periksa rentang tanggal, filter site, dan grain.")
        return

    path, counts = write(baris, sectors, belum, Path(args.out), {
        "site": args.site, "before": before, "after": after})

    total_kpi = sum(1 for b in baris if "kategori" not in b)
    kosong = sum(1 for b in baris if "kategori" not in b and not b.get("belum")
                 and not b.get("before") and not b.get("after"))
    print(f"Sektor terdeteksi : {sectors}")
    print(f"Baris KPI         : {total_kpi}")
    print(f"  terisi          : {total_kpi - counts['belum']}")
    print(f"  belum dipetakan : {counts['belum']}")
    print(f"  dipetakan tapi kolomnya tidak ada di arsip : {kosong}")
    print(f"Vonis usulan      : {counts[rules.PASS]} PASS, "
          f"{counts[rules.NOT_PASS]} NOT PASS, {counts.get(rules.INFO, 0)} lainnya")
    print(f"\n-> {path}")
    print("Vonis di draf ini USULAN. Periksa, lalu pakai kolom Override bila "
          "keputusannya berbeda.")


if __name__ == "__main__":
    main()
