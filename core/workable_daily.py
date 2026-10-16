"""
core/workable_daily.py — Workable Daily: urutan prioritas site yang paling mudah dikejar.

Tujuan (PIC, 8 Okt 2026): dari site yang belum memenuhi target, pilih yang paling mudah dibuat lolos
dulu. Bukan sekadar lolos/gagal — keluarannya daftar URUT.

Aturan yang dikonfirmasi PIC:
  - 13 Okt: dinilai per site per BAND SATUAN (L850, L900, L1800, L2100, L2300; L700 hanya bila opsi 'L700 = LB'),
    BUKAN gabungan LB/MB/HB — alasan reject reviewer menyebut band satuan ("SE Band 2100 not pass"); MB gabungan
    menutupi L2100 yang gagal (KWG-1015 PRS 8 Okt: L1800 1,87 / L2100 1,31 → MB 1,64 lolos).
  - ambang per PROFIL di data/workable_daily_ambang.csv: 'reviewer' (default, PIC 13 Okt) dan 'spesifikasi 8 Okt'
    (pembanding; tiap run dihitung juga → kolom 'Status (spesifikasi 8 Okt)')
  - Avail stable (PIC 13 Okt): availability ≥ 99% per band pada H-1..H-n (AVAIL_HARI, default 3), peran blokir →
    status 'Tidak stabil' (HOLD (Avail)) bila ADA hari < 99%; data < n hari → kolom Avail 'belum dinilai (k/n hari)',
    status KPI tidak diturunkan (koreksi user 14 Okt); NO DATA hanya bila KPI-nya sendiri kosong
  - data daily H-1; mode lama (kelompok LB/MB/HB, 8 Okt) tetap ada untuk pembanding & regresi report cloud (G4.20)

Masih asumsi (bisa disetel lewat argumen, belum dikonfirmasi):
  - QPSK gagal (≥ 50%) → kelompok "Jangan submit" (peran 'blokir' di tabel ambang)
  - "Hampir": ≤ HAMPIR_MAX_GAGAL KPI×band gagal DAN tiap selisih ≤ HAMPIR_MAX_GAP dari ambang
  - XL dan SF dihitung terpisah (counter beda vendor/penamaan; tidak dicampur dalam satu rasio)
  - KPI×band yang kosong → "Data kurang" (bukan Workable)

Kolom (konfirmasi PIC 8 Okt): SE XL = 4G_Spectral_Efficiency_DL_*_V2 · CQI = 4G_Cell_CQI_Num/Den.

Kelompok & urutan:  1 Workable · 2 Hampir · 3 Sulit · 4 Jangan submit (QPSK) / Tidak stabil (Avail) · 5 Data kurang
Di dalam kelompok: jumlah KPI×band gagal ↑, lalu total selisih relatif ↑.
"""
from __future__ import annotations

import csv
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

import duckdb
import pandas as pd

from core.runtime import DataTidakAda

ROOT = Path(__file__).resolve().parent.parent
AMBANG_CSV = ROOT / "data" / "workable_daily_ambang.csv"

HAMPIR_MAX_GAGAL = 2
HAMPIR_MAX_GAP = 0.10

BAND_GROUP = {"850": "LB", "900": "LB", "1800": "MB", "2100": "MB", "2300": "HB"}
BAND_SATUAN = {"700": "L700", "850": "L850", "900": "L900", "1800": "L1800", "2100": "L2100", "2300": "L2300"}
#: urutan kolom nilai: band satuan (aturan 13 Okt), lalu kelompok (mode lama)
BANDS = ("L700", "L850", "L900", "L1800", "L2100", "L2300", "LB", "MB", "HB")
KPIS = ("SE", "CQI", "Rank2", "QPSK")

#: aturan penilaian (diatur tab Workable lewat aturan()): band satuan, profil ambang, syarat Avail stable
PER_BAND = True                    # False = kelompok LB/MB/HB (aturan lama 8 Okt) — pembanding & regresi
PROFIL = "reviewer"                # profil di data/workable_daily_ambang.csv
PROFIL_PEMBANDING = "spesifikasi 8 Okt"
AVAIL = True                       # syarat Avail stable (PIC 13 Okt)
AVAIL_HARI = 3
#: kelompok mode lama ← baris band satuan profil yang sama
_WAKIL = {"LB": "L900", "MB": "L1800", "HB": "L2300"}

#: indikator arsip PMOWS per tech: kpi → (num, den, skala)
SPEC = {
    # SE XL = versi V2 (konfirmasi PIC 8 Okt 2026); versi 1 memberi nilai jauh lebih rendah (KWG-1082 HB 1,44 vs 2,09)
    "4G_XL": {"SE": ("4G_Spectral_Efficiency_DL_Num_V2", "4G_Spectral_Efficiency_DL_Den_V2", 1),
              "CQI": ("4G_Cell_CQI_Num", "4G_Cell_CQI_Den", 1),     # konfirmasi PIC: 4G_Cell_CQI (bukan Average CQI)
              "Rank2": ("4G_Cell_MIMO Transmission Rank eq 2 Rate_Num",
                        "4G_Cell_MIMO Transmission Rank eq 2 Rate_Den", 100),
              "QPSK": ("4G_Cell_QPSK Rate_Num", "4G_Cell_QPSK Rate_Den", 100)},
    "4G_SF": {"SE": ("Spectral Efficiency_Num", "Spectral Efficiency_Den", 1),
              "CQI": ("CQI_Num", "CQI_Den", 1),
              "Rank2": ("MIMO Transmission Rank2 Rate_Num", "MIMO Transmission Rank2 Rate_Den", 100),
              "QPSK": ("DL QPSK Ratio_Num", "DL QPSK Ratio_Den", 100)},
}
STATUS_ORDER = {"Workable": 1, "Hampir": 2, "Sulit": 3, "Jangan submit": 4, "Tidak stabil": 4, "Data kurang": 5}


@dataclass
class Ambang:
    kpi: str
    band: str
    op: str
    nilai: float
    peran: str

    def lolos(self, v: float) -> bool:
        return {">": v > self.nilai, ">=": v >= self.nilai, "<": v < self.nilai, "<=": v <= self.nilai}[self.op]

    def gap(self, v: float) -> float:
        """Selisih relatif ke ambang (0 bila lolos). '>' : kurang berapa; '<' : lebih berapa."""
        if self.lolos(v):
            return 0.0
        return (self.nilai - v) / self.nilai if self.op.startswith(">") else (v - self.nilai) / self.nilai


def baris_ambang(path: Path = AMBANG_CSV, profil: str | None = None) -> list[dict]:
    """Baris tabel ambang untuk satu profil (+ baris profil '*', mis. Avail). Berkas lama tanpa kolom profil = '*'."""
    profil = profil or PROFIL
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    return [r for r in rows if (r.get("profil") or "*").strip() in ("*", profil)]


def profil_tersedia(path: Path = AMBANG_CSV) -> list[str]:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(dict.fromkeys(r["profil"].strip() for r in csv.DictReader(f) if (r.get("profil") or "*").strip() != "*"))


def load_ambang(path: Path = AMBANG_CSV, profil: str | None = None, kelompok: bool | None = None,
                avail: bool | None = None) -> dict[tuple[str, str], Ambang]:
    """{(kpi, band): Ambang} untuk profil aktif. kelompok (mode lama): LB/MB/HB ← baris L900/L1800/L2300 profil itu.
    Baris Avail (band '*') hanya bila avail (default AVAIL)."""
    kelompok = (not PER_BAND) if kelompok is None else kelompok
    avail = AVAIL if avail is None else avail
    out = {}
    for r in baris_ambang(path, profil):
        a = Ambang(r["kpi"], r["band"], r["op"].strip(), float(r["ambang"]), r["peran"].strip())
        if r["kpi"] == "Avail":
            if avail:
                out[("Avail", "*")] = a
            continue
        out[(r["kpi"], r["band"])] = a
    if kelompok:
        for g, w in _WAKIL.items():
            for k in KPIS:
                if (k, w) in out:
                    a = out[(k, w)]
                    out[(k, g)] = Ambang(k, g, a.op, a.nilai, a.peran)
        # berkas lama (band LB/MB/HB langsung) tetap terbaca
    return out


@contextmanager
def aturan(per_band: bool | None = None, profil: str | None = None, avail: bool | None = None,
           l700: bool | None = None, hari: int | None = None):
    """Setel aturan penilaian sementara (dipulihkan sesudahnya) — dipakai UI, pembanding profil, dan gerbang."""
    global PER_BAND, PROFIL, AVAIL, L700_LB, AVAIL_HARI
    lama = (PER_BAND, PROFIL, AVAIL, L700_LB, AVAIL_HARI)
    try:
        if hari is not None:
            AVAIL_HARI = hari
        if per_band is not None:
            PER_BAND = per_band
        if profil is not None:
            PROFIL = profil
        if avail is not None:
            AVAIL = avail
        if l700 is not None:
            L700_LB = l700
        yield
    finally:
        PER_BAND, PROFIL, AVAIL, L700_LB, AVAIL_HARI = lama


#: aturan lama (sebelum 13 Okt): kelompok LB/MB/HB, spesifikasi 8 Okt, tanpa Avail — report cloud 9 Okt (G4.20)
VERSI_LAMA = dict(per_band=False, profil="spesifikasi 8 Okt", avail=False)


def aturan_teks() -> str:
    return (f"{'band satuan' if PER_BAND else 'kelompok LB/MB/HB'}, profil '{PROFIL}', "
            f"Avail stable {'ON ' + str(AVAIL_HARI) + ' hari' if AVAIL else 'OFF'}, L700 {'ON' if L700_LB else 'OFF'}")


#: L700 (Band 28, kode nama cell 07): belum ada keputusan PIC → tidak dinilai. True = dinilai (opsi tab Workable)
L700_LB = False


def band_group(b) -> str | None:
    """Band mentah ('1800', 'L1800', 1800.0) → label penilaian: band satuan 'L1800' (aturan 13 Okt) atau kelompok 'MB'
    (mode lama). L700 hanya bila opsi L700 = LB."""
    t = str(b or "").strip().upper().lstrip("L").replace(".0", "")
    if t == "700" and not L700_LB:
        return None
    if PER_BAND:
        return BAND_SATUAN.get(t)
    return "LB" if t == "700" else BAND_GROUP.get(t)


CELL_DOWN_AVAIL = "N · cell down H-1 (PRB.Avail=0)"           # contoh (hanya H-1); umum: avail_cell_down(['H-1', 'H-2'])


def avail_cell_down(label: list[str]) -> str:
    return f"N · cell down {', '.join(label)} (PRB.Avail=0)"


def kol_cell_down(n_hari: int) -> str:
    """Nama kolom 'Cell down H-1..H-n' (F9-4; dulu 'Cell down H-1')."""
    return f"Cell down H-1..H-{max(1, int(n_hari or 1))}"


def terapkan_cell_down(hasil: pd.DataFrame, pb: pd.DataFrame, cd: dict, ambang: dict, tracker=None, log=print) -> pd.DataFrame:
    """[F9-1, F9-4] Site dengan ≥1 cell down di H-1..H-n (workable_prs.ringkas_cell_down; konsisten dengan aturan Avail PIC
    ≥99% H-1..H-3) → Status 'Tidak stabil' (HOLD (Avail)), Avail 'N · cell down H-1, H-2 (PRB.Avail=0)', kolom
    'Cell down H-1..H-n' (band k/n @H-x) / Cell down hari / Status band aktif (dari data H-1). Band mati sebagian
    dulu tersembunyi (rasio hanya dari cell hidup → bisa PASS), band mati penuh dulu NO DATA. Status band aktif = penilaian
    KPI hanya dari band yang hidup ('— (site down)' bila semua band mati); Failed/Missing KPI ikut penilaian band aktif."""
    per = cd.get("site", {})
    out = hasil.copy()
    kol_cd = kol_cell_down(cd.get("rentang", (None, None, 1))[2])
    for c in (kol_cd, "Cell down hari", "Status band aktif"):
        out[c] = None
    if not per or out.empty:
        return out
    amb_kpi = {k: v for k, v in ambang.items() if k[0] != "Avail"}
    asli = {}
    n = 0
    for i, r in out.iterrows():
        info = per.get(r["Site"])
        if not info:
            continue
        n += 1
        sub = pb[(pb["site"] == r["Site"]) & ~pb["band"].isin(info["penuh"])]
        # Failed KPI / QPSK / jumlah gagal tetap dari penilaian asli (band mati penuh tidak menghasilkan 'gagal', hanya
        # 'tanpa data'); Missing KPI dibersihkan dari band yang mati penuh (bukan data hilang)
        if "Tanpa data" in out and isinstance(r.get("Tanpa data"), str):
            out.at[i, "Tanpa data"] = ", ".join(x.strip() for x in r["Tanpa data"].split(",")
                                                if x.strip() and x.strip().split(" ")[-1] not in info["penuh"])
        if sub.empty:
            ba = "— (site down)"
        else:
            hb = nilai_site(sub, amb_kpi, tracker=tracker)
            hb = hb[hb["Tech"] == r["Tech"]] if "Tech" in hb and len(hb) else hb
            ba = hb["Status"].iloc[0] if len(hb) else "Data kurang"
        out.at[i, "Status band aktif"] = ba
        asli[r["Site"]] = r["Status"]           # status sebelum override (pembanding @TDD; kolom 'Status (profil)' tetap)
        out.at[i, "Status"] = "Tidak stabil"
        out.at[i, "Avail"] = avail_cell_down(info["label"])
        out.at[i, kol_cd] = info["h13"]
        out.at[i, "Cell down hari"] = info["hari"]
    d0, d1, nh = cd.get("rentang", (None, None, 0))
    log(f"cell down (semua counter 0 & PRB.DL.Avail = 0, Integrity terisi): {n} site dengan ≥1 cell down di H-1..H-{nh} → "
        f"HOLD (Avail); jendela {d0} s/d {d1} ({nh} hari)")
    out.attrs.update(hasil.attrs)
    out.attrs["cell_down_rentang"] = (d0, d1, nh)
    out.attrs["status_asli"] = asli
    return out


def riwayat_status(hasil: pd.DataFrame, tanggal: str, status_hari, n_tampil: int = 3, n_streak: int = 7) -> pd.DataFrame:
    """Tambah 'KPI Status H-1…H-n' (H-1 = tanggal dinilai; semua = penilaian KPI hari itu tanpa syarat Avail, F9-7),
    'PASS streak' (hari PASS berturut-turut mundur dari H-1, s/d
    n_streak hari) dan 'Stabil' (PASS ≥ 3 hari berturut-turut). status_hari(tgl) → {site: Status internal} atau None bila
    data hari itu tidak ada → 'Data kurang' (NO DATA), tidak dilewati."""
    from datetime import date as _d
    kol = "Status KPI" if "Status KPI" in hasil.columns else "Status"
    out = hasil.copy()
    sites = out["Site"].astype(str)
    # F9-7: H-1 = penilaian KPI hari itu saja (tanpa syarat Avail / override cell down), sama seperti H-2/H-3; HOLD (Avail)
    # hanya di KPI Status utama + Priority. Cadangan bila status_hari(H-1) tidak ada: status sebelum override (F9-1).
    h1 = hasil.set_index("Site")[kol].astype(str).to_dict()
    h1.update({str(s): v for s, v in hasil.attrs.get("status_asli", {}).items()})
    t0 = _d.fromisoformat(tanggal)
    h1.update({str(s): v for s, v in (status_hari(tanggal) or {}).items()})
    hari = [h1]
    h1_streak = h1
    for k in range(1, max(n_tampil, n_streak)):
        m = status_hari(f"{t0 - timedelta(days=k)}")
        hari.append(m or {})
    for k in range(n_tampil):
        out[f"KPI Status H-{k + 1}"] = sites.map(hari[k]).fillna("Data kurang")
    def streak(s):
        n = 0
        for h in [h1_streak] + hari[1:]:
            if h.get(s) != "Workable":
                break
            n += 1
        return n
    out["PASS streak"] = sites.map(streak)
    out["Stabil"] = out["PASS streak"].ge(3).map({True: "ya", False: ""})
    out.attrs.update(hasil.attrs)
    out.attrs["riwayat_tanggal"] = [f"{t0 - timedelta(days=k)}" for k in range(n_tampil)]
    return out


def beda_status(a: pd.DataFrame, b: pd.DataFrame) -> pd.DataFrame:
    """Site yang status/tingkatnya berbeda antara dua hasil run (mis. L700 OFF vs ON)."""
    kol = "Tingkat" if "Tingkat" in a.columns else "Status"
    k = ["Site", "Tech"] if "Tech" in a.columns and "Tech" in b.columns else ["Site"]
    m = a[k + [kol]].merge(b[k + [kol]], on=k, how="outer", suffixes=(" OFF", " ON"))
    return m[m[f"{kol} OFF"].fillna("") != m[f"{kol} ON"].fillna("")]


def _ada_arsip(archive) -> bool:
    return Path(archive).exists() and next(Path(archive).rglob("*.parquet"), None) is not None


def fetch(archive: Path, tanggal: str, techs=("4G_XL", "4G_SF")) -> pd.DataFrame:
    """Σ num/den per (tech, site, band, indikator) untuk satu hari. Grain 1d dipakai bila ada, selain itu 1H
    dijumlah (Σnum/Σden harian = rasio harian yang sama)."""
    names = sorted({n for t in techs for kp in SPEC[t].values() for n in kp[:2]})
    if not _ada_arsip(archive):                     # arsip masih kosong (hari pertama) → bukan galat
        return pd.DataFrame(columns=["tech", "site", "cluster", "band", "indicator_name", "total", "n_cell"])
    con = duckdb.connect()
    try:
        con.execute(f"CREATE VIEW obs AS SELECT * FROM read_parquet('{Path(archive).as_posix()}/**/*.parquet', "
                    "hive_partitioning = 1, union_by_name = true)")
        grains = con.execute("SELECT tech, grain, COUNT(*) FROM obs WHERE date = CAST(? AS DATE) GROUP BY 1, 2",
                             [tanggal]).fetchall()
        pick = {}
        for t, g, _ in grains:
            if t in techs and g in ("1d", "1H"):
                pick[t] = "1d" if g == "1d" or pick.get(t) == "1d" else "1H"
        if not pick:
            return pd.DataFrame(columns=["tech", "site", "cluster", "band", "indicator_name", "total", "n_cell"])
        frames = []
        for t, g in pick.items():
            frames.append(con.execute(f"""
                SELECT tech, site_id AS site, ANY_VALUE(CAST(cluster AS VARCHAR)) AS cluster,
                       CAST(band AS VARCHAR) AS band, indicator_name, SUM(value) AS total,
                       COUNT(DISTINCT entity) AS n_cell
                FROM obs
                WHERE tech = ? AND grain = ? AND date = CAST(? AS DATE)
                  AND indicator_name IN ({",".join("?" * len(names))}) AND site_id IS NOT NULL
                GROUP BY 1, 2, 4, 5""", [t, g, tanggal, *names]).df().assign(grain=g))
        return pd.concat(frames, ignore_index=True)
    finally:
        con.close()


def ada_store(kpi_root, tanggal: str, techs=("4G_XL", "4G_SF")) -> bool:
    """Store bersama (state/kpi, source=PMOWS) punya data PMOWS tech ini pada tanggal itu?"""
    if not kpi_root:
        return False
    r = Path(kpi_root) / "source=PMOWS"
    return any(any((r / f"tech={t}" / f"grain={g}" / f"date={tanggal}").glob("*.parquet")) or
               any((r / f"tech={t}" / "grain=1d").glob(f"month={tanggal[:7]}/*.parquet")) for t in techs for g in ("1d", "1h"))


def fetch_store(kpi_root, tanggal: str, peta: pd.DataFrame | None = None, techs=("4G_XL", "4G_SF")) -> pd.DataFrame:
    """Bentuk sama dengan fetch() tetapi dari store bersama (PMOWS format lebar, F6 langkah A1).
    site = siteref (cell → tower) bila ada, cadangan kolom MSC tarikan; cluster dari siteref. Grain 1d bila ada, selain itu
    1h dijumlah (Σnum/Σden harian = rasio harian yang sama)."""
    from core import arsip_kpi as A
    names = sorted({n for t in techs for kp in SPEC[t].values() for n in kp[:2]})
    kosong = pd.DataFrame(columns=["tech", "site", "cluster", "band", "indicator_name", "total", "n_cell"])
    con = duckdb.connect()
    frames = []
    try:
        pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str),
                                                         "cluster": pd.Series(dtype=str)})
        con.register("peta_df", pk[["cell", "tower", "cluster"]].drop_duplicates("cell"))
        for t in techs:
            for g in ("1d", "1h"):
                try:
                    cols = A.view(con, kpi_root, t, g, "pm", "PMOWS")
                except FileNotFoundError:
                    continue
                n = con.execute(f"SELECT COUNT(*) FROM pm WHERE date = DATE '{tanggal}'").fetchone()[0]
                if not n:
                    continue
                pakai = [c for c in names if c in cols]
                if not pakai:
                    break
                ada = {r[0] for r in con.execute("DESCRIBE SELECT * FROM pm").fetchall()}
                band = "CAST(p.band AS VARCHAR)" if "band" in ada else "NULL::VARCHAR"
                site = "COALESCE(m.tower, NULLIF(CAST(p.site AS VARCHAR), ''))" if "site" in ada else "m.tower"
                q = ", ".join('"' + c + '"' for c in pakai)
                frames.append(con.execute(f"""
                    SELECT '{t}' AS tech, site, ANY_VALUE(cluster) AS cluster, band, indicator_name, SUM(value) AS total,
                           COUNT(DISTINCT cell) AS n_cell, '{g}' AS grain
                    FROM (SELECT {site} AS site, m.cluster AS cluster, {band} AS band, p.cell AS cell, {q}
                          FROM pm p LEFT JOIN peta_df m ON m.cell = p.cell WHERE p.date = DATE '{tanggal}')
                         UNPIVOT INCLUDE NULLS (value FOR indicator_name IN ({q}))
                    WHERE site IS NOT NULL GROUP BY site, band, indicator_name""").df())
                break                                    # 1d didahulukan; 1h hanya bila 1d tidak ada
    finally:
        con.close()
    return pd.concat(frames, ignore_index=True) if frames else kosong


def diagnosa(archive: Path, tanggal: str, techs=("4G_XL", "4G_SF")) -> list[str]:
    """Peringatan mutu data hari itu: cell tanpa site_id (tidak bisa dinilai per site) dan hari hourly tidak lengkap."""
    names = sorted({n for t in techs for kp in SPEC[t].values() for n in kp[:2]})
    if not _ada_arsip(archive):
        return [f"arsip PMOWS masih kosong ({archive})"]
    con = duckdb.connect()
    out = []
    try:
        con.execute(f"CREATE VIEW obs AS SELECT * FROM read_parquet('{Path(archive).as_posix()}/**/*.parquet', "
                    "hive_partitioning = 1, union_by_name = true)")
        cols = {r[0] for r in con.execute("DESCRIBE obs").fetchall()}
        ph = ",".join("?" * len(names))
        for t, n_cell, n_row in con.execute(f"""
                SELECT tech, COUNT(DISTINCT entity), COUNT(*) FROM obs
                WHERE date = CAST(? AS DATE) AND indicator_name IN ({ph}) AND site_id IS NULL GROUP BY 1""",
                [tanggal, *names]).fetchall():
            out.append(f"PERINGATAN {t} {tanggal}: {n_cell} cell ({n_row:,} baris) tanpa site_id — tidak ikut dinilai; "
                       "ingest ulang setelah siteref dibangun (tab Data → Batalkan batch → masukkan lagi)")
        if "day_complete" in cols:
            for t, n_cell, sites in con.execute(f"""
                    SELECT tech, COUNT(DISTINCT entity), LIST(DISTINCT site_id)[1:8] FROM obs
                    WHERE date = CAST(? AS DATE) AND grain = '1H' AND indicator_name IN ({ph})
                      AND day_complete = FALSE GROUP BY 1""", [tanggal, *names]).fetchall():
                out.append(f"PERINGATAN {t} {tanggal}: {n_cell} cell hourly tidak lengkap 24 jam — nilai harian dari jam yang "
                           f"ada saja (contoh site: {', '.join(str(x) for x in sites if x)})")
    finally:
        con.close()
    return out


def diagnosa_store(kpi_root, tanggal: str, peta: pd.DataFrame | None = None, techs=("4G_XL", "4G_SF")) -> list[str]:
    """[F7-9] diagnosa() dari store bersama (PMOWS format lebar). Sama dengan arsip lama: cell tanpa tower (siteref; arsip
    lama: site_id diisi siteref saat ingest; cadangan MSC tarikan) dan hari hourly < 24 jam bernilai (per tanggal, semua
    cell hari itu ditandai — aturan day_complete arsip lama)."""
    from core import arsip_kpi as A
    names = sorted({n for t in techs for kp in SPEC[t].values() for n in kp[:2]})
    out = []
    con = duckdb.connect()
    try:
        pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str)})
        con.register("peta_df", pk[["cell", "tower"]].drop_duplicates("cell"))
        for t in techs:
            for g in ("1d", "1h"):
                try:
                    cols = A.view(con, kpi_root, t, g, "pm", "PMOWS")
                except FileNotFoundError:
                    continue
                pakai = [c for c in names if c in cols]
                if not pakai:
                    continue
                ada = {r[0] for r in con.execute("DESCRIBE SELECT * FROM pm").fetchall()}
                site = "COALESCE(m.tower, NULLIF(CAST(p.site AS VARCHAR), ''))" if "site" in ada else "m.tower"
                isi = " OR ".join(f'p."{c}" IS NOT NULL' for c in pakai)
                n_cell, n_row = con.execute(f"""SELECT COUNT(DISTINCT p.cell), COUNT(*) FROM pm p LEFT JOIN peta_df m
                    ON m.cell = p.cell WHERE p.date = DATE '{tanggal}' AND {site} IS NULL""").fetchone()
                n_row *= len(pakai)                          # satuan sama dengan arsip lama: baris per indikator
                if n_cell:
                    out.append(f"PERINGATAN {t} {tanggal}: {n_cell} cell ({n_row:,} baris) tanpa site_id — tidak ikut "
                               "dinilai; bangun/muat siteref (cell → tower) lalu Hitung ulang")
                if g == "1h":
                    jam, n_cell, sites = con.execute(f"""SELECT (SELECT COUNT(DISTINCT hour(waktu)) FROM pm p
                            WHERE p.date = DATE '{tanggal}' AND ({isi})),
                        COUNT(DISTINCT p.cell), LIST(DISTINCT {site})[1:8]
                        FROM pm p LEFT JOIN peta_df m ON m.cell = p.cell WHERE p.date = DATE '{tanggal}'""").fetchone()
                    if n_cell and (jam or 0) < 24:
                        out.append(f"PERINGATAN {t} {tanggal}: {n_cell} cell hourly tidak lengkap 24 jam — nilai harian "
                                   f"dari jam yang ada saja (contoh site: {', '.join(str(x) for x in sites if x)})")
                break                                        # 1d didahulukan, sama dengan fetch_store
    finally:
        con.close()
    return out


def tanggal_tersedia_store(kpi_root, techs=("4G_XL", "4G_SF")) -> list[str]:
    """Tanggal 4G XL/SF di store bersama (dari nama partisi; bulan terkompaksi tidak dirinci)."""
    if not kpi_root:
        return []
    r = Path(kpi_root) / "source=PMOWS"
    return sorted({d.name[5:] for t in techs for d in r.glob(f"tech={t}/grain=*/date=*")})


def site_ber_kpi(archive, tanggal: str, kpi_root=None, peta: pd.DataFrame | None = None) -> tuple[set, str]:
    """[F7-10] Site yang sudah punya KPI daily 4G XL/SF pada tanggal itu → (set site, sumber). Store bersama dulu (bila
    punya data tanggal itu), arsip PMOWS lama = cadangan transisi. Dipakai 'TQL remaining SSH' (site yang belum ada →
    perlu ditarik)."""
    if ada_store(kpi_root, tanggal):
        raw = fetch_store(kpi_root, tanggal, peta)
        return set(raw["site"].dropna()), "store bersama"
    raw = fetch(Path(archive), tanggal)
    return (set(raw["site"].dropna()) if not raw.empty else set()), "arsip PMOWS lama"


def tanggal_tersedia(archive: Path, techs=("4G_XL", "4G_SF")) -> list[str]:
    """Tanggal 4G yang ada di arsip (dari nama partisi, tanpa membaca isi)."""
    if not Path(archive).exists():
        return []
    out = {d.name.split("=", 1)[1] for t in techs for d in Path(archive).glob(f"tech={t}/grain=*/date=*")}
    return sorted(out)


def nilai_per_band(raw: pd.DataFrame) -> pd.DataFrame:
    """→ satu baris per (tech, site, kelompok band) dengan kolom SE/CQI/Rank2/QPSK."""
    if raw.empty:
        return pd.DataFrame()
    raw = raw.assign(bg=raw["band"].map(band_group)).dropna(subset=["bg"])
    g = raw.groupby(["tech", "site", "bg", "indicator_name"], as_index=False).agg(
        total=("total", "sum"), cluster=("cluster", "first"))
    # n_cell = TOTAL cell kelompok band: maks antar-indikator per band mentah, lalu Σ band mentah (L1800 + L2100).
    # Dulu maks atas kelompok → MB site L1800+L2100 tercatat 3, bukan 6.
    nc = raw.groupby(["tech", "site", "bg", "band"])["n_cell"].max().groupby(["tech", "site", "bg"]).sum()
    rows = []
    for (t, s, b), part in g.groupby(["tech", "site", "bg"]):
        v = dict(zip(part["indicator_name"], part["total"]))
        r = {"tech": t, "site": s, "band": b, "cluster": part["cluster"].iloc[0], "n_cell": int(nc[(t, s, b)])}
        for k, (num, den, sk) in SPEC[t].items():
            d = v.get(den)
            r[k] = (v.get(num, 0) / d * sk) if d not in (None, 0) and pd.notna(d) and v.get(num) is not None else None
        rows.append(r)
    return pd.DataFrame(rows)


def nilai_site(per_band: pd.DataFrame, ambang: dict, max_gagal=HAMPIR_MAX_GAGAL, max_gap=HAMPIR_MAX_GAP,
               tracker: pd.DataFrame | None = None) -> pd.DataFrame:
    """Kelompok + urutan prioritas per (tech, site). Bila ambang punya ('Avail', '*') dan per_band membawa kolom
    'Avail H-1..H-n' (tambah_avail), kolom 'Avail' (koreksi user 14 Okt):
      ada hari dengan availability < ambang (band mana pun)  → 'Tidak stabil' = HOLD (Avail), walau data belum lengkap
      semua n hari ada & lolos                              → 'Y (n/n hari)'
      data < n hari (belum diarsip)                          → 'belum dinilai (k/n hari)' — status KPI TIDAK diturunkan
    NO DATA hanya bila KPI-nya sendiri kosong."""
    out = []
    av_a = ambang.get(("Avail", "*"))
    hari_av = sorted((c for c in per_band.columns if str(c).startswith("Avail H-")), key=lambda c: int(c[8:])) \
        if av_a is not None else []
    if av_a is not None and not hari_av:
        hari_av = [f"Avail H-{h}" for h in range(1, AVAIL_HARI + 1)]
    for (t, s), part in per_band.groupby(["tech", "site"]):
        gagal, blokir, kurang, wide = [], [], [], {}
        tak_stabil, hari_ada = [], {}
        for _, r in part.iterrows():
            for k in KPIS:
                a = ambang.get((k, r["band"]))
                v = r.get(k)
                wide[f"{k} {r['band']}"] = None if v is None or pd.isna(v) else round(float(v), 3)
                if a is None:
                    continue
                if v is None or pd.isna(v):
                    kurang.append(f"{k} {r['band']}")
                    continue
                if not a.lolos(v):
                    item = (k, r["band"], float(v), a, a.gap(v))
                    (blokir if a.peran == "blokir" else gagal).append(item)
            if av_a is not None:
                for c in hari_av:
                    v = r.get(c)
                    h = c[6:]                                       # 'H-2'
                    ok = v is not None and pd.notna(v)
                    wide[f"Avail {r['band']} {h}"] = round(float(v), 2) if ok else None
                    hari_ada[h] = hari_ada.get(h, True) and ok          # hari dinilai = semua band ada datanya
                    if ok and not av_a.lolos(float(v)):
                        tak_stabil.append(f"Avail {r['band']} {float(v):.1f}% {h} (thr {av_a.op}{av_a.nilai:g}%)")
        # KPI×band yang kosong TIDAK boleh dianggap lolos: tanpa data QPSK, site bisa tersubmit padahal QPSK ≥ 50.
        if blokir:
            st = "Jangan submit"
        elif tak_stabil:
            st = "Tidak stabil"
        elif not gagal and kurang:
            st = "Data kurang"
        elif not gagal:
            st = "Workable"
        elif len(gagal) <= max_gagal and max(g[4] for g in gagal) <= max_gap:
            st = "Hampir"
        else:
            st = "Sulit"
        fmt = lambda g: (f"{g[0]} {g[1]} {g[2]:.3g} (thr {g[3].op}{g[3].nilai:g}, "
                         f"{'below' if g[3].op.startswith('>') else 'above'} {g[4] * 100:.1f}%)")
        stabil = {}
        if av_a is not None:
            k_ada, n_av = sum(hari_ada.values()), len(hari_av)
            stabil = {"Avail": (f"N (<{av_a.nilai:g}%)" if tak_stabil else
                                f"Y ({k_ada}/{n_av} hari)" if k_ada == n_av else f"belum dinilai ({k_ada}/{n_av} hari)")}
        out.append({"Status": st, "Tech": t.replace("4G_", ""), "Site": s, "Cluster": part["cluster"].iloc[0],
                    "Band": "/".join(b for b in BANDS if b in set(part["band"])), "Cell": int(part["n_cell"].sum()),
                    "Jml gagal": len(gagal), "Total selisih %": round(sum(g[4] for g in gagal) * 100, 2),
                    "Yang kurang": "; ".join([fmt(g) for g in sorted(gagal, key=lambda x: x[4])] + tak_stabil),
                    "QPSK blokir": "; ".join(fmt(g) for g in blokir),
                    "Tanpa data": ", ".join(kurang), **stabil, **wide})
    df = pd.DataFrame(out)
    if df.empty:
        return df
    if tracker is not None:
        t = tracker.drop_duplicates("Site ID Final").set_index("Site ID Final")
        for c in ("MOCN Status", "Keep/Drop", "Partners"):
            if c in t.columns:
                df[c] = df["Site"].map(t[c])
    df["_o"] = df["Status"].map(STATUS_ORDER)
    df = df.sort_values(["_o", "Jml gagal", "Total selisih %", "Site"]).drop(columns="_o").reset_index(drop=True)
    df.insert(0, "Prioritas", range(1, len(df) + 1))
    # kolom nilai dicocokkan persis "<KPI> <band>": dulu startswith("QPSK ") ikut membuang kolom 'QPSK blokir'
    nilai = [f"{k} {b}" for k in KPIS for b in BANDS if f"{k} {b}" in df.columns]
    nilai += [c for b in BANDS for c in df.columns if str(c).startswith(f"Avail {b} H-")]
    kol = [c for c in df.columns if c not in set(nilai)]
    return df[kol + nilai]


# ── Avail stable (PIC 13 Okt) ───────────────────────────────────────────────
NAV_PMOWS = "4G_NAV_Exclude_Project_KPI"   # = (periode − L.Cell.Unavail.Dur.Sys)/periode, setara counter PRS (kpi_map)
UNAVAIL_PRS = "L.Cell.Unavail.Dur.Sys"


def avail_hari(tanggal: str, n: int | None = None, kpi_root=None, archive=None, peta: pd.DataFrame | None = None,
               utama: str = "PRS") -> pd.DataFrame:
    """Availability per cell-periode untuk H-1..H-n → long: site, band (mentah '2100'), date, up_s, periode_s, sumber.
    Sumber: PRS (arsip KPI, L.Cell.Unavail.Dur.Sys dari 4G_KPI_Daily/Hourly_Core), PMOWS store (NAV Exclude Project),
    arsip PMOWS lama. Site-band-hari yang ada di beberapa sumber: `utama` didahulukan. Kosong → DataFrame kosong."""
    from core.workable_prs import BAND_KODE, _KODE
    n = n or AVAIL_HARI
    t0 = date.fromisoformat(tanggal)
    d0, d1 = f"{t0 - timedelta(days=n - 1)}", tanggal
    kol = ["site", "band", "date", "up_s", "periode_s", "sumber"]
    frames = []
    pk = peta if peta is not None else pd.DataFrame({"cell": pd.Series(dtype=str), "tower": pd.Series(dtype=str)})
    if kpi_root:
        from core import arsip_kpi as A
        con = duckdb.connect()
        try:
            con.register("peta_df", pk[["cell", "tower"]].drop_duplicates("cell"))
            for g, per in (("1d", 86400), ("1h", 3600)):            # PRS: 1d (4G_KPI_Daily) dulu, lalu 1h
                try:
                    cnt = A.view(con, kpi_root, "4G", g, f"pa{g}", "PRS")
                except FileNotFoundError:
                    continue
                if UNAVAIL_PRS not in cnt:
                    continue
                d = con.execute(f"""SELECT COALESCE(m.tower, p.site) AS site, p.cell, CAST(p.date AS VARCHAR) AS date,
                                      SUM({per} - LEAST({per}, GREATEST(0, p."{UNAVAIL_PRS}"))) AS up_s,
                                      COUNT(*) * {per} AS periode_s
                                    FROM pa{g} p LEFT JOIN peta_df m ON m.cell = p.cell
                                    WHERE p.date BETWEEN DATE '{d0}' AND DATE '{d1}' AND p."{UNAVAIL_PRS}" IS NOT NULL
                                    GROUP BY 1, 2, 3""").df()
                if len(d):
                    d["band"] = d["cell"].astype(str).str.extract(_KODE)[0].map(BAND_KODE)
                    frames.append(d.assign(sumber=f"PRS {g}")[kol])
                    break
            for t in ("4G_XL", "4G_SF"):                              # PMOWS store bersama
                for g, per in (("1d", 86400), ("1h", 3600)):
                    try:
                        cnt = A.view(con, kpi_root, t, g, "pm", "PMOWS")
                    except FileNotFoundError:
                        continue
                    if NAV_PMOWS not in cnt:
                        continue
                    ada = {r[0] for r in con.execute("DESCRIBE SELECT * FROM pm").fetchall()}
                    site = "COALESCE(m.tower, NULLIF(CAST(p.site AS VARCHAR), ''))" if "site" in ada else "m.tower"
                    band = "CAST(p.band AS VARCHAR)" if "band" in ada else "NULL::VARCHAR"
                    d = con.execute(f"""SELECT {site} AS site, {band} AS band, CAST(p.date AS VARCHAR) AS date,
                                          SUM(LEAST(100, GREATEST(0, p."{NAV_PMOWS}")) / 100 * {per}) AS up_s,
                                          COUNT(*) * {per} AS periode_s
                                        FROM pm p LEFT JOIN peta_df m ON m.cell = p.cell
                                        WHERE p.date BETWEEN DATE '{d0}' AND DATE '{d1}' AND p."{NAV_PMOWS}" IS NOT NULL
                                        GROUP BY 1, 2, 3""").df()
                    if len(d):
                        frames.append(d.assign(sumber=f"PMOWS {g}")[kol])
                        break
        finally:
            con.close()
    if archive and _ada_arsip(archive):                               # arsip PMOWS lama (transisi)
        con = duckdb.connect()
        try:
            src = (f"read_parquet('{Path(archive).as_posix()}/**/*.parquet', hive_partitioning = 1, union_by_name = true)")
            d = con.execute(f"""SELECT site_id AS site, CAST(band AS VARCHAR) AS band, CAST(date AS VARCHAR) AS date,
                                  SUM(LEAST(100, GREATEST(0, value)) / 100 * CASE WHEN grain = '1d' THEN 86400 ELSE 3600 END)
                                      AS up_s,
                                  SUM(CASE WHEN grain = '1d' THEN 86400 ELSE 3600 END) AS periode_s
                                FROM {src}
                                WHERE indicator_name = '{NAV_PMOWS}' AND value IS NOT NULL AND site_id IS NOT NULL
                                  AND date BETWEEN DATE '{d0}' AND DATE '{d1}' AND grain IN ('1d', '1H')
                                GROUP BY 1, 2, 3""").df()
            if len(d):
                frames.append(d.assign(sumber="PMOWS arsip lama")[kol])
        except duckdb.Error:
            pass
        finally:
            con.close()
    if not frames:
        return pd.DataFrame(columns=kol)
    av = pd.concat(frames, ignore_index=True).dropna(subset=["site", "band"])
    av["band"] = av["band"].astype(str).str.upper().str.lstrip("L").str.replace(".0", "", regex=False)
    av["_p"] = (~av["sumber"].str.startswith(utama)).astype(int)
    av["_s"] = av["sumber"]
    # satu sumber per site-band-hari (yang utama dulu); di dalam sumber itu Σ semua cell
    pilih = av.sort_values("_p").drop_duplicates(["site", "band", "date"])[["site", "band", "date", "_s"]]
    av = av.merge(pilih, on=["site", "band", "date", "_s"])
    return av.groupby(["site", "band", "date"], as_index=False).agg(
        up_s=("up_s", "sum"), periode_s=("periode_s", "sum"), sumber=("sumber", "first"))


def tambah_avail(pb: pd.DataFrame, av: pd.DataFrame | None, tanggal: str, n: int | None = None) -> pd.DataFrame:
    """Kolom 'Avail H-1..H-n' (%) per baris site × band penilaian (band satuan atau kelompok, Σup/Σperiode)."""
    n = n or AVAIL_HARI
    if pb is None or pb.empty:
        return pb
    out = pb.copy()
    t0 = date.fromisoformat(tanggal)
    if av is None or av.empty:
        for h in range(1, n + 1):
            out[f"Avail H-{h}"] = None
        return out
    a = av.assign(lab=av["band"].map(band_group)).dropna(subset=["lab"])
    for h in range(1, n + 1):
        d = f"{t0 - timedelta(days=h - 1)}"
        g = a[a["date"].astype(str).str[:10] == d].groupby(["site", "lab"])[["up_s", "periode_s"]].sum()
        pct = (g["up_s"] / g["periode_s"] * 100).where(g["periode_s"] > 0)
        out[f"Avail H-{h}"] = [pct.get((s, b)) for s, b in zip(out["site"], out["band"])]
    return out


def pembanding(pb: pd.DataFrame, hasil: pd.DataFrame, ambang_path: Path = AMBANG_CSV,
               profil: str | None = None, tracker=None) -> tuple[pd.DataFrame, str]:
    """Hitung ulang dengan profil pembanding → kolom 'Status (<profil>)' + teks ringkas jumlah site yang berubah."""
    profil = profil or (PROFIL_PEMBANDING if PROFIL != PROFIL_PEMBANDING else "reviewer")
    alt = nilai_site(pb, load_ambang(ambang_path, profil), tracker=tracker)
    kol = f"Status ({profil})"
    out = hasil.copy()
    if alt.empty or out.empty:
        out[kol] = None
        return out, f"profil pembanding '{profil}': tidak ada data"
    m = alt.set_index(["Tech", "Site"])["Status"]
    out[kol] = [m.get((t, s)) for t, s in zip(out["Tech"], out["Site"])]
    beda = out[out[kol].notna() & (out[kol] != out["Status"])]
    arah = beda.groupby(["Status", kol]).size().sort_values(ascending=False)
    teks = (f"profil aktif '{PROFIL}' vs '{profil}': {len(beda)} site berubah status"
            + (" (status pembanding→aktif: " + ", ".join(f"{LABEL_KPI.get(b, b)}→{LABEL_KPI.get(a, a)} {n}" for (a, b), n in arah.head(6).items())
               + ")" if len(beda) else ""))
    out.attrs.update(hasil.attrs)
    out.attrs["pembanding"] = teks
    return out, teks


def run(archive: Path, tanggal: str | None = None, sites: list[str] | None = None, cluster: str | None = None,
        tracker: pd.DataFrame | None = None, ambang_path: Path = AMBANG_CSV, log=print,
        per_band: pd.DataFrame | None = None, kpi_root=None, peta: pd.DataFrame | None = None,
        avail: pd.DataFrame | None = None, cell_down: dict | None = None) -> tuple[pd.DataFrame, pd.DataFrame, str]:
    """kpi_root (F6 A1): store bersama dibaca lebih dulu bila punya data PMOWS tanggal itu; arsip lama = cadangan transisi.
    per_band (opsional): nilai per site×band yang sudah dihitung dari sumber lain (core.workable_prs) — arsip
    PMOWS tidak dibaca; penilaian & urutan tetap sama.
    avail (opsional, avail_hari()): availability H-1..H-n untuk syarat Avail stable (aktif bila AVAIL); data kurang →
    kolom Avail 'belum dinilai (k/n hari)', status KPI tidak diturunkan.
    Selalu dihitung juga dengan profil pembanding → kolom 'Status (<profil>)', teks di attrs['pembanding']."""
    tanggal = tanggal or (date.today() - timedelta(days=1)).isoformat()
    ambang = load_ambang(ambang_path)

    def nilai(pb):
        if AVAIL and ("Avail", "*") in ambang:
            pb = tambah_avail(pb, avail, tanggal)
            n_av = int(pb[[c for c in pb.columns if str(c).startswith("Avail H-")]].notna().any(axis=1).sum())
            log(f"Avail stable (≥{ambang[('Avail', '*')].nilai:g}% {AVAIL_HARI} hari): data availability untuk "
                f"{n_av}/{len(pb)} site×band" + ("" if n_av else " — belum ada (4G_Workable_Daily/4G_KPI_Daily "
                                                                 "L.Cell.Unavail.Dur.Sys / PMOWS NAV) → Avail 'belum dinilai', "
                                                                 "status KPI tidak diturunkan"))
        if cell_down and cell_down.get("pengecualian"):          # band yang sengaja dimatikan: tidak dinilai
            kecuali = cell_down["pengecualian"]
            buang = [(s, b) in kecuali for s, b in zip(pb["site"], pb["band"])]
            if any(buang):
                log(f"band dikecualikan (data/workable_band_pengecualian.csv): {sum(buang)} site×band tidak dinilai")
                pb = pb[[not x for x in buang]]
        h = nilai_site(pb, ambang, tracker=tracker)
        h, teks = pembanding(pb, h, ambang_path, tracker=tracker)
        log(f"Workable pembanding: {teks}")
        if cell_down:
            h = terapkan_cell_down(h, pb, cell_down, ambang, tracker, log)
        return h, pb

    if per_band is not None:
        pb = per_band
        if sites:
            pb = pb[pb["site"].isin(set(sites))]
        if cluster:
            pb = pb[pb["cluster"].astype(str).str.contains(cluster, case=False, na=False)]
        if pb.empty:
            raise DataTidakAda(f"tidak ada site yang cocok dengan saringan pada {tanggal} (sumber PRS)")
        hasil, pb = nilai(pb)
        log(f"Workable Daily {tanggal} (PRS, {aturan_teks()}): {len(hasil)} site · " + " · ".join(
            f"{LABEL_KPI[k]} {int((hasil['Status'] == k).sum())}" for k in STATUS_ORDER if (hasil["Status"] == k).any()))
        return hasil, pb, tanggal
    if ada_store(kpi_root, tanggal):
        for line in diagnosa_store(kpi_root, tanggal, peta):          # F7-9: dulu hanya di jalur arsip lama
            log(line)
        raw = fetch_store(kpi_root, tanggal, peta)
        log(f"PMOWS {tanggal}: store bersama {kpi_root} (format lebar)")
    else:
        for line in diagnosa(archive, tanggal):
            log(line)
        raw = fetch(archive, tanggal)
    if raw.empty:
        ada = sorted(set(tanggal_tersedia(archive)) | set(tanggal_tersedia_store(kpi_root)))
        raise DataTidakAda(
            f"arsip tidak punya data 4G XL/SF tanggal {tanggal}. Masukkan tarikan PMOWS lewat tab Data → 'Pilih berkas…' → "
            "'Proses semua' (siteref sudah dibangun dulu, karena kolom MSC tarikan kosong)"
            + (f". Tanggal yang sudah ada di arsip: {', '.join(ada[-7:])}" if ada else ". Arsip masih kosong."))
    if sites:
        raw = raw[raw["site"].isin(set(sites))]
    if cluster:
        raw = raw[raw["cluster"].astype(str).str.contains(cluster, case=False, na=False)]
    if raw.empty:
        raise DataTidakAda(f"tidak ada site yang cocok dengan saringan pada {tanggal}")
    hilang = sorted({n for t in raw["tech"].unique() for kp in SPEC[t].values() for n in kp[:2]}
                    - set(raw["indicator_name"]))
    if hilang:
        log(f"indikator tidak ada di arsip {tanggal}: {', '.join(hilang)} — KPI terkait jadi 'Tanpa data'")
    lain = sorted(set(raw.loc[raw["band"].map(band_group).isna(), "band"].astype(str)))
    if lain:
        log(f"band tidak dinilai: {', '.join(lain)}")
    pb = nilai_per_band(raw)
    hasil, pb = nilai(pb)
    log(f"Workable Daily {tanggal} ({aturan_teks()}): {len(hasil)} site×tech · " + " · ".join(
        f"{LABEL_KPI[k]} {int((hasil['Status'] == k).sum())}" for k in STATUS_ORDER if (hasil["Status"] == k).any()))
    return hasil, pb, tanggal


# ── label engineering (report & app). Label internal di atas tetap dipakai logika dan gerbang. ──────────
LABEL_KPI = {"Workable": "PASS", "Hampir": "MARGINAL", "Sulit": "FAIL", "Jangan submit": "HOLD (QPSK)",
             "Tidak stabil": "HOLD (Avail)", "Data kurang": "NO DATA"}
LABEL_KELAS = {"Mudah": "P1 · Ready (doc only)", "Sedang": "P2 · Remote fix", "Sulit": "P3 · Major fix",
               "KPI belum ada": "P4 · No KPI data", "Jangan submit": "HOLD · QPSK ≥50%",
               "Tidak stabil": "HOLD · Avail <99%"}
LABEL_HYG = {"Mudah": "Admin/Doc", "Sedang": "Remote (OSS)", "Sulit": "Site visit"}
KOLOM_EN = {"Prioritas": "Rank", "Tingkat": "Priority Class", "Hygiene": "Hygiene Class", "Status KPI": "KPI Status",
            "Status": "KPI Status", "Jml gagal": "# KPI Fail", "Total selisih %": "Total Gap %",
            "Yang kurang": "Failed KPI (value vs threshold)", "QPSK blokir": "QPSK Hold", "Tanpa data": "Missing KPI",
            "Hygiene dasar": "Hygiene Basis", "Sumber": "KPI Source", "Status band aktif": "KPI Status band aktif"}
LEGEND = [
    ("Priority Class", "Definition"),
    (LABEL_KELAS["Mudah"], "KPI PASS and hygiene issue is document/admin only — submit after paperwork"),
    (LABEL_KELAS["Sedang"], "KPI MARGINAL (parameter/RF tuning) and/or hygiene fixable remotely via OSS (alarm, config)"),
    (LABEL_KELAS["Sulit"], "KPI FAIL (optimization/physical tuning) and/or hygiene needs field work (cross feeder, hardware)"),
    (LABEL_KELAS["KPI belum ada"], "No daily KPI for the date, or availability data H-1..H-3 missing (see Missing KPI) "
                                   "— pull data first"),
    (LABEL_KELAS["Jangan submit"], "QPSK ratio ≥ 50% on any band — do not submit"),
    (LABEL_KELAS["Tidak stabil"], "Availability < 99% on any band on any of H-1..H-3, or ≥1 cell down on any of H-1..H-3 "
                                  "(all counters 0, "
                                  "PRB.DL.Avail = 0) — do not submit"),
    (None, None),
    ("KPI Status", None),
    ("PASS", "All KPI × band meet threshold (each single band: L850, L900, L1800, L2100, L2300; PIC 13 Oct)"),
    ("MARGINAL", f"≤{HAMPIR_MAX_GAGAL} KPI × band fail, each gap ≤{HAMPIR_MAX_GAP:.0%} from threshold"),
    ("FAIL", "More failures or larger gap"),
    ("HOLD (QPSK)", "QPSK ≥ 50%"),
    ("HOLD (Avail)", "Availability < 99% on a band on any of H-1..H-3, or ≥1 cell down on any of H-1..H-3 (see 'Cell down "
                     "H-1..H-3' and sheet "
                     "'Cell down'; 'KPI Status band aktif' = KPI of the live bands only)"),
    ("NO DATA", "Site/cell not in the PRS result (check NE objects), or at least one KPI × band missing"),
    ("Avail", "Y (3/3 days) = stable ≥99% · N = a day <99% (→ HOLD (Avail)) · 'not yet evaluated (k/3 days)' = availability "
              "data incomplete, KPI Status not downgraded"),
    ("KPI Status H-1..H-3", "KPI-only evaluation of that day (no Avail rule / cell-down override); HOLD (Avail) appears only "
                            "in KPI Status + Priority. PASS streak counts these daily KPI results"),
    (None, None),
    ("Hygiene Class", None),
    ("Admin/Doc", "00 Clear · 01.4 MR on Discovery No Data · 07 AOR No Photo (data/document)"),
    ("Remote (OSS)", "03 alarm/config new antenna · 04 VSWR > 1.3 · 05 SA alarm · 06 ASM > 6 dBm · On Going Check"),
    ("Site visit", "01 cross feeder · 02 Low Band · 08 antenna height/azimuth ≠ RFD"),
    ("", "mapping: data/workable_hygiene_tier.csv"),
    (None, None),
    ("Priority Class = worst of (KPI Status, Hygiene Class). Sort: class → hygiene → # KPI fail → total gap → "
     "milestone stage.", None),
]
_TDD_KOL = ("KPI Status @TDD", )


def engineering(df: pd.DataFrame) -> pd.DataFrame:
    """Hasil run()/run_remaining() → label engineering untuk app & xlsx (nilai dan nama kolom)."""
    d = df.copy()
    for c in d.columns:
        if c == "Tingkat":
            d[c] = d[c].map(lambda x: LABEL_KELAS.get(x, x))
        elif c in ("Status", "Status KPI", "Status band aktif") or c.startswith(_TDD_KOL) or c.startswith("KPI Status H-") \
                or c.startswith("Status ("):
            d[c] = d[c].map(lambda x: LABEL_KPI.get(x, x))
        elif c == "Hygiene":
            d[c] = d[c].map(lambda x: LABEL_HYG.get(x, x))
    return d.rename(columns=KOLOM_EN)


def write(hasil: pd.DataFrame, per_band: pd.DataFrame, tanggal: str, out: Path, ambang_path: Path = AMBANG_CSV,
          sumber: list[tuple[str, str]] | None = None, ekstra: list[tuple[str, pd.DataFrame]] | None = None) -> Path:
    """xlsx: Priority (label engineering) · [ekstra, mis. 'Untuk Submission Plan', 'Beda plan vs app'] · Legend ·
    Source (bila ada) · Per band · Threshold."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fills = {"Workable": "C6EFCE", "Hampir": "FFEB9C", "Sulit": "F8CBAD", "Jangan submit": "D9D9D9", "Data kurang": "EDEDED",
             "Mudah": "C6EFCE", "Sedang": "FFEB9C", "KPI belum ada": "EDEDED", "Tidak stabil": "D9D9D9"}
    for lab in (LABEL_KPI, LABEL_KELAS):
        fills.update({v: fills[k] for k, v in lab.items()})
    hasil = engineering(hasil)
    head_fill, head_font = PatternFill("solid", fgColor="1F3864"), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    body = Font(name="Arial", size=10)
    wb = Workbook()

    def sheet(ws, df, widths):
        ws.append(list(df.columns))
        for c in ws[1]:
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for row in df.itertuples(index=False):
            ws.append([None if (v is None or (not isinstance(v, (str, bytes)) and pd.isna(v))) else v for v in row])
        cols = list(df.columns)
        for r in ws.iter_rows(min_row=2):
            for c in r:
                c.font = body
            for kc in ("Priority Class", "KPI Status", "KPI Status H-1", "KPI Status H-2", "KPI Status H-3") + \
                    tuple(c for c in cols if str(c).startswith("Status (")):
                if kc in cols and r[cols.index(kc)].value in fills:
                    r[cols.index(kc)].fill = PatternFill("solid", fgColor=fills[r[cols.index(kc)].value])
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = widths.get(c, max(10, min(len(c) + 2, 16)))
        ws.freeze_panes = "D2"
        if len(df):
            ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "Priority"
    sheet(ws, hasil, {"Site": 18, "Cluster": 30, "Failed KPI (value vs threshold)": 70, "QPSK Hold": 40, "Missing KPI": 24,
                      "KPI Status": 14, "Priority Class": 22, "Hygiene Class": 14, "Milestone": 32, "Issue Subcategory": 32,
                      "OWS Remark L1": 60, "PLO": 22})
    for nm, dfx in ekstra or []:
        sheet(wb.create_sheet(nm[:31]), dfx, {"Site ID XL": 18, "Cluster Name": 26, "Failed KPI (value vs threshold)": 70,
                                              "Priority Class": 22, "Beda": 90, "Catatan": 40, "ZMG Milestone (plan)": 32,
                                              "Milestone (SSH Tracker)": 32})
    lg = wb.create_sheet("Legend")
    for a, b in LEGEND:
        lg.append([a, b])
    for r in lg.iter_rows():
        for c in r:
            c.font = body
        if r[0].value in ("Priority Class", "KPI Status", "Hygiene Class"):
            for c in r:
                c.fill, c.font = head_fill, head_font
        elif r[0].value in fills:
            r[0].fill = PatternFill("solid", fgColor=fills[r[0].value])
    lg.column_dimensions["A"].width, lg.column_dimensions["B"].width = 26, 100
    if sumber:
        sm = wb.create_sheet("Source")
        for a, b in sumber:
            sm.append([a, b])
        for r in sm.iter_rows():
            r[0].font, r[1].font = Font(name="Arial", bold=True, size=10), body
        sm.column_dimensions["A"].width, sm.column_dimensions["B"].width = 18, 140
    sheet(wb.create_sheet("Per band"), per_band.drop(columns=["tdd"], errors="ignore").round(3), {"site": 18, "cluster": 30})
    am = pd.read_csv(ambang_path, dtype=str).fillna("")
    if "profil" in am:
        am.insert(0, "aktif", am["profil"].map(lambda p: "ya" if p in ("*", PROFIL) else
                                               ("pembanding" if p == PROFIL_PEMBANDING or p == "reviewer" else "")))
    sheet(wb.create_sheet("Threshold"), am, {"catatan": 50, "profil": 18})
    info = wb["Threshold"]
    info.append([])
    for t in (f"Daily data {tanggal}, evaluated per site per "
              f"{'single band (L850/L900/L1800/L2100/L2300; PIC 13 Oct)' if PER_BAND else 'band group LB/MB/HB'} "
              f"(Σnum/Σden), profile '{PROFIL}'; Avail stable {'≥99% H-1..H-' + str(AVAIL_HARI) if AVAIL else 'off'}.",
              f"MARGINAL = ≤{HAMPIR_MAX_GAGAL} KPI×band fail and each gap ≤{HAMPIR_MAX_GAP:.0%} from threshold (adjustable).",
              "QPSK role 'blokir' → HOLD (QPSK). Order: PASS, MARGINAL, FAIL, HOLD (QPSK), NO DATA;"
              " within a group: # KPI fail, then total gap."):
        info.append([t])
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


# ── remaining SSH (SSH Tracker V2) ──────────────────────────────────────────
TINGKAT_ORDER = {"Mudah": 1, "Sedang": 2, "Sulit": 3, "KPI belum ada": 4, "Jangan submit": 5, "Tidak stabil": 5}

KPI_LEVEL = {"Workable": 1, "Hampir": 2, "Sulit": 3}


def run_remaining(archive: Path, ssh: pd.DataFrame, tanggal: str | None = None, tracker: pd.DataFrame | None = None,
                  ambang_path: Path = AMBANG_CSV, log=print,
                  per_band: pd.DataFrame | None = None, kpi_root=None,
                  peta: pd.DataFrame | None = None, avail: pd.DataFrame | None = None,
                  cell_down: dict | None = None) -> tuple[pd.DataFrame, pd.DataFrame, str]:
    """Prioritas untuk site remaining SSH: tingkat = yang terberat dari (KPI, hygiene); QPSK blokir → Jangan submit;
    site tanpa data KPI H-1 → 'KPI belum ada' (tetap tampil dengan info hygiene supaya bisa ditarik datanya)."""
    from core import ssh_tracker as ST
    tanggal = tanggal or (date.today() - timedelta(days=1)).isoformat()
    rem = ST.remaining(ssh)
    rem = rem.assign(Site=ST.site_final(rem, tracker)).drop_duplicates("Site")
    tiers = ST.load_tiers()
    # kolom tracker yang dipakai + format (lama '05.1. …' / baru 'Open_05.1. …_detail'); status Open/Closed bisa hanya ada
    # di kolom 'Hygiene' tracker (12 Okt) → dibaca SEBELUM kolom itu ditimpa tingkat hasil hitungan
    kol, fmt = ST.kolom_hygiene(rem)
    urai = rem[kol].map(ST.urai_hygiene)
    status = urai.map(lambda x: x[0])
    if status.isna().all() and "Hygiene" in rem and kol != "Hygiene":
        hz = rem["Hygiene"].map(ST.urai_hygiene)
        status = hz.map(lambda x: x[0])
    rem["Hygiene Status"] = status
    rem["Hygiene Detail"] = urai.map(lambda x: x[2])
    rem["Issue Subcategory"] = urai.map(lambda x: x[1]).astype("string")
    teks = [f"{s}_{i}" if isinstance(s, str) else i for s, i in zip(status, rem["Issue Subcategory"].fillna(""))]
    tt = pd.Series(teks, index=rem.index).map(lambda x: ST.tier_of(x, tiers))
    rem["Hygiene"], rem["Hygiene dasar"] = tt.map(lambda x: x[0]), tt.map(lambda x: x[1])
    sumber_hyg = (f"kolom '{kol}' (format {fmt}); Closed_ = Admin/Doc {'ON' if ST.CLOSED_ADMIN else 'OFF'}"
                  + (f"; status Open/Closed dari kolom 'Hygiene'" if kol != "Hygiene" and status.notna().any()
                     and urai.map(lambda x: x[0]).isna().all() else ""))
    log(f"hygiene SSH Tracker: {sumber_hyg} · Open {int((status == 'Open').sum())} · Closed {int((status == 'Closed').sum())}")
    blm = sorted({b for b in rem["Hygiene dasar"] if "belum dipetakan" in b})
    if blm:
        log(f"Issue Subcategory belum dipetakan (dianggap Sedang): {'; '.join(blm)} — tambah di {ST.TIER_CSV.name}")
    sites = list(rem["Site"])
    try:
        kpi, pb, tanggal = run(archive, tanggal, sites, None, tracker, ambang_path, log, per_band=per_band,
                               kpi_root=kpi_root, peta=peta, avail=avail, cell_down=cell_down)
    except DataTidakAda as e:
        log(f"KPI: {e}")
        kpi = pd.DataFrame(columns=["Status", "Tech", "Site", "Band", "Cell", "Jml gagal", "Total selisih %",
                                    "Yang kurang", "QPSK blokir", "Tanpa data"])
        pb = pd.DataFrame()
    kpi = kpi.drop(columns=[c for c in ("Prioritas", "Cluster", "MOCN Status", "Keep/Drop", "Partners") if c in kpi.columns])
    kpi = kpi.rename(columns={"Status": "Status KPI"})
    info = rem[["Site", "ID", "Zone", "Cluster Name", "Simple PLO", "Milestone", "Hygiene", "Issue Subcategory",
                "Hygiene Status", "Hygiene Detail", "OWS Remark L1", "MOCN Date"]].rename(
        columns={"ID": "ID SSH", "Cluster Name": "Cluster", "Simple PLO": "PLO"})
    df = info.merge(kpi, on="Site", how="left")
    df.attrs.update(kpi.attrs)             # F9-1: pembanding / status_asli / rentang cell down ikut (dulu hilang saat merge)
    tanpa_kpi = df["Status KPI"].isna()
    df["Status KPI"] = df["Status KPI"].fillna("Data kurang")
    # F9-1: NO DATA hanya bila site tidak ada di hasil PRS / arsip sama sekali → kolom Catatan (Missing KPI tetap arti lamanya)
    df["Catatan"] = None
    df.loc[tanpa_kpi, "Catatan"] = ("tidak ada di CSV PRS — cek objek NE" if per_band is not None
                                    else "tidak ada di arsip PMOWS tanggal ini")

    def tingkat(r):
        if r["Status KPI"] in ("Jangan submit", "Tidak stabil"):
            return r["Status KPI"]
        if r["Status KPI"] == "Data kurang":
            return "KPI belum ada"
        lvl = max(KPI_LEVEL[r["Status KPI"]], ST.TIER_ORDER[r["Hygiene"]])
        return {1: "Mudah", 2: "Sedang", 3: "Sulit"}[lvl]
    df.insert(0, "Tingkat", df.apply(tingkat, axis=1))
    df["_t"] = df["Tingkat"].map(TINGKAT_ORDER)
    df["_h"] = df["Hygiene"].map(ST.TIER_ORDER)
    df["_m"] = df["Milestone"].map(ST.tahap)
    df = df.sort_values(["_t", "_h", "Jml gagal", "Total selisih %", "_m", "Site"], na_position="last")
    df = df.drop(columns=["_t", "_h", "_m"]).reset_index(drop=True)
    df.insert(0, "Prioritas", range(1, len(df) + 1))
    df["OWS Remark L1"] = df["OWS Remark L1"].astype("string").str.replace("_x0009_", " ").str.replace("_x000a_", " | ")
    n_kpi = int((df["Tingkat"] != "KPI belum ada").sum())
    log(f"remaining SSH: {len(rem)} site · KPI {tanggal} ada untuk {n_kpi} baris · " + " · ".join(
        f"{LABEL_KELAS[k].split(' · ')[0]} {int((df['Tingkat'] == k).sum())}" for k in TINGKAT_ORDER
        if (df["Tingkat"] == k).any()))
    for line in rencana_tarik(df, tanggal, "PRS" if per_band is not None else "PMOWS"):
        log(line)
    df.attrs["hygiene_sumber"] = sumber_hyg                # → sheet Source (UI)
    return df, pb, tanggal


def rencana_tarik(df: pd.DataFrame, tanggal: str, sumber: str = "PMOWS") -> list[str]:
    """Umpan balik konkret: site mana yang harus ditarik, rentang tanggal, grain, dan kolom KPI yang wajib ada."""
    kurang = df[df["Tingkat"] == "KPI belum ada"]
    pre = []
    av = df[df["Avail"].astype(str).str.startswith("belum")] if "Avail" in df else df.iloc[0:0]
    if len(av):              # Avail belum dinilai: status tidak diturunkan, tetapi data availability perlu ditarik
        t0 = date.fromisoformat(tanggal)
        pre = [f"RENCANA TARIK AVAILABILITY — {len(av)} site Avail belum dinilai (data H-1..H-{AVAIL_HARI}, "
               f"{t0 - timedelta(days=AVAIL_HARI - 1)} s/d {tanggal}, belum lengkap)",
               "  tarikan: PRS 4G_Workable_Daily (kini memuat L.Cell.Unavail.Dur.Sys) / 4G_KPI_Daily, atau PMOWS 4G XL/SF "
               f"Daily kolom {NAV_PMOWS}(%) → inbox → Hitung ulang",
               f"  site: {', '.join(av['Site'].astype(str).head(40))}{' …' if len(av) > 40 else ''}"]
    if kurang.empty:
        return pre + [f"rencana tarik KPI: tidak ada — semua site remaining punya KPI daily {tanggal}"]
    return pre + _rencana_kpi(kurang, tanggal, sumber)


def _rencana_kpi(kurang: pd.DataFrame, tanggal: str, sumber: str) -> list[str]:
    zona = kurang["Zone"].value_counts().to_dict() if "Zone" in kurang else {}
    head = (f"RENCANA TARIK — {len(kurang)} site tanpa KPI daily {tanggal}"
            + (f" ({', '.join(f'{k} {v}' for k, v in zona.items())})" if zona else ""))
    if sumber == "PRS":
        return [head, f"  site: {', '.join(kurang['Site'].astype(str))}",
                "  tarikan: tab Tarik → preset '4G Workable Daily' (objek = cell site per IP) → impor + run di PRS → "
                "unduh Query Result IP69/IP197 → tab Data → Hitung ulang",
                "  bila site tidak ada di whole-network: site belum on-air / ID lama — cek Master Tracker"]
    out = [head,
           f"  rentang: {tanggal} 00:00 s/d {tanggal} 23:59 (1 hari, H-1) · grain Daily",
           "  tarikan: PMOWS 4G XL Daily + 4G SF Daily (site MOCN Done bisa punya cell XL dan SF)",
           "  kolom wajib 4G XL: " + ", ".join(n for kp in SPEC["4G_XL"].values() for n in kp[:2]),
           "  kolom wajib 4G SF: " + ", ".join(n for kp in SPEC["4G_SF"].values() for n in kp[:2]),
           "  langkah: 'Salin site tanpa KPI ke tab Tarik' → Buat TQL → tarik → tab Data → Hitung ulang"]
    return out
