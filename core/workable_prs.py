"""
core/workable_prs.py — KPI Workable Daily dari hasil report PRS "4G Workable Daily" (tanpa tkinter).

Masukan: CSV "Query Result" per sheet hasil run report PRS (satu CSV per sheet, IP69 dan IP197 terpisah):
    Date,eNodeB Name,Cell FDD TDD Indication,Cell Name,LocalCell Id,eNodeB Function Name,Integrity,
    L.ChMeas.CQI.DL.0 … .15, L.Thrp.bits.DL(bit), L.Thrp.Time.Cell.DL.HighPrecision(ms), L.ChMeas.PRB.DL.Avail,
    L.ChMeas.PRB.DL.Used.Avg, L.ChMeas.RI.Rank1–4, L.Traffic.DL.SCH.QPSK/16QAM/64QAM/256QAM.TB
Grain DAY (template) — bila yang datang HOUR, baris per jam dijumlah per hari (counter, bukan rata-rata rasio);
SE memakai detik periode yang sebenarnya (24 jam × 3600 = 86400 per hari).

Rumus per site × kelompok band (Σ atas cell):
    CQI    = Σ(i·CQI.DL.i) / Σ CQI.DL.i                        (≈ 4G_Cell_CQI PMOWS)
    Rank2% = Σ RI.Rank2 / Σ RI.Rank1..4 × 100                   (identik PMOWS, G0.7)
    QPSK%  = Σ QPSK.TB / Σ (QPSK+16QAM+64QAM+256QAM).TB × 100   (identik PMOWS, G0.7)
    SE     = Σ L.Thrp.bits.DL / Σ (PRB.DL.Used.Avg × 180e3 × detik periode × f)
             f = TDD_FAKTOR (porsi subframe DL, default 0,66) untuk CELL_TDD, 1 untuk FDD.
             Struktur sama dengan SE V2 PMOWS; faktor TDD masih PERKIRAAN sampai uji kesetaraan (G4.21) lulus.
Band dari nama cell XX4G<kode>: 09=L900, 85=L850, 18=L1800, 21=L2100, 23=L2300. Kode lain (mis. 07) dilaporkan,
tidak dinilai. Site dari tag '#TOWER#' di eNodeB Name. PRS tidak memisahkan operator: semua cell Huawei dinilai
satu baris per site (tech 4G_XL, sama dengan report cloud 9 Okt).
"""
from __future__ import annotations

import io
import re
from pathlib import Path

import pandas as pd

from core.runtime import DataTidakAda, KontrakRusak

TDD_FAKTOR = 0.66
PRB_HZ = 180e3
#: 07 = L700 / Band 28 (whole-network: band 28, DL EARFCN 9285, 15 MHz) — dinilai hanya bila workable_daily.L700_LB
BAND_KODE = {"09": "900", "85": "850", "18": "1800", "21": "2100", "23": "2300", "07": "700"}
CQI = [f"L.ChMeas.CQI.DL.{i}" for i in range(16)]
RI = [f"L.ChMeas.RI.Rank{i}" for i in range(1, 5)]
TB = [f"L.Traffic.DL.SCH.{m}.TB" for m in ("QPSK", "16QAM", "64QAM", "256QAM")]
BITS, PRB_USED = "L.Thrp.bits.DL", "L.ChMeas.PRB.DL.Used.Avg"
WAJIB = CQI + RI + TB + [BITS, PRB_USED]
#: F7-3: availability per cell (detik tidak tersedia, sistem) — opsional (template sebelum 14 Okt belum memuatnya)
UNAVAIL = "L.Cell.Unavail.Dur.Sys"
_TAG = re.compile(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})#")
_KODE = re.compile(r"^[A-Z0-9]{2}4G(\d\d)")


def kepala(lines: list[str]) -> int:
    """Indeks baris kepala hasil report PRS: 'Date,' / 'Start Time,' + eNodeB Name + Cell Name; -1 bila bukan."""
    for i, l in enumerate(lines[:30]):
        s = l.lstrip("﻿").strip('"')
        if s.startswith(("Date,", 'Date",', "Start Time,", 'Start Time",')) and "eNodeB Name" in l and "Cell Name" in l:
            return i
    return -1


def read_prs_csv(path) -> pd.DataFrame:
    """Satu CSV hasil report → tabel baku: date, ne, site, cell, local_cell, mode (FDD/TDD), kode_band, band, counter…"""
    p = Path(path)
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gbk", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    lines = text.splitlines()
    i = kepala(lines)
    if i < 0:
        raise KontrakRusak(f"{p.name}: bukan hasil report PRS (tidak ada baris kepala 'Date,…eNodeB Name…Cell Name')")
    df = pd.read_csv(io.StringIO("\n".join(lines[i:])), dtype=str)
    df.columns = [re.sub(r"\((bit|ms|s|%)\)$", "", c.strip()) for c in df.columns]
    tcol = "Date" if "Date" in df.columns else "Start Time"
    df["date"] = pd.to_datetime(df[tcol], errors="coerce")
    df = df[df["date"].notna()].copy()                   # baris footer/ringkasan tanpa tanggal dibuang
    hilang = [c for c in WAJIB if c not in df.columns]
    if hilang:
        raise KontrakRusak(f"{p.name}: kolom counter Workable tidak lengkap — hilang {', '.join(hilang[:6])}"
                           f"{' …' if len(hilang) > 6 else ''}. Pakai preset '4G Workable Daily' di tab Tarik.")
    num = [c for c in df.columns if c.startswith(("L.", "N."))]
    for c in num:
        df[c] = pd.to_numeric(df[c].str.replace(",", "", regex=False), errors="coerce")
    out = pd.DataFrame({
        "date": df["date"].dt.normalize(), "jam": df["date"].dt.hour, "ne": df["eNodeB Name"].astype(str),
        "cell": df["Cell Name"].astype(str), "local_cell": df["LocalCell Id"].astype(str),
        "mode": df["Cell FDD TDD Indication"].astype(str).str.replace("CELL_", "", regex=False),
        # F9-1: Integrity terisi + semua counter 0 = cell down (bukan data hilang)
        "integrity": df["Integrity"].astype(str).str.replace("%", "", regex=False).pipe(pd.to_numeric, errors="coerce") / 100
        if "Integrity" in df else None,
    })
    out["site"] = out["ne"].str.extract(_TAG)[0]
    out["kode_band"] = out["cell"].str.extract(_KODE)[0]
    out["band"] = out["kode_band"].map(BAND_KODE)
    out["berkas"] = p.name
    return pd.concat([out, df[num].reset_index(drop=True).set_axis(out.index)], axis=1)


def baca(paths, tanggal: str | None = None, log=print) -> pd.DataFrame:
    """Gabung beberapa CSV (IP69 + IP197); baris ganda (berkas sama dimasukkan dua kali) dibuang; saring tanggal."""
    frames = [read_prs_csv(p) for p in paths]
    if not frames:
        raise DataTidakAda("belum ada CSV hasil report PRS 4G Workable Daily — masukkan lewat tab Data")
    df = pd.concat(frames, ignore_index=True)
    n0 = len(df)
    df = df.drop_duplicates(["date", "jam", "ne", "local_cell"], keep="last")
    if len(df) < n0:
        log(f"PRS: {n0 - len(df)} baris ganda (tanggal, eNodeB, LocalCell sama) dibuang")
    if tanggal:
        ada = sorted(df["date"].dt.strftime("%Y-%m-%d").unique())
        df = df[df["date"] == pd.Timestamp(tanggal)]
        if df.empty:
            raise DataTidakAda(f"CSV PRS tidak punya tanggal {tanggal}; yang ada: {', '.join(ada[-7:])}")
    return df


def baca_arsip(kpi_root, tanggal: str) -> pd.DataFrame:
    """Sama dengan baca() tetapi dari arsip KPI Parquet (source=PRS/tech=4G/grain=1d, view batch terbaru). Kosong →
    DataTidakAda (tanggal itu belum diarsip / counter Workable belum ada)."""
    import duckdb
    from core import arsip_kpi as A
    con = duckdb.connect()
    try:
        try:
            cnt = A.view(con, kpi_root, "4G", "1d")
        except FileNotFoundError:
            raise DataTidakAda("arsip KPI PRS 4G daily kosong") from None
        hilang = [c for c in WAJIB if c not in cnt]
        if hilang:
            raise DataTidakAda(f"arsip belum memuat counter Workable ({', '.join(hilang[:3])} …)")
        kol = ", ".join(['"' + c + '"' for c in WAJIB + ([UNAVAIL] if UNAVAIL in cnt else [])])
        pa = ', "L.ChMeas.PRB.DL.Avail"' if "L.ChMeas.PRB.DL.Avail" in cnt else ""
        d = con.execute(f"SELECT date, ne, cell, local_cell, mode, site, integrity, {kol}{pa} FROM prs "
                        f"WHERE date = DATE '{tanggal}' AND \"{CQI[0]}\" IS NOT NULL").df()
    finally:
        con.close()
    if d.empty:
        raise DataTidakAda(f"arsip KPI tidak punya data Workable tanggal {tanggal}")
    d["date"] = pd.to_datetime(d["date"])
    d["jam"] = 0
    d["kode_band"] = d["cell"].astype(str).str.extract(_KODE)[0]
    d["band"] = d["kode_band"].map(BAND_KODE)
    d["berkas"] = "arsip KPI"
    return d


PRB_AVAIL = "L.ChMeas.PRB.DL.Avail"
PENGECUALIAN_CSV = Path(__file__).resolve().parent.parent / "data" / "workable_band_pengecualian.csv"


def pengecualian_band(path=PENGECUALIAN_CSV) -> dict[tuple[str, str], str]:
    """{(site, band 'L2300'): alasan} — band yang SENGAJA dimatikan: tidak dihitung cell down & tidak dinilai."""
    try:
        d = pd.read_csv(path, dtype=str).fillna("")
    except (OSError, pd.errors.EmptyDataError):
        return {}
    return {(r["site"].strip(), "L" + r["band"].strip().upper().lstrip("L")): r.get("alasan", "")
            for _, r in d.iterrows() if r.get("site", "").strip() and r.get("band", "").strip()}


def cell_down(df: pd.DataFrame) -> pd.DataFrame:
    """[F9-1] Cell down per cell per hari (temuan 14 Okt): Integrity terisi, L.ChMeas.PRB.DL.Avail = 0 dan SEMUA counter = 0
    → cell tidak melayani sepanjang hari (bukan data hilang; NO DATA hanya bila cell tidak ada di CSV). L.Cell.Unavail.Dur.Sys
    tidak ikut syarat (counter Sys tidak menangkap lock manual). → date, site, ne, cell, band (mentah), lab ('L2300')."""
    kol = ["date", "site", "ne", "cell", "band", "lab"]
    if df is None or df.empty:
        return pd.DataFrame(columns=kol)
    cnt = [c for c in df.columns if c.startswith("L.") and c != UNAVAIL]
    d = df[df["site"].notna() & df["band"].notna()]
    if "integrity" in d:
        d = d[d["integrity"].notna()]
    nol = d[cnt].fillna(-1).eq(0).all(axis=1)
    if PRB_AVAIL in d:
        nol &= d[PRB_AVAIL].eq(0)
    out = d[nol].copy()
    out["date"] = pd.to_datetime(out["date"]).dt.strftime("%Y-%m-%d")
    out["lab"] = "L" + out["band"].astype(str)
    return out[kol].drop_duplicates(["date", "ne", "cell"])


def ringkas_cell_down(df_h1: pd.DataFrame, df_semua: pd.DataFrame, tanggal: str,
                      pengecualian: dict | None = None) -> dict:
    """Ringkasan per site untuk Workable: {'site': {...}, 'sheet': DataFrame, 'rentang': (d0, d1, n_hari)}.
    F9-4 (konsisten dengan aturan Avail PIC ≥99% H-1..H-3): per site dengan ≥1 cell down di HARI MANA PUN pada jendela
    H-1..H-n (df_semua = baris jendela): teks 'L850 2/3 @H-1, L1800 3/3 @H-2' (k cell mati / n cell band itu pada hari itu),
    hari 'L850 1/3 hari, …', label ['H-1', 'H-2'], penuh {band mati semua di H-1} (untuk KPI band aktif = data H-1).
    Band di tabel pengecualian dilewati."""
    from core.workable_daily import band_group
    pengecualian = pengecualian or {}
    semua = df_semua if df_semua is not None and len(df_semua) else df_h1
    cd = cell_down(semua)
    cd = cd[cd["lab"].map(band_group).notna()] if len(cd) else cd
    cd = cd[[(s, b) not in pengecualian for s, b in zip(cd["site"], cd["lab"])]] if len(cd) else cd
    hari = sorted(pd.to_datetime(semua["date"]).dt.strftime("%Y-%m-%d").unique()) if len(semua) else [tanggal]
    n_hari = len(hari)
    h1 = df_h1[df_h1["site"].notna() & df_h1["band"].notna()].copy()
    h1["lab"] = "L" + h1["band"].astype(str)
    n_cell = h1.groupby(["site", "lab"])["cell"].nunique()
    sm = semua[semua["site"].notna() & semua["band"].notna()].copy()
    sm["lab"] = "L" + sm["band"].astype(str)
    sm["d"] = pd.to_datetime(sm["date"]).dt.strftime("%Y-%m-%d")
    n_cell_hari = sm.groupby(["site", "lab", "d"])["cell"].nunique()
    t0 = pd.Timestamp(tanggal)
    lab_h = lambda d: f"H-{(t0 - pd.Timestamp(d)).days + 1}"  # noqa: E731
    per = {}
    for s, part in cd.groupby("site"):
        k = part.groupby(["date", "lab"])["cell"].nunique()
        hari_urut = sorted(k.index.get_level_values(0).unique(), reverse=True)            # H-1 dulu
        teks = ", ".join(f"{b} {k[(d, b)]}/{int(n_cell_hari.get((s, b, d), k[(d, b)]))} @{lab_h(d)}"
                         for d in hari_urut for b in sorted(k.loc[d].index, key=lambda x: int(x[1:])))
        hr = part.groupby("lab")["date"].nunique()
        k1 = k.loc[tanggal] if tanggal in k.index.get_level_values(0) else pd.Series(dtype=int)
        per[s] = dict(h13=teks, label=[lab_h(d) for d in hari_urut],
                      hari=", ".join(f"{b} {hr[b]}/{n_hari} hari" for b in sorted(hr.index)),
                      penuh={b for b in k1.index if k1[b] >= int(n_cell.get((s, b), k1[b]))},
                      bands=set(n_cell.loc[s].index) if s in n_cell.index.get_level_values(0) else set())
    sheet = pd.DataFrame(columns=["Site", "Band", "Cell Name", "Tanggal semua counter = 0", f"Jumlah hari (dari {n_hari})",
                                  "eNodeB Name"])
    if len(cd):
        g = cd.groupby(["site", "lab", "cell"]).agg(tgl=("date", lambda x: ", ".join(sorted(set(x)))),
                                                    n=("date", "nunique"), ne=("ne", "first")).reset_index()
        sheet = pd.DataFrame({"Site": g["site"], "Band": g["lab"], "Cell Name": g["cell"], "Tanggal semua counter = 0": g["tgl"],
                              f"Jumlah hari (dari {n_hari})": g["n"], "eNodeB Name": g["ne"]}) \
            .sort_values(["Site", "Band", "Cell Name"]).reset_index(drop=True)
    return dict(site=per, sheet=sheet, rentang=(hari[0], hari[-1], n_hari))


KOL_BANDING = ["Site", "Status Avail (Unavail.Dur.Sys)", "Status cell down", "Avail < ambang (band hari)",
               "Cell down (band k/n @H-x)", "Unavail.Dur.Sys cell down (s)", "Integrity min", "Sebab", "Pola",
               "Alarm SSH tracker"]
#: F10-4 (koreksi user 16 Okt): cell down + Unavail.Dur.Sys = 0 tidak selalu lock — CKR-1658 (BBU CPRI Optical Module Not
#: Ready) dan KWG-2080 (Board Not In Position) juga Sys = 0 tapi penyebabnya hardware → label netral + kolom alarm SSH tracker
SEBAB_SYS0 = "Unavail.Sys = 0 (lock / cell tidak ter-setup)"
TOL_POLA = 0.5          # poin %: semua band site turun dengan % 'sama' pada hari yang sama → site-wide (power/TX)


def banding_avail(jendela: pd.DataFrame, tanggal: str, ambang: float = 99.0, pengecualian: dict | None = None) -> dict:
    """[F9-5] Bandingkan per site: Avail dari L.Cell.Unavail.Dur.Sys (ada hari×band < ambang di jendela H-1..H-n) vs deteksi
    cell down (semua counter 0 & PRB.DL.Avail 0). Hanya bila CSV memuat kolom Unavail (template 4G_Workable_Daily baru).
    → dict(ada, sheet (hanya site yang statusnya beda), n_site, n_sama, sebab {sebab: n}). Sebab:
      - SEBAB_SYS0 'Unavail.Sys = 0 (lock / cell tidak ter-setup)': cell down tetapi Unavail.Dur.Sys ≈ 0 s → lock operator,
        cell tidak ter-setup, atau hardware (lihat kolom 'Alarm SSH tracker', diisi tambah_alarm);
      - 'sistem (gangguan sebagian hari)': Avail < ambang tanpa cell down → cell mati sebagian hari, counter tidak nol;
      - 'sistem (cell down, Avail band tetap ≥ ambang)': jarang — Unavail tercatat tapi band banyak cell;
      - '+ integrity < 100%': ada baris site di jendela dengan Integrity < 100% (jam hilang; counter/Unavail parsial).
    F9-7: kolom Pola ('site-wide (power/TX) @H-x' bila semua band site turun dengan % sama (selisih ≤ TOL_POLA) atau semua
    cell semua band mati pada hari yang sama; selain itu 'per band/cell') dan lock = calon baris pengecualian (site, band,
    alasan) dari cell down + Unavail.Dur.Sys = 0 di SEMUA site (termasuk yang statusnya sama)."""
    kosong = dict(ada=False, sheet=pd.DataFrame(columns=KOL_BANDING), n_site=0, n_sama=0, sebab={},
                  lock=pd.DataFrame(columns=["site", "band", "alasan", "persisten"]))
    if jendela is None or jendela.empty or UNAVAIL not in jendela or jendela[UNAVAIL].notna().sum() == 0:
        return kosong
    from core.workable_daily import band_group
    pengecualian = pengecualian or {}
    d = jendela[jendela["site"].notna() & jendela["band"].notna() & jendela[UNAVAIL].notna()].copy()
    lab = "L" + d["band"].astype(str)
    d = d[lab.map(band_group).notna() & pd.Series([(s, b) not in pengecualian for s, b in zip(d["site"], lab)], index=d.index)]
    if d.empty:
        return kosong
    t0 = pd.Timestamp(tanggal)
    hx = lambda x: f"H-{(t0 - pd.Timestamp(x)).days + 1}"  # noqa: E731
    av = avail_long(d)
    av["pct"] = av["up_s"] / av["periode_s"] * 100
    av["_b"] = pd.to_numeric(av["band"], errors="coerce")
    rendah = av[av["pct"] < ambang].sort_values(["site", "date", "_b"], ascending=[True, False, True])
    t_av = rendah.groupby("site").apply(lambda g: ", ".join(f"L{b} {p:.1f}% {hx(x)}" for b, p, x in
                                                             zip(g["band"], g["pct"], g["date"])), include_groups=False)
    # F9-7 Pola: hari dengan SEMUA band site turun bersama (Avail: semua < ambang & selisih ≤ TOL_POLA poin; cell down: semua
    # cell semua band mati) = site-wide (power/TX); selain itu per band/cell
    sw = {}
    for (s, x), g in av.groupby(["site", "date"]):
        if (g["pct"] < ambang).all() and g["pct"].max() - g["pct"].min() <= TOL_POLA:
            sw.setdefault(s, set()).add(x)
    cdd = cell_down(d)
    d["d"] = pd.to_datetime(d["date"]).dt.strftime("%Y-%m-%d")
    un = cdd.merge(d[["d", "ne", "cell", UNAVAIL]], left_on=["date", "ne", "cell"], right_on=["d", "ne", "cell"], how="left")
    n_cell = d.groupby(["site", "band", "d"])["cell"].nunique()
    n_site_hari = d.groupby(["site", "d"])["band"].unique().to_dict()                     # band yang ada per site per hari
    t_cd = {}
    for s, g in cdd.groupby("site"):
        k = g.groupby(["date", "band"])["cell"].nunique()
        t_cd[s] = ", ".join(f"L{b} {k[(x, b)]}/{n_cell.get((s, b, x), k[(x, b)])} @{hx(x)}"
                            for x in sorted(k.index.get_level_values(0).unique(), reverse=True)
                            for b in sorted(k.loc[x].index, key=lambda v: int(v)))
        for x in k.index.get_level_values(0).unique():
            semua_b = set(n_site_hari.get((s, x), ()))
            if semua_b and all(k.get((x, b), 0) >= n_cell.get((s, b, x), 1) for b in semua_b):
                sw.setdefault(s, set()).add(x)
    pola = lambda s: (f"site-wide (power/TX) @{', '.join(hx(x) for x in sorted(sw[s], reverse=True))}"  # noqa: E731
                      if s in sw else "per band/cell")
    # F9-7 calon pengecualian: band dengan cell down + Unavail.Dur.Sys = 0 (lock manual), semua site — TIDAK ditulis otomatis
    lk = un[un[UNAVAIL].fillna(-1).eq(0)]
    n_hr = d["d"].nunique()
    lock = []
    for (s, b), g in lk.groupby(["site", "band"]):
        hr = sorted(g["date"].unique(), reverse=True)
        kn = max(g.groupby("date")["cell"].nunique().items(), key=lambda t: t[1])
        sifat = (f"persisten {len(hr)}/{n_hr} hari" if len(hr) >= n_hr else
                 f"sementara {len(hr)}/{n_hr} hari" + (" site-wide - bukan lock band?" if set(hr) <= sw.get(s, set()) else ""))
        lock.append({"site": s, "band": f"L{b}", "alasan": f"Unavail.Sys=0? cell down {kn[1]}/{n_cell.get((s, b, kn[0]), kn[1])} @"
                     f"{'/'.join(hx(x) for x in hr)} Unavail.Dur.Sys 0 s; {sifat} (s/d {tanggal}) - menunggu konfirmasi PIC",
                     "_p": len(hr) >= n_hr})
    lock = pd.DataFrame(lock, columns=["site", "band", "alasan", "_p"])
    if len(lock):                                                   # persisten dulu (calon pengecualian paling kuat)
        lock = lock.assign(_b=lock["band"].str[1:].astype(int)).sort_values(["_p", "site", "_b"], ascending=[False, True, True])
    lock = lock.rename(columns={"_p": "persisten"}).drop(columns="_b", errors="ignore").reset_index(drop=True)
    integ = d.groupby("site")["integrity"].min() if "integrity" in d else pd.Series(dtype=float)
    s_av, s_cd = set(t_av.index), set(t_cd)
    baris, sebab = [], {}
    for s in sorted(s_av ^ s_cd):
        u = un.loc[un["site"] == s, UNAVAIL]
        if s in s_cd:
            sb = SEBAB_SYS0 if u.fillna(0).max() < 3600 else "sistem (cell down, Avail band tetap ≥ ambang)"
        else:
            sb = "sistem (gangguan sebagian hari)"
        im = integ.get(s)
        if pd.notna(im) and im < 1:
            sb += " + integrity < 100%"
        sebab[sb] = sebab.get(sb, 0) + 1
        baris.append({"Site": s, "Status Avail (Unavail.Dur.Sys)": "N" if s in s_av else "Y",
                      "Status cell down": "ya" if s in s_cd else "tidak", "Avail < ambang (band hari)": t_av.get(s),
                      "Cell down (band k/n @H-x)": t_cd.get(s),
                      "Unavail.Dur.Sys cell down (s)": ", ".join(f"{v:g}" for v in sorted(set(u.dropna()))) if len(u) else None,
                      "Integrity min": None if pd.isna(im) else f"{im * 100:.0f}%", "Sebab": sb, "Pola": pola(s)})
    n_site = d["site"].nunique()
    return dict(ada=True, sheet=pd.DataFrame(baris, columns=KOL_BANDING), n_site=n_site, n_sama=n_site - len(baris),
                sebab=sebab, lock=lock)


def alarm_ssh(teks) -> str | None:
    """[F10-4] Teks SA Alarm dari Issue/Detail Hygiene SSH tracker: 'SA Alarm 12-Oct: A, B // …' dan 'SA Alarm "A"' → 'A, B | …'."""
    import re
    t = str(teks or "").replace("_x000a_", "\n")
    if t in ("", "nan", "None"):
        return None
    hasil = re.findall(r"SA Alarm[^:\"\n]*?:\s*(.+?)(?=\s*//|\n|$)", t) + re.findall(r'SA Alarm\s*"([^"]+)"', t)
    hasil = [x.strip(" ,;") for x in hasil if x.strip(" ,;")]
    return " | ".join(dict.fromkeys(hasil)) or None


def tambah_alarm(bd: dict, alarm: dict[str, str]) -> dict:
    """[F10-4] Isi kolom 'Alarm SSH tracker' sheet banding + catatan alarm di alasan calon pengecualian. alarm = {site: teks}."""
    if not bd.get("ada"):
        return bd
    sh = bd["sheet"].copy()
    sh["Alarm SSH tracker"] = sh["Site"].map(alarm)
    lk = bd["lock"].copy()
    if len(lk):
        lk["alasan"] = [a + (f"; alarm SSH: {alarm[s]}" if alarm.get(s) else "") for s, a in zip(lk["site"], lk["alasan"])]
    return {**bd, "sheet": sh, "lock": lk}


def alarm_tracker(ssh: pd.DataFrame, site: pd.Series | None = None) -> dict[str, str]:
    """{site: teks SA Alarm} dari SSH tracker (kolom Detail Hygiene, cadangan Issue Subcategory). site = Site final per baris
    (ssh_tracker.site_final) bila ada; selain itu kolom ID."""
    if ssh is None or ssh.empty:
        return {}
    kunci = (site if site is not None else ssh["ID"]).astype(str)
    out = {}
    for k, *teks in zip(kunci, *[ssh[c] if c in ssh else [None] * len(ssh) for c in ("Detail Hygiene", "Issue Subcategory")]):
        a = alarm_ssh(" // ".join(str(x) for x in teks if x is not None and str(x) != "nan"))
        if a:
            out[k] = a
    return out


def baris_pengecualian(lock: pd.DataFrame) -> list[str]:
    """[F9-7] Baris CSV 'site,band,alasan' siap salin ke data/workable_band_pengecualian.csv (tidak ditulis otomatis)."""
    import csv as _csv
    buf = io.StringIO()
    w = _csv.writer(buf, lineterminator="\n")
    for _, r in (lock if lock is not None else pd.DataFrame()).iterrows():
        w.writerow([r["site"], r["band"], r["alasan"]])
    return buf.getvalue().splitlines()


def avail_long(df: pd.DataFrame, sumber: str = "PRS Workable") -> pd.DataFrame:
    """Availability dari kolom L.Cell.Unavail.Dur.Sys hasil report Workable (F7-3) → bentuk workable_daily.avail_hari:
    site, band (mentah '2100'), date, up_s, periode_s, sumber. Periode = 86400 s (DAY) atau 3600 s (HOUR) per baris."""
    kol = ["site", "band", "date", "up_s", "periode_s", "sumber"]
    if df is None or df.empty or UNAVAIL not in df.columns:
        return pd.DataFrame(columns=kol)
    d = df[df["site"].notna() & df["band"].notna() & df[UNAVAIL].notna()].copy()
    if d.empty:
        return pd.DataFrame(columns=kol)
    per_hari = d.groupby(["date", "ne", "local_cell"])["jam"].transform("count")
    d["periode_s"] = (per_hari > 1).map({True: 3600, False: 86400})
    d["up_s"] = d["periode_s"] - d[UNAVAIL].clip(lower=0).clip(upper=d["periode_s"])
    d["date"] = pd.to_datetime(d["date"]).dt.strftime("%Y-%m-%d")
    g = d.groupby(["site", "band", "date"], as_index=False)[["up_s", "periode_s"]].sum()
    return g.assign(sumber=sumber)[kol]


def per_band(df: pd.DataFrame, tdd_faktor: float = TDD_FAKTOR, log=print) -> pd.DataFrame:
    """→ bentuk yang sama dengan workable_daily.nilai_per_band: tech, site, band (LB/MB/HB), cluster, n_cell, SE…QPSK."""
    from core.workable_daily import band_group
    if df.empty:
        return pd.DataFrame()
    tanpa_site = df[df["site"].isna()]
    if len(tanpa_site):
        log(f"PRS: {tanpa_site['cell'].nunique()} cell tanpa tag '#TOWER#' di eNodeB Name — tidak dinilai "
            f"(contoh: {', '.join(tanpa_site['ne'].unique()[:3])})")
    lain = df[df["site"].notna() & df["band"].isna()]
    if len(lain):
        kode = ", ".join(sorted(lain["kode_band"].fillna("?").unique()))
        log(f"PRS: {lain['cell'].nunique()} cell kode band {kode} (band belum diketahui) tidak dinilai — site: "
            + ", ".join(sorted(lain["site"].unique())))
    from core import workable_daily as _WD
    l7 = df[df["site"].notna() & (df["band"] == "700")]
    if len(l7) and not _WD.L700_LB:
        log(f"PRS: {l7['cell'].nunique()} cell L700 (Band 28) tidak dinilai — keputusan PIC belum ada "
            f"(opsi 'L700 = LB' di tab Workable); site: {', '.join(sorted(l7['site'].unique())[:20])}"
            f"{' …' if l7['site'].nunique() > 20 else ''}")
    d = df[df["site"].notna() & df["band"].notna()].copy()
    d = d[d["band"].map(band_group).notna()]
    # detik periode per baris: DAY = 86400, HOUR = 3600 (jam di kolom tanggal ≠ 0 atau ada >1 baris per hari)
    per_hari = d.groupby(["date", "ne", "local_cell"])["jam"].transform("count")
    d["detik"] = (per_hari > 1).map({True: 3600, False: 86400})
    d["faktor"] = d["mode"].eq("TDD").map({True: tdd_faktor, False: 1.0})
    d["se_den"] = d[PRB_USED] * PRB_HZ * d["detik"] * d["faktor"]
    d["cqi_num"] = sum(d[c] * i for i, c in enumerate(CQI))
    d["cqi_den"] = d[CQI].sum(axis=1)
    d["ri_den"] = d[RI].sum(axis=1)
    d["tb_den"] = d[TB].sum(axis=1)
    d["bg"] = d["band"].map(band_group)
    # n_cell = TOTAL cell kelompok band (L1800 + L2100), sama dengan jalur PMOWS; kolom Cell site = Σ kelompok.
    # Cell kode band tak dikenal (07) tidak dinilai → tidak dihitung. (Report cloud 9 Okt memakai maks per band mentah.)
    nc = d.groupby(["site", "bg"])["cell"].nunique().rename("n_cell")
    g = d.groupby(["site", "bg"]).agg(bits=(BITS, "sum"), se_den=("se_den", "sum"),
                                      cqi_num=("cqi_num", "sum"), cqi_den=("cqi_den", "sum"),
                                      r2=("L.ChMeas.RI.Rank2", "sum"), ri_den=("ri_den", "sum"),
                                      qpsk=("L.Traffic.DL.SCH.QPSK.TB", "sum"), tb_den=("tb_den", "sum"),
                                      tdd=("mode", lambda s: bool(s.eq("TDD").any()))).join(nc).reset_index()
    rasio = lambda n, dd, k=1: (g[n] / g[dd] * k).where(g[dd] > 0)
    return pd.DataFrame({"tech": "4G_XL", "site": g["site"], "band": g["bg"], "cluster": None, "n_cell": g["n_cell"],
                         "SE": rasio("bits", "se_den"), "CQI": rasio("cqi_num", "cqi_den"),
                         "Rank2": rasio("r2", "ri_den", 100), "QPSK": rasio("qpsk", "tb_den", 100),
                         "tdd": g["tdd"], "sumber": "PRS"})


def tdd_sensitif(df: pd.DataFrame, hasil: pd.DataFrame, faktor=(0.60, 0.75), ambang_path=None,
                 avail: pd.DataFrame | None = None, tanggal: str | None = None) -> pd.DataFrame:
    """Tambah 'KPI Status @TDD f' untuk tiap faktor + 'SE HB TDD-sensitive' = 'ya' bila status berubah.
    Faktor TDD masih perkiraan: kolom ini menunjukkan site mana yang vonisnya bergantung pada perkiraan itu.
    avail/tanggal: data Avail stable yang sama dengan run utama (aturan aktif), supaya hanya faktor TDD yang berbeda."""
    from core import workable_daily as WD
    amb = WD.load_ambang(ambang_path or WD.AMBANG_CSV)
    kol = "Status KPI" if "Status KPI" in hasil.columns else "Status"
    out = hasil.copy()
    # F9-1: site HOLD karena cell down → bandingkan dengan status sebelum override (penilaian KPI yang sama dengan @TDD)
    asli = hasil.attrs.get("status_asli", {})
    dasar = pd.Series([asli.get(s, v) for s, v in zip(out["Site"], out[kol])], index=out.index)
    alt = []
    for f in faktor:
        pbf = per_band(df, f, log=lambda *_: None)
        if ("Avail", "*") in amb and tanggal:
            pbf = WD.tambah_avail(pbf, avail, tanggal)
        st = WD.nilai_site(pbf, amb).set_index("Site")["Status"]
        c = f"KPI Status @TDD {f:.2f}"
        out[c] = out["Site"].map(st).fillna(dasar)
        alt.append(c)
    beda = (out[alt].ne(dasar, axis=0)).any(axis=1)
    out["SE HB TDD-sensitive"] = beda.map({True: "ya", False: None})
    return out


def rentang_csv(df_h1: pd.DataFrame, semua: pd.DataFrame | None = None) -> tuple[str, str, list[str]]:
    """[F9-3] Rentang tanggal di CSV yang dipakai (berkas yang menyumbang baris H-1) → (awal, akhir, ['berkas: a s/d b', …])."""
    semua = semua if semua is not None and len(semua) else df_h1
    rows = []
    awal, akhir = None, None
    for b in sorted(df_h1["berkas"].unique()):
        d = pd.to_datetime(semua.loc[semua["berkas"] == b, "date"])
        if d.empty:
            continue
        a_, z_ = d.min().strftime("%Y-%m-%d"), d.max().strftime("%Y-%m-%d")
        rows.append(f"{b}: {a_}" + ("" if a_ == z_ else f" s/d {z_}") + f" ({d.dt.normalize().nunique()} hari)")
        awal, akhir = min(awal or a_, a_), max(akhir or z_, z_)
    return awal or "", akhir or "", rows


def ringkas(df: pd.DataFrame, pb: pd.DataFrame, tanggal: str, tdd_faktor: float,
            semua: pd.DataFrame | None = None) -> list[tuple[str, str]]:
    """Baris sheet 'Source' xlsx: asal data dan rumus (dibaca orang yang memeriksa angka). semua = semua baris CSV (semua
    tanggal) → rentang tanggal di CSV ditulis terpisah dari tanggal yang dinilai (F9-3)."""
    from core import workable_daily as _WD
    awal, akhir, per_berkas = rentang_csv(df, semua)
    lain = df[df["site"].notna() & df["band"].isna()]
    l7 = df[df["site"].notna() & (df["band"] == "700")]
    tidak = []
    if len(lain):
        tidak.append(f"{lain['cell'].nunique()} cell kode band {', '.join(sorted(lain['kode_band'].fillna('?').unique()))}: "
                     + ", ".join(sorted(lain["site"].unique())))
    if len(l7) and not _WD.L700_LB:
        tidak.append(f"{l7['cell'].nunique()} cell L700 (Band 28, kode 07; menunggu keputusan PIC): "
                     + ", ".join(sorted(l7["site"].unique())))
    return [
        ("Source", f"PRS 4G_Workable_Daily (Day) · rentang CSV {awal}" + ("" if awal == akhir else f" s/d {akhir}")
                   + f" · dinilai H-1 = {tanggal} · {df['cell'].nunique()} cell, {df['site'].nunique()} site"),
        ("Data CSV", "; ".join(per_berkas) or "-"),
        ("CQI", "Σ(i·CQI.DL.i)/ΣCQI.DL.i — setara 4G_Cell_CQI PMOWS (uji kesetaraan G4.21)"),
        ("Rank2 %", "RI.Rank2/Σ RI.Rank1..4 ×100 — identik dengan PMOWS (gate G0.7)"),
        ("QPSK %", "DL.SCH.QPSK.TB/Σ TB (QPSK+16QAM+64QAM+256QAM) ×100 — identik dengan PMOWS (gate G0.7)"),
        ("SE", "L.Thrp.bits.DL / (PRB.DL.Used.Avg × 180 kHz × 86400 s) — struktur sama dengan SE V2 PMOWS"),
        ("SE TDD (L2300)", f"Den × faktor {tdd_faktor:g} (porsi subframe DL) — PERKIRAAN sampai uji kesetaraan G4.21; "
                           "kolom 'SE HB TDD-sensitive' = status berubah bila faktor 0,60/0,75"),
        ("Band", "dari nama cell XX4G<kode>: 09=L900, 85=L850, 18=L1800, 21=L2100, 23=L2300 — "
                 + ("dinilai per band satuan (PIC 13 Okt)" if _WD.PER_BAND else "dinilai per kelompok LB/MB/HB (aturan lama)")),
        ("Not evaluated", "; ".join(tidak) or "-"),
        ("XL/SF", "PRS tidak memisahkan operator: semua cell Huawei dinilai satu baris per site (Tech = XL)"),
    ]
