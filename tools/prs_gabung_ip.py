#!/usr/bin/env python3
"""
prs_gabung_ip.py — gabungkan hasil export PRS dari beberapa server (IP69, IP197, …)
menjadi satu berkas, per sub-report.

Kenapa: satu request RNO bisa berisi site di dua server (Jabo inti di IP197, luar
Jabo di IP69). Template yang sama dijalankan di tiap IP, lalu hasilnya digabung di sini.

Masukan yang diterima (boleh campur):
  * .zip langsung dari PRS (PRS selalu membungkus hasil export dengan zip). Isinya dibaca di
    memori, tidak perlu diekstrak dulu
  * .xlsx hasil export PRS — tiap sheet = satu sub-report
    (mis. "4G_CQI_SE_THP_Rank2_QPSK" dan "RSSI")
  * .csv hasil export PRS — PRS memecah per sub-report: <report>_Query_Result_<waktu>(<sub-report>).csv;
    nama sub-report diambil dari tanda kurung di akhir nama berkas. Preamble (nama report,
    Save Time, User Name) dan footer "Total N Records" dibuang otomatis

Keluaran: CSV utuh per sub-report (<awalan>_<sub-report>.csv, tidak dipecah) + <awalan>_Ringkasan.csv
(baris per IP, site, cell, rentang waktu, baris ganda yang dibuang, kolom yang beda).
Opsional --site: hanya site tertentu.

Pemakaian:
    python prs_gabung_ip.py hasil_IP69.xlsx hasil_IP197.xlsx
    python prs_gabung_ip.py folder_export/ -o Gabungan_KWG          → Gabungan_KWG_<sub-report>.csv
    python prs_gabung_ip.py a.xlsx b.xlsx --ip a.xlsx=69 --ip b.xlsx=197

IP dikenali dari (urutan): --ip, nama berkas/zip (IP69 / _197), nama report di preamble.
Bila template tidak membawa IP di namanya (mis. 5G_TA_ZMG), berikan whole-network export:
    python prs_gabung_ip.py *.zip --wholenet LTE_Cell_WholeNetwork_69.csv NR_Cell_WholeNetwork_197.csv ...
maka IP ditentukan per baris dari Tower ID (site ada di berkas _69 atau _197).

Butuh: pandas (openpyxl hanya bila masukan berupa .xlsx).
"""
from __future__ import annotations

import argparse
import csv
import io
import logging
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

log = logging.getLogger("gabung")
TAG = re.compile(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})")
IP_RE = re.compile(r"(?:IP[_-]?|_)(69|197)(?=\D|$)", re.I)
TIME_COLS = ("Time", "Start Time", "Date")
NE_COLS = ("eNodeB Name", "gNodeB Name", "NE Name", "LTE_NAME")
CELL_COLS = ("Cell Name", "CellName")
LCID_COLS = ("LocalCell Id", "Local Cell ID", "LocalCellId", "NR Cell ID", "Cell ID")
JUNK = {"/0", "NIL", "N/A", "NA", "-", "", "#DIV/0!", "NULL"}


# ── membaca ─────────────────────────────────────────────────────────────────
def _header_row(rows: list[list]) -> int | None:
    """Baris kepala = baris pertama yang memuat kolom waktu dan kolom NE/cell."""
    for i, r in enumerate(rows[:40]):
        vals = {str(x).strip() for x in r if x is not None}
        if vals & set(TIME_COLS) and vals & set(NE_COLS + CELL_COLS):
            return i
    return None


def _report_name(preamble: list[list]) -> str:
    for r in preamble:
        for x in r:
            s = str(x or "").strip()
            if s and ":" not in s and not s.lower().startswith(("save time", "user name")):
                return s
    return ""


def _frame(rows: list[list], src: str) -> tuple[pd.DataFrame, str]:
    h = _header_row(rows)
    if h is None:
        raise ValueError(f"{src}: tidak ada baris kepala (Time + eNodeB/Cell Name)")
    cols = [str(x).strip() if x is not None else f"kol{i}" for i, x in enumerate(rows[h])]
    body = []
    for r in rows[h + 1:]:
        first = str(r[0] if r else "").strip()
        if not first or first.lower().startswith("total"):
            continue
        body.append(list(r) + [None] * (len(cols) - len(r)))
    df = pd.DataFrame([b[:len(cols)] for b in body], columns=cols)
    return df, _report_name(rows[:h])


SUB_RE = re.compile(r"\(([^()]+)\)\s*$")


def _read_csv_text(text: str, name: str) -> tuple[str, pd.DataFrame, str]:
    rows = list(csv.reader(io.StringIO(text)))
    df, rep = _frame(rows, name)
    stem = Path(name).stem
    m = SUB_RE.search(stem)                        # ..._Query_Result_<ts>(<sub-report>).csv
    sub = m.group(1).strip() if m else _guess_subreport(df, stem)
    return sub, df, rep


def _read_xlsx_bytes(data: bytes, name: str) -> list[tuple[str, pd.DataFrame, str]]:
    from openpyxl import load_workbook
    out = []
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if _header_row(rows) is None:
            log.info("  %s › %s: bukan tabel data (dilewati)", name, ws.title)
            continue
        df, rep = _frame(rows, f"{name} › {ws.title}")
        out.append((ws.title, df, rep))
    wb.close()
    return out


def read_any(path: Path) -> list[tuple[str, pd.DataFrame, str, str]]:
    """Kembalikan [(nama_subreport, frame, nama_report, nama_berkas_asal)]."""
    suf = path.suffix.lower()
    if suf == ".zip":
        import zipfile
        out = []
        with zipfile.ZipFile(path) as z:
            for m in z.namelist():
                ms = m.lower()
                if ms.endswith(".csv"):
                    sub, df, rep = _read_csv_text(z.read(m).decode("utf-8-sig", errors="replace"), m)
                    out.append((sub, df, rep, f"{path.name}/{Path(m).name}"))
                elif ms.endswith((".xlsx", ".xlsm")):
                    out += [(a, b, c, f"{path.name}/{Path(m).name}") for a, b, c in _read_xlsx_bytes(z.read(m), m)]
        if not out:
            raise ValueError(f"{path.name}: zip tidak berisi .csv/.xlsx")
        return out
    if suf in (".xlsx", ".xlsm"):
        return [(a, b, c, path.name) for a, b, c in _read_xlsx_bytes(path.read_bytes(), path.name)]
    if suf == ".csv":
        sub, df, rep = _read_csv_text(path.read_text(encoding="utf-8-sig", errors="replace"), path.name)
        return [(sub, df, rep, path.name)]
    raise ValueError(f"{path.name}: format {path.suffix} tidak didukung")


def load_wholenet(paths) -> dict[str, str]:
    """Tower ID → IP dari whole-network export (LTE/NR_Cell_WholeNetwork_<ip>.csv)."""
    m = {}
    for p in map(Path, paths or []):
        ip = IP_RE.search(p.name)
        if not ip:
            log.warning("%s: IP tidak terbaca dari nama berkas whole-network", p.name)
            continue
        text = p.read_text(encoding="utf-8-sig", errors="replace")
        for t in set(TAG.findall(text)):
            if t in m and m[t] != ip.group(1):
                log.warning("Tower %s ada di whole-network IP%s dan IP%s", t, m[t], ip.group(1))
            m.setdefault(t, ip.group(1))
        log.info("whole-network %s: %d tower → IP%s", p.name, len(set(TAG.findall(text))), ip.group(1))
    return m


def _guess_subreport(df: pd.DataFrame, stem: str) -> str:
    """CSV tidak membawa nama sheet: tebak dari kolom (RSSI punya L.UL.Interference.*)."""
    if any(c.startswith("L.UL.Interference") for c in df.columns):
        return "RSSI"
    if any(c.startswith(("L.ChMeas.CQI", "L.ChMeas.RI", "L.Traffic.DL.SCH")) for c in df.columns):
        return "4G_CQI_SE_THP_Rank2_QPSK"
    return re.sub(r"[_-]?IP[_-]?(69|197)", "", stem)


def detect_ip(path: Path, report: str, override: dict) -> str:
    if path.name in override:
        return override[path.name]
    for s in (path.name, report):
        m = IP_RE.search(s or "")
        if m:
            return m.group(1)
    return "?"


# ── menggabung ──────────────────────────────────────────────────────────────
def _pick(cols, cands):
    return next((c for c in cands if c in cols), None)


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    tcol = _pick(df.columns, TIME_COLS)
    if tcol:
        df[tcol] = pd.to_datetime(df[tcol], errors="coerce")
    ids = {tcol, _pick(df.columns, NE_COLS), _pick(df.columns, CELL_COLS), _pick(df.columns, LCID_COLS),
           "Cell FDD TDD Indication", "eNodeB Function Name", "gNodeB Function Name", "Integrity"}
    for c in df.columns:
        if c in ids or c in ("_ip", "_file"):
            continue
        s = df[c].astype(str).str.strip()
        if s.isin(JUNK | {"None", "nan"}).all():
            df[c] = pd.NA
            continue
        num = pd.to_numeric(s.where(~s.isin(JUNK | {"None", "nan"})), errors="coerce")
        if num.notna().sum() >= max(1, int(0.5 * s.ne("").sum())):   # kolom angka
            df[c] = num
    return df


LTE_TA_W = [156, 234, 546, 1014, 1950, 3510, 6630, 14430, 30030, 53430, 76830]


def cek_ta_5g(df: pd.DataFrame, asal: str) -> None:
    """Peringatan bila 'Average_TA (m)' 5G ternyata dihitung dengan bobot bucket LTE (156…76830,
    Index0–10) — terbukti di 5G_TA_ZMG: nilainya ±2,5× lebih besar dari definisi NR."""
    idx = [f"N.RA.TA.UE.Index{i}" for i in range(11)]
    if "Average_TA (m)" not in df or not all(c in df for c in idx):
        return
    x = df[idx].apply(pd.to_numeric, errors="coerce")
    den = x.sum(axis=1)
    lte = (x * LTE_TA_W).sum(axis=1) / den.where(den > 0)
    ta = pd.to_numeric(df["Average_TA (m)"], errors="coerce")
    m = ta.notna() & lte.notna()
    if m.sum() and ((lte[m] - ta[m]).abs() < 0.01).mean() > 0.9:
        log.warning("%s: 'Average_TA (m)' memakai bobot TA LTE (156…76830, Index0–10) untuk counter NR "
                    "— nilai ±2,5× terlalu besar; jangan dipakai sebagai TA 5G", asal)


def merge(parts: list[tuple[str, pd.DataFrame]]) -> tuple[pd.DataFrame, dict]:
    """parts: [(ip, frame)] untuk satu sub-report."""
    cols_by_ip = {ip: list(f.columns) for ip, f in parts}
    allcols = list(dict.fromkeys(c for _, f in parts for c in f.columns))
    beda = {ip: sorted(set(allcols) - set(c)) for ip, c in cols_by_ip.items() if set(allcols) - set(c)}
    df = pd.concat([f for _, f in parts], ignore_index=True, sort=False)[allcols]
    tcol, ne, cell, lcid = (_pick(df.columns, x) for x in (TIME_COLS, NE_COLS, CELL_COLS, LCID_COLS))
    key = [k for k in (tcol, ne, cell or lcid) if k]
    n0 = len(df)
    dua_ip = []
    if key:
        # Baris yang sama muncul di dua IP → simpan dari IP "rumah" site itu (IP dengan baris terbanyak
        # untuk site tsb.), lalu yang kolomnya lebih terisi. Site lintas-IP dilaporkan.
        tw = df[ne].astype(str).str.extract(TAG)[0] if ne else pd.Series(index=df.index, dtype=str)
        cnt = df.assign(_tw=tw).groupby(["_tw", "_ip"]).size()
        rumah = cnt.reset_index().sort_values(0, ascending=False).drop_duplicates("_tw").set_index("_tw")["_ip"]
        multi = cnt.reset_index().groupby("_tw")["_ip"].nunique()
        dua_ip = sorted(multi[multi > 1].index)
        df["_rumah"] = (df["_ip"] == tw.map(rumah)).astype(int)
        df["_isi"] = df.notna().sum(axis=1)
        df = df.sort_values(["_rumah", "_isi"], ascending=False).drop_duplicates(key, keep="first")
        df = df.drop(columns=["_rumah", "_isi"]).sort_values([k for k in key if k])
    info = {"baris_masuk": n0, "baris_keluar": len(df), "ganda_dibuang": n0 - len(df), "kolom_beda": beda,
            "kunci": " + ".join(key), "site_dua_ip": dua_ip}
    if ne and ne in df:
        df.insert(df.columns.get_loc(ne) + 1, "Tower ID", df[ne].astype(str).str.extract(TAG)[0])
    return df.reset_index(drop=True), info


def saring_site(hasil: dict, tokens) -> tuple[dict, list[str]]:
    """Ambil hanya site yang diminta. Token: Tower ID lengkap (JAW-JB-CBI-0545) atau potongannya
    (CBI-0545) — dicocokkan ke kolom Tower ID, lalu ke nama NE bila Tower ID kosong."""
    toks = [t.strip().upper() for t in tokens if t and t.strip()]
    if not toks:
        return hasil, []
    out, ketemu = {}, set()
    for sub, df in hasil.items():
        tw = df["Tower ID"].astype(str).str.upper() if "Tower ID" in df else pd.Series("", index=df.index)
        ne = df[_pick(df.columns, NE_COLS)].astype(str).str.upper() if _pick(df.columns, NE_COLS) else tw
        m = pd.Series(False, index=df.index)
        for t in toks:
            hit = tw.eq(t) | tw.str.endswith(t, na=False) | ne.str.contains(t, regex=False, na=False)
            if hit.any():
                ketemu.add(t)
            m |= hit
        out[sub] = df[m].reset_index(drop=True)
        log.info("FILTER %-28s %s → %s baris (%d site)", sub[:28], f"{len(df):,}", f"{int(m.sum()):,}",
                 out[sub]["Tower ID"].nunique() if "Tower ID" in out[sub] else 0)
    hilang = [t for t in toks if t not in ketemu]
    if hilang:
        log.warning("site tidak ditemukan di data: %s", ", ".join(hilang))
    return out, hilang


def kumpulkan(masukan) -> list[Path]:
    files = []
    for m in masukan:
        p = Path(m)
        files += sorted(x for x in p.iterdir() if x.suffix.lower() in (".xlsx", ".csv", ".zip")) if p.is_dir() else [p]
    return files


EXCEL_MAX = 1_048_575          # baris data per sheet (1.048.576 dikurangi baris kepala)


def _sheet(name: str) -> str:
    return re.sub(r"[\[\]:*?/\\]", "_", name)[:31]


def _siap_tulis(df: pd.DataFrame) -> pd.DataFrame:
    """Buang kolom internal, kembalikan waktu ke format PRS (tanpa detik; tanpa jam bila harian)."""
    df = df.drop(columns=[c for c in ("_ip", "_file") if c in df.columns])
    tcol = _pick(df.columns, TIME_COLS)
    if tcol and pd.api.types.is_datetime64_any_dtype(df[tcol]):
        t = df[tcol]
        harian = bool((t.dropna().dt.hour.eq(0) & t.dropna().dt.minute.eq(0)).all())
        df = df.copy()
        df[tcol] = t.dt.strftime("%Y-%m-%d" if harian else "%Y-%m-%d %H:%M")
    return df


def tulis(hasil: dict, ringkas: pd.DataFrame, out: Path) -> Path:
    """CSV saja: satu berkas utuh per sub-report (tanpa dipecah) + Ringkasan.
    Ditulis ke berkas sementara dulu; berkas setengah jadi tidak pernah tertinggal bila gagal."""
    base = Path(out).with_suffix("")
    base.parent.mkdir(parents=True, exist_ok=True)
    first = None
    for sub, df in hasil.items():
        df = _siap_tulis(df)
        p = Path(f"{base}_{_sheet(sub)}.csv")
        tmp = p.with_suffix(".tmp")
        try:
            df.to_csv(tmp, index=False, encoding="utf-8-sig")
            tmp.replace(p)
        except Exception:
            tmp.unlink(missing_ok=True)
            raise
        first = first or p
        log.info("OUTPUT %s (%s baris)", p.name, f"{len(df):,}")
        if len(df) > EXCEL_MAX:
            log.info("  catatan: %s baris > batas tampilan Excel (1.048.576) — berkas tetap utuh; Excel hanya "
                     "menampilkan sebagian, gunakan filter site di tool bila perlu dibuka di Excel", f"{len(df):,}")
    ringkas.to_csv(f"{base}_Ringkasan.csv", index=False, encoding="utf-8-sig")
    log.info("OUTPUT %s_Ringkasan.csv", base.name)
    return first or base


def run(files, out=None, override=None, wholenet=None, site_filter=None) -> tuple[Path | None, pd.DataFrame]:
    """Inti penggabungan (dipakai CLI dan GUI). Kembalikan (berkas_keluaran, ringkasan)."""
    override = dict(override or {})
    files = [Path(f) for f in files]
    out_path = Path(out).resolve() if out else None
    files = [f for f in files if f.resolve() != out_path and not f.name.startswith("PRS_Gabungan_")
             and not f.name.endswith("_Ringkasan.csv")]
    tower_ip = load_wholenet(wholenet)
    if not files:
        log.error("tidak ada berkas .xlsx/.csv/.zip")
        return None, pd.DataFrame()
    per_sub: dict[str, list[tuple[str, pd.DataFrame]]] = {}
    ringkas = []
    for f in files:
        try:
            subs = read_any(f)
        except Exception as e:  # noqa: BLE001
            log.error("%s: %s", f.name, e)
            continue
        for sub, df, rep, asal in subs:
            if "Source_IP" in df.columns or "Tower ID" in df.columns:   # hasil gabungan sebelumnya
                log.info("  %s › %s: sudah hasil gabungan (ada kolom Tower ID) — dilewati", asal, sub)
                continue
            ip = detect_ip(f, rep, override)
            df = _clean(df)
            cek_ta_5g(df, asal)
            ne0 = _pick(df.columns, NE_COLS)
            if tower_ip and ne0:
                per = df[ne0].astype(str).str.extract(TAG)[0].map(tower_ip)
                src_ip = ("IP" + per).fillna(f"IP{ip}")
                if ip == "?" and per.notna().any():
                    ip = "/".join(sorted(per.dropna().unique()))
                if per.isna().any():
                    log.warning("%s: %d baris site tidak ada di whole-network", asal, int(per.isna().sum()))
            else:
                src_ip = f"IP{ip}"
            if ip == "?":
                log.warning("%s: IP tidak terbaca (nama report '%s') — pakai --ip %s=69|197 atau --wholenet",
                            asal, rep, f.name)
            # asal IP/berkas hanya dipakai di dalam (pemilihan baris ganda) dan di sheet Ringkasan;
            # tidak ditulis per baris — dulu menambah ±80 MB pada 1,5 juta baris
            df["_ip"] = src_ip
            df["_file"] = asal
            ne = _pick(df.columns, NE_COLS)
            tcol = _pick(df.columns, TIME_COLS)
            sites = df[ne].astype(str).str.extract(TAG)[0].nunique() if ne else 0
            cells = df[_pick(df.columns, CELL_COLS) or _pick(df.columns, LCID_COLS)].nunique() if (
                _pick(df.columns, CELL_COLS) or _pick(df.columns, LCID_COLS)) else 0
            t0, t1 = (df[tcol].min(), df[tcol].max()) if tcol else (None, None)
            log.info("%-45s %-28s IP%-4s %6d baris · %3d site · %4d cell · %s → %s", asal[-45:], sub[:28], ip,
                     len(df), sites, cells, t0, t1)
            ringkas.append({"Sub-report": sub, "Berkas": asal, "IP": f"IP{ip}", "Report": rep, "Baris": len(df),
                            "Site": sites, "Cell": cells, "Mulai": t0, "Selesai": t1})
            per_sub.setdefault(sub, []).append((ip, df))

    if not per_sub:
        log.error("tidak ada data yang terbaca")
        return None, pd.DataFrame(ringkas)
    out = Path(out or f"PRS_Gabungan_{datetime.now():%Y%m%d_%H%M}")
    hasil = {}
    for sub, parts in per_sub.items():
        ips = sorted({ip for ip, _ in parts})
        df, info = merge(parts)
        hasil[sub] = df
        log.info("GABUNG %-28s %s → %d baris (masuk %d, ganda dibuang %d) · kunci %s", sub[:28], "+".join(f"IP{i}" for i in ips),
                 info["baris_keluar"], info["baris_masuk"], info["ganda_dibuang"], info["kunci"])
        if info["site_dua_ip"]:
            log.warning("  %s: site muncul di lebih dari satu IP (dipakai baris dari IP rumahnya): %s", sub,
                        ", ".join(info["site_dua_ip"][:10]))
        for ip, miss in info["kolom_beda"].items():
            log.warning("  %s: kolom IP%s tidak memuat %s — dibiarkan kosong", sub, ip, miss[:6])
        ringkas.append({"Sub-report": sub, "Berkas": "(gabungan)", "IP": "+".join(f"IP{i}" for i in ips),
                        "Baris": info["baris_keluar"], "Ganda dibuang": info["ganda_dibuang"],
                        "Kolom beda": "; ".join(f"IP{k}: {', '.join(v)}" for k, v in info["kolom_beda"].items()),
                        "Site di >1 IP": ", ".join(info["site_dua_ip"])})
    if site_filter:
        hasil, hilang = saring_site(hasil, site_filter)
        ringkas.append({"Sub-report": "(filter site)", "Berkas": f"{len(list(site_filter))} site diminta",
                        "Baris": sum(len(d) for d in hasil.values()), "Kolom beda": "",
                        "Site di >1 IP": ("tidak ditemukan: " + ", ".join(hilang)) if hilang else ""})
    out = tulis(hasil, pd.DataFrame(ringkas), out)
    return out, pd.DataFrame(ringkas)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("masukan", nargs="+", help="berkas .xlsx/.csv/.zip atau folder berisi export PRS")
    ap.add_argument("-o", "--out", help="awalan berkas keluaran (default: PRS_Gabungan_<waktu>) → <awalan>_<sub-report>.csv")
    ap.add_argument("--ip", action="append", default=[], metavar="BERKAS=IP",
                    help="paksa IP untuk berkas/zip tertentu, mis. --ip export1.zip=197")
    ap.add_argument("--wholenet", nargs="*", default=[],
                    help="LTE/NR_Cell_WholeNetwork_<ip>.csv: IP ditentukan per baris dari Tower ID")
    ap.add_argument("--site", nargs="*", default=[], help="hanya site ini (Tower ID atau potongannya, mis. CBI-0545)")
    ap.add_argument("--site-file", help="berkas teks: satu Tower ID per baris")
    a = ap.parse_args(argv)
    for st in (sys.stdout, sys.stderr):          # konsol Windows (cp1252) tidak boleh mematikan log
        try:
            st.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S")
    sites = list(a.site)
    if a.site_file:
        sites += [l.strip() for l in Path(a.site_file).read_text(encoding="utf-8-sig").splitlines() if l.strip()]
    out, _ = run(kumpulkan(a.masukan), a.out, dict(x.split("=", 1) for x in a.ip), a.wholenet, sites)
    return 0 if out else 1


if __name__ == "__main__":
    sys.exit(main())
