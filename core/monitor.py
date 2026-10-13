"""
core/monitor.py — Monitor: cek KPI terhadap target RESMI, dengan jejak asal dan versi.

Target diambil dari workbook yang sedang dipakai (keputusan 2 Okt 2026):
    targets_ssv5g(xlsb)   -> Fix Target sheet 'Summary Tower' (5G SSH)
    targets_ssv4g(xlsb)   -> sheet 'Refs' (4G/2G, per band Low/Mid/High/L700)
    hygiene_rows(xlsx)    -> 'Summary Hygene' + detail ASM untuk cek silang

Skoring (autozero, full score) TIDAK direplikasi; Monitor hanya menghitung
nilai Σ Num / Σ Den yang sama dengan workbook dan menandai lulus/tidak.

Status sebuah cek:
    LULUS / GAGAL / DATA_TIDAK_LENGKAP / INFO
DATA_TIDAK_LENGKAP dipakai bila masukan kosong atau tidak bermakna (jendela
tanpa baris, Den = 0, ISD = 0) — tidak pernah disamakan dengan GAGAL.
"""
from __future__ import annotations

import hashlib
import json
import re
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd

LULUS, GAGAL, KURANG, INFO = "LULUS", "GAGAL", "DATA_TIDAK_LENGKAP", "INFO"
LOWER_IS_BETTER = re.compile(r"drop|rssi|latenc|loss|lantency|vswr|asm", re.I)


@dataclass
class Target:
    kpi: str
    nilai: float | None          # None = maintain/improve atau TBD
    arah: str                    # ">=", "<=", "maintain"
    grain: str = ""              # BH / WD / OPH / DAY
    band: str = ""               # "" = semua
    sumber: str = ""             # berkas + sheet
    versi: str = ""              # hash isi berkas sumber


@dataclass
class Hasil:
    objek: str
    kpi: str
    nilai: float | None
    target: Target
    status: str
    alasan: str = ""


@dataclass
class Insight:
    nama: str
    versi: int
    dibuat: str
    asal: dict                    # batch/berkas, definisi, target versi, masker
    hasil: list[Hasil] = field(default_factory=list)

    def ringkas(self) -> dict:
        s = pd.Series([h.status for h in self.hasil]).value_counts().to_dict()
        return {"versi": self.versi, **s}


def _hash(path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()[:10]


def _arah(kpi: str, raw: str = "") -> str:
    if "maintain" in raw.lower() and not re.search(r"\d", raw):
        return "maintain"
    return "<=" if LOWER_IS_BETTER.search(kpi) else ">="


def _cmp(v, t: Target) -> str:
    if v is None or pd.isna(v):
        return KURANG
    if t.arah == "maintain" or t.nilai is None:
        return INFO
    return LULUS if (v >= t.nilai if t.arah == ">=" else v <= t.nilai) else GAGAL


# ── target resmi ────────────────────────────────────────────────────────────
def targets_ssv5g(path) -> list[Target]:
    """Fix Target dari 'Summary Tower' SSV 5G: baris (grain, KPI, fix target)."""
    from python_calamine import CalamineWorkbook
    rows = CalamineWorkbook.from_path(str(path)).get_sheet_by_name("Summary Tower").to_python(nrows=40)
    ver, src = _hash(path), f"{Path(path).name} › Summary Tower"
    out = []
    for r in rows:
        if len(r) > 2 and str(r[0]).strip() in ("WD", "BH", "OPH") and isinstance(r[2], (int, float)):
            kpi = str(r[1]).strip()
            arah = "maintain" if "volume" in kpi.lower() else _arah(kpi)
            out.append(Target(kpi, float(r[2]), arah, str(r[0]).strip(), "", src, ver))
    return out


def targets_ssv4g(path) -> list[Target]:
    """Refs SSV 4G: satu Target per KPI per band (Low/Mid/High/L700)."""
    from python_calamine import CalamineWorkbook
    rows = CalamineWorkbook.from_path(str(path)).get_sheet_by_name("Refs").to_python()
    ver, src = _hash(path), f"{Path(path).name} › Refs"
    bands = ["LowBand", "MidBand", "HighBand", "L700"]
    out = []
    for r in rows[1:]:
        if len(r) < 10 or str(r[0]).strip() not in ("4G", "2G"):
            continue
        kpi = str(r[5]).strip()
        for b, v in zip(bands, r[6:10]):
            if isinstance(v, (int, float)):
                arah = "maintain" if v == 0 and str(r[1]).strip().lower().startswith("traffic") else _arah(kpi)
                out.append(Target(kpi, float(v) if arah != "maintain" else None, arah, "", b, src, ver))
            else:
                out.append(Target(kpi, None, "maintain" if not str(v).strip() else "info", "", b, src, ver))
    return out


# ── evaluasi 5G SSH dari sheet raw SSV 5G ───────────────────────────────────
KPI5G = {  # nama KPI di Summary Tower -> (sheet raw, num, den, faktor)
    "User Downlink Average Throughput": ("BH", "5G_User Downlink Average Throughput_Num",
                                         "5G_User Downlink Average Throughput_Denom", 1),
    "User Uplink Average Throughput": ("BH", "5G_User Uplink Average Throughput_Num",
                                       "5G_User Uplink Average Throughput_Denom", 1),
    "SgNB Drop Rate": ("BH", "5G_SgNB Drop Rate gNB_Numerator", "5G_SgNB Drop Rate gNB_Denom", 100),
    "SgNB Add Success Rate": ("BH", "5G_SgNB Add Success Rate_Num", "5G_SgNB Add Success Rate_Denom", 100),
    "DL Spectrum efficiency": ("WD", "5G_DL Spectrum Effectiveness_Num", "5G_DL Spectrum Effectiveness_Denom", 1),
    "UL RSSI": ("OPH", "5G_UL RSSI_NUM_MPI", "5G_UL RSSI_DENOM_MPI", 1),
    "DL+UL Volume (GB)": ("WD", "5G_Payload_MPI", None, 1),
    # PSSector = Mob PSCell Change (= Intra + Inter SgNB); identik dengan SSV 5G v12 (98,1379 CBI-8876)
    "PSSector Change Success Rate": ("BH", "5G_Mob PSCell Change Success Rate_Num",
                                     "5G_Mob PSCell Change Success Rate_Denom", 100),
    "CQI": ("BH", "5G_Average CQI Distribution_Num", "5G_Average CQI Distribution_Denom", 1),
}


def raw5g(path) -> dict[str, pd.DataFrame]:
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(str(path))
    out = {}
    for g in ("WD", "BH", "OPH"):
        r = wb.get_sheet_by_name(f"5G Raw ({g})").to_python()
        d = pd.DataFrame(r[1:], columns=[str(x) for x in r[0]])
        d = d[d["MOEntity"].astype(str).str.len() > 0].copy()
        d["Time"] = pd.to_datetime(d["Time"], errors="coerce")
        for c in d.columns[7:]:
            d[c] = pd.to_numeric(d[c], errors="coerce")
        out[g] = d
    return out


def eval_5g(raw: dict, targets: list[Target], tower: str, start, end, band: str = "n40") -> list[Hasil]:
    res = []
    for t in targets:
        spec = KPI5G.get(t.kpi)
        if not spec:
            res.append(Hasil(tower, t.kpi, None, t, INFO, "KPI belum dipetakan ke kolom raw"))
            continue
        g, num, den, k = spec
        d = raw[g]
        w = d[(d.Tower == tower) & (d.Band == band) & (d.Time >= pd.Timestamp(start)) & (d.Time <= pd.Timestamp(end))]
        if w.empty:
            res.append(Hasil(tower, t.kpi, None, t, KURANG, f"tidak ada baris {g} {band} {start}..{end}"))
            continue
        if den is None:
            v = float(w[num].sum())
        else:
            dsum = w[den].sum()
            v = float(w[num].sum() / dsum * k) if dsum else None
        st = _cmp(v, t)
        res.append(Hasil(tower, t.kpi, v, t, st, f"{g} {band} {len(w)} baris, Σ{num.split('_')[-1]}/Σ{(den or '').split('_')[-1]}"))
    return res


# ── hygiene: cek silang ringkasan vs detail ─────────────────────────────────
def hygiene_asm_check(path) -> pd.DataFrame:
    """Hitung ulang ASM per tower dari detail (selisih port terbesar) dan bandingkan
    dengan 'Summary Hygene'. Mengembalikan baris yang ringkasannya bertentangan."""
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(str(path))
    r = wb.get_sheet_by_name("2. ASM (BH)").to_python()
    a = pd.DataFrame(r[1:], columns=[str(x) for x in r[0]])
    pairs = [c for c in ("0-1", "1-2", "2-3") if c in a.columns]
    a["_max"] = a[pairs].apply(pd.to_numeric, errors="coerce").max(axis=1)
    worst = a.groupby("TOWER")["_max"].max()
    s = wb.get_sheet_by_name("Summary Hygene").to_python()
    tower = next((str(x[0]) for x in s if x and re.match(r"^[A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4}$", str(x[0]))), None)
    row = next((x for x in s if len(x) > 4 and "ASM" in str(x[1])), None)
    out = []
    if tower and row:
        dihitung = float(worst.get(tower, float("nan")))
        status_detail = LULUS if dihitung < 6 else GAGAL
        status_ringkas = LULUS if str(row[4]).strip().lower() == "pass" else GAGAL
        if status_detail != status_ringkas:
            out.append({"tower": tower, "kpi": "ASM (RSSI port imbalance)", "nilai_ringkasan": row[3],
                        "nilai_detail": dihitung, "status_ringkasan": status_ringkas,
                        "status_detail": status_detail, "target": "Δ < 6 dB"})
    return pd.DataFrame(out)


def ta_check(rows: pd.DataFrame, ta_col="90% TA MOCN (M)", isd_col="ISD (M)") -> pd.DataFrame:
    """TA terhadap ISD. ISD kosong atau 0 = DATA_TIDAK_LENGKAP, bukan overshoot."""
    d = rows.copy()
    ta = pd.to_numeric(d[ta_col], errors="coerce")
    isd = pd.to_numeric(d[isd_col], errors="coerce")
    d["status_monitor"] = [KURANG if (pd.isna(i) or i == 0 or pd.isna(t)) else (LULUS if t <= i else GAGAL)
                           for t, i in zip(ta, isd)]
    return d


# ── insight bervesi ─────────────────────────────────────────────────────────
def make_insight(nama: str, hasil: list[Hasil], asal: dict, store=None) -> Insight:
    """Simpan insight sebagai versi baru; versi lama tidak dihapus."""
    store = Path(store) if store else None
    versi = 1
    if store:
        store.mkdir(parents=True, exist_ok=True)
        versi = len(list(store.glob(f"{nama}_v*.json"))) + 1
    ins = Insight(nama, versi, datetime.now().isoformat(timespec="seconds"), asal, hasil)
    if store:
        (store / f"{nama}_v{versi}.json").write_text(
            json.dumps(asdict(ins), default=str, ensure_ascii=False, indent=1), encoding="utf-8")
    return ins


def compare(lama: Insight, baru: Insight) -> pd.DataFrame:
    """Temuan yang bertahan / berubah / baru / gugur, beserta sebab (perbedaan asal)."""
    key = lambda h: (h.objek, h.kpi)
    a, b = {key(h): h for h in lama.hasil}, {key(h): h for h in baru.hasil}
    sebab = "; ".join(f"{k}: {lama.asal.get(k)} → {baru.asal.get(k)}"
                      for k in sorted(set(lama.asal) | set(baru.asal)) if lama.asal.get(k) != baru.asal.get(k))
    rows = []
    for k in sorted(set(a) | set(b)):
        x, y = a.get(k), b.get(k)
        if x and y:
            kind = "bertahan" if x.status == y.status else "berubah"
        else:
            kind = "baru" if y else "gugur"
        rows.append({"objek": k[0], "kpi": k[1], "lama": x.status if x else None,
                     "baru": y.status if y else None, "jenis": kind, "sebab": sebab if kind != "bertahan" else ""})
    return pd.DataFrame(rows)


def stale(ins: Insight, asal_sekarang: dict) -> list[str]:
    """Kunci asal yang berubah sejak insight dibuat (batch, definisi, target, siteref)."""
    return [k for k, v in ins.asal.items() if asal_sekarang.get(k, v) != v]
