"""
core/ssh_tracker.py — SSH Tracker V2 (daftar progres SSH per site) → site remaining + tingkat kesulitan.

Bentuk berkas yang beredar (contoh remaining_SSH_8oct_update.xlsx) hanya berisi PIVOT; data mentah 4.506 site
tersimpan di pivot cache. Dibaca dari:
  1. sheet 'SSH Tracker V2' bila ada (berkas lengkap), selain itu
  2. pivotCacheRecords (berkas pivot saja).

remaining = MOCN 'Done' dan Milestone belum lulus/batal (bukan 1., 1A., 15., 22., N/A).
Pivot contoh menyembunyikan 9. dan 10. (dokumen ISDP/persiapan); di sini keduanya ikut dihitung.

Tingkat kesulitan hygiene dibaca dari kode Issue Subcategory (data/workable_hygiene_tier.csv, bisa diubah):
  Mudah  = dokumen/admin · Sedang = alarm/konfigurasi (remote) · Sulit = perlu ke site.
Tahap milestone dipakai sebagai pemecah seri: yang lebih dekat selesai didahulukan.
"""
from __future__ import annotations

import csv
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pandas as pd

from core.runtime import DataTidakAda, KontrakRusak

ROOT = Path(__file__).resolve().parent.parent
TIER_CSV = ROOT / "data" / "workable_hygiene_tier.csv"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
WAJIB = {"ID", "MOCN", "Milestone", "Issue Subcategory"}
SELESAI = ("1. ", "1A. ", "15. ", "22. ", "N/A")
TIER_ORDER = {"Mudah": 1, "Sedang": 2, "Sulit": 3}
#: tahap milestone: makin kecil makin dekat lulus
TAHAP = {"3": 1, "9": 2, "5": 3, "13": 4, "10": 5, "4": 6, "8": 7, "12": 8, "11": 9, "21": 10}


def is_ssh_tracker(path) -> str | None:
    """Alasan bila berkas ini SSH Tracker V2 (sheet atau pivot cache), selain itu None."""
    p = Path(path)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        return None
    try:
        with zipfile.ZipFile(p) as z:
            names = z.namelist()
            wb = z.read("xl/workbook.xml").decode("utf-8", "replace")
            if "SSH Tracker V2" in wb:
                return "sheet SSH Tracker V2"
            for n in names:
                if n.startswith("xl/pivotCache/pivotCacheDefinition"):
                    d = z.read(n).decode("utf-8", "replace")
                    if all(f'name="{k}"' in d for k in ("Milestone", "Issue Subcategory", "MOCN")):
                        return "pivot dari SSH Tracker V2 (Milestone + Issue Subcategory)"
    except (zipfile.BadZipFile, KeyError, OSError):
        return None
    return None


def _from_pivot(p: Path) -> tuple[pd.DataFrame, str]:
    with zipfile.ZipFile(p) as z:
        defs = sorted(n for n in z.namelist() if n.startswith("xl/pivotCache/pivotCacheDefinition"))
        for dn in defs:
            d = ET.fromstring(z.read(dn))
            fields, shared = [], []
            for cf in d.find("m:cacheFields", NS):
                fields.append(cf.get("name"))
                si = cf.find("m:sharedItems", NS)
                shared.append([None if it.tag.endswith("}m") else it.get("v") for it in (si if si is not None else [])])
            if not WAJIB <= set(fields):
                continue
            rn = dn.replace("pivotCacheDefinition", "pivotCacheRecords")
            rows = []
            for rec in ET.fromstring(z.read(rn)):
                row = []
                for i, v in enumerate(rec):
                    tag = v.tag.split("}")[1]
                    row.append(shared[i][int(v.get("v"))] if tag == "x" else None if tag == "m" else v.get("v"))
                rows.append(row)
            ref = d.get("refreshedDate")
            when = (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(ref))).strftime("%Y-%m-%d %H:%M") if ref else ""
            return pd.DataFrame(rows, columns=fields), when
    raise KontrakRusak(f"{p.name}: tidak ada pivot cache SSH Tracker V2 (kolom {sorted(WAJIB)})")


def read(path) -> tuple[pd.DataFrame, str]:
    """→ (data per site, keterangan snapshot)."""
    p = Path(path)
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(str(p))
    if "SSH Tracker V2" in wb.sheet_names:
        rows = wb.get_sheet_by_name("SSH Tracker V2").to_python()
        hi = next((i for i, r in enumerate(rows[:5]) if WAJIB <= {str(x).strip() for x in r}), None)
        if hi is None:
            raise KontrakRusak(f"{p.name}: sheet SSH Tracker V2 tanpa kolom {sorted(WAJIB)} di 5 baris pertama")
        df = pd.DataFrame(rows[hi + 1:], columns=[str(x).strip() for x in rows[hi]])
        when = "sheet SSH Tracker V2"
    else:
        df, when = _from_pivot(p)
        when = f"pivot cache, refresh {when}"
    df.columns = [str(c).strip() for c in df.columns]
    # 898 baris di SSH Tracker V2 tidak punya ID (mis. JAW-JB-BKS-1049 hanya punya NEWID) → ID diisi dari NEWID;
    # baris tanpa ID maupun NEWID dibuang.
    kosong = lambda c: df[c].isna() | df[c].astype(str).str.strip().isin(["", "nan", "None", "<NA>"])
    if "NEWID" in df:
        df.loc[kosong("ID") & ~kosong("NEWID"), "ID"] = df.loc[kosong("ID") & ~kosong("NEWID"), "NEWID"]
    df = df[~kosong("ID")].copy()
    df["ID"] = df["ID"].astype(str).str.strip()
    for c in ("Milestone", "Issue Subcategory", "Issue Category"):
        if c in df:
            df[c] = df[c].astype("string").str.replace("\xa0", " ").str.strip()
    return df.reset_index(drop=True), when


def remaining(df: pd.DataFrame) -> pd.DataFrame:
    ms = df["Milestone"].fillna("N/A").astype(str)
    r = df[(df["MOCN"].astype(str) == "Done") & ~ms.str.startswith(SELESAI)].copy()
    if r.empty:
        raise DataTidakAda("tidak ada site remaining (MOCN Done dan milestone belum lulus)")
    return r


def load_tiers(path: Path = TIER_CSV) -> list[tuple[str, str, str]]:
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [(r["kode"].strip(), r["tingkat"].strip(), r["catatan"]) for r in csv.DictReader(f)]


#: SSH Tracker format baru (13 Okt): 'Closed_<kode>_<detail>' = issue selesai → Admin/Doc (opsi, MENUNGGU KONFIRMASI)
CLOSED_ADMIN = True
_STATUS = re.compile(r"^\s*(Open|Closed)_(.*)$", re.I | re.S)


def urai_hygiene(teks) -> tuple[str | None, str, str]:
    """Kolom hygiene SSH Tracker → (status Open/Closed/None, inti '05.1. SA Alarm Issue', detail).
    Format lama: '05.1. SA Alarm Issue'. Format baru (12–13 Okt): 'Open_05.1. SA Alarm Issue_SA Alarm 12-Oct: …' /
    'Closed_00. Clear_Hygiene Clear' / 'Open_02.1. Low Band_0' (detail '0' = kosong)."""
    t = "" if teks is None or (not isinstance(teks, str) and pd.isna(teks)) else str(teks).strip()
    if t in ("<NA>", "nan", "None"):
        t = ""
    m = _STATUS.match(t)
    if not m:
        return None, t, ""
    inti, _, detail = m.group(2).partition("_")
    detail = detail.replace("_x000a_", " | ").replace("_x0009_", " ").strip()
    return m.group(1).capitalize(), inti.strip(), "" if detail in ("0", "-") else detail


def kolom_hygiene(df: pd.DataFrame) -> tuple[str, str]:
    """Kolom tracker yang dipakai untuk tingkat hygiene + format yang terdeteksi."""
    for c in ("Issue Subcategory", "Hygiene"):
        if c in df:
            s = df[c].dropna().astype(str)
            if s.str.match(r"^\s*(Open|Closed)_\d{2}", case=False).any():
                return c, "baru (Open_/Closed_<kode>_<detail>)"
            if s.str.match(r"^\s*\d{2}").any():
                return c, "lama (<kode>. <nama>)"
    return "Issue Subcategory", "tidak dikenali"


def tier_of(sub, tiers, closed_admin: bool | None = None) -> tuple[str, str]:
    """('Mudah'|'Sedang'|'Sulit', sumber). Kode terpanjang yang cocok menang (01.4 sebelum 01).
    Format baru 'Open_/Closed_…': awalan dibuang; Closed_ → Mudah bila opsi CLOSED_ADMIN (default ON)."""
    status, t, _ = urai_hygiene(sub)
    if status == "Closed" and (CLOSED_ADMIN if closed_admin is None else closed_admin):
        return "Mudah", f"Closed_ ({t or 'tanpa kode'}) → issue selesai = Admin/Doc (opsi)"
    if not t or t in ("<NA>", "nan"):
        return "Sedang", "Issue Subcategory kosong → Sedang"
    m = re.match(r"^(\d{2}(?:\.\d+)?)", t)
    code = m.group(1) if m else ""
    for k, tier, _ in tiers:                       # teks tanpa kode (mis. 'On Going Check') dicocokkan utuh
        if k.lower() == t.lower():
            return tier, f"teks '{k}'"
    best = None
    for k, tier, _ in tiers:
        if code == k or code.startswith(k + "."):
            if best is None or len(k) > len(best[0]):
                best = (k, tier)
    return (best[1], f"kode {best[0]}") if best else ("Sedang", f"kode '{code or t}' belum dipetakan → Sedang")


def tahap(ms) -> int:
    m = re.match(r"^(\d+)", "" if ms is None or pd.isna(ms) else str(ms))
    return TAHAP.get(m.group(1), 99) if m else 99


def site_final(df: pd.DataFrame, tracker: pd.DataFrame | None) -> pd.Series:
    """ID tracker SSH bisa ID lama SF (ZBGR_4229) → Site ID Final lewat Master Tracker; NEWID dipakai bila ada."""
    sid = df["NEWID"].where(df["NEWID"].notna() & df["NEWID"].astype(str).str.strip().ne(""), df["ID"]) \
        if "NEWID" in df else df["ID"]
    sid = sid.astype(str).str.strip()
    if tracker is not None:
        old = dict(zip(tracker["Site ID Old"].astype(str), tracker["Site ID Final"]))
        fin = set(tracker["Site ID Final"])
        sid = sid.map(lambda x: x if x in fin else old.get(x, x))
    return sid


def tracker_match(df: pd.DataFrame, snapshots: list[Path]) -> list[dict]:
    """Snapshot Master Tracker mana yang paling sesuai dengan isi SSH Tracker (MOCN status & tanggal MOCN)."""
    out = []
    a = df.drop_duplicates("ID").set_index("ID")
    d1 = pd.to_datetime(a["MOCN Date"], errors="coerce").dt.normalize() if "MOCN Date" in a else None
    for p in snapshots:
        t = pd.read_parquet(p, columns=["Site ID Final", "MOCN Status", "Actual MOCN Date"]).drop_duplicates("Site ID Final")
        t = t.set_index("Site ID Final")
        j = a.index.intersection(t.index)
        st = int((a.loc[j, "MOCN"].astype(str) != t.loc[j, "MOCN Status"].astype(str)).sum())
        dd = 0
        if d1 is not None:
            d2 = pd.to_datetime(t.loc[j, "Actual MOCN Date"], errors="coerce").dt.normalize()
            x, y = d1.loc[j], d2
            dd = int((~((x == y) | (x.isna() & y.isna()))).sum())
        out.append({"snapshot": p.stem.replace("tracker_", ""), "site": len(j), "beda_status": st, "beda_tanggal": dd})
    return sorted(out, key=lambda r: (r["beda_status"] + r["beda_tanggal"], -int(r["snapshot"].replace("-", "") or 0)))


def diff(lama: pd.DataFrame, baru: pd.DataFrame) -> dict:
    """Perubahan remaining SSH antar dua versi berkas: yang keluar (lulus/batal), yang masuk, dan milestone/issue
    yang berubah pada site yang masih remaining."""
    ra, rb = remaining(lama), remaining(baru)
    ai, bi = lama.drop_duplicates("ID").set_index("ID"), baru.drop_duplicates("ID").set_index("ID")
    f = lambda v: "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)
    sa, sb = set(ra["ID"]), set(rb["ID"])
    keluar = [(x, f(ai.at[x, "Milestone"]), f(bi.at[x, "Milestone"]) if x in bi.index else "(hilang)") for x in sorted(sa - sb)]
    masuk = [(x, f(ai.at[x, "Milestone"]) if x in ai.index else "(baru)", f(bi.at[x, "Milestone"])) for x in sorted(sb - sa)]
    tetap = sorted(sa & sb)
    ms = [(x, f(ai.at[x, "Milestone"]), f(bi.at[x, "Milestone"])) for x in tetap if f(ai.at[x, "Milestone"]) != f(bi.at[x, "Milestone"])]
    iss = [(x, f(ai.at[x, "Issue Subcategory"]), f(bi.at[x, "Issue Subcategory"])) for x in tetap
           if f(ai.at[x, "Issue Subcategory"]) != f(bi.at[x, "Issue Subcategory"])]
    return {"lama": len(ra), "baru": len(rb), "keluar": keluar, "masuk": masuk, "milestone": ms, "issue": iss}
