"""
core/inbox.py — satu pintu masuk: kenali jenis berkas dari ISI, bukan nama.

    det = detect(path)          -> Deteksi(jenis, sumber, tech, ip, alasan, ...)
    det.jenis in JENIS          # mis. "PMOWS_4G_SF", "PRS_QUERY", "MASTER_TRACKER"

Prinsip:
  * Nama berkas TIDAK dipakai untuk memutuskan (nama `*_4G_Hourly_SF.csv`
    pernah membuat data SF masuk partisi 4G_XL). Nama hanya dipakai untuk
    tanggal snapshot (RAN 5G, Master Tracker) dan IP whole-network.
  * Ciri bertabrakan atau tak dikenal -> galat Ambigu; app bertanya.
  * Alasan selalu ditulis supaya keputusan bisa diperiksa di log.
"""
from __future__ import annotations

import csv
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from core.runtime import Ambigu, DataTidakAda

JENIS = {
    "PMOWS_4G_XL": "tarikan PMOWS 4G XL", "PMOWS_4G_SF": "tarikan PMOWS 4G SF",
    "PMOWS_2G": "tarikan PMOWS 2G", "PMOWS_5G": "tarikan PMOWS 5G",
    "PRS_EXPORT": "ekspor PRS", "PRS_QUERY": "PRS Query Result",
    "WHOLENET": "whole-network export", "PRS_TEMPLATE": "template PRS (XML)",
    "PMOWS_MAPPING": "zip mapping PMOWS", "SITEREF_CACHE": "siteref cache JSON",
    "MASTER_TRACKER": "Master Tracker MOCN", "RAN_5G": "RAN 5G report",
    "RINJANI": "Rinjani sitelist", "W36": "Mapping Cell name to Sector (W36)",
    "SSV_4G": "SSV 4G KPI Simulation", "SSV_5G": "SSV 5G KPI Simulation",
    "HYGIENE": "Hygiene Report", "TA_SSH": "TA SSH", "MML": "hasil MML U2020",
    "PRS_CATALOG": "katalog counter PRS", "SSH_TRACKER": "SSH Tracker V2 (remaining SSH)",
    "PRS_RESULT": "hasil report PRS (Query Result per sheet)", "SUBMISSION_PLAN": "Submission Plan harian",
}
TUJUAN = {
    "PMOWS_4G_XL": "arsip PMOWS", "PMOWS_4G_SF": "arsip PMOWS", "PMOWS_2G": "arsip PMOWS",
    "PMOWS_5G": "arsip PMOWS", "PRS_EXPORT": "arsip PRS", "PRS_QUERY": "arsip PRS",
    "WHOLENET": "indeks site → IP", "PRS_TEMPLATE": "pustaka KPI", "PMOWS_MAPPING": "katalog",
    "SITEREF_CACHE": "siteref", "MASTER_TRACKER": "tracker", "RAN_5G": "siteref 5G (pendukung)",
    "RINJANI": "siteref (cluster)", "W36": "siteref", "SSV_4G": "target Monitor",
    "SSV_5G": "target Monitor", "HYGIENE": "target & cek hygiene", "TA_SSH": "cek TA",
    "MML": "konteks konfigurasi", "PRS_CATALOG": "katalog counter PRS", "SSH_TRACKER": "Workable (remaining SSH)",
    "PRS_RESULT": "Workable (sumber PRS)", "SUBMISSION_PLAN": "daftar site & cluster (Workable, hygiene, TQL)",
}


@dataclass
class Deteksi:
    path: Path
    jenis: str
    alasan: str
    sumber: str = ""            # PMOWS / PRS / referensi
    tech: str = ""
    ip: str = ""
    tanggal: str = ""           # tanggal snapshot dari nama/isi, bila ada
    info: dict = field(default_factory=dict)

    @property
    def tujuan(self) -> str:
        return TUJUAN.get(self.jenis, "?")


def _date_from_name(name: str) -> str:
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", name)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.search(r"(\d{1,2})-([A-Za-z]{3})-(\d{2})", name)
    if m:
        mon = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
        try:
            return f"20{m.group(3)}-{mon.index(m.group(2).lower()) + 1:02d}-{int(m.group(1)):02d}"
        except ValueError:
            return ""
    return ""


def _head_text(path: Path, n: int = 12) -> list[str]:
    with path.open(encoding="utf-8-sig", errors="replace") as f:
        return [next(f, "").rstrip("\r\n") for _ in range(n)]


def _csv_header(lines: list[str]) -> tuple[int, list[str]]:
    for i, l in enumerate(lines):
        if l.startswith("Time,") or l.startswith('"Time"') or ",MOEntity," in l or l.startswith("TowerID,"):
            return i, next(csv.reader([l]))
    return -1, []


def _detect_csv(path: Path) -> Deteksi:
    lines = _head_text(path)
    first = next(csv.reader([lines[0]])) if lines and lines[0] else []
    if first and first[0].strip().strip('"') == "NE Type Name":
        ne = first[1].strip().strip('"') if len(first) > 1 else ""
        m = re.search(r"(?:IP[_-]?|_)(\d{2,3})(?=\D*$)", path.stem)
        return Deteksi(path, "WHOLENET", f"baris 1 'NE Type Name,{ne}'", "referensi",
                       {"4GBTS": "4G", "5GBTS": "5G"}.get(ne, ne), m.group(1) if m else "")
    if first and first[0].strip().lower() == "ne type" and len(lines) > 1 and "KPI ID" in lines[1]:
        m = re.search(r"IP[_-]?(\d{2,3})", path.stem)
        return Deteksi(path, "PRS_CATALOG", f"baris 1 'NE type,{first[1]}' + kolom KPI ID", "PRS",
                       {"4GBTS": "4G", "5GBTS": "5G"}.get(first[1].strip(), first[1]), m.group(1) if m else "")
    if lines and lines[0].startswith("Script Task"):
        return Deteksi(path, "MML", "baris 1 'Script Task'", "referensi")
    if first[:2] == ["Report Name", "Status"]:
        st = next(csv.reader([lines[1]])) if len(lines) > 1 and lines[1] else []
        raise Ambigu(f"{path.name}: ini CSV status IMPOR template PRS ({' · '.join(st[1:3]) or 'tanpa isi'}), bukan hasil run "
                     "report. Unduh hasil run report (Query Result per sheet) lalu masukkan di sini.")
    from core import workable_prs as WP
    for i_s, l_s in enumerate(lines):
        # hasil report PRS objek CellSectorEQUIP (ASM): tanpa kolom Cell Name → 'Date,eNodeB Name,Local cell ID,Sector
        # equipment ID,…' (tarikan nyata 4G_ASM_RSSI 14 Okt); nilai port kosong = NIL
        s_ = l_s.lstrip("﻿").strip('"')
        if s_.startswith(("Date,", "Start Time,", "Time,")) and "eNodeB Name" in s_ and "Sector equipment ID" in s_:
            h_ = next(csv.reader([s_]))
            m = re.search(r"IP[_-]?(\d{2,3})", path.stem)
            n_c = sum(c.startswith("L.") for c in h_)
            return Deteksi(path, "PRS_RESULT", f"kepala '{h_[0]},eNodeB Name,Local cell ID,Sector equipment ID' "
                           f"(objek CellSectorEQUIP / ASM) · {n_c} counter", "PRS", "4G_SEQ", m.group(1) if m else "",
                           "", info={"workable": False, "asm": True})
    for i_g, l_g in enumerate(lines):
        # F10-2: hasil report PRS 5G harian per cell: 'Date,gNodeB Name,Cell Name,NR Cell ID,…' (ZMG_Harian 5G_TA, preamble
        # Save Time di atasnya) — dulu hanya kepala 'Time' (5G_RSSI per jam) yang dikenali → ditolak
        s_ = l_g.lstrip("﻿").strip('"')
        if s_.startswith(("Date,", "Start Time,")) and "gNodeB Name" in s_ and "eNodeB Name" not in s_:
            h_ = next(csv.reader([s_]))
            m = re.search(r"IP[_-]?(\d{2,3})", path.stem)
            n_c = sum(c.startswith("N.") for c in h_)
            return Deteksi(path, "PRS_RESULT", f"kepala '{h_[0]},gNodeB Name,…' (5G per cell) · {n_c} counter", "PRS", "5G",
                           m.group(1) if m else "", "", info={"workable": False})
    k = WP.kepala(lines)
    if k >= 0:
        # hasil run report PRS diunduh per sheet: "Date,eNodeB Name,…,Cell Name,…" tanpa preamble/footer
        h = next(csv.reader([lines[k]]))
        hs = {re.sub(r"\((bit|ms|s|%)\)$", "", c.strip()) for c in h}
        m = re.search(r"IP[_-]?(\d{2,3})", path.stem)
        workable = not (set(WP.WAJIB) - hs)
        tanggal = ""
        try:
            import pandas as pd
            d = pd.read_csv(path, usecols=[h[0]], skiprows=k, encoding="utf-8-sig")[h[0]].astype(str).str[:10]
            d = d[d.str.match(r"\d{4}-\d{2}-\d{2}")]          # penutup 'Total N Records' bukan tanggal
            tanggal = f"{d.min()}..{d.max()}" if d.min() != d.max() else d.min()
        except (ValueError, OSError):
            pass
        return Deteksi(path, "PRS_RESULT", f"kepala '{h[0]},eNodeB Name,…Cell Name' · "
                       + ("counter Workable lengkap" if workable else f"{sum(c.startswith('L.') for c in h)} counter (bukan Workable)"),
                       "PRS", "4G", m.group(1) if m else "", tanggal, info={"workable": workable})
    i, h = _csv_header(lines)
    if i < 0:
        raise Ambigu(f"{path.name}: tidak ada baris kepala yang dikenali (Time / MOEntity)")
    hs = set(h)
    preamble = any(l.startswith("Save Time") for l in lines[:i])
    has_moe = "MOEntity" in hs
    has_ne = bool(hs & {"eNodeB Name", "gNodeB Name"})
    if has_moe and has_ne:
        raise Ambigu(f"{path.name}: ciri PMOWS (MOEntity) dan PRS (eNodeB/gNodeB Name) sama-sama ada")
    if has_moe:
        k4, k5 = any(c.startswith("4G_") for c in h), any(c.startswith("5G_") for c in h)
        if k4 and k5:
            # Tarikan lintas domain (uji 8 Okt: MOEntity = Tower ID, kolom 4G_ dan 5G_ sekaligus). Level site tanpa
            # kolom band → tidak bisa dinilai per site per band, dan 4G/5G akan tercampur di satu partisi arsip.
            raise Ambigu(f"{path.name}: tarikan lintas domain (kolom 4G_ dan 5G_ dalam satu berkas, objek site) — "
                         "tidak bisa dipakai Workable (per band). Tarik per domain di level cell: 4G XL, 4G SF, 5G")
        if any(c.startswith("(4G Cell FDD_SF)") for c in h):
            return Deteksi(path, "PMOWS_4G_SF", "MOEntity + kolom (4G Cell FDD_SF)…", "PMOWS", "4G_SF")
        if any(c.startswith("(4G Cell FDD)") for c in h):
            return Deteksi(path, "PMOWS_4G_XL", "MOEntity + kolom (4G Cell FDD)…", "PMOWS", "4G_XL")
        if any(c.startswith("(2G Cell)") for c in h) or any(c.startswith("2G_") for c in h):
            return Deteksi(path, "PMOWS_2G", "MOEntity + kolom 2G", "PMOWS", "2G")
        if "TowerID" in hs or any(c.startswith("5G_") for c in h):
            return Deteksi(path, "PMOWS_5G", "MOEntity + kolom 5G_…/TowerID", "PMOWS", "5G")
        raise Ambigu(f"{path.name}: MOEntity ada tapi teknologi tidak terbaca dari kolom")
    if has_ne:
        tech = "4G" if "eNodeB Name" in hs else "5G"
        counters = [c for c in h if re.match(r"^[LN]\.[A-Za-z0-9.]+", c)]
        if preamble:
            return Deteksi(path, "PRS_EXPORT", f"preamble Save Time + {tech} NE Name", "PRS", tech,
                           info={"report": next((l for l in lines[:i] if l and ":" not in l), "")})
        return Deteksi(path, "PRS_QUERY", f"tanpa preamble, {len(counters)} kolom counter {tech}",
                       "PRS", tech)
    raise Ambigu(f"{path.name}: kepala '{h[:4]}…' tidak cocok pola PMOWS maupun PRS")


def _sheets(path: Path) -> list[str]:
    from python_calamine import CalamineWorkbook
    return CalamineWorkbook.from_path(str(path)).sheet_names


def _detect_book(path: Path) -> Deteksi:
    from core.ssh_tracker import is_ssh_tracker
    alasan = is_ssh_tracker(path)
    if alasan:                                   # pivot saja (Sheet1) atau sheet SSH Tracker V2
        return Deteksi(path, "SSH_TRACKER", alasan, "referensi", tanggal=_date_from_name(path.name))
    try:
        sh = set(_sheets(path))
    except Exception as e:  # noqa: BLE001
        raise Ambigu(f"{path.name}: workbook tidak terbaca ({e})") from e
    d = _date_from_name(path.name)
    rules = [
        ({"Master Tracker", "Tracker Cluster"}, "MASTER_TRACKER", "sheet Master Tracker + Tracker Cluster"),
        ({"RINJANI Sitelist DB"}, "RINJANI", "sheet RINJANI Sitelist DB"),
        ({"Refs", "Day 4G", "PassFail KPI"}, "SSV_4G", "sheet Refs + Day 4G + PassFail KPI"),
        ({"5G KPI D03", "5G Raw (WD)"}, "SSV_5G", "sheet 5G KPI D03 + 5G Raw (WD)"),
        ({"Summary Hygene", "2. ASM (BH)"}, "HYGIENE", "sheet Summary Hygene + 2. ASM (BH)"),
        ({"RAN 5G"}, "RAN_5G", "sheet RAN 5G"),
    ]
    hits = [(j, a) for need, j, a in rules if need <= sh]
    if len(hits) > 1:
        raise Ambigu(f"{path.name}: cocok ke beberapa jenis {[j for j, _ in hits]}")
    if hits:
        j, a = hits[0]
        return Deteksi(path, j, a, "referensi", tanggal=d)
    from python_calamine import CalamineWorkbook
    from core.submission_plan import adalah_plan
    wb = CalamineWorkbook.from_path(str(path))
    for nm in wb.sheet_names[:4]:
        if adalah_plan(wb.get_sheet_by_name(nm).to_python(nrows=6)) is not None:
            return Deteksi(path, "SUBMISSION_PLAN", f"sheet {nm}: kolom Site ID XL + Workable by KPI/ZMG Milestone",
                           "referensi", tanggal=d)
    if len(sh) == 1:
        rows =CalamineWorkbook.from_path(str(path)).get_sheet_by_index(0).to_python(nrows=2)
        head = {str(x).strip().lower() for x in (rows[0] if rows else [])}
        if {"tower id", "90% ta mocn (m)"} <= head:
            return Deteksi(path, "TA_SSH", "kolom tower id + 90% TA MOCN (M)", "referensi", tanggal=d)
        if {"cellname"} & head or {"cell name"} & head and {"sector"} & head:
            return Deteksi(path, "W36", "kolom Cellname/Sector", "referensi", tanggal=d)
    raise Ambigu(f"{path.name}: sheet {sorted(sh)[:6]} tidak dikenali")


def detect(path) -> Deteksi:
    path = Path(path)
    if not path.exists():
        raise DataTidakAda(str(path))
    suf = path.suffix.lower()
    if suf in (".csv", ".txt"):
        return _detect_csv(path)
    if suf == ".xml":
        head = path.read_text(encoding="utf-8", errors="replace")[:400]
        if "<root" in head and "<report" in head:
            name = re.search(r'<report name="([^"]*)"', head)
            return Deteksi(path, "PRS_TEMPLATE", "<root><report>", "PRS",
                           info={"report": name.group(1) if name else ""})
        raise Ambigu(f"{path.name}: XML bukan template PRS")
    if suf == ".json":
        head = path.read_text(encoding="utf-8", errors="replace")[:200]
        if '"_meta"' in head and ('"lookup"' in path.read_text(encoding="utf-8", errors="replace")[:4096]
                                  or "n_entries" in head):
            return Deteksi(path, "SITEREF_CACHE", "JSON _meta + lookup", "referensi")
        raise Ambigu(f"{path.name}: JSON tidak dikenali")
    if suf == ".zip":
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
        if any("Mapping Relationship" in n for n in names):
            return Deteksi(path, "PMOWS_MAPPING", "berisi Mapping Relationship …csv", "PMOWS")
        from core import arsip_kpi as A
        anggota = A.zip_prs(path)
        if anggota:                       # F8-3: ekspor CSV PRS → zip, satu CSV per sub-report
            subs = [A.kunci(Path(n).name)[2] or Path(n).stem for n in anggota]
            rep, ip, _ = A.kunci(Path(anggota[0]).name)
            return Deteksi(path, "PRS_RESULT", f"zip {len(anggota)} CSV hasil report {rep} ({', '.join(subs)})", "PRS", "",
                           ip, "", info={"workable": False, "zip": True, "sub": subs})
        raise Ambigu(f"{path.name}: isi zip tidak dikenali")
    if suf in (".xlsx", ".xlsm"):
        from core import arsip_kpi as A
        subs = A.xlsx_prs(path)
        if subs:                          # F8-3: ekspor Excel PRS → satu sheet per sub-report
            rep, ip, _ = A.kunci(path.name)
            return Deteksi(path, "PRS_RESULT", f"xlsx {len(subs)} sheet hasil report {rep} ({', '.join(subs)})", "PRS", "",
                           ip, "", info={"workable": False, "xlsx": True, "sub": subs})
    if suf in (".xlsx", ".xlsb", ".xlsm", ".xls"):
        return _detect_book(path)
    raise Ambigu(f"{path.name}: ekstensi {suf} tidak didukung")


def detect_many(paths) -> tuple[list[Deteksi], list[tuple[Path, str]]]:
    ok, bad = [], []
    for p in paths:
        try:
            ok.append(detect(p))
        except (Ambigu, DataTidakAda) as e:
            bad.append((Path(p), str(e)))
    return ok, bad


def entitas_cell(d: Deteksi):
    """[F10-1] Nama cell untuk % ter-resolve, dibaca longgar (tanpa kontrak Workable). None bila objek bukan cell (ASM =
    sector equipment, tanpa Cell Name) atau berkas zip/xlsx — % ter-resolve hanya informasi, bukan syarat masuk."""
    import pandas as pd
    if d.info.get("asm") or d.info.get("zip") or d.info.get("xlsx"):
        return None
    lines = _head_text(d.path, 30)
    for i, l in enumerate(lines):
        h = next(csv.reader([l.lstrip("﻿")])) if l else []
        kol = next((c for c in ("Cell Name", "MOEntity") if c in h), None)
        if kol:
            s = pd.read_csv(d.path, usecols=[kol], skiprows=i, dtype=str, encoding="utf-8-sig")[kol]
            return s[s.notna() & ~s.str.startswith("Total", na=False)].drop_duplicates()
    return None
