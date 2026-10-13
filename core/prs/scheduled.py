"""
core/prs/scheduled.py — template PRS untuk Scheduled Report (F5, arsip KPI harian). Tanpa tkinter.

Syarat report terjadwal (keputusan 10 Okt 2026):
  - tanggal RELATIF "Yesterday" (dateRangeEnum WEB_YESTERDAY, queryTimeTypeEnum SPEC_TIME_SEGMENT, DAY maupun HOUR)
  - objek = custom view seluruh jaringan (BYVIEW, OSS=Taishan0x, Rule sView_OSS) — BUKAN daftar site tetap
  - system counter saja (ID sama di IP69 dan IP197); user counter SQM/HTI hanya ada di IP197 → tidak dipakai
  - nama report TETAP (report terjadwal diganti/replace di PRS, bukan diimpor berulang)
Jangan memakai XML "PRS cepat" (tanggal SPECIFIED + daftar site) untuk jadwal: report akan menarik tanggal yang sama tiap hari.

Template:
  4G_KPI_Daily        semua counter dari data/kpi_map_pmows_prs.csv (status ok/kira) + counter pembanding, DAY
  4G_KPI_Hourly_Core  counter inti per jam, HOUR
  4G_TA / 4G_ASM_RSSI / 5G_RSSI_ZMG  template harian lama (tests/fixtures) diubah ke view + Yesterday
Grup view per IP: data/prs_view_groups.json (PERLU DIKONFIRMASI — grup mana milik server mana belum tercatat).
"""
from __future__ import annotations

import csv
import json
import re
from pathlib import Path

from core.prs import xml_builder as B

ROOT = Path(__file__).resolve().parent.parent.parent
CATALOG = ROOT / "data" / "prs_counter_catalog.csv"
KPI_MAP = ROOT / "data" / "kpi_map_pmows_prs.csv"
GROUPS = ROOT / "data" / "prs_view_groups.json"
OUT = ROOT / "data" / "prs_templates" / "terjadwal"
FIX = ROOT / "tests" / "fixtures"
log = B.log

TOKEN = re.compile(r"L\.[A-Za-z0-9_.\-]+")

#: counter tambahan di Daily: untuk pembanding PMOWS (KPI berstatus 'tidak'/'belum') dan analisis TA/RSSI
PEMBANDING = (["L.Traffic.User.Max", "L.ChMeas.PRB.UL.Used.Avg", "L.ChMeas.PRB.UL.Avail", "L.UL.Interference.Max",
               "L.UL.Interference.Min", "L.E-RAB.AbnormRel.QCI.1", "L.E-RAB.NormRel.QCI.1"]
              + [f"L.RA.TA.UE.Index{i}" for i in range(12)])

#: counter inti per jam (31; 11 Okt: histogram CQI dibuang — CQI tetap di Daily; 13 Okt: + outage): payload, user,
#: throughput user DL/UL, PRB (→ SE), RI (→ Rank2), TB modulasi (→ QPSK), drop, VoLTE setup, HO, RSSI, outage.
#: L.Traffic.User.Avg = penentu busy hour (retensi hari 31–90)
HOURLY_CORE = (["L.Thrp.bits.DL", "L.Thrp.bits.UL", "L.Traffic.User.Avg", "L.Thrp.bits.DL.LastTTI",
                "L.Thrp.Time.DL.RmvLastTTI", "L.Thrp.bits.UE.UL.LastTTI", "L.Thrp.Time.UE.UL.RmvLastTTI",
                "L.ChMeas.PRB.DL.Used.Avg", "L.ChMeas.PRB.DL.Avail"]
               + [f"L.ChMeas.RI.Rank{i}" for i in range(1, 5)]
               + [f"L.Traffic.DL.SCH.{m}.TB" for m in ("QPSK", "16QAM", "64QAM", "256QAM")]
               + ["L.E-RAB.AbnormRel", "L.E-RAB.NormRel", "L.E-RAB.SuccEst.QCI.1", "L.E-RAB.AttEst.QCI.1"]
               + [f"L.HHO.{a}.{b}.{c}" for a in ("IntraeNB", "IntereNB") for b in ("IntraFreq", "InterFreq")
                  for c in ("ExecSuccOut", "ExecAttOut")]
               + ["L.UL.Interference.Avg", "L.Cell.Unavail.Dur.Sys"])      # outage per jam (13 Okt) → 31 counter

#: F6 E — data hygiene mentah (tanpa PASS/FAIL), satu template per kebutuhan: nama → (tech builder, NE katalog, counter, grain)
#: 4G RSSI per jam memakai 4G_KPI_Hourly_Core (L.UL.Interference.Avg + L.Traffic.User.Avg sebagai penentu BH).
#: 4G_ASM_Hourly: objek CellSectorEQUIP tidak ada di custom view → objek dipilih saat membuat jadwal di PRS (README);
#: BH ASM = jam user terbanyak cell 4G yang sama (L.Traffic.User.Avg dari Hourly_Core).
#: 4G_TA_Daily opsional: counter yang sama sudah ada di 4G_KPI_Daily (PEMBANDING) — jadwalkan salah satu saja.
HYGIENE = {
    "4G_TA_Daily": ("4G", "4GBTS", [f"L.RA.TA.UE.Index{i}" for i in range(12)], "DAY"),
    "4G_ASM_Hourly": ("4G_SEQ", "4GBTS", [f"L.CellSectorEQUIP.UL.RSSI.Avg.Ant{i}" for i in range(8)], "HOUR"),
    "5G_TA_Daily": ("5G", "5GBTS", [f"N.RA.TA.UE.Index{i}" for i in range(16)], "DAY"),
    "5G_RSSI_Hourly": ("5G", "5GBTS", ["N.UL.NI.Avg", "N.User.RRCConn.Avg"], "HOUR"),
}

#: template harian lama (sudah lolos impor) yang diubah ke view + Yesterday
LAMA = {"4G_TA": "1790920542951_4G_TA_1790920399054.xml",
        "4G_ASM_RSSI": "1790920542953_4G_ASM_RSSI_1790920318615.xml",
        "5G_RSSI_ZMG": "1790920542954_5G_RSSI_ZMG_1790920419801.xml"}


def view_groups(ip: str) -> list[str]:
    try:
        g = json.loads(GROUPS.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        g = {}
    return [x for x in g.get(str(ip), ["Taishan01", "Taishan02"]) if x]


def katalog(ne: str = "4GBTS") -> dict[str, dict[str, str]]:
    """counter → {IP69: id, IP197: id}"""
    out: dict[str, dict[str, str]] = {}
    with open(CATALOG, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            if r["NE"] == ne:
                out.setdefault(r["KPI Name"], {})[r["IP"]] = r["KPI ID"]
    return out


def kpi_map() -> list[dict]:
    with open(KPI_MAP, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def counters_daily() -> list[str]:
    """Urut seperti kpi_map (ok/kira), lalu counter pembanding; tanpa duplikat."""
    seen: dict[str, None] = {}
    for r in kpi_map():
        if r["status"] in ("ok", "kira"):
            for e in (r["num_expr"], r["den_expr"]):
                for t in TOKEN.findall(e):
                    seen.setdefault(t)
    for t in PEMBANDING:
        seen.setdefault(t)
    return list(seen)


def library(names: list[str], ip: str, tech: str = "4G", ne: str = "4GBTS") -> B.Library:
    cat = katalog(ne)
    lib = B.Library()
    hilang = [n for n in names if f"IP{ip}" not in cat.get(n, {})]
    if hilang:
        raise ValueError(f"counter tidak ada di katalog PRS {ne} IP{ip}: {hilang}")
    for n in names:
        lib.kpis[(tech, n)] = B.Kpi(tech, n, cat[n][f"IP{ip}"], "SYSTEM_COUNTER", "prs_counter_catalog")
    return lib


def build(nama: str, names: list[str], ip: str, grain: str, groups: list[str] | None = None, tech: str = "4G",
          ne: str = "4GBTS") -> str:
    """XML satu report terjadwal: satu sheet, objek view seluruh jaringan (4G/5G) atau kosong (4G_SEQ: CellSectorEQUIP,
    objek dipilih saat membuat jadwal), tanggal Yesterday."""
    groups = groups or view_groups(ip)
    if len(names) > B.PRS_MAX_KPI:
        raise ValueError(f"{nama}: {len(names)} counter melebihi batas PRS {B.PRS_MAX_KPI} per report")
    lib = library(names, ip, tech, ne)
    kpis = [lib.get(tech, n) for n in names]
    mode = "empty" if tech == "4G_SEQ" else "view"
    sheet = (nama, tech, kpis, [], dict(mode=mode, groups=groups, grain=grain, date_mode="WEB_YESTERDAY"))
    obj = "objek CellSectorEQUIP dipilih saat menjadwalkan" if mode == "empty" else f"view {'+'.join(groups)}"
    desc = f"Scheduled {grain} kemarin, {obj}, {len(names)} system counter (RNO Workbench; arsip KPI harian)"
    return B.build_xml(f"{nama}_IP{ip}", desc, [sheet], lib, "2026-01-01 00:00", "2026-01-01 00:00")


def to_scheduled(text: str, groups: list[str], nama: str | None = None) -> tuple[str, list[str]]:
    """Template lama → terjadwal: tiap sheet LTECell/NRCell jadi view + WEB_YESTERDAY. Sheet CellSectorEQUIP (ASM)
    tidak punya objek view → dibiarkan (objek dipilih saat membuat jadwal di PRS) dan dicatat."""
    obj_tech = {"LTECell": "4G", "NRCell": "5G"}
    catatan: list[str] = []
    out, pos = [], 0
    for m in re.finditer(r'<sheet name="([^"]*)".*?</sheet>', text, re.S):
        s = m.group(0)
        obj = re.search(r'<objType objTypeId="(\w+)"', s).group(1)
        out.append(text[pos:m.start()])
        pos = m.end()
        tech = obj_tech.get(obj)
        if tech is None:
            catatan.append(f"sheet '{m.group(1)}' ({obj}): objek tidak ada di view — pilih objek saat membuat jadwal di PRS")
        else:
            blok = "\n".join(B._sheet_xml("x", tech, [], [], "view", "", "", groups))
            v = re.search(r"<objectViewType.*?</checkedObjects>", blok, re.S).group(0)
            s = re.sub(r"<objectViewType.*?</checkedObjects>", lambda _: v, s, count=1, flags=re.S)
        s = re.sub(r'dateRangeEnum="\w+"', 'dateRangeEnum="WEB_YESTERDAY"', s, count=1)
        s = re.sub(r'queryTimeTypeEnum="\w+"', 'queryTimeTypeEnum="SPEC_TIME_SEGMENT"', s, count=1)
        d = re.search(r'<date beginDate="([^" ]*)', s)
        tgl = d.group(1) if d else "2026-01-01"
        s = re.sub(r'<date beginDate="[^"]*" endDate="[^"]*"/>', f'<date beginDate="{tgl} 00:00" endDate="{tgl} 00:00"/>',
                   s, count=1)
        out.append(s)
    out.append(text[pos:])
    xml = "".join(out)
    if nama:
        xml = re.sub(r'(<report name=")[^"]*(")', rf"\g<1>{nama}\g<2>", xml, count=1)
    return xml, catatan


def tulis_semua(out_dir: Path = OUT, ips=("69", "197")) -> list[Path]:
    """Bangun semua template terjadwal per IP → data/prs_templates/terjadwal/<nama>_IP<ip>.xml (nama tetap)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ditulis = []
    for ip in ips:
        g = view_groups(ip)
        for nama, names, grain in (("4G_KPI_Daily", counters_daily(), "DAY"), ("4G_KPI_Hourly_Core", HOURLY_CORE, "HOUR")):
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(build(nama, names, ip, grain, g), encoding="utf-8", newline="\n")
            log.info("terjadwal %s: %d counter, %s, view %s", p.name, len(names), grain, "+".join(g))
            ditulis.append(p)
        for nama, (tech, ne, names, grain) in HYGIENE.items():          # F6 E: data hygiene mentah
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(build(nama, names, ip, grain, g, tech, ne), encoding="utf-8", newline="\n")
            log.info("terjadwal %s: %d counter %s, %s, %s", p.name, len(names), tech, grain,
                     "objek CellSectorEQUIP dipilih saat menjadwalkan (tidak ada di view)" if tech == "4G_SEQ"
                     else f"view {'+'.join(g)}")
            ditulis.append(p)
        for nama, f in LAMA.items():
            xml, cat = to_scheduled((FIX / f).read_text(encoding="utf-8"), g, f"{nama}_IP{ip}")
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(xml, encoding="utf-8", newline="\n")
            for c in cat:
                log.info("%s: %s", p.name, c)
            ditulis.append(p)
    return ditulis


def periksa(text: str, hanya_system: bool = True) -> list[str]:
    """Syarat terjadwal per sheet: Yesterday + SPEC_TIME_SEGMENT; sheet cell = view; jumlah counter ≤ 300.
    hanya_system=False (template lama): user counter boleh asal definisinya ikut di <userCounters> berkas."""
    masalah = []
    n = 0
    defs = set(re.findall(r'<counter id="(\d+)"', text))
    for m in re.finditer(r'<sheet name="([^"]*)".*?</sheet>', text, re.S):
        s, nm = m.group(0), m.group(1)
        n += len(re.findall(r"<counter ", s))
        if 'dateRangeEnum="WEB_YESTERDAY"' not in s:
            masalah.append(f"{nm}: tanggal bukan Yesterday")
        if 'queryTimeTypeEnum="SPEC_TIME_SEGMENT"' not in s:
            masalah.append(f"{nm}: queryTimeType bukan SPEC_TIME_SEGMENT")
        obj = re.search(r'<objType objTypeId="(\w+)"', s).group(1)
        if obj in ("LTECell", "NRCell") and 'viewType="BYVIEW"' not in s:
            masalah.append(f"{nm}: objek bukan custom view")
        if obj in ("LTECell", "NRCell") and "Rule Name=sView_OSS" not in s:
            masalah.append(f"{nm}: grup view tidak ada")
        uc = re.findall(r'counterId="(\d+)"[^>]*type="USER_COUNTER"', s)
        if uc and hanya_system:
            masalah.append(f"{nm}: memakai user counter (tidak sama di IP69/IP197)")
        elif set(uc) - defs:
            masalah.append(f"{nm}: user counter tanpa definisi di berkas: {sorted(set(uc) - defs)}")
    if n > B.PRS_MAX_KPI:
        masalah.append(f"{n} counter > {B.PRS_MAX_KPI}")
    return masalah
