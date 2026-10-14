"""
core/prs/scheduled.py — template PRS untuk Scheduled Report (F5, arsip KPI harian). Tanpa tkinter.

Syarat report terjadwal (keputusan 10 Okt 2026):
  - tanggal RELATIF "Yesterday" (dateRangeEnum WEB_YESTERDAY, queryTimeTypeEnum SPEC_TIME_SEGMENT, DAY maupun HOUR)
  - objek = by NE (objectViewType BYLEVEL, objectInstance PLMN kosong) → objek dipilih saat run/jadwal: PILIH SEMUA NE.
    KOREKSI 14 Okt: custom view OSS (Taishan01/02, Rule sView_OSS) ≠ seluruh jaringan (hanya sebagian site) — tidak dipakai
  - system counter saja (ID sama di IP69 dan IP197); user counter SQM/HTI hanya ada di IP197 → tidak dipakai
  - nama report TETAP (report terjadwal diganti/replace di PRS, bukan diimpor berulang)
Jangan memakai XML "PRS cepat" (tanggal SPECIFIED + daftar site) untuk jadwal: report akan menarik tanggal yang sama tiap hari.

Template:
  4G_KPI_Daily        semua counter dari data/kpi_map_pmows_prs.csv (status ok/kira) + counter pembanding, DAY
  4G_KPI_Hourly_Core  counter inti per jam, HOUR
  4G_TA / 4G_ASM_RSSI / 5G_RSSI_ZMG  template harian lama (tests/fixtures) diubah ke by NE + Yesterday
"""
from __future__ import annotations

import csv
import re
import shutil
from pathlib import Path

from core.prs import xml_builder as B

ROOT = Path(__file__).resolve().parent.parent.parent
CATALOG = ROOT / "data" / "prs_counter_catalog.csv"
KPI_MAP = ROOT / "data" / "kpi_map_pmows_prs.csv"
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

#: template harian lama (sudah lolos impor) yang diubah ke by NE + Yesterday
LAMA = {"4G_TA": "1790920542951_4G_TA_1790920399054.xml",
        "4G_ASM_RSSI": "1790920542953_4G_ASM_RSSI_1790920318615.xml",
        "5G_RSSI_ZMG": "1790920542954_5G_RSSI_ZMG_1790920419801.xml"}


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


def build(nama: str, names: list[str], ip: str, grain: str, tech: str = "4G", ne: str = "4GBTS") -> str:
    """XML satu report terjadwal: satu sheet, objek by NE (BYLEVEL, kosong → pilih semua NE saat run/jadwal), tanggal
    Yesterday."""
    if len(names) > B.PRS_MAX_KPI:
        raise ValueError(f"{nama}: {len(names)} counter melebihi batas PRS {B.PRS_MAX_KPI} per report")
    lib = library(names, ip, tech, ne)
    kpis = [lib.get(tech, n) for n in names]
    sheet = (nama, tech, kpis, [], dict(mode="empty", grain=grain, date_mode="WEB_YESTERDAY"))
    desc = (f"Scheduled {grain} kemarin, by NE (objek dipilih saat run/jadwal: pilih semua NE), {len(names)} system counter "
            "(RNO Workbench; arsip KPI harian)")
    return B.build_xml(f"{nama}_IP{ip}", desc, [sheet], lib, "2026-01-01 00:00", "2026-01-01 00:00")


#: blok objek by NE (sama dengan ZMG_Harian & 4G_ASM_RSSI yang lolos impor): BYLEVEL, objectInstance PLMN kosong
BLOK_NE = ('<objectViewType viewType="BYLEVEL" viewName="0"/>\n        <objectInstance>\n          <objType objTypeId="PLMN">'
           '\n          </objType>\n        </objectInstance>\n        <checkedObjects>\n        </checkedObjects>')


def to_scheduled(text: str, nama: str | None = None) -> tuple[str, list[str]]:
    """Template lama → terjadwal: tiap sheet jadi by NE (BYLEVEL, objek kosong → pilih semua NE saat run/jadwal) +
    WEB_YESTERDAY. Objek tetap (daftar NE/cell) atau custom view dibuang dan dicatat."""
    catatan: list[str] = []
    out, pos = [], 0
    for m in re.finditer(r'<sheet name="([^"]*)".*?</sheet>', text, re.S):
        s = m.group(0)
        out.append(text[pos:m.start()])
        pos = m.end()
        lama = re.search(r"<objectViewType.*?</checkedObjects>", s, re.S)
        if lama and lama.group(0) != BLOK_NE:
            if 'viewType="BYVIEW"' in lama.group(0) or "<instances>" in lama.group(0):
                catatan.append(f"sheet '{m.group(1)}': objek tetap/custom view diganti by NE (pilih semua NE saat jadwal)")
            s = s.replace(lama.group(0), BLOK_NE, 1)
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


#: F8-2 — TUGAS HARIAN NYATA (14 Okt). Pagi: ZMG_Harian (satu report per IP, 5 sub-report, by NE, Yesterday; user counter
#: sengaja dibuang karena ID beda per IP) — berkas asli di data/prs_templates/terjadwal/ZMG_Harian_IP*.xml (TIDAK dibangkitkan).
#: Sore: 4G_Workable_Daily (data/prs_templates, + L.Cell.Unavail.Dur.Sys) — disalin ke folder terjadwal.
HARIAN = "ZMG_Harian"
SUB_HARIAN = {"4G_TA": ("4G", "1d"), "4G_ASM": ("4G_SEQ", "1d"), "4G_RSSI": ("4G", "1d"), "5G_TA": ("5G", "1d"),
              "5G_RSSI": ("5G", "1h")}
#: sub-report ZMG_Harian ← sheet template asli yang sudah lolos impor (struktur harus sama, user counter boleh hilang)
ASAL_HARIAN = {"4G_TA": ("4G_TA", 0), "4G_ASM": ("4G_ASM_RSSI", 0), "4G_RSSI": ("4G_ASM_RSSI", 1), "5G_TA": ("4G_TA", 1),
               "5G_RSSI": ("5G_RSSI_ZMG", 0)}
WORKABLE_DIR = ROOT / "data" / "prs_templates"
TUGAS = {"ZMG_Harian": "pagi", "4G_Workable_Daily": "sore"}      # dijadwalkan (dasar proyeksi disk F8-6)


_OBJ_TECH = {"LTECell": "4G", "CellSEqm": "4G_SEQ", "NRCell": "5G"}


def tugas_terjadwal(lain=()) -> tuple[dict, list[str]]:
    """[F8-6] Counter per (tech, grain) dari XML tugas yang BENAR-BENAR dijadwalkan: ZMG_Harian (pagi) + 4G_Workable_Daily
    (sore) + `lain` (nama template lain yang dijadwalkan, mis. dari setting). Per IP isinya sama → IP69 dipakai sebagai acuan
    (jumlah objek seluruh jaringan dihitung terpisah). → ({(tech, grain): counter}, ["nama: sub-report grain counter", …])."""
    out: dict = {}
    ket = []
    for nama in list(TUGAS) + [x for x in lain if x and x not in TUGAS]:
        f = next((d / f"{nama}_IP69.xml" for d in (OUT, WORKABLE_DIR) if (d / f"{nama}_IP69.xml").exists()), None)
        if f is None:
            ket.append(f"{nama}: XML tidak ditemukan — tidak dihitung")
            continue
        for s in _sheets(f.read_text(encoding="utf-8")):
            k = (_OBJ_TECH.get(s["obj"], s["obj"]), "1h" if s["grain"] == "HOUR" else "1d")
            n = len(s["sys"]) + len(s["usr"])
            out[k] = out.get(k, 0) + n
            ket.append(f"{nama}/{s['nama']}: {k[0]} {k[1]} {n} counter")
    return out, ket


def _sheets(text: str) -> list[dict]:
    import xml.etree.ElementTree as ET
    out = []
    for sh in ET.fromstring(text).iter("sheet"):
        oc = sh.find("objectCondition")
        out.append(dict(nama=sh.get("name"), ne=sh.find("neTypeInfo").get("neTypeName"), obj=oc.find("objType").get("objTypeId"),
                        cols=[x.get("colName") for x in oc.find("showAttr")],
                        grain=sh.find("timeCondition").get("timeDimType"),
                        sys=[(c.get("name"), c.get("counterId")) for c in sh.find("counters") if c.get("type") == "SYSTEM_COUNTER"],
                        usr=[c.get("name") for c in sh.find("counters") if c.get("type") != "SYSTEM_COUNTER"]))
    return out


def periksa_harian(text: str, ip: str) -> list[str]:
    """ZMG_Harian: syarat terjadwal (Yesterday, by NE, system counter saja, ≤300) + validate_xml + 5 sub-report dengan
    struktur sama dengan sheet template asli yang lolos impor (NE, objek, kolom tampil, grain, system counter + ID)."""
    p = OUT / f"{HARIAN}_IP{ip}.xml"
    masalah = periksa(text) + B.validate_xml(text, B.load_library([p]) if p.exists() else B.Library(),
                                             B.load_catalog(CATALOG), ip)
    import re as _re
    if _re.search(r'<report name="([^"]*)"', text).group(1) != f"{HARIAN}_IP{ip}":
        masalah.append("nama report harus tetap ZMG_Harian_IP<ip>")
    sh = {s["nama"]: s for s in _sheets(text)}
    if list(sh) != list(SUB_HARIAN):
        masalah.append(f"sub-report {list(sh)} ≠ {list(SUB_HARIAN)}")
    for nm, (asal, k) in ASAL_HARIAN.items():
        if nm not in sh:
            continue
        a = _sheets((FIX / LAMA[asal]).read_text(encoding="utf-8"))[k]
        s = sh[nm]
        beda = [x for x in ("ne", "obj", "cols", "grain", "sys") if s[x] != a[x]]
        if beda or s["usr"]:
            masalah.append(f"{nm}: beda dengan {asal}/{a['nama']} di {beda or 'user counter'}")
    return masalah


def tulis_harian(out_dir: Path = OUT, ips=("69", "197")) -> list[Path]:
    """Template harian UTAMA (tombol 'Template terjadwal'): ZMG_Harian (pagi) + 4G_Workable_Daily (sore) per IP, diperiksa
    lalu ditaruh di out_dir. ZMG_Harian = berkas asli (tidak dibangkitkan)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ditulis = []
    for ip in ips:
        for nama, src in ((HARIAN, OUT / f"{HARIAN}_IP{ip}.xml"), ("4G_Workable_Daily", WORKABLE_DIR / f"4G_Workable_Daily_IP{ip}.xml")):
            x = src.read_text(encoding="utf-8")
            m = periksa_harian(x, ip) if nama == HARIAN else periksa(x)
            if m:
                raise ValueError(f"{src.name}: {'; '.join(m)}")
            dst = out_dir / f"{nama}_IP{ip}.xml"
            if dst.resolve() != src.resolve():
                shutil.copy2(src, dst)
            log.info("harian %s (%s): %s", dst.name, TUGAS[nama], ", ".join(f"{s['nama']} {s['grain']} {len(s['sys'])}"
                                                                          for s in _sheets(x)))
            ditulis.append(dst)
    return ditulis


def tulis_semua(out_dir: Path = OUT, ips=("69", "197")) -> list[Path]:
    """Template harian utama (tulis_harian) + template TERPISAH lama per IP (opsi) → <nama>_IP<ip>.xml (nama tetap)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ditulis = tulis_harian(out_dir, ips)
    for ip in ips:
        for nama, names, grain in (("4G_KPI_Daily", counters_daily(), "DAY"), ("4G_KPI_Hourly_Core", HOURLY_CORE, "HOUR")):
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(build(nama, names, ip, grain), encoding="utf-8", newline="\n")
            log.info("terjadwal %s: %d counter, %s, by NE", p.name, len(names), grain)
            ditulis.append(p)
        for nama, (tech, ne, names, grain) in HYGIENE.items():          # F6 E: data hygiene mentah
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(build(nama, names, ip, grain, tech, ne), encoding="utf-8", newline="\n")
            log.info("terjadwal %s: %d counter %s, %s, by NE", p.name, len(names), tech, grain)
            ditulis.append(p)
        for nama, f in LAMA.items():
            xml, cat = to_scheduled((FIX / f).read_text(encoding="utf-8"), f"{nama}_IP{ip}")
            p = out_dir / f"{nama}_IP{ip}.xml"
            p.write_text(xml, encoding="utf-8", newline="\n")
            for c in cat:
                log.info("%s: %s", p.name, c)
            ditulis.append(p)
    return ditulis


def periksa(text: str, hanya_system: bool = True) -> list[str]:
    """Syarat terjadwal per sheet: Yesterday + SPEC_TIME_SEGMENT; objek by NE (BYLEVEL, tanpa objek tetap, BUKAN custom
    view OSS — view itu hanya sebagian site); jumlah counter ≤ 300.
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
        if 'viewType="BYVIEW"' in s or "sView_OSS" in s:
            masalah.append(f"{nm}: custom view OSS (bukan seluruh jaringan) — harus by NE")
        elif 'viewType="BYLEVEL"' not in s:
            masalah.append(f"{nm}: objek bukan by NE (BYLEVEL)")
        blok = re.search(r"<objectInstance>.*?</checkedObjects>", s, re.S)
        if blok and "<object " in blok.group(0):
            masalah.append(f"{nm}: objek tetap di template (harus kosong → pilih semua NE saat jadwal)")
        uc = re.findall(r'counterId="(\d+)"[^>]*type="USER_COUNTER"', s)
        if uc and hanya_system:
            masalah.append(f"{nm}: memakai user counter (tidak sama di IP69/IP197)")
        elif set(uc) - defs:
            masalah.append(f"{nm}: user counter tanpa definisi di berkas: {sorted(set(uc) - defs)}")
    if n > B.PRS_MAX_KPI:
        masalah.append(f"{n} counter > {B.PRS_MAX_KPI}")
    return masalah
