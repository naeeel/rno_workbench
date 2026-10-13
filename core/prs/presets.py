"""
core/prs/presets.py — "PRS cepat": template jadi + daftar site → XML PRS per IP.

Pengguna tidak memilih pustaka/KPI satu per satu. Satu preset = template yang sudah lolos impor
di server (data/prs_templates, versi per IP bila ID user counter berbeda). Yang diganti hanya:
  - objek: cell site yang diminta, per IP (whole-network export menentukan site ada di IP mana)
  - tanggal: begin/end; grain mengikuti template (HOUR/DAY)
Semua yang lain (KPI, sub-report, userCounters, kolom identitas) dibiarkan PERSIS seperti template —
template itu yang sudah terbukti bisa diimpor, jadi tidak dibangun ulang.

Sheet ber-objek sector-equipment (ASM, CellSEqm) tidak bisa diisi per cell dari export; dibiarkan
kosong dan objeknya dipilih di PRS (dicatat di log).

Preset "4G/5G PRB & User" tidak punya template: dibangun dari system counter (ID sama di IP69 dan
IP197 menurut katalog PRS), jadi tidak butuh definisi user counter.
"""
from __future__ import annotations

import csv
import re
from datetime import datetime
from pathlib import Path

from core.prs import xml_builder as B
from core.runtime import DataTidakAda, KontrakRusak

ROOT = Path(__file__).resolve().parent.parent.parent
TPL = ROOT / "data" / "prs_templates"
log = B.log

#: nama preset → {ip: berkas template}; "*" = berlaku untuk semua IP
PRESETS: dict[str, dict[str, str]] = {
    "4G Workable Daily (CQI · SE · Rank2 · QPSK)": {"69": "4G_Workable_Daily_IP69.xml",
                                                    "197": "4G_Workable_Daily_IP197.xml"},
    "4G CQI · SE · THP · Rank2 · QPSK + RSSI": {"69": "4G_CQI_SE_THP_Rank2_QPSK_RSSI_IP69.xml",
                                                "197": "4G_CQI_SE_THP_Rank2_QPSK_RSSI_IP197.xml"},
    "4G SSH: HO Out/In + Rank4": {"69": "4G_SSH_HO_Rank4_IP69.xml", "197": "4G_SSH_HO_Rank4_IP197.xml"},
    "5G Nhael ZMG (+4G)": {"69": "5G_4G_Nhael_ZMG_IP69.xml", "197": "5G_Nhael_ZMG_IP197.xml"},
    "4G/5G PRB & User": {"*": ""},
    "4G ASM + RSSI": {"*": "4G_ASM_RSSI_default.xml"},
}

#: pilihan awal bila belum ada pilihan tersimpan — sengaja disebut, bukan "yang pertama di daftar"
DEFAULT = "4G Workable Daily (CQI · SE · Rank2 · QPSK)"
#: nama lama → nama sekarang, supaya pilihan tersimpan (settings "ui") tetap terbaca
#: (label sementara 0.9.9 awal untuk template CQI/SE/THP lama)
ALIAS = {"4G Workable: CQI · SE · Rank2 · QPSK (+THP, RSSI)": "4G CQI · SE · THP · Rank2 · QPSK + RSSI"}
#: kegunaan singkat, ditampilkan di baris info kartu XML PRS
GUNA = {
    DEFAULT: "bahan tab Workable H-1 per cell (DAY, 28 system counter; lolos impor + run PRS 9 Okt)",
    "4G CQI · SE · THP · Rank2 · QPSK + RSSI": "CQI/SE/THP/Rank2/QPSK per jam + RSSI harian",
    "4G SSH: HO Out/In + Rank4": "KPI SSH yang tidak ada di PMOWS",
    "5G Nhael ZMG (+4G)": "monitor 5G ZMG",
    "4G/5G PRB & User": "beban sel (system counter, tanpa user counter)",
    "4G ASM + RSSI": "interferensi UL; objek ASM dipilih di PRS",
}


def canonical(name: str) -> str | None:
    """Nama preset sekarang untuk nama apa pun yang pernah dipakai; None bila tidak dikenal."""
    name = ALIAS.get(name, name)
    return name if name in PRESETS else None


#: system counter PRB & user (ID dari katalog PRS IP69 = IP197)
PRB_USER = {
    "4G": [("1526726740", "L.ChMeas.PRB.DL.Used.Avg"), ("1526728433", "L.ChMeas.PRB.DL.Avail"),
           ("1526726737", "L.ChMeas.PRB.UL.Used.Avg"), ("1526728434", "L.ChMeas.PRB.UL.Avail"),
           ("1526727378", "L.Traffic.User.Avg"), ("1526727379", "L.Traffic.User.Max"),
           ("1526728969", "L.Traffic.ActiveUser.DL.Avg"), ("1526728970", "L.Traffic.ActiveUser.DL.Max"),
           ("1526728972", "L.Traffic.ActiveUser.UL.Avg"),
           ("1526728261", "L.Thrp.bits.DL"), ("1526728259", "L.Thrp.bits.UL")],
    "5G": [("1911816540", "N.PRB.DL.Used.Avg"), ("1911816679", "N.PRB.DL.Avail.Avg"),
           ("1911816541", "N.PRB.UL.Used.Avg"), ("1911816582", "N.PRB.UL.Avail.Avg"),
           ("1911816771", "N.User.RRCConn.Avg"), ("1911816772", "N.User.RRCConn.Max"),
           ("1911816643", "N.ThpVol.DL"), ("1911816645", "N.ThpVol.UL")],
}

_SHEET = re.compile(r"(<sheet name=\"([^\"]*)\".*?</sheet>)", re.S)
_OBJ = re.compile(r"<objectViewType[^>]*/>\s*<objectInstance>.*?</checkedObjects>", re.S)
_DATE = re.compile(r'<date beginDate="[^"]*" endDate="[^"]*"/>')
_RANGE = re.compile(r'dateRangeEnum="\w+"')
OBJ_TECH = {"LTECell": "4G", "NRCell": "5G"}


def template_for(preset: str, ip: str) -> Path | None:
    m = PRESETS[preset]
    f = m.get(ip, m.get("*"))
    return TPL / f if f else None


def techs_of(preset: str) -> list[str]:
    if not any(PRESETS[preset].values()):
        return ["4G", "5G"]
    out = set()
    for f in filter(None, PRESETS[preset].values()):
        for _, obj in re.findall(r'<sheet name="([^"]*)".*?<objType objTypeId="([^"]+)"', (TPL / f).read_text("utf-8"), re.S):
            if obj in OBJ_TECH:
                out.add(OBJ_TECH[obj])
    return sorted(out)


def sheets_of(preset: str) -> list[tuple[str, str]]:
    """[(nama sheet, grain)] dari template pertama preset — untuk ditampilkan di UI."""
    f = next((x for x in PRESETS[preset].values() if x), None)
    if not f:
        return [("4G", "HOUR"), ("5G", "HOUR")]
    out = []
    for m in _SHEET.finditer((TPL / f).read_text("utf-8")):
        g = re.search(r'timeDimType="(\w+)"', m.group(1))
        out.append((m.group(2), g.group(1) if g else "?"))
    return out


def _ringkas_counter(names: list[str]) -> str:
    """['L.ChMeas.CQI.DL.0' … '.15', 'L.ChMeas.RI.Rank1' … ] → 'CQI.DL.0–15, RI.Rank1–4, …'."""
    grp: dict[str, list] = {}
    for n in names:
        short = re.sub(r"^[LN]\.(ChMeas\.|Traffic\.)?", "", n)
        m = re.fullmatch(r"(.*?\D)(\d+)", short)
        k, v = (m.group(1), int(m.group(2))) if m else (short, None)
        grp.setdefault(k, []).append(v)
    out = []
    for k, vs in grp.items():
        nums = sorted(v for v in vs if v is not None)
        out.append(f"{k}{nums[0]}–{nums[-1]}" if len(nums) > 1 else f"{k}{nums[0]}" if nums else k)
    return ", ".join(out)


def summary_of(preset: str) -> list[tuple[str, str, int, str]]:
    """[(sheet, grain, jumlah counter, ringkasan counter)] dari template pertama preset — baris info UI."""
    preset = canonical(preset) or preset
    f = next((x for x in PRESETS.get(preset, {}).values() if x), None)
    if not f:
        return [(t, "HOUR", len(rows), _ringkas_counter([n for _, n in rows])) for t, rows in PRB_USER.items()]
    out = []
    for m in _SHEET.finditer((TPL / f).read_text("utf-8")):
        g = re.search(r'timeDimType="(\w+)"', m.group(1))
        names = re.findall(r'<counter [^>]*name="([^"]+)"', m.group(1))
        out.append((m.group(2), g.group(1) if g else "?", len(names), _ringkas_counter(names)))
    return out


def _objects(tech: str, cells, begin: str, end: str) -> str:
    """Blok objectViewType…checkedObjects untuk mode cell, dari pembangkit yang sama dengan tab lanjutan."""
    lines = B._sheet_xml("x", tech, [], cells, "cell", begin, end)
    txt = "\n".join(lines)
    m = _OBJ.search(txt)
    return m.group(0)


def retarget(text: str, cells_by_tech: dict, begin: str, end: str) -> tuple[str, list[str]]:
    """Ganti objek + tanggal tiap sheet. Sheet cell tanpa cell di IP ini dibuang (PRS menolak objek kosong).
    Kembalikan (xml, catatan)."""
    notes, out, pos = [], [], 0
    kept = 0
    for m in _SHEET.finditer(text):
        sheet, name = m.group(1), m.group(2)
        obj = re.search(r'<objType objTypeId="([^"]+)"', sheet).group(1)
        tech = OBJ_TECH.get(obj)
        out.append(text[pos:m.start()])
        pos = m.end()
        sheet = _RANGE.sub('dateRangeEnum="SPECIFIED"', _DATE.sub(f'<date beginDate="{begin}" endDate="{end}"/>', sheet, 1), 1)
        # tanggal tetap + HOUR = CONTINUAL_TIME (pasangan yang dipakai template HOUR hasil ekspor server);
        # template relatif 'kemarin' (WEB_YESTERDAY) memakai SPEC_TIME_SEGMENT. DAY dibiarkan.
        sheet = re.sub(r'(timeDimType="HOUR"[^>]*queryTimeTypeEnum=")\w+(")', r"\g<1>CONTINUAL_TIME\g<2>", sheet, 1)
        if tech is None:
            notes.append(f"sheet '{name}' ({obj}): objek sector-equipment dipilih di PRS")
            out.append(sheet)
            kept += 1
            continue
        cells = cells_by_tech.get(tech) or []
        if not cells:
            notes.append(f"sheet '{name}' dibuang: tidak ada cell {tech} di server ini")
            out.append("")
            continue
        out.append(_OBJ.sub(lambda _: _objects(tech, cells, begin, end), sheet, 1))
        kept += 1
    out.append(text[pos:])
    xml = "".join(out)
    if not kept:
        raise DataTidakAda("semua sheet kosong untuk server ini")
    return re.sub(r"\n\s*\n(\s*<sheet|\s*</report>)", r"\n\1", xml), notes


def _prb_library() -> B.Library:
    lib = B.Library()
    for tech, rows in PRB_USER.items():
        for cid, name in rows:
            lib.kpis[(tech, name)] = B.Kpi(tech, name, cid, "SYSTEM_COUNTER", "PRB_USER")
    return lib


def run(preset: str, sites: list[str], exports, out_dir, begin: str, end: str, label: str | None = None,
        annotate=None) -> tuple[list[Path], Path | None]:
    """sites: Tower ID (cluster sudah diurai pemanggil). exports: [B.Export] whole-network.
    annotate(site) → teks tambahan untuk site yang tidak ditemukan (mis. status Tracker)."""
    if canonical(preset) is None:
        raise KontrakRusak(f"preset tidak dikenal: {preset}")
    preset = canonical(preset)
    if not sites:
        raise DataTidakAda("daftar site kosong")
    techs = techs_of(preset)
    have = {e.tech for e in exports}
    if not exports or not (set(techs) & have):
        raise DataTidakAda(f"belum ada whole-network export {'/'.join(techs)} — klik 'Whole-network…' di kartu XML PRS "
                           "(atau tab Data) dan pilih LTE/NR_Cell_WholeNetwork_69/197.csv")
    for k in ("begin", "end"):
        try:
            datetime.strptime((begin if k == "begin" else end), "%Y-%m-%d %H:%M")
        except ValueError:
            raise KontrakRusak(f"tanggal {k} harus 'YYYY-MM-DD HH:MM'") from None
    per, report = B.resolve_servers(exports, sites, [t for t in techs if t in have], "active", None, False)
    ips = sorted({ip for ip, _ in per}, key=lambda x: int(x) if x.isdigit() else 0)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
    base = B._safe(label or preset.split(" (")[0].replace(" · ", "_").replace(" ", "_").replace("/", "_").replace(":", ""))
    written = []
    for ip in ips:
        cells_by_tech = {t: per.get((ip, t), []) for t in techs}
        n_site = len({c.site for cs in cells_by_tech.values() for c in cs})
        tpl = template_for(preset, ip)
        # nama report unik per pembuatan: PRS menolak impor bila nama sudah ada
        rname = f"{base}_IP{ip}_{n_site}s_{stamp[4:14]}"          # mmddHHMMSS
        if tpl is None:                                     # PRB & User: dibangun dari system counter
            lib = _prb_library()
            sheets = [(t, t, [lib.get(t, n) for _, n in PRB_USER[t]], cs) for t, cs in cells_by_tech.items() if cs]
            if not sheets:
                continue
            xml = B.build_xml(rname, f"{preset} {n_site} site, dibuat {stamp}", sheets, lib, begin, end)
            notes = []
        else:
            if not tpl.exists():
                raise DataTidakAda(f"template {tpl.name} tidak ada di data/prs_templates")
            lib = B.load_library([tpl])
            text = tpl.read_text(encoding="utf-8")
            text = re.sub(r'(<report name=")[^"]*(")', rf'\g<1>{rname}\g<2>', text, 1)
            text = re.sub(r'(<report [^>]*desc=")[^"]*(")', rf'\g<1>{preset} {n_site} site, dibuat {stamp}\g<2>', text, 1)
            try:
                xml, notes = retarget(text, cells_by_tech, begin, end)
            except DataTidakAda as e:
                log.warning("IP%s: %s — dilewati", ip, e)
                continue
        for prob in B.validate_xml(xml, lib, None, ip):
            log.warning("IP%s: %s", ip, prob)
        for n in notes:
            log.info("IP%s: %s", ip, n)
        p = out_dir / f"{rname}.xml"
        p.write_text(xml, encoding="utf-8", newline="\n")
        written.append(p)
        log.info("IP%s → %s (nama report di PRS: %s) · %s", ip, p.name, rname, " · ".join(
            f"{t}: {len({c.site for c in cs})} site / {len(cs)} cell" for t, cs in cells_by_tech.items() if cs))
    found = {r["site"] for r in report if r["cell"]}
    miss = [s for s in sites if s not in found]
    for s in miss:
        log.warning("%s tidak ada di whole-network %s%s", s, "/".join(techs), f" — {annotate(s)}" if annotate else "")
    rep = None
    if report:
        rep = out_dir / f"{base}_ringkasan_{stamp}.csv"
        with rep.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(report[0]))
            w.writeheader()
            w.writerows(report)
    if not written:
        raise DataTidakAda("tidak ada XML dibuat: tidak satu pun site ditemukan di whole-network export")
    return written, rep
