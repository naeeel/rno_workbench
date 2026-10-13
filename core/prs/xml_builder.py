#!/usr/bin/env python3
"""
prs_xml_builder.py - Rakit template report PRS (XML U2020) dari:
  (1) pustaka KPI  : satu/lebih template XML yang sudah jalan (definisi user counter ikut)
  (2) daftar site  : dicocokkan ke Object Tree Export whole-network per server
                     (LTE_Cell_WholeNetwork_<ip>.csv, NR_Cell_WholeNetwork_<ip>.csv)
Hasil: SATU XML PER SERVER (IP), berisi sheet 4G dan/atau 5G sesuai KPI + site
yang ditemukan di server itu. Siap diimpor ke PRS.

Hanya stdlib. Bisa dipakai dari GUI (prs_xml_gui.py) atau CLI:

  python prs_xml_builder.py --library 5G_Nhael_ZMG.xml \
      --export LTE_Cell_WholeNetwork_69.csv NR_Cell_WholeNetwork_69.csv \
               LTE_Cell_WholeNetwrok_197.csv NR_Cell_WholeNetwork_197.csv \
      --sites JAW-JB-BDG-0399 JAW-JK-CKG-0193 \
      --kpi 4G:"Total Payload 4G (GB)" 5G:"HTI_5G Payload(GB)" \
      --begin "2026-09-01 00:00" --end "2026-09-07 23:59" --label REQ_Payload --out hasil

Aturan pencocokan site sama dengan site_template_gui.py v2: nama NE memuat
'#<SITE_ID>' yang TIDAK diikuti angka (tahan nama rusak '...#JAW-JK-TJP-0101MC',
dan JAW-JB-BKS-125 tidak cocok ke JAW-JB-BKS-1257).
"""
from __future__ import annotations

import argparse
import csv
import json
import logging
import re
import sys
import xml.etree.ElementTree as ET
from collections import OrderedDict, defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from xml.sax.saxutils import quoteattr

log = logging.getLogger("prs_xml")

# ---------------------------------------------------------------------------
# Kerangka per teknologi (diambil dari template yang sudah terbukti jalan)
# ---------------------------------------------------------------------------
TECH = {
    "4G": dict(
        neTypeId="-7", neTypeName="4GBTS", cell_obj="LTECell", cell_disp="LTE Cell",
        ne_obj="LTE", ne_attr="LTE_NAME", cell_attr="LocalCellId",
        show=[("LTE", "eNodeB", "LTE_NAME", "eNodeB Name", "1"),
              ("LTECell", "LTE Cell", "FddTddInd", "Cell FDD TDD Indication", "1"),
              ("LTECell", "LTE Cell", "CellName", "Cell Name", "1"),
              ("LTECell", "LTE Cell", "LocalCellId", "LocalCell Id", "0"),
              ("LTECell", "LTE Cell", "ENodeBFunctionName", "eNodeB Function Name", "1")],
        cell_id_cols=["localcellid", "localcellidentity", "localcell"],
        ne_cols=["enodebname"],
        grp_obj="LTECellGrp", grp_attr="LTECellGrpName",
    ),
    "5G": dict(
        neTypeId="-9", neTypeName="5GBTS", cell_obj="NRCell", cell_disp="NR Cell",
        ne_obj="NR", ne_attr="NR_NAME", cell_attr="NrCellIndex",
        show=[("NR", "gNodeB", "NR_NAME", "gNodeB Name", "1"),
              ("NRCell", "NR Cell", "CELLNAME", "Cell Name", "1"),
              ("NRCell", "NR Cell", "NrCellIndex", "NR Cell ID", "0"),
              ("NRCell", "NR Cell", "GNODEBFUNCTIONNAME", "gNodeB Function Name", "1")],
        cell_id_cols=["nrcellid", "nrcellindex", "cellid"],
        ne_cols=["gnodebname"],
        grp_obj="NRCellGrp", grp_attr="NRCellGrpName",
    ),
    # 4G per sector-equipment (ASM / RSSI per antena). Objek hanya mode 'empty' (dipilih saat run di PRS).
    "4G_SEQ": dict(
        neTypeId="-7", neTypeName="4GBTS", cell_obj="CellSEqm", cell_disp="CellSectorEQUIP",
        ne_obj="LTE", ne_attr="LTE_NAME", cell_attr="LocalCellId",
        show=[("LTE", "eNodeB", "LTE_NAME", "eNodeB Name", "1"),
              ("CellSEqm", "CellSectorEQUIP", "LocalCellId", "Local cell ID", "0"),
              ("CellSEqm", "CellSectorEQUIP", "SectorEqmId", "Sector equipment ID", "0"),
              ("CellSEqm", "CellSectorEQUIP", "eNodeBId", "eNodeB ID Configured with Sector Equipment", "0")],
        cell_id_cols=[], ne_cols=[],
    ),
}
NE_TYPE_TO_TECH = {"-7": "4G", "-9": "5G", "4GBTS": "4G", "5GBTS": "5G"}
VIEW_RULE = "sView_OSS"          # custom view U2020: All Network dipecah ke OSS=Taishan01/02/...


def view_group_name(g: str) -> str:
    """'Taishan01' -> 'OSS=Taishan01,Rule Name=sView_OSS'; nama lengkap dibiarkan."""
    g = g.strip()
    return g if "=" in g else f"OSS={g},Rule Name={VIEW_RULE}"
STATE_COLS = ["cellactivatestate", "cellactivestate"]
BAND_COLS = ["frequencyband"]
IP_RE = re.compile(r"(?:IP[_-]?|_)(\d{2,3})(?=\D*$)", re.I)


def _norm(s: str) -> str:
    return re.sub(r"[\s_\-()*]+", "", s.replace("\ufeff", "")).lower()


# ---------------------------------------------------------------------------
# 1. Pustaka KPI
# ---------------------------------------------------------------------------
@dataclass
class Kpi:
    tech: str
    name: str
    counter_id: str
    ctype: str                       # USER_COUNTER / SYSTEM_COUNTER
    source: str
    formula: str = ""                # untuk deteksi konflik antar pustaka


@dataclass
class Library:
    kpis: "OrderedDict[tuple[str, str], Kpi]" = field(default_factory=OrderedDict)
    # id user counter -> (atribut <kpi>, atribut <counter>)
    defs: dict = field(default_factory=dict)
    missing_defs: set = field(default_factory=set)

    def names(self, tech):
        return [k.name for (t, _), k in self.kpis.items() if t == tech]

    def get(self, tech, name):
        return self.kpis.get((tech, name))


def load_library(paths) -> Library:
    lib = Library()
    for p in map(Path, paths):
        root = ET.parse(p).getroot()
        uc = root.find("userCounters")
        local_defs = {}
        if uc is not None:
            for k in uc:
                for c in k.findall("counter"):
                    local_defs[c.get("id")] = (dict(k.attrib), dict(c.attrib))
        for cid, d in local_defs.items():
            if cid in lib.defs and lib.defs[cid][1].get("formula") != d[1].get("formula"):
                log.warning("Pustaka: user counter id %s (%s) beda rumus di %s — dipakai versi pertama",
                            cid, d[1].get("name"), p.name)
            lib.defs.setdefault(cid, d)
        n_new = 0
        conflicts = []
        for sh in root.iter("sheet"):
            tech = NE_TYPE_TO_TECH.get(sh.find("neTypeInfo").get("neTypeId"))
            if tech is None:
                log.warning("%s: sheet '%s' NE type tidak didukung, dilewati", p.name, sh.get("name"))
                continue
            for c in sh.findall("./counters/counter"):
                cid, name, ctype = c.get("counterId"), c.get("name"), c.get("type")
                formula = local_defs.get(cid, ({}, {}))[1].get("formula", "")
                if ctype == "USER_COUNTER" and cid not in local_defs:
                    lib.missing_defs.add(cid)
                key = (tech, name)
                if key in lib.kpis:
                    old = lib.kpis[key]
                    if old.counter_id != cid:
                        conflicts.append(f"{name} [{tech}] {old.counter_id}->{cid}")
                        log.debug("Pustaka: '%s' [%s] ada di %s (id %s) dan %s (id %s)",
                                  name, tech, old.source, old.counter_id, p.name, cid)
                    continue
                lib.kpis[key] = Kpi(tech, name, cid, ctype, p.name, formula)
                n_new += 1
        log.info("Pustaka %-55s | +%d KPI | %d definisi user counter", p.name, n_new, len(local_defs))
        if conflicts:
            log.warning("  %d KPI bernama sama tapi ID user counter beda dengan pustaka sebelumnya "
                        "(dipakai versi pustaka yang lebih dulu dimuat): %s%s", len(conflicts),
                        "; ".join(conflicts[:5]), " ..." if len(conflicts) > 5 else "")
    if lib.missing_defs:
        names = [k.name for k in lib.kpis.values() if k.counter_id in lib.missing_defs]
        log.warning("User counter TANPA definisi di pustaka (impor bisa gagal bila tak ada di server): %s", names)
    return lib


SIBLING_RE = re.compile(r"^\s*[_ ]?\(?(num|den|nom|denom|numerator|denominator)\)?$", re.I)


def expand_selection(lib: Library, tech: str, names, with_siblings: bool):
    """Tambahkan pasangan _Num/_Den bila diminta, urut seperti pustaka.
    Menangani variasi penamaan yang ada di template nyata:
      'X' -> 'X_Num','X_Den','XDen'  |  'X (Nom)' -> 'X (Denom)'
      'X (%)' / 'X (DU)' -> 'X_Den' (akhiran dalam kurung dibuang dulu)"""
    chosen = set(names)
    if with_siblings:
        allnames = lib.names(tech)
        for n in names:
            if lib.get(tech, n) is None:
                continue
            src = lib.get(tech, n).source          # pasangan harus dari template yang sama
            bases = {n, re.sub(r"\s*\((?:Nom|Denom)\)$", "", n), re.sub(r"\s*\([^()]*\)$", "", n)}
            for base in bases:
                for m in allnames:
                    if (m != n and m.startswith(base) and SIBLING_RE.match(m[len(base):])
                            and lib.get(tech, m).source == src):
                        chosen.add(m)
    unknown = [n for n in chosen if lib.get(tech, n) is None]
    if unknown:
        raise ValueError(f"KPI {tech} tidak ada di pustaka: {unknown}")
    return [n for n in lib.names(tech) if n in chosen]


def dependency_closure(lib: Library, counter_ids):
    """Semua user counter yang dibutuhkan (rekursif lewat [id] di rumus)."""
    need, stack = OrderedDict(), list(counter_ids)
    while stack:
        cid = stack.pop()
        if cid in need or cid not in lib.defs:
            continue
        need[cid] = lib.defs[cid]
        formula = lib.defs[cid][1].get("formula", "")
        stack.extend(i for i in re.findall(r"\[(\d+)\]", formula.split("#", 1)[-1])
                     if i in lib.defs)
    return need


def base_counters(lib: Library, counter_ids):
    out = set()
    for cid, (_, c) in dependency_closure(lib, counter_ids).items():
        out |= {i for i in re.findall(r"\[(\d+)\]", c.get("formula", "").split("#", 1)[-1])
                if i not in lib.defs}
    out |= {i for i in counter_ids if i not in lib.defs}
    return out


# ---------------------------------------------------------------------------
# 2. Object Tree Export whole-network
# ---------------------------------------------------------------------------
@dataclass
class Export:
    path: Path
    ip: str
    tech: str
    header: list
    cols: dict                      # peran -> nama kolom asli
    rows: list                      # (ne, cell_id, state, band) — ringkas, bukan baris penuh
    index: dict                     # TOWER-ID -> [posisi di rows]


TOWER_RE = re.compile(r"#([A-Z]{3}-[A-Z]{2}-[A-Z]{3}-\d{4})(?!\d)")


def load_export(path, ip: str | None = None, tech: str | None = None) -> Export:
    """Baca Object Tree Export (baris 1-2 meta, baris 3 header) secara streaming.
    Yang disimpan hanya 4 kolom yang dibutuhkan + indeks Tower ID, sehingga berkas
    ~190 MB cukup dibaca sekali lalu dipakai untuk banyak request."""
    path = Path(path)
    with path.open(encoding="utf-8-sig", newline="") as f:
        rdr = csv.reader(f)
        meta = [next(rdr, []), next(rdr, [])]
        header = next(rdr, [])
        meta_txt = " ".join(",".join(m) for m in meta).upper()
        if "SECTOREQUIP" in meta_txt.replace(" ", "") or "SECTOR_EQUIP" in path.name.upper():
            raise ValueError(f"{path.name}: CellSectorEQUIP bukan objek cell untuk report KPI")
        if tech is None:
            if "NR CELL" in meta_txt or "5GBTS" in meta_txt or path.name.upper().startswith("NR"):
                tech = "5G"
            elif "LTE CELL" in meta_txt or "4GBTS" in meta_txt or path.name.upper().startswith("LTE"):
                tech = "4G"
            else:
                raise ValueError(f"{path.name}: tech tidak terdeteksi dari meta {meta}")
        if ip is None:
            m = IP_RE.search(path.stem)
            if not m:
                raise ValueError(f"{path.name}: IP tidak terbaca dari nama file, isi manual")
            ip = m.group(1)
        t = TECH[tech]
        hn = [_norm(h) for h in header]

        def find(cands, required, what):
            for c in cands:
                if c in hn:
                    return hn.index(c)
            if required:
                raise ValueError(f"{path.name}: kolom {what} tidak ditemukan. Header: {header}")
            return None
        ne_i = find(t["ne_cols"], False, "NE name")
        ne_i = 0 if ne_i is None else ne_i
        cell_i = find(t["cell_id_cols"], True, "ID cell (" + "/".join(t["cell_id_cols"]) + ")")
        st_i, bd_i = find(STATE_COLS, False, "state"), find(BAND_COLS, False, "band")
        need = max(ne_i, cell_i)
        rows, index = [], defaultdict(list)
        for r in rdr:
            if len(r) <= need or not r[ne_i].strip():
                continue
            ne = r[ne_i].strip()
            rows.append((ne, r[cell_i].strip(),
                         r[st_i] if st_i is not None and st_i < len(r) else None,
                         r[bd_i].strip() if bd_i is not None and bd_i < len(r) else ""))
            for tw in set(TOWER_RE.findall(_clean(ne).upper())):
                index[tw].append(len(rows) - 1)
    cols = {"ne": header[ne_i], "cell": header[cell_i],
            "state": header[st_i] if st_i is not None else "-",
            "band": header[bd_i] if bd_i is not None else "-"}
    ex = Export(path, ip, tech, header, cols, rows, dict(index))
    log.info("Export %-40s | IP%s %s | %9d baris | %6d tower | NE='%s' cell='%s' state=%s band=%s",
             path.name, ip, tech, len(rows), len(index), cols["ne"], cols["cell"], cols["state"], cols["band"])
    return ex


def _clean(s: str) -> str:
    return re.sub(r"[\s\u00a0\u200b\ufeff]+", " ", s).strip()


def site_pattern(site: str):
    return re.compile("#" + re.escape(_clean(site).upper()) + r"(?!\d)")


def is_active(state: str | None):
    if state is None:
        return None
    s = state.strip().upper()
    if "DEACTIVE" in s or "INACTIVE" in s:
        return False
    if s.endswith("ACTIVE"):
        return True
    return None


@dataclass
class Cell:
    site: str
    ne: str
    cell_id: str
    active: bool | None
    band: str


def find_cells(ex: Export, sites):
    """{site: [Cell]}. Site berformat Tower ID baku dicari lewat indeks (cepat);
    format lain (jarang) dicari dengan pola '#<site>' tak diikuti angka."""
    out = defaultdict(list)
    slow = []
    for s in sites:
        if TOWER_RE.fullmatch("#" + s):
            for i in ex.index.get(s, []):
                ne, cid, st, bd = ex.rows[i]
                out[s].append(Cell(s, ne, cid, is_active(st), bd))
        else:
            slow.append((s, site_pattern(s)))
    if slow:
        for ne, cid, st, bd in ex.rows:
            up = _clean(ne).upper()
            for s, p in slow:
                if p.search(up):
                    out[s].append(Cell(s, ne, cid, is_active(st), bd))
    return out


def resolve_servers(exports, sites, techs, dual_policy="active", bands=None, drop_inactive=False):
    """Tentukan cell per (ip, tech). Kembalikan (objek, laporan per site)."""
    per = defaultdict(list)                      # (ip, tech) -> [Cell]
    report = []
    for tech in techs:
        found = {}                               # site -> {ip: [Cell]}
        for ex in (e for e in exports if e.tech == tech):
            for s, cells in find_cells(ex, sites).items():
                if bands:
                    cells = [c for c in cells if c.band in bands]
                found.setdefault(s, {}).setdefault(ex.ip, []).extend(cells)
        for s in sites:
            by_ip = {ip: c for ip, c in found.get(s, {}).items() if c}
            pick = list(by_ip)
            note = ""
            if not by_ip:
                note = "tidak ditemukan di server mana pun"
            elif len(by_ip) > 1:
                act = {ip: sum(1 for c in cs if c.active) for ip, cs in by_ip.items()}
                if dual_policy == "active":
                    pick = [ip for ip, n in act.items() if n > 0] or list(by_ip)
                elif dual_policy == "first":
                    pick = [sorted(by_ip)[0]]
                note = "ada di >1 server " + ", ".join(
                    f"IP{ip}: {len(by_ip[ip])} cell/{act[ip]} aktif" for ip in sorted(by_ip)) \
                    + f" -> dipakai {'+'.join('IP' + p for p in sorted(pick))}"
            for ip in pick:
                cells = by_ip[ip]
                if drop_inactive:
                    cells = [c for c in cells if c.active is not False]
                per[(ip, tech)].extend(cells)
            for ip, cs in by_ip.items():
                report.append(dict(site=s, tech=tech, ip=ip, dipakai=ip in pick,
                                   cell=len(cs), aktif=sum(1 for c in cs if c.active),
                                   nonaktif=sum(1 for c in cs if c.active is False),
                                   ne=len({c.ne for c in cs}),
                                   band=" ".join(sorted({c.band for c in cs if c.band})),
                                   catatan=note))
            if not by_ip:
                report.append(dict(site=s, tech=tech, ip="", dipakai=False, cell=0, aktif=0,
                                   nonaktif=0, ne=0, band="", catatan=note))
    return per, report


# ---------------------------------------------------------------------------
# 3. Tulis XML
# ---------------------------------------------------------------------------
def _attrs(d: dict) -> str:
    return " ".join(f"{k}={quoteattr(str(v))}" for k, v in d.items())


def _sheet_xml(name, tech, kpis, cells, mode, begin, end, groups=(), grain="HOUR", date_mode="SPECIFIED",
               show=None):
    """mode: cell | ne | view (grup custom view OSS) | empty (objek dipilih saat run).
    grain: HOUR | DAY.  date_mode: SPECIFIED | WEB_YESTERDAY (relatif, untuk template harian)."""
    t = TECH[tech]
    if tech == "4G_SEQ" and mode != "empty":
        raise ValueError("CellSectorEQUIP hanya didukung mode 'empty' (pilih objek di PRS)")
    if mode == "view" and not groups:
        raise ValueError("mode 'view' butuh minimal satu grup (mis. Taishan01)")
    L = []
    a = L.append
    a(f'    <sheet name={quoteattr(name)} sheetType="NORMAL_TO_C" tableChartShowMode="TABLEANDCHART">')
    a(f'      <neTypeInfo neTypeId="{t["neTypeId"]}" neTypeName="{t["neTypeName"]}" vendorId="1048576" verndorName="Huawei"/>')
    a('      <objectCondition>')
    for tag in ("objType", "queryObjDimTypeId", "objTypeForObjTree"):
        a(f'        <{tag} objTypeId="{t["cell_obj"]}" displayName="{t["cell_disp"]}"/>')
    a('        <objectViewType viewType="BYVIEW" viewName="OSS"/>' if mode == "view"
      else '        <objectViewType viewType="BYLEVEL" viewName="0"/>')
    ne_order = list(OrderedDict.fromkeys(c.ne for c in cells))
    a('        <objectInstance>')
    if mode in ("view", "empty"):
        if mode == "view":
            gnames = [view_group_name(g) for g in groups]
            for blk in ("objectInstance", "checkedObjects"):
                if blk == "checkedObjects":
                    a('        <checkedObjects>')
                a(f'          <objType objTypeId="{t["grp_obj"]}">')
                a('            <attrs>')
                a(f'              <attr objTypeId="{t["grp_obj"]}" name="{t["grp_attr"]}" valueType="7"/>')
                a('            </attrs>')
                a('            <instances>')
                for g in gnames:
                    at = ({t["grp_attr"]: g, "parentGrpName": "-1"} if blk == "objectInstance"
                          else {"selectStat": "ALL_SELECT", t["grp_attr"]: g})
                    a(f'              <object {_attrs(at)}/>')
                a('            </instances>')
                a('          </objType>')
                a('        </objectInstance>' if blk == "objectInstance" else '        </checkedObjects>')
        else:
            a('          <objType objTypeId="PLMN">')
            a('          </objType>')
            a('        </objectInstance>')
            a('        <checkedObjects>')
            a('        </checkedObjects>')
        L += _tail(t, kpis, begin, end, grain, date_mode, show)
        return L
    if mode == "cell":
        a(f'          <objType objTypeId="{t["cell_obj"]}">')
        a('            <attrs>')
        a(f'              <attr objTypeId="{t["ne_obj"]}" name="{t["ne_attr"]}" valueType="7"/>')
        a(f'              <attr objTypeId="{t["cell_obj"]}" name="{t["cell_attr"]}" valueType="0"/>')
        a(f'              <attr objTypeId="{t["cell_obj"]}" name="OBJID" valueType="0"/>')
        a('            </attrs>')
        a('            <instances>')
        seen = set()
        for c in cells:
            if (c.ne, c.cell_id) in seen:
                continue
            seen.add((c.ne, c.cell_id))
            a(f'              <object {_attrs({t["ne_attr"]: c.ne, t["cell_attr"]: c.cell_id, "OBJID": "0", "parentGrpName": "-1"})}/>')
    else:
        a(f'          <objType objTypeId="{t["ne_obj"]}">')
        a('            <attrs>')
        a(f'              <attr objTypeId="{t["ne_obj"]}" name="{t["ne_attr"]}" valueType="7"/>')
        a('            </attrs>')
        a('            <instances>')
        for ne in ne_order:
            a(f'              <object {_attrs({t["ne_attr"]: ne, "parentGrpName": "-1"})}/>')
    a('            </instances>')
    a('          </objType>')
    a('        </objectInstance>')
    a('        <checkedObjects>')
    a(f'          <objType objTypeId="{t["ne_obj"]}">')
    a('            <attrs>')
    a(f'              <attr objTypeId="{t["ne_obj"]}" name="{t["ne_attr"]}" valueType="7"/>')
    a('            </attrs>')
    a('            <instances>')
    stat = "PART_SELECT" if mode == "cell" else "ALL_SELECT"
    for ne in ne_order:
        a(f'              <object {_attrs({"selectStat": stat, t["ne_attr"]: ne})}/>')
    a('            </instances>')
    a('          </objType>')
    a('        </checkedObjects>')
    L += _tail(t, kpis, begin, end, grain, date_mode, show)
    return L


def _tail(t, kpis, begin, end, grain="HOUR", date_mode="SPECIFIED", show=None):
    """show: daftar kolom identitas (objectTypeId, objectTypeName, attrName, colName, dataType);
    default per tech, bisa diganti agar sama dengan template sumber."""
    L = []
    a = L.append
    a('        <showAttr>')
    for i, sa in enumerate(show or t["show"]):
        oid, oname, attr, col, dt = sa[:5]
        tb, gr = (list(sa[5:7]) + ["1", "1"])[:2]
        a(f'          <attr objectTypeId="{oid}" objectTypeName="{oname}" attrName="{attr}" '
          f'colName="{col}" dataType="{dt}" colIndex="{i}" isShowTable="{tb}" isShowGraph="{gr}"/>')
    a('        </showAttr>')
    a('        <objectFilter>')
    a('        </objectFilter>')
    a('      </objectCondition>')
    a('      <counters>')
    for k in kpis:
        a(f'        <counter {_attrs({"counterId": k.counter_id, "name": k.name, "alias": "", "type": k.ctype})}/>')
    a('      </counters>')
    g = grain.upper()
    dim, dname = ("DAY", "Day") if g == "DAY" else ("HOUR", "Hour")
    qt = "CONTINUAL_TIME" if (g == "HOUR" and date_mode == "SPECIFIED") else "SPEC_TIME_SEGMENT"
    a(f'      <timeCondition timeDimType="{dim}" timeDimName="{dname}" queryTimeTypeEnum="{qt}" showTimeSplit="false" customTimeDetail="">')
    a(f'        <dateRange dateRangeEnum="{date_mode}">')
    a(f'          <date beginDate="{begin}" endDate="{end}"/>')
    a('          <offset offsetUnit="DAY" offsetBegin="0" offsetEnd="0"/>')
    a('          <compareSpan span="0"/>')
    a('        </dateRange>')
    a('        <timeRange timeRangeTypeEnum="ALL_TIMESEG" selectedHour="0" busyRuleId="-1"/>')
    a('      </timeCondition>')
    a('      <charts chartColumn="2" legendWidth="0">')
    a('      </charts>')
    a('      <filter simple="true"/>')
    a('      <topN counterId="-1" op="LT" value="0"/>')
    a('      <benchMarkId id="-1"/>')
    a('      <database queryMode="SQL" sqlText=""/>')
    a('    </sheet>')
    return L


def build_xml(report_name, desc, sheets, lib: Library, begin, end, mode="cell",
              path="\\", common_time=True) -> str:
    """sheets: list of (sheet_name, tech, [Kpi], [Cell]) atau (..., opts) dengan opts
    {mode, groups, grain, date_mode, begin, end} untuk mengatur tiap sheet sendiri."""
    L = ['<?xml version="1.0" encoding="utf-8"?>', '<root version="2.0">',
         f'  <report name={quoteattr(report_name)} path={quoteattr(path)} commonObj="false" '
         f'commonTime="{"true" if common_time else "false"}" desc={quoteattr(desc)}>']
    all_ids = []
    for sh in sheets:
        name, tech, kpis, cells = sh[:4]
        o = sh[4] if len(sh) > 4 else {}
        L += _sheet_xml(name, tech, kpis, cells, o.get("mode", mode), o.get("begin", begin), o.get("end", end),
                        o.get("groups", ()), o.get("grain", "HOUR"), o.get("date_mode", "SPECIFIED"),
                        o.get("show"))
        all_ids += [k.counter_id for k in kpis]
    L.append('  </report>')
    L.append('  <userCounters>')
    for cid, (kattr, cattr) in dependency_closure(lib, all_ids).items():
        L.append(f'    <kpi {_attrs(kattr)}>')
        L.append(f'      <counter {_attrs(cattr)}/>')
        L.append('    </kpi>')
    L.append('  </userCounters>')
    L.append('</root>')
    return "\n".join(L) + "\n"


def validate_xml(text: str, lib: Library, catalog=None, ip=None):
    """Periksa XML hasil: parse ulang, semua user counter terdefinisi, counter dasar ada di IP."""
    root = ET.fromstring(text)
    defs = {c.get("id") for k in root.find("userCounters") for c in k.findall("counter")}
    problems = []
    for sh in root.iter("sheet"):
        for c in sh.findall("./counters/counter"):
            if c.get("type") == "USER_COUNTER" and c.get("counterId") not in defs:
                problems.append(f"[{sh.get('name')}] '{c.get('name')}' user counter tanpa definisi")
    for k in root.find("userCounters"):
        for c in k.findall("counter"):
            for i in re.findall(r"\[(\d+)\]", c.get("formula", "").split("#", 1)[-1]):
                if i in lib.defs and i not in defs:
                    problems.append(f"'{c.get('name')}' memanggil user counter {i} yang tidak ikut")
    if catalog and ip:
        ids = [c.get("counterId") for sh in root.iter("sheet") for c in sh.findall("./counters/counter")]
        miss = sorted({catalog["name"].get(i, i) for i in base_counters(lib, ids)
                       if i not in lib.missing_defs and ip not in catalog["ip"].get(i, set())})
        if miss:
            problems.append(f"counter tidak tersedia di IP{ip}: {miss}")
    return problems


def load_catalog(path):
    cat = {"name": {}, "ip": defaultdict(set)}
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            cat["name"][r["KPI ID"]] = r["KPI Name"]
            cat["ip"][r["KPI ID"]].add(re.sub(r"\D", "", r["IP"]))
    return cat


# ---------------------------------------------------------------------------
# 3b. Rinjani: cluster -> site, ID lama SF -> New XL ID
# ---------------------------------------------------------------------------
RINJANI_SHEET = "RINJANI Sitelist DB"
PRS_MAX_KPI = 300            # batas "selected KPI" per report di PRS
CLUSTER_RE = re.compile(r"^H_\d{2}\.\d{2}_CL\d+_", re.I)


@dataclass
class Rinjani:
    path: Path
    cluster_col: str
    tower_cluster: dict          # New XL ID -> cluster
    cluster_towers: dict         # cluster(UPPER) -> [New XL ID]
    cluster_name: dict           # cluster(UPPER) -> nama asli
    old_to_tower: dict           # Site ID lama (NJKT_1798, ...) -> New XL ID
    tower_info: dict             # New XL ID -> {operator, keepdrop}


def _rinjani_rows(path: Path):
    """Baris sheet RINJANI Sitelist DB sebagai dict. Header dicari (baris yang
    memuat 'New XL ID'), bukan diasumsikan di baris 5. Hasil disimpan sebagai
    cache CSV di samping berkas; dipakai ulang selama berkas sumber tidak berubah."""
    cache = path.with_name(path.stem + ".rinjani_cache.csv")
    if cache.exists() and cache.stat().st_mtime >= path.stat().st_mtime:
        with cache.open(encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f)), True
    if path.suffix.lower() in (".csv", ".txt"):
        return _rinjani_csv(path), False
    try:
        from openpyxl import load_workbook
    except ImportError as e:
        raise ValueError("openpyxl dibutuhkan untuk membaca Rinjani .xlsx") from e
    wb = load_workbook(path, read_only=True, data_only=True)
    if RINJANI_SHEET not in wb.sheetnames:
        raise ValueError(f"{path.name}: sheet '{RINJANI_SHEET}' tidak ada ({wb.sheetnames})")
    it = wb[RINJANI_SHEET].iter_rows(values_only=True)
    header = None
    for _ in range(15):
        r = next(it, None)
        if r is None:
            break
        if any(str(x).strip() == "New XL ID" for x in r if x is not None):
            header = [re.sub(r"\s+", " ", str(x)).strip() if x is not None else f"col{i}" for i, x in enumerate(r)]
            break
    if header is None:
        raise ValueError(f"{path.name}: header 'New XL ID' tidak ditemukan di 15 baris pertama")
    rows = [dict(zip(header, ["" if v is None else str(v) for v in r])) for r in it if r and r[1] is not None]
    wb.close()
    try:
        with cache.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=header)
            w.writeheader()
            w.writerows(rows)
    except OSError:
        pass
    return rows, False


def _rinjani_csv(path: Path) -> list[dict]:
    """Rinjani diekspor ke CSV (uji Windows 8 Okt): header = baris pertama yang memuat 'New XL ID'
    dalam 15 baris; pemisah koma/titik koma/tab dikenali; utf-8 lalu cp1252."""
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    lines = text.splitlines()
    try:
        dialect = csv.Sniffer().sniff("\n".join(lines[:20]), delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    rd = list(csv.reader(lines, dialect))
    for i, r in enumerate(rd[:15]):
        if any(str(x).strip() == "New XL ID" for x in r):
            header = [re.sub(r"\s+", " ", str(x)).strip() or f"col{j}" for j, x in enumerate(r)]
            return [dict(zip(header, row)) for row in rd[i + 1:] if row and any(c.strip() for c in row)]
    raise ValueError(f"{path.name}: header 'New XL ID' tidak ditemukan di 15 baris pertama (CSV)")


def load_rinjani(path, cluster_col: str = "HTI Cluster Name") -> Rinjani:
    path = Path(path)
    rows, cached = _rinjani_rows(path)
    if not rows:
        raise ValueError(f"{path.name}: sheet kosong")
    if cluster_col not in rows[0]:
        raise ValueError(f"kolom cluster '{cluster_col}' tidak ada; pilihan: "
                         f"{[k for k in rows[0] if 'Cluster' in k]}")
    kd = next((k for k in rows[0] if k.startswith("HTI Keep/ Drop Update")), None)
    tc, ct, cn, old, info = {}, defaultdict(list), {}, {}, {}
    alt = "Cluster Name" if cluster_col != "Cluster Name" else "HTI Cluster Name"
    for r in rows:
        t = _clean(r.get("New XL ID", "")).upper()
        if not TOWER_RE.fullmatch("#" + t):          # 'X' dan placeholder lain
            continue
        cl = _clean(r.get(cluster_col, "")) or _clean(r.get(alt, ""))
        tc[t] = cl
        if cl:
            ct[cl.upper()].append(t)
            cn[cl.upper()] = cl
        sid = _clean(r.get("Site ID", "")).upper()
        if sid and sid != t:
            old[sid] = t
        info[t] = {"operator": r.get("Operator", ""), "keepdrop": r.get(kd, "") if kd else ""}
    log.info("Rinjani %s%s | %d tower | %d cluster (%s) | %d ID lama SF",
             path.name, " (cache)" if cached else "", len(tc), len(ct), cluster_col, len(old))
    return Rinjani(path, cluster_col, tc, dict(ct), cn, old, info)


def expand_site_tokens(tokens, rj: Rinjani | None):
    """Token daftar site -> Tower ID. Token boleh: Tower ID, ID lama SF
    (NJKT_1798), atau nama cluster (H_32.15_CL22_Karawang). Tak pernah menebak:
    token yang tidak dikenali tetap diteruskan apa adanya dan dicatat."""
    out, notes = [], []
    for raw in tokens:
        tok = _clean(raw)
        if not tok:
            continue
        up = tok.upper()
        if rj and CLUSTER_RE.match(tok):
            towers = rj.cluster_towers.get(up)
            if not towers:
                notes.append(f"cluster tidak dikenal: {tok}")
                continue
            out += towers
            notes.append(f"cluster {rj.cluster_name[up]} -> {len(towers)} site")
        elif rj and up in rj.old_to_tower and not TOWER_RE.fullmatch("#" + up):
            out.append(rj.old_to_tower[up])
            notes.append(f"{tok} -> {rj.old_to_tower[up]} (ID lama)")
        else:
            out.append(up)
    for n in notes[:30]:
        log.info("  ekspansi: %s", n)
    if len(notes) > 30:
        log.info("  ekspansi: ... %d lagi", len(notes) - 30)
    return list(OrderedDict.fromkeys(out))


# ---------------------------------------------------------------------------
# 4. Orkestrasi
# ---------------------------------------------------------------------------
def _safe(s):
    return re.sub(r"[^A-Za-z0-9\-]+", "_", s).strip("_")


def _lib_spec(library_paths):
    """[(path, ip|None)] dari 'path' atau 'ip=path' / (path, ip)."""
    out = []
    for x in library_paths or []:
        if isinstance(x, (tuple, list)):
            out.append((str(x[0]), (str(x[1]) if x[1] not in (None, "") else None)))
        elif re.match(r"^\d{2,3}=", str(x)):
            ip, _, path = str(x).partition("=")
            out.append((path, ip))
        else:
            out.append((str(x), None))
    return out


def libraries_for(library_paths, ips):
    """Pustaka per IP: pustaka khusus IP itu dimuat LEBIH DULU (menang saat nama
    sama), lalu pustaka umum. Penting karena ID user counter berbeda antar server."""
    spec = _lib_spec(library_paths)
    cache, out = {}, {}
    for ip in ips:
        order = tuple([p for p, i in spec if i == ip] + [p for p, i in spec if i is None])
        if not order:
            continue
        if order not in cache:
            log.info("Memuat pustaka untuk IP%s: %s", ip, ", ".join(Path(p).name for p in order))
            cache[order] = load_library(order)
        out[ip] = cache[order]
    return out


def run(library_paths, export_paths, sites, kpi_sel, out_dir, label, begin, end,
        mode="cell", with_siblings=True, dual_policy="active", bands=None,
        drop_inactive=False, catalog_path=None, exports=None, lib=None, rinjani=None):
    """kpi_sel: {'4G': [nama...], '5G': [nama...]} (tech tanpa KPI = tidak dibuat).
    library_paths: 'file.xml' (semua IP) atau '69=file.xml' / (file, '69') (khusus IP)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    rj = load_rinjani(rinjani) if isinstance(rinjani, (str, Path)) else rinjani
    sites = expand_site_tokens(sites, rj)
    if not sites:
        raise ValueError("Daftar site kosong")
    if rj:
        unk = [x for x in sites if x not in rj.tower_cluster]
        if unk:
            log.warning("%d site tidak ada di Rinjani (cluster kosong di ringkasan): %s%s", len(unk),
                        ", ".join(unk[:10]), " ..." if len(unk) > 10 else "")
    kpi_sel = {t: list(n) for t, n in kpi_sel.items() if n}
    if not kpi_sel:
        raise ValueError("Belum ada KPI dipilih")
    exports = exports or [load_export(p) for p in export_paths]
    no_src = [t for t in kpi_sel if not any(e.tech == t for e in exports)]
    if no_src:
        raise ValueError(f"Tidak ada whole-network export untuk {no_src}")
    per, report = resolve_servers(exports, sites, list(kpi_sel), dual_policy, bands, drop_inactive)
    ips = sorted({ip for ip, _ in per}, key=lambda x: int(x) if x.isdigit() else 0)
    libs = {ip: lib for ip in ips} if lib is not None else libraries_for(library_paths, ips)
    catalog = load_catalog(catalog_path) if catalog_path else None
    for tech, names in kpi_sel.items():
        nowhere = [n for n in names if not any(L.get(tech, n) for L in libs.values())]
        if nowhere and libs:
            raise ValueError(f"KPI {tech} tidak ada di pustaka mana pun: {nowhere}")

    stamp = datetime.now().strftime("%Y%m%d%H%M%S")
    written = []
    for ip in ips:
        L = libs.get(ip)
        if L is None:
            log.error("IP%s: tidak ada pustaka KPI untuk server ini — dilewati", ip)
            continue
        sheets = []
        for tech in ("5G", "4G"):
            cells = per.get((ip, tech), [])
            if tech not in kpi_sel or not cells:
                continue
            ok = [n for n in kpi_sel[tech] if L.get(tech, n)]
            miss = [n for n in kpi_sel[tech] if not L.get(tech, n)]
            if miss:
                log.warning("IP%s %s: KPI tidak ada di pustaka server ini, dilewati: %s", ip, tech, miss)
            if not ok:
                continue
            names = expand_selection(L, tech, ok, with_siblings)
            log.info("IP%s KPI %s (%d): %s%s", ip, tech, len(names), ", ".join(names[:15]),
                     f" ... +{len(names) - 15}" if len(names) > 15 else "")
            sheets.append((tech, tech, [L.get(tech, n) for n in names], cells))
        if not sheets:
            continue
        n_kpi = sum(len(k) for _, _, k, _ in sheets)
        log.info("IP%s: %d KPI terpilih (batas PRS %d)", ip, n_kpi, PRS_MAX_KPI)
        if n_kpi > PRS_MAX_KPI:
            raise ValueError(f"IP{ip}: {n_kpi} KPI melebihi batas PRS {PRS_MAX_KPI} per report — "
                             f"kurangi KPI atau matikan 'Sertakan _Num/_Den'")
        n_sites = len({c.site for _, _, _, cs in sheets for c in cs})
        rname = f"{_safe(label)}_IP{ip}_{n_sites}s_{stamp[4:14]}"   # unik (mmddHHMMSS): PRS menolak nama yang sudah ada
        desc = f"{'+'.join(s[1] for s in sheets)} {n_sites} site, dibuat {stamp}"
        xml = build_xml(rname, desc, sheets, L, begin, end, mode)
        for prob in validate_xml(xml, L, catalog, ip):
            log.warning("IP%s: %s", ip, prob)
        path = out_dir / f"{rname}.xml"
        path.write_text(xml, encoding="utf-8", newline="\n")
        written.append(path)
        log.info("OUTPUT IP%s: %s | %s", ip, path.name, " | ".join(
            f"{t}: {len(k)} KPI, {len({c.ne for c in cs})} NE, {len(cs)} cell" for _, t, k, cs in sheets))
    if not report:
        return written, None

    if rj:
        for r in report:
            r["cluster"] = rj.tower_cluster.get(r["site"], "")
            inf = rj.tower_info.get(r["site"], {})
            r["operator"], r["keep_drop"] = inf.get("operator", ""), inf.get("keepdrop", "")
    rep = out_dir / f"{_safe(label)}_ringkasan_{stamp}.csv"
    with rep.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(report[0]))
        w.writeheader()
        w.writerows(report)
    found_any = {r["site"] for r in report if r["cell"]}
    for tech in kpi_sel:
        miss_t = [r["site"] for r in report if r["tech"] == tech and not r["cell"]]
        if miss_t:
            log.info("%s: %d/%d site tanpa cell %s (contoh: %s%s)", tech, len(miss_t), len(sites), tech,
                     ", ".join(miss_t[:10]), " ..." if len(miss_t) > 10 else "")
    miss = [s for s in sites if s not in found_any]
    if miss:
        if rj:
            drop = [x for x in miss if rj.tower_info.get(x, {}).get("keepdrop", "").lower().startswith("drop")]
            keep = [x for x in miss if x not in drop]
            if drop:
                log.info("%d site Drop (Rinjani) tidak punya cell di export — wajar bila sudah dismantle", len(drop))
            if keep:
                log.warning("%d site non-Drop TIDAK ADA di export mana pun: %s", len(keep), ", ".join(keep))
        else:
            log.warning("%d site TIDAK ADA di export mana pun (4G maupun 5G): %s", len(miss), ", ".join(miss))
    dual = sorted({(r["site"], r["tech"]) for r in report if r["catatan"].startswith("ada di >1")})
    for s, t in dual:
        log.warning("%s [%s] %s", s, t, next(r["catatan"] for r in report if r["site"] == s and r["tech"] == t))
    log.info("Ringkasan: %s", rep.name)
    return written, rep


def run_view(library_paths, kpi_sel, groups, out_dir, label, begin, end, grain="DAY",
             date_mode="WEB_YESTERDAY", ip=None, with_siblings=True, catalog_path=None, report_path="\\"):
    """Template seluruh jaringan lewat custom view (OSS=Taishan01/02/..., Rule sView_OSS).
    Tidak butuh daftar site maupun whole-network export. Counter L.CellSectorEQUIP.* otomatis
    masuk sheet CellSectorEQUIP (objek dipilih saat run, karena objek ini tidak ada di grup view)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    groups = [g for g in (groups or []) if g.strip()]
    if not groups:
        raise ValueError("Mode view butuh minimal satu grup, mis. Taishan01")
    libs = libraries_for(library_paths, [ip] if ip else [None]) if ip else {None: load_library(
        [p for p, _ in _lib_spec(library_paths)])}
    L = libs.get(ip) if ip else libs[None]
    if L is None:
        raise ValueError(f"Tidak ada pustaka untuk IP{ip}")
    sheets = []
    for tech in ("5G", "4G"):
        names = [n for n in kpi_sel.get(tech, []) if n]
        if not names:
            continue
        miss = [n for n in names if not L.get(tech, n)]
        if miss:
            raise ValueError(f"KPI {tech} tidak ada di pustaka: {miss}")
        names = expand_selection(L, tech, names, with_siblings)
        seq = [n for n in names if n.startswith("L.CellSectorEQUIP.")]
        cell = [n for n in names if n not in seq]
        o = dict(grain=grain, date_mode=date_mode)
        if cell:
            sheets.append((tech, tech, [L.get(tech, n) for n in cell], [], dict(o, mode="view", groups=groups)))
            log.info("Sheet %s: %d KPI, grup %s", tech, len(cell), ", ".join(view_group_name(g) for g in groups))
        if seq:
            sheets.append(("ASM", "4G_SEQ", [L.get(tech, n) for n in seq], [], dict(o, mode="empty")))
            log.info("Sheet ASM (CellSectorEQUIP): %d KPI, objek dipilih saat run di PRS", len(seq))
    if not sheets:
        raise ValueError("Belum ada KPI dipilih")
    n_kpi = sum(len(k) for _, _, k, _, _ in sheets)
    log.info("%d KPI terpilih (batas PRS %d) | %s, tanggal %s", n_kpi, PRS_MAX_KPI, grain,
             "kemarin (relatif)" if date_mode == "WEB_YESTERDAY" else f"{begin} s/d {end}")
    if n_kpi > PRS_MAX_KPI:
        raise ValueError(f"{n_kpi} KPI melebihi batas PRS {PRS_MAX_KPI} per report")
    rname = _safe(label) + (f"_IP{ip}" if ip else "")
    xml = build_xml(rname, f"view {'+'.join(groups)}", sheets, L, begin, end, path=report_path,
                    common_time=len({(o['grain'], o['date_mode']) for *_, o in sheets}) == 1)
    catalog = load_catalog(catalog_path) if catalog_path else None
    for prob in validate_xml(xml, L, catalog, ip):
        log.warning("%s", prob)
    path = out_dir / f"{rname}_{datetime.now():%Y%m%d%H%M%S}.xml"
    path.write_text(xml, encoding="utf-8", newline="\n")
    log.info("OUTPUT: %s", path.name)
    return path


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--library", nargs="+", required=True,
                    help="template XML sumber KPI; awali '69=' agar khusus server itu (mis. 69=A.xml 197=B.xml)")
    ap.add_argument("--export", nargs="*", default=[], help="LTE/NR_Cell_WholeNetwork_<ip>.csv (tidak perlu di mode view)")
    ap.add_argument("--sites", nargs="*", default=[])
    ap.add_argument("--sites-file", help="txt/csv, satu Site ID per baris (kolom pertama)")
    ap.add_argument("--kpi", nargs="+", required=True, help='format TECH:"Nama KPI", mis. 5G:"HTI_5G Payload(GB)"')
    ap.add_argument("--no-siblings", action="store_true", help="jangan otomatis tambah _Num/_Den")
    ap.add_argument("--mode", choices=["cell", "ne", "view"], default="cell",
                    help="view = seluruh grup custom view (tanpa site/export)")
    ap.add_argument("--groups", nargs="*", default=[], help="mode view: Taishan01 Taishan02 (atau nama lengkap)")
    ap.add_argument("--grain", choices=["hour", "day"], default="hour")
    ap.add_argument("--yesterday", action="store_true", help="tanggal relatif 'kemarin' (template harian)")
    ap.add_argument("--ip", help="mode view: pustaka IP mana yang dipakai")
    ap.add_argument("--dual", choices=["active", "both", "first"], default="active")
    ap.add_argument("--band", nargs="*")
    ap.add_argument("--drop-inactive", action="store_true")
    ap.add_argument("--catalog", help="prs_catalog_master.csv untuk cek counter per IP")
    ap.add_argument("--rinjani", help="Rinjani_Internal_Clean_List.xlsx: --sites boleh berisi nama cluster / ID lama SF")
    ap.add_argument("--cluster-col", default="HTI Cluster Name", choices=["HTI Cluster Name", "Cluster Name"])
    ap.add_argument("--begin")
    ap.add_argument("--end")
    ap.add_argument("--label", default="REQ")
    ap.add_argument("--out", default=".")
    ap.add_argument("--list-kpi", action="store_true", help="tampilkan isi pustaka lalu keluar")
    a = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s",
                        datefmt="%H:%M:%S", stream=sys.stdout)
    try:
        if a.list_kpi:
            lib = load_library([p for p, _ in _lib_spec(a.library)])
            for (t, n), k in lib.kpis.items():
                print(f"{t}\t{k.ctype[:4]}\t{n}")
            return 0
        sites = list(a.sites)
        if a.sites_file:
            with open(a.sites_file, encoding="utf-8-sig") as f:
                sites += [l.split(",")[0].strip() for l in f if l.strip()]
        sel = defaultdict(list)
        for k in a.kpi:
            t, _, n = k.partition(":")
            sel[t.strip().upper()].append(n.strip().strip('"'))
        today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        begin = a.begin or (today - timedelta(days=7)).strftime("%Y-%m-%d %H:%M")
        end = a.end or (today - timedelta(minutes=1)).strftime("%Y-%m-%d %H:%M")
        if a.mode == "view":
            run_view(a.library, dict(sel), a.groups, a.out, a.label, begin, end, a.grain.upper(),
                     "WEB_YESTERDAY" if a.yesterday else "SPECIFIED", a.ip, not a.no_siblings, a.catalog)
            return 0
        if not a.export:
            raise ValueError("--export wajib untuk mode cell/ne")
        run(a.library, a.export, sites, dict(sel), a.out, a.label, begin, end, a.mode,
            not a.no_siblings, a.dual, set(a.band) if a.band else None, a.drop_inactive, a.catalog,
            rinjani=load_rinjani(a.rinjani, a.cluster_col) if a.rinjani else None)
    except (ValueError, FileNotFoundError, ET.ParseError) as e:
        log.error("GAGAL: %s", e)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
