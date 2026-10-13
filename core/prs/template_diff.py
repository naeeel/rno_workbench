#!/usr/bin/env python3
"""
prs_template_diff.py - Bandingkan definisi KPI dua template report PRS (ekspor XML U2020).

Yang dibandingkan per kolom KPI:
  * rumus user counter, di-expand sampai ke counter dasar (ID -> nama counter via katalog)
  * versi NE yang berlaku untuk rumus, aturan pembagian nol, valueType
Pencocokan kolom A <-> B, berurutan:
  1. nama dinormalisasi (koma, "(%)", "(DU)", spasi, huruf besar/kecil diabaikan)
  2. himpunan counter dasar identik + akhiran sama (_Num/_Den/tanpa akhiran)
  3. sisanya: kandidat padanan = kolom yang counter-nya subset/superset
Status: SAMA | SAMA (format) | BEDA SKALA xk | BEDA | HANYA A | HANYA B

Pemakaian:
  python prs_template_diff.py A.xml B.xml --catalog prs_catalog_master.csv --sheet-a 5G --out hasil.xlsx
  (--catalog opsional: CSV dari prs_catalog.py, untuk nama counter dan ketersediaan per IP)
"""
from __future__ import annotations

import argparse
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REF = re.compile(r"\[(\d+)\]")


def load_template(path: Path, sheet: str | None):
    root = ET.parse(path).getroot()
    rep = root.find("report")
    defs = {}
    uc = root.find("userCounters")
    if uc is not None:
        for k in uc:
            for c in k.findall("counter"):
                defs[c.get("id")] = dict(c.attrib, fss=k.get("fssName"))
    sheets = {s.get("name"): s for s in root.iter("sheet")}
    if sheet is None:
        sheet = next(iter(sheets))
    if sheet not in sheets:
        raise ValueError(f"{path.name}: sheet '{sheet}' tidak ada. Pilihan: {list(sheets)}")
    sh = sheets[sheet]
    cols = [dict(pos=i, name=c.get("name"), cid=c.get("counterId"), type=c.get("type"))
            for i, c in enumerate(sh.findall("./counters/counter"))]
    tc = sh.find(".//timeCondition")
    meta = {"file": path.name, "report": rep.get("name"), "path": rep.get("path"),
            "desc": rep.get("desc"), "sheet": sheet,
            "ne": sh.find("neTypeInfo").get("neTypeName"),
            "objects": len(sh.findall(".//objectInstance//object")),
            "time": tc.get("timeDimName") if tc is not None else "",
            "sheets_in_file": list(sheets)}
    return meta, pd.DataFrame(cols), defs


def split_formula(f: str):
    return f.split("#", 1) if "#" in f else ("", f)


def expand(expr, defs, names, depth=0):
    def rep(m):
        i = m.group(1)
        if i in defs and depth < 8:
            return "(" + expand(split_formula(defs[i]["formula"])[1], defs, names, depth + 1) + ")"
        return names.get(i, f"?{i}")
    return REF.sub(rep, expr)


def base_ids(expr, defs, depth=0):
    out = set()
    for i in REF.findall(expr):
        if i in defs and depth < 8:
            out |= base_ids(split_formula(defs[i]["formula"])[1], defs, depth + 1)
        else:
            out.add(i)
    return out


def describe(df, defs, names):
    rows = []
    for r in df.itertuples():
        d = defs.get(r.cid)
        if d:
            ver, ex = split_formula(d.get("formula", ""))
            rows.append(dict(name=r.name, cid=r.cid, type=r.type, version=ver,
                             formula=expand(ex, defs, names),
                             ids=frozenset(base_ids(ex, defs)),
                             zerodiv=d.get("zeroDivisionRuleType"),
                             zeroval=d.get("zeroDivisionSpecValue"),
                             valuetype=d.get("valueType"), creator=d.get("creator")))
        else:  # system counter: kolom = counter itu sendiri
            rows.append(dict(name=r.name, cid=r.cid, type=r.type, version="",
                             formula=names.get(r.cid, r.name), ids=frozenset({r.cid}),
                             zerodiv="", zeroval="", valuetype="", creator=""))
    return pd.DataFrame(rows)


def norm_name(n):
    n = n.lower().replace(",", "")
    n = re.sub(r"\((%|du)\)", "", n)
    return re.sub(r"[\s_]+", "", n)


def suffix(n):
    m = re.search(r"_(num|den|nom|denom)$", n.strip(), re.I)
    return {"nom": "num", "denom": "den"}.get(m.group(1).lower(), m.group(1).lower()) if m else ""


def norm_expr(e):
    return re.sub(r"\s", "", e)


def strip_parens(e):
    return re.sub(r"[()\s]", "", e)


TOKEN = re.compile(r"\?\d+|[A-Za-z][A-Za-z0-9_.]*")


def evaluate(expr, values):
    """Evaluasi rumus yang sudah di-expand dengan nilai counter tertentu."""
    py = expr.replace("{", "(").replace("}", ")")
    py = TOKEN.sub(lambda m: repr(values.setdefault(m.group(0), None) or 0.0), py)
    if not re.fullmatch(r"[\d.eE+\-*/() ]+", py):
        raise ValueError("token tak dikenal")
    return eval(py, {"__builtins__": {}}, {})


def classify(fa, fb, trials=5):
    """Teks sama -> SAMA. Lalu uji numerik dengan nilai counter acak:
    hasil identik -> SAMA (format); rasio konstan -> BEDA SKALA; selain itu BEDA."""
    a, b = norm_expr(fa), norm_expr(fb)
    if a == b:
        return "SAMA", ""
    import random
    rng = random.Random(7)
    ratios = []
    try:
        for _ in range(trials):
            vals = {t: rng.uniform(1, 1000) for t in set(TOKEN.findall(a) + TOKEN.findall(b))}
            va, vb = evaluate(a, dict(vals)), evaluate(b, dict(vals))
            ratios.append(va / vb if vb else float("nan"))
    except (ValueError, ZeroDivisionError, SyntaxError):
        return "BEDA", "tidak bisa diuji numerik"
    if all(abs(r - 1) < 1e-9 for r in ratios):
        return "SAMA (format)", "rumus beda tulis, hasil identik (uji numerik)"
    if all(abs(r / ratios[0] - 1) < 1e-9 for r in ratios):
        k = ratios[0]
        return f"BEDA SKALA x{k:g}", f"A = {k:g} x B (uji numerik)"
    return "BEDA", ""


def match(A, B):
    pairs, ua, ub = [], set(A.index), set(B.index)
    nb = {}
    for j in B.index:
        nb.setdefault(norm_name(B.at[j, "name"]), []).append(j)
    for i in list(ua):
        c = [j for j in nb.get(norm_name(A.at[i, "name"]), []) if j in ub]
        if c:
            pairs.append((i, c[0], "nama")); ua.discard(i); ub.discard(c[0])
    for i in sorted(ua):
        c = [j for j in sorted(ub) if B.at[j, "ids"] == A.at[i, "ids"]
             and suffix(B.at[j, "name"]) == suffix(A.at[i, "name"])]
        if len(c) == 1:
            pairs.append((i, c[0], "counter")); ua.discard(i); ub.discard(c[0])
    return pairs, sorted(ua), sorted(ub)


def build(A, B, names, avail):
    pairs, ua, ub = match(A, B)
    rows = []

    def avail_str(ids):
        if not avail:
            return ""
        miss = {ip: [names.get(i, i) for i in ids if ip not in avail.get(i, set())]
                for ip in sorted({ip for s in avail.values() for ip in s})}
        return "; ".join(f"tidak ada di {ip}: {', '.join(v)}" for ip, v in miss.items() if v) or "semua IP"

    for i, j, how in pairs:
        a, b = A.loc[i], B.loc[j]
        st, det = classify(a.formula, b.formula)
        notes = [det] if det else []
        if a.ids != b.ids:
            oa = sorted(names.get(x, x) for x in a.ids - b.ids)
            ob = sorted(names.get(x, x) for x in b.ids - a.ids)
            if oa: notes.append("counter hanya di A: " + ", ".join(oa))
            if ob: notes.append("counter hanya di B: " + ", ".join(ob))
        if a.version != b.version and a.version and b.version:
            notes.append("versi NE beda")
        if (a.zerodiv or b.zerodiv) and a.zerodiv != b.zerodiv:
            notes.append(f"aturan bagi-nol beda ({a.zerodiv} vs {b.zerodiv})")
        if a["name"] != b["name"]:
            notes.append("nama kolom beda")
        rows.append(dict(Pos_A=a.name + 1 if False else i + 1, Kolom_A=a["name"],
                         Pos_B=j + 1, Kolom_B=b["name"], Dicocokkan_via=how, Status=st,
                         Catatan="; ".join(notes), Rumus_A=a.formula, Rumus_B=b.formula,
                         Versi_A=a.version, Versi_B=b.version,
                         BagiNol_A=a.zerodiv, BagiNol_B=b.zerodiv,
                         Ketersediaan_counter=avail_str(a.ids | b.ids)))
    for side, idxs, D, O in (("A", ua, A, B), ("B", ub, B, A)):
        for i in idxs:
            r = D.loc[i]
            cand = [O.at[j, "name"] for j in O.index
                    if (O.at[j, "ids"] < r.ids or r.ids < O.at[j, "ids"]) and
                    suffix(O.at[j, "name"]) == suffix(r["name"])]
            rows.append({f"Pos_{side}": i + 1, f"Kolom_{side}": r["name"],
                         "Status": f"HANYA {side}",
                         "Catatan": ("kandidat padanan (counter subset/superset): " + ", ".join(cand)) if cand else "",
                         f"Rumus_{side}": r.formula, f"Versi_{side}": r.version,
                         f"BagiNol_{side}": r.zerodiv,
                         "Ketersediaan_counter": avail_str(r.ids)})
    out = pd.DataFrame(rows)
    order = ["Pos_A", "Kolom_A", "Pos_B", "Kolom_B", "Dicocokkan_via", "Status", "Catatan",
             "Rumus_A", "Rumus_B", "Versi_A", "Versi_B", "BagiNol_A", "BagiNol_B",
             "Ketersediaan_counter"]
    out = out.reindex(columns=order)
    out["_s"] = out["Pos_A"].fillna(999) + out["Pos_B"].fillna(0) / 1000
    return out.sort_values("_s").drop(columns="_s").reset_index(drop=True)


FILL = {"SAMA": "E2EFDA", "SAMA (format)": "E2EFDA", "BEDA": "F8CBAD",
        "HANYA A": "FFF2CC", "HANYA B": "FFF2CC"}


def write_xlsx(out, meta_a, meta_b, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Ringkasan"
    f = Font(name="Arial", size=10)
    hf = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    hfill = PatternFill("solid", start_color="1F3864")
    ws.append(["Atribut", "Template A", "Template B"])
    for k in ["file", "report", "path", "desc", "sheet", "ne", "objects", "time", "sheets_in_file"]:
        ws.append([k, str(meta_a[k]), str(meta_b[k])])
    ws.append([])
    ws.append(["Status", "Jumlah"])
    start = ws.max_row
    for st in ["SAMA", "SAMA (format)", "BEDA", "HANYA A", "HANYA B"]:
        ws.append([st, f"=COUNTIF(Detail!F:F,\"{st}\")"])
    ws.append(["BEDA SKALA", "=COUNTIF(Detail!F:F,\"BEDA SKALA*\")"])
    for row in ws.iter_rows():
        for c in row:
            c.font = f
    for c in ws[1] + ws[start]:
        c.font, c.fill = hf, hfill
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 60

    d = wb.create_sheet("Detail")
    d.append(list(out.columns))
    for c in d[1]:
        c.font, c.fill = hf, hfill
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in out.itertuples(index=False):
        d.append(["" if pd.isna(v) else (int(v) if isinstance(v, float) and v.is_integer() else v)
                  for v in r])
    widths = [6, 38, 6, 38, 12, 18, 50, 70, 70, 26, 26, 9, 9, 40]
    for i, w in enumerate(widths, 1):
        d.column_dimensions[get_column_letter(i)].width = w
    for row in d.iter_rows(min_row=2):
        st = row[5].value or ""
        color = FILL.get(st, "F8CBAD" if st.startswith("BEDA") else None)
        for c in row:
            c.font = f
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if color:
                c.fill = PatternFill("solid", start_color=color)
    d.freeze_panes = "C2"
    d.auto_filter.ref = d.dimensions
    wb.save(path)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("a", type=Path)
    ap.add_argument("b", type=Path)
    ap.add_argument("--sheet-a")
    ap.add_argument("--sheet-b")
    ap.add_argument("--catalog", type=Path, help="prs_catalog_master.csv dari prs_catalog.py")
    ap.add_argument("--out", type=Path, default=Path("PRS_Template_Diff.xlsx"))
    x = ap.parse_args(argv)

    names, avail = {}, {}
    if x.catalog:
        cat = pd.read_csv(x.catalog, dtype=str, keep_default_na=False)
        for i, n, ip in zip(cat["KPI ID"], cat["KPI Name"], cat["IP"]):
            names[i] = n
            avail.setdefault(i, set()).add(ip)
    try:
        ma, ca, da = load_template(x.a, x.sheet_a)
        mb, cb, db = load_template(x.b, x.sheet_b)
    except ValueError as e:
        print(f"GAGAL: {e}")
        return 1
    A, B = describe(ca, da, names), describe(cb, db, names)
    out = build(A, B, names, avail)
    write_xlsx(out, ma, mb, x.out)
    print(f"A: {ma['file']} [{ma['sheet']}] {len(A)} kolom | B: {mb['file']} [{mb['sheet']}] {len(B)} kolom")
    print(out["Status"].value_counts().to_string())
    unknown = sorted({m for f in pd.concat([A.formula, B.formula]) for m in re.findall(r"\?(\d+)", f)})
    if unknown:
        print(f"Counter tanpa nama (tidak ada di katalog/definisi): {unknown}")
    print(f"OUTPUT: {x.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
