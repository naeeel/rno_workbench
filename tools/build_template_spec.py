# [F1] dipindah dari arsip_kpi_pmows/build_template_spec.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
build_template_spec.py
----------------------
Menyusun daftar kolom untuk template PMOWS yang akan dibuat, langsung dari
indicator_catalog.parquet (Lapis 0) dan header tarikan yang sudah berjalan.

Output: Spesifikasi_Template_PMOWS.xlsx — satu sheet per template, plus
sheet ringkasan anggaran kolom dan sheet daftar yang perlu diverifikasi.

Semua nama indikator diambil apa adanya dari katalog resmi PMOWS. Jangan
diedit saat menyusun template — imbuhan seperti (%), (dBm), (#) adalah
sumber kekacauan pencocokan yang sudah terbukti terjadi.
"""

from __future__ import annotations

import re
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core import theme as T

_S = T.excel_styles()
FONT_NAME = T.XL_FONT
HEAD_FILL = _S["head_fill"]
HEAD_FONT = _S["head_font"]
BODY_FONT = _S["body"]
TITLE_FONT = _S["title"]
SUB_FONT = _S["sub"]
NOTE_FONT = _S["note"]
GOOD_FILL = _S["good"]
WARN_FILL = _S["warn"]
BAD_FILL = _S["bad"]
INFO_FILL = _S["neutral"]
CAT_FILL = _S["band"]


CATALOG = Path("/mnt/user-data/outputs/indicator_catalog.parquet")
CCH = Path("/mnt/user-data/uploads/Dashboard_February_1_New.xlsx")
OUT = Path("/mnt/user-data/outputs/Spesifikasi_Template_PMOWS.xlsx")

COLUMN_LIMIT = 100  # batas kolom KPI per template (di luar kolom identitas)

FONT = "Arial"
BODY = Font(name=FONT, size=10)

# Kolom identitas — di luar hitungan batas 100.
IDENTITY_4G = [
    "Time", "MOEntity", "(4G Cell FDD)Operator", "(4G eNodeB FDD)MSC",
    "(4G Cell FDD)System", "(4G Cell FDD)TxRxMode", "(4G Cell FDD)Vendor",
    "(4G Cell FDD)BAND",
]
IDENTITY_2G = [
    "Time", "MOEntity", "(2G Cell)MSC", "(2G Cell)Vendor", "(2G Cell)BAND",
]

# 8 KPI SSH yang belum ada di tarikan 4G XL sekarang.
# Satu varian dipilih per KPI — varian lain sengaja TIDAK diambil supaya
# anggaran kolom tidak habis. Pilihan dicatat di sheet Verifikasi.
SSH_ADDITIONS_XL = [
    ("CSFB Success Rate", ["4G_Cell_CSFB Success Rate_Num", "4G_Cell_CSFB Success Rate_Den"]),
    ("S1 Signalling SR", ["S1 Success rate_Num", "S1 Success rate_DeNum"]),
    ("IRAT HO SR", ["4G_Voice Inter RAT Handover Success Rate_Num",
                    "4G_Voice Inter RAT Handover Success Rate_Denom"]),
    ("VoLTE HO SR", ["4G_Cell_VOLTE Handover Success Rate exclude InterFddTdd_Num",
                     "4G_Cell_VOLTE Handover Success Rate exclude InterFddTdd_Denom"]),
    ("SRVCC SR", ["4G_SRVCC Success Rate_Num", "4G_SRVCC Success Rate_Denom"]),
    ("VoLTE Drop Call Rate", ["4G_Cell_VOLTE Call Drop Rate_Num",
                              "4G_Cell_VOLTE Call Drop Rate_Denom"]),
    ("DL BLER", ["4G_DL BLER_Num", "4G_DL BLER_Denom"]),
    ("UL BLER", ["4G_UL BLER_Num", "4G_UL BLER_Denom"]),
]

# Inti 2G: pasangan Num/Den level cell + skalar volume/availability.
CORE_2G_PAIRS = [
    "2G_Cell_Call Setup Success Rate",
    "2G_Cell_SDCCH Success Rate",
    "2G_Cell_Sdcch Drop Rate",
    "2G_Cell_Perceive Drop Rate",
    "2G_Cell_Perceived Congestion Rate",
    "2G_Voice Drop rate",
    "2G_Voice Intra RAT handover success rate",
    "2G_Tch Avail",
]
CORE_2G_SCALARS = [
    "2G_NAV_KPI",
    "2G_Voice Traffic Volume_KPI",
    "2G_Total Payload GB_KPI",
    "2G_Cell_TchTraffic_MPI",
    "2G_Sdcch Traffic_KPI",
    "2G_Sdcch Avail_KPI",
]

# Padanan SF untuk tiap metrik XL. None = tidak ada padanan di katalog SF.
# Beberapa punya varian ganda (mis. CQI vs SQM_CQI) — dipilih satu, sisanya
# masuk daftar verifikasi.
SF_MAP = {
    "Payload": ["Traffic Payload PLMN (XL/Smart) & Total"],
    "RRC User": ["RRC User PLMN (XL/Smart) & Total",
                 "RRC User PLMN (XL/Smart) & Total_AVG"],
    "VoLTE Traffic": ["VoLTE Traffic"],
    "Average TA": ["Avg_TA_Num", "Avg_TA_Den"],
    "DL PRB Utilization": ["DL PRB Utilization_Num", "DL PRB Utilization_Den"],
    "UL PRB Utilization": ["UL PRB Utilization_Num", "UL PRB Utilization_Den"],
    "CQI": ["CQI_Num", "CQI_Den"],
    "DL QPSK Ratio": ["DL QPSK Ratio_Num", "DL QPSK Ratio_Den"],
    "DL Cell Throughput": ["DL Cell Throughput_Num", "DL Cell Throughput_Den"],
    "UL Cell Throughput": ["UL Cell Throughput_Num", "UL Cell Throughput_Den"],
    "DL Packet Loss (PDCP)": ["DL Packet Loss (PDCP)_Num", "DL Packet Loss (PDCP)_Den"],
    "UL Packet Loss (PDCP)": ["UL Packet Loss (PDCP)_Num", "UL Packet Loss (PDCP)_Den"],
    "VoLTE DL packet loss": ["VoLTE DL packet loss Ratio_Num", "VoLTE DL packet loss Ratio_Den"],
    "VoLTE UL packet loss": ["VoLTE UL packet loss Ratio_Num", "VoLTE UL packet loss Ratio_Den"],
    "E-RAB Drop Rate": ["E-RAB Drop Rate_Num", "E-RAB Drop Rate_Den"],
    "VoLTE Drop Rate": ["SQM_VOLTE_Drop_Rate_Num", "SQM_VOLTE_Drop_Rate_Den"],
    "CA Payload": ["CA Payload"],
}


def normalize(name: str) -> str:
    text = str(name).replace("\xa0", " ").replace("\ufeff", "")
    text = re.sub(r"\((%|dBm|dB|GB|Erl|ms|kbps|Mbps|#)\)\s*$", "", text)
    return re.sub(r"\s+", " ", text).strip()


def load_catalog() -> pd.DataFrame:
    return pd.read_parquet(CATALOG).drop_duplicates(["tech", "indicator_name"])


def existing_xl_columns() -> list[str]:
    book = openpyxl.load_workbook(CCH, read_only=True)
    header = [cell.value for cell in next(book["RAW"].iter_rows(min_row=1, max_row=1))]
    return [
        h for h in header
        if h and not str(h).startswith("(") and normalize(h) not in {"Time", "MOEntity"}
    ]


def build_rows_xl(catalog: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    xl = catalog[catalog["tech"] == "4G_XL"]
    meta = xl.set_index("indicator_name")[["base_metric", "role", "model_type"]]
    valid = set(xl["indicator_name"])

    rows: list[dict] = []
    checks: list[dict] = []

    for column in existing_xl_columns():
        clean = normalize(column)
        info = meta.loc[clean] if clean in meta.index else None
        rows.append({
            "Nama indikator di PMOWS": clean,
            "Metrik dasar": info["base_metric"] if info is not None else "?",
            "Peran": info["role"] if info is not None else "?",
            "Model": info["model_type"] if info is not None else "?",
            "Status": "sudah ditarik",
            "Dipakai oleh": "SSH, SSV, Monitoring",
        })
        if column != clean:
            checks.append({
                "Item": clean,
                "Catatan": f"di file lama tertulis '{column}' — imbuhan itu TIDAK ada di "
                           f"PMOWS. Jangan menambahkannya saat menyusun template.",
            })

    for kpi_name, columns in SSH_ADDITIONS_XL:
        for column in columns:
            present = column in valid
            info = meta.loc[column] if present else None
            rows.append({
                "Nama indikator di PMOWS": column,
                "Metrik dasar": info["base_metric"] if info is not None else "?",
                "Peran": info["role"] if info is not None else "?",
                "Model": info["model_type"] if info is not None else "?",
                "Status": "TAMBAHAN BARU" if present else "TIDAK DITEMUKAN",
                "Dipakai oleh": f"SSH ({kpi_name})",
            })
            if not present:
                checks.append({"Item": column,
                               "Catatan": "tidak ada di katalog 4G XL — periksa ejaannya"})

    checks.append({
        "Item": "SRVCC Success Rate",
        "Catatan": "katalog punya 5 varian (generic, L2G, L2U, Execution, Preparation). "
                   "Dipilih yang generic. L2U bahkan punya Num 1+Num 2 dan Denom 1+Denom 2 "
                   "— kalau varian itu yang dipakai, biayanya 4 kolom, bukan 2.",
    })
    checks.append({
        "Item": "VoLTE Drop Call Rate",
        "Catatan": "katalog punya 3 varian: VOLTE Call Drop Rate, VoLTE E2E Drop Rate, "
                   "VoLTE Radio Drop Rate. Dipilih VOLTE Call Drop Rate — konfirmasi mana "
                   "yang dipakai laporan SSH.",
    })
    checks.append({
        "Item": "IRAT HO Success Rate",
        "Catatan": "katalog XL HANYA punya versi voice-specific "
                   "(4G_Voice Inter RAT Handover Success Rate). Versi generic tidak ada, "
                   "jadi pertanyaan generic-vs-voice sudah tertutup.",
    })
    checks.append({
        "Item": "SQM_EUT_PRB_Avail(#)",
        "Catatan": "ada di output Process CSV tapi TIDAK ada di katalog PMOWS mana pun. "
                   "Kemungkinan kolom turunan tool lain, bukan indikator PMOWS.",
    })
    return rows, checks


def build_rows_sf(catalog: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    sf = catalog[catalog["tech"] == "4G_SF"]
    meta = sf.set_index("indicator_name")[["base_metric", "role", "model_type"]]
    valid = set(sf["indicator_name"])

    rows: list[dict] = []
    checks: list[dict] = []
    for label, columns in SF_MAP.items():
        for column in columns:
            present = column in valid
            info = meta.loc[column] if present else None
            rows.append({
                "Nama indikator di PMOWS": column,
                "Metrik dasar": info["base_metric"] if info is not None else "?",
                "Peran": info["role"] if info is not None else "?",
                "Model": info["model_type"] if info is not None else "?",
                "Status": "padanan XL" if present else "TIDAK DITEMUKAN",
                "Dipakai oleh": label,
            })
            if not present:
                checks.append({"Item": f"SF / {column}",
                               "Catatan": "tidak ada di katalog 4G SF"})

    for missing in ["IRAT HO Success Rate", "VoLTE Handover Success Rate", "SRVCC Success Rate"]:
        checks.append({
            "Item": f"SF / {missing}",
            "Catatan": "TIDAK ADA di katalog 4G SF sama sekali. Gap struktural di sisi "
                       "PMOWS — tidak bisa ditutup dengan menambah kolom.",
        })
    checks.append({
        "Item": "SF / CQI, QPSK, E-RAB Drop",
        "Catatan": "masing-masing punya dua varian (mis. CQI vs SQM_CQI). Dipilih varian "
                   "tanpa awalan SQM_. Verifikasi MO Type sebelum dipakai — jangan asal pilih.",
    })
    checks.append({
        "Item": "SF / DL iBLER",
        "Catatan": "strukturnya beda dari XL: ada DUA kolom Num yang harus dijumlah dulu "
                   "sebelum dibagi Den. Belum dimasukkan ke daftar ini.",
    })
    return rows, checks


def build_rows_2g(catalog: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    g2 = catalog[catalog["tech"] == "2G"]
    meta = g2.set_index("indicator_name")[["base_metric", "role", "model_type"]]
    by_base = g2.groupby("base_metric")

    rows: list[dict] = []
    checks: list[dict] = []
    for base in CORE_2G_PAIRS:
        if base not in by_base.groups:
            checks.append({"Item": f"2G / {base}", "Catatan": "tidak ada di katalog 2G"})
            continue
        group = by_base.get_group(base)
        for _, record in group[group["role"].isin(["NUM", "DEN"])].iterrows():
            rows.append({
                "Nama indikator di PMOWS": record["indicator_name"],
                "Metrik dasar": base,
                "Peran": record["role"],
                "Model": record["model_type"],
                "Status": "inti 2G",
                "Dipakai oleh": "SSH, SSV",
            })
    for scalar in CORE_2G_SCALARS:
        present = scalar in meta.index
        info = meta.loc[scalar] if present else None
        rows.append({
            "Nama indikator di PMOWS": scalar,
            "Metrik dasar": info["base_metric"] if info is not None else "?",
            "Peran": info["role"] if info is not None else "?",
            "Model": info["model_type"] if info is not None else "?",
            "Status": "inti 2G" if present else "TIDAK DITEMUKAN",
            "Dipakai oleh": "SSH, SSV, Monitoring",
        })
        if not present:
            checks.append({"Item": f"2G / {scalar}", "Catatan": "tidak ada di katalog 2G"})

    checks.append({
        "Item": "2G / nama NAV",
        "Catatan": "katalog punya 2G_NAV_KPI, NAV 2G KPI, RAN_2G_NAV_KPI, IH_2G_NAV. "
                   "Dipilih 2G_NAV_KPI. Konfirmasi mana yang dipakai laporan.",
    })
    checks.append({
        "Item": "2G / kolom Operator",
        "Catatan": "sheet Day 2G di SSV minta kolom Operator, tapi header 2G dari "
                   "processor tidak menuliskannya. Pastikan template menyertakannya.",
    })
    return rows, checks


def write_sheet(book, title: str, rows: list[dict], identity: list[str], note: str) -> int:
    sheet = book.create_sheet(title)
    sheet["A1"] = note
    sheet["A1"].font = Font(name=FONT, bold=True, size=11)
    sheet["A2"] = (
        f"Kolom identitas (di luar batas {COLUMN_LIMIT} kolom KPI): "
        + ", ".join(identity)
    )
    sheet["A2"].font = Font(name=FONT, italic=True, size=9)
    sheet["A3"] = ("Salin kolom 'Nama indikator di PMOWS' APA ADANYA. Jangan menambah "
                   "imbuhan (%), (dBm), atau (#) — itu memutus pencocokan otomatis.")
    sheet["A3"].font = Font(name=FONT, italic=True, size=9, color="C00000")

    headers = list(rows[0].keys())
    start = 5
    sheet.cell(start, 1, "No").fill = HEAD_FILL
    sheet.cell(start, 1).font = HEAD_FONT
    for index, header in enumerate(headers, start=2):
        cell = sheet.cell(start, index, header)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT

    for offset, row in enumerate(rows, start=1):
        line = start + offset
        sheet.cell(line, 1, offset).font = BODY
        for index, header in enumerate(headers, start=2):
            cell = sheet.cell(line, index, row[header])
            cell.font = BODY
            if row["Status"] == "TAMBAHAN BARU":
                cell.fill = GOOD_FILL
            elif row["Status"] == "TIDAK DITEMUKAN":
                cell.fill = WARN_FILL

    widths = [5, 58, 40, 8, 16, 26]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = sheet.cell(start + 1, 1)
    return len(rows)


def main() -> None:
    catalog = load_catalog()
    book = openpyxl.Workbook()
    book.remove(book["Sheet"])

    xl_rows, xl_checks = build_rows_xl(catalog)
    sf_rows, sf_checks = build_rows_sf(catalog)
    g2_rows, g2_checks = build_rows_2g(catalog)

    counts = {
        "ZMG_4G_XL": write_sheet(book, "ZMG_4G_XL", xl_rows, IDENTITY_4G,
                                 "Template 4G XL — dipakai untuk Hourly, Daily, dan BH "
                                 "(daftar kolom IDENTIK di ketiganya)"),
        "ZMG_4G_SF": write_sheet(book, "ZMG_4G_SF", sf_rows, IDENTITY_4G,
                                 "Template 4G SF — padanan SF dari metrik XL"),
        "ZMG_2G": write_sheet(book, "ZMG_2G", g2_rows, IDENTITY_2G,
                              "Template 2G — inti KPI cell level"),
    }

    # --- Ringkasan anggaran kolom ---
    summary = book.create_sheet("Ringkasan", 0)
    summary["A1"] = "Anggaran kolom template PMOWS"
    summary["A1"].font = Font(name=FONT, bold=True, size=13)
    summary["A2"] = f"Batas PMOWS: {COLUMN_LIMIT} kolom KPI per template (kolom identitas tidak dihitung)"
    summary["A2"].font = Font(name=FONT, italic=True, size=9)

    head = ["Template", "Granularitas", "Kolom KPI", "Batas", "Sisa", "Catatan"]
    for index, text in enumerate(head, start=1):
        cell = summary.cell(4, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT

    plan = [
        ("ZMG_4G_XL_Hourly_v1", "1H", counts["ZMG_4G_XL"], "sumber utama arsip"),
        ("ZMG_4G_XL_Daily_v1", "1d", counts["ZMG_4G_XL"], "daftar kolom sama persis dengan Hourly"),
        ("ZMG_4G_XL_BH_v1", "BH (RAN_4G_Connected_User)", counts["ZMG_4G_XL"], "boleh disubset ke 69 kolom SSV"),
        ("ZMG_4G_SF_Hourly_v1", "1H", counts["ZMG_4G_SF"], "SF tidak punya level 15m"),
        ("ZMG_4G_SF_Daily_v1", "1d", counts["ZMG_4G_SF"], ""),
        ("ZMG_2G_Hourly_v1", "1H", counts["ZMG_2G"], ""),
        ("ZMG_2G_Daily_v1", "1d", counts["ZMG_2G"], ""),
        ("ZMG_5G_Hourly_v1", "1H", 0, "BELUM BISA — mapping 5G belum ada"),
    ]
    for offset, (name, grain, used, note) in enumerate(plan, start=5):
        summary.cell(offset, 1, name).font = BODY
        summary.cell(offset, 2, grain).font = BODY
        summary.cell(offset, 3, used).font = BODY
        summary.cell(offset, 4, COLUMN_LIMIT).font = BODY
        cell = summary.cell(offset, 5, f"={COLUMN_LIMIT}-C{offset}")
        cell.font = BODY
        summary.cell(offset, 6, note).font = BODY
        if used > COLUMN_LIMIT:
            for column in range(1, 7):
                summary.cell(offset, column).fill = WARN_FILL

    for index, width in enumerate([30, 28, 12, 8, 8, 46], start=1):
        summary.column_dimensions[get_column_letter(index)].width = width

    # --- Verifikasi ---
    checks = book.create_sheet("Verifikasi")
    checks["A1"] = "Yang perlu dikonfirmasi sebelum template dibuat"
    checks["A1"].font = Font(name=FONT, bold=True, size=13)
    for index, text in enumerate(["No", "Item", "Catatan"], start=1):
        cell = checks.cell(3, index, text)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
    for offset, record in enumerate(xl_checks + sf_checks + g2_checks, start=1):
        line = 3 + offset
        checks.cell(line, 1, offset).font = BODY
        checks.cell(line, 2, record["Item"]).font = BODY
        cell = checks.cell(line, 3, record["Catatan"])
        cell.font = BODY
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        for column in range(1, 4):
            checks.cell(line, column).fill = WARN_FILL
    for index, width in enumerate([5, 40, 95], start=1):
        checks.column_dimensions[get_column_letter(index)].width = width
    checks.freeze_panes = checks.cell(4, 1)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    book.save(OUT)
    print(f"-> {OUT}")
    for name, used in counts.items():
        print(f"   {name:12s} {used:3d} kolom KPI  (sisa {COLUMN_LIMIT - used})")


if __name__ == "__main__":
    main()
