"""
Cluster Siteref Processor — GUI App
appByNathanael  •  v19.1  •  Windows 11 Style UI
v19.1 changes:
  - find_csvs(): broadened to detect DAILY/WEEKLY/PICO/BUSY_HOUR/BH CSVs
    in addition to HOURLY; column-based fallback classification
  - detect_period_type(): Time column is primary signal, filename secondary;
    correctly returns DAILY for date-only Time values
  - Output Split Mode: No Split = one file per cluster full range;
    Split Operational Day only applied to HOURLY/BUSY_HOUR
  - _add_date_hour(): Hour = NULL for date-only/non-hourly (no fake Hour=0)
  - Indexer: Hour = NULL for date-only indexed files
  - RNO Request Builder: renamed to Date Filter Mode (Calendar Date /
    Operational Date) — separate concept from Output Split Mode
  - Version, build.bat, README updated to v19.1
  - All v19 features preserved
"""

import os, sys, json, glob, math, time, threading, traceback, queue, re, sqlite3, subprocess
import numbers
import ctypes
from datetime import datetime as _dt
GOLDEN_EPOCH = _dt(2000, 1, 1)
from datetime import datetime, date, timedelta
from pathlib import Path

# ── Third-party ────────────────────────────────────────────────────────────────
import pandas as pd
import numpy as np
import xlsxwriter

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from tqdm import tqdm
    HAS_TQDM = True
except ImportError:
    HAS_TQDM = False

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ══════════════════════════════════════════════════════════════════════════════
#  CONSTANTS / DOMAIN LOGIC
# ══════════════════════════════════════════════════════════════════════════════

APP_VERSION = 'v19.2'
FONT_NAME   = 'Aptos Narrow'
FONT_SIZE   = 11

LOOKUP_COLS_2G = ['TowerID', 'VENDOR', 'Band']
LOOKUP_COLS_4G = [
    '(4G eNodeB FDD)MSC', '(4G Cell FDD)System',
    '(4G Cell FDD)TxRxMode', '(4G Cell FDD)Vendor', '(4G Cell FDD)BAND',
]

RENAME_COLS_4G = {
    '4G_Downlink User Throughput_Num'            : '4G_Cell_Downlink User Throughput_Num',
    '4G_Downlink User Throughput_Den'            : '4G_Cell_Downlink User Throughput_Den',
    '4G_DL Resource Block Utilizing Rate_KPI(%)' : 'Cap_RAN_4G_DL PRB Utilization_KPI',
}

RENAME_COLS_4G_SF = {
    # FIX (SF KPI data-loss bug — THE major bug, found via real-file
    # diff): this dict used to have only 5 entries (System/TxRxMode/Vendor/
    # Band/MSC). None of the ~65 actual KPI VALUE columns were mapped, and
    # SF's raw column names are completely different from XL's (e.g. SF
    # 'User Throuput DL_Num' vs XL '4G_Cell_Downlink User Throughput_Num' —
    # note the source typo "Throuput", carried over verbatim from the SF
    # export itself). Since none of those raw names matched any name in
    # HEADERS_4G, _write_excel() filled every one of them with None for
    # every SF row — rows survived (so summary counts looked fine, "0
    # dibuang"), but 69 of 71 KPI columns came out 100% blank. Verified by
    # comparing a real SF export against a real processed Trend Macro
    # output: SF's raw column ORDER lines up 1:1 positionally with
    # HEADERS_4G from index 10 onward for 67 straight columns, which is
    # what this mapping is built from.
    '(MSC_SF)MO Entity Name'    : '__sf_tower_hint__',
    '(4G Cell FDD_SF)Operator'  : '(4G Cell FDD)Operator',
    '(4G Cell FDD_SF)System'    : '(4G Cell FDD)System',
    '(4G Cell FDD_SF)TxRxMode'  : '(4G Cell FDD)TxRxMode',
    '(4G Cell FDD_SF)Vendor'    : '(4G Cell FDD)Vendor',
    '(4G Cell FDD_SF)Band'      : '(4G Cell FDD)BAND',
    '(4G Cell FDD_SF)BAND'      : '(4G Cell FDD)BAND',

    '4G_NAV_Exclude_Project_KPI'            : '4G_NAV_Exclude_Project_KPI(%)',
    '4G_NAV_Include_Project_KPI'            : '4G_NAV_Include_Project_KPI(%)',
    'The availability of Availbility(%)'    : '4G_NAV_KPI(%)',
    'Traffic Payload PLMN (XL/Smart) & Total': '4G_Total Payload GB_KPI',
    'VoLTE Traffic'                          : '4G_VoLTE Traffic (Erl)_KPI',
    'User Throuput DL_Num'                  : '4G_Cell_Downlink User Throughput_Num',
    'User Throuput DL_Den'                  : '4G_Cell_Downlink User Throughput_Den',
    'User Throuput UL_Num'                  : '4G_Cell_Uplink User Throughput_Num',
    'User Throuput UL_Den'                  : '4G_Cell_Uplink User Throughput_Den',
    'DL Cell Throughput_Num'                : '4G_PDCP Cell Throughput DL_Num',
    'DL Cell Throughput_Den'                : '4G_PDCP Cell Throughput DL_Denom',
    'UL Cell Throughput_Num'                : '4G_PDCP Cell Throughput UL_Num',
    'UL Cell Throughput_Den'                : '4G_PDCP Cell Throughput UL_Den',
    'VoLTE DL packet loss Ratio_Num'        : '4G_Cell_VOLTE DL Packet Loss Ratio_Num',
    'VoLTE DL packet loss Ratio_Den'        : '4G_Cell_VOLTE DL Packet Loss Ratio_Den',
    'VoLTE UL packet loss Ratio_Num'        : '4G_Cell_VOLTE UL Packet Loss Ratio_Num',
    'VoLTE UL packet loss Ratio_Den'        : '4G_Cell_VOLTE UL Packet Loss Ratio_Den',
    'Session Setup Success Rate_A_Num'      : '4G_Cell_Session Setup Success Rate_A_Num',
    'Session Setup Success Rate_A_Den'      : '4G_Cell_Session Setup Success Rate_A_Den',
    'Session Setup Success Rate_B_Num'      : '4G_Cell_Session Setup Success Rate_B_Num',
    'Session Setup Success Rate_B_Den'      : '4G_Cell_Session Setup Success Rate_B_Den',
    'Session Setup Success Rate_C_Num'      : '4G_Cell_Session Setup Success Rate_C_Num',
    'Session Setup Success Rate_C_Den'      : '4G_Cell_Session Setup Success Rate_C_Den',
    'Voice Call Success Rate (VoLTE)_Num'   : '4G_Cell_VoLTE CSSR_Num 1',
    'Voice Call Success Rate (VoLTE)_Den'   : '4G_Cell_VoLTE CSSR_Denom 1',
    'CSSR2N'                                : '4G_Cell_VoLTE CSSR_Num 2',
    'CSSR2D'                                : '4G_Cell_VoLTE CSSR_Denom 2',
    'CSSR3N'                                : '4G_Cell_VoLTE CSSR_Num 3',
    'CSSR3D'                                : '4G_Cell_VoLTE CSSR_Denom 3',
    'CSSR4N'                                : '4G_Cell_VoLTE CSSR_Num 4',
    'CSSR4D'                                : '4G_Cell_VoLTE CSSR_Denom 4',
    'E-RAB Drop Rate_Num'                   : '4G_LERABDropRate_Num',
    'E-RAB Drop Rate_Den'                   : '4G_LERABDropRate_Den',
    'Handover Success Rate Inter and Intra-Frequency_Num': '4G_Cell_Handover Success Rate Inter and Intra_Frequency_Num',
    'Handover Success Rate Inter and Intra-Frequency_Den': '4G_Cell_Handover Success Rate Inter and Intra_Frequency_Den',
    'CQI_Num'                               : '4G_Cell_CQI_Num',
    'CQI_Den'                               : '4G_Cell_CQI_Den',
    'DL QPSK Ratio_Num'                     : '4G_Cell_QPSK Rate_Num',
    'DL QPSK Ratio_Den'                     : '4G_Cell_QPSK Rate_Den',
    'Spectral Efficiency_Num'               : '4G_Spectral_Efficiency_DL_Num',
    'Spectral Efficiency_Den'               : '4G_Spectral_Efficiency_DL_Den',
    'DL Packet Loss (PDCP)_Num'             : '4G_Cell_DL Packet Loss (PDCP )_Num',
    'DL Packet Loss (PDCP)_Den'             : '4G_Cell_DL Packet Loss (PDCP )_Den',
    'UL Packet Loss (PDCP)_Num'             : '4G_Cell_UL Packet Loss (PDCP )_Num',
    'UL Packet Loss (PDCP)_Den'             : '4G_Cell_UL Packet Loss (PDCP )_Den',
    'Packet Latency'                        : '4G_Cell_Packet Latency_Num',
    'LatencyD'                              : '4G_Cell_Packet Latency_Den',
    'MIMO Transmission Rank2 Rate_Num'      : '4G_Cell_MIMO Transmission Rank eq 2 Rate_Num',
    'MIMO Transmission Rank2 Rate_Den'      : '4G_Cell_MIMO Transmission Rank eq 2 Rate_Den',
    'UL RSSI_Num'                           : '4G_UL RSSI_Num(dBm)',
    'UL RSSI_Den'                           : '4G_UL RSSI_Denom(dBm)',
    'UL RSSI'                               : '4G_ULRSSI_KPI(dBm)',
    'RSSI'                                  : '4G_LRSSI_KPI(dBm)',
    'Last tti_Num'                          : '4G_Cell_Last TTI Ratio_Num',
    'Last tti_Den'                          : '4G_Cell_Last TTI Ratio_Den',
    'Avg_TA_Num'                            : '4G_Average TA Num_MPI',
    'Avg_TA_Den'                            : '4G_Average TA Den_MPI',
    'RRC User PLMN (XL/Smart) & Total'      : '4G_Connected User_KPI',
    'ConnUeMax'                             : '4G_Connected User Max_KPI',
    'VoLTE User'                            : '4G_VoLTE User_KPI',
    'VolteUserMax'                          : '4G_VoLTE User Max_KPI',
    'NPM_EUT_PRB_Avail'                     : 'SQM_EUT_PRB_Avail(#)',
    'DL PRB Utilization'                    : 'Cap_RAN_4G_DL PRB Utilization_KPI',
    # '4G_Spectral_Efficiency_DL_KPI', '_KPI_V2', '_Num_V2', '_Den_V2' need
    # no rename — SF already uses the exact same names as HEADERS_4G for these.
    #
    # NOTE: HEADERS_4G indices 77-80 (4G_DL/UL Resource Block Utilizing Rate
    # Num_MPI/Den_MPI) have no corresponding column in this SF sample file at
    # all — SF appears to only report PRB via NPM_EUT_PRB_Avail/DL PRB
    # Utilization, not the Num_MPI/Den_MPI breakdown. Left unmapped (stays
    # blank for SF rows) rather than guessed; flag if a future SF file turns
    # out to carry these under yet another name.
}

_INTERNAL_COLS = {'__cluster__'}

# ── KPI aggregation rules for hourly→daily conversion (S3-T4) ──
# Source: SQL reference from senior engineer.
# Rule: sum these directly (traffic/user accumulation cols)
_KPI_SUM_COLS_4G = [
    '4G_Total Payload GB_KPI',
    '4G_VoLTE Traffic (Erl)_KPI',
    '4G_Connected User_KPI',
    '4G_Connected User Max_KPI',
    '4G_VoLTE User_KPI',
    '4G_VoLTE User Max_KPI',
]
# Rule: sum Num and Den separately, caller divides for final KPI
# Tuples of (numerator_col, denominator_col)
_KPI_SIMPLE_RATIO_4G = [
    # FIX (KPI mapping audit vs Huawei Big Data catalog): this used to reference
    # '4G_Downlink User Throughput_Num/_Den' — the RAW source name. But
    # _apply_rename_4g() (RENAME_COLS_4G, see above) renames that to
    # '4G_Cell_Downlink User Throughput_Num/_Den' before the Trend Macro Excel
    # is written (HEADERS_4G already expects the renamed form). Since Data
    # Library/query_library() import that already-renamed Excel, the column
    # in Parquet is always '4G_Cell_...', so this rule never matched and
    # Downlink User Throughput was silently skipped during hourly->daily
    # conversion. Now matches the post-rename name actually stored.
    ('4G_Cell_Downlink User Throughput_Num',
     '4G_Cell_Downlink User Throughput_Den'),
    ('4G_Cell_Uplink User Throughput_Num',
     '4G_Cell_Uplink User Throughput_Den'),
    ('4G_PDCP Cell Throughput DL_Num',
     '4G_PDCP Cell Throughput DL_Denom'),
    ('4G_PDCP Cell Throughput UL_Num',
     '4G_PDCP Cell Throughput UL_Den'),
    ('4G_LERABDropRate_Num',
     '4G_LERABDropRate_Den'),
    ('4G_Cell_Handover Success Rate Inter and Intra_Frequency_Num',
     '4G_Cell_Handover Success Rate Inter and Intra_Frequency_Den'),
    ('4G_Cell_CQI_Num',                '4G_Cell_CQI_Den'),
    ('4G_Cell_Last TTI Ratio_Num',     '4G_Cell_Last TTI Ratio_Den'),
    ('4G_Average TA Num_MPI',          '4G_Average TA Den_MPI'),
    ('4G_Spectral_Efficiency_DL_Num_V2',
     '4G_Spectral_Efficiency_DL_Den_V2'),
    ('4G_UL RSSI_Num(dBm)',            '4G_UL RSSI_Denom(dBm)'),
    # FIX (KPI mapping audit vs Huawei Big Data catalog): typo "MIME" -> "MIMO".
    # HEADERS_4G (below) already spells it correctly; this tuple didn't, so
    # the Num column here never matched the real Parquet column, and MIMO
    # Transmission Rank rate silently dropped its Num during daily conversion.
    ('4G_Cell_MIMO Transmission Rank eq 2 Rate_Num',
     '4G_Cell_MIMO Transmission Rank eq 2 Rate_Den'),
    ('4G_DL Resource Block Utilizing Rate Num_MPI',
     '4G_DL Resource Block Utilizing Rate Den_MPI'),
    ('4G_UL Resource Block Utilizing Rate Num_MPI',
     '4G_UL Resource Block Utilizing Rate Den_MPI'),
]

HEADERS_4G = [
    'Date', 'Hour', 'Time',
    '(4G Cell FDD)Operator', 'MOEntity',
    '(4G eNodeB FDD)MSC', '(4G Cell FDD)System',
    '(4G Cell FDD)TxRxMode', '(4G Cell FDD)Vendor', '(4G Cell FDD)BAND',
    '4G_NAV_Exclude_Project_KPI(%)', '4G_NAV_Include_Project_KPI(%)',
    '4G_NAV_KPI(%)', '4G_Total Payload GB_KPI', '4G_VoLTE Traffic (Erl)_KPI',
    '4G_Cell_Downlink User Throughput_Num', '4G_Cell_Downlink User Throughput_Den',
    '4G_Cell_Uplink User Throughput_Num', '4G_Cell_Uplink User Throughput_Den',
    '4G_PDCP Cell Throughput DL_Num', '4G_PDCP Cell Throughput DL_Denom',
    '4G_PDCP Cell Throughput UL_Num', '4G_PDCP Cell Throughput UL_Den',
    '4G_Cell_VOLTE DL Packet Loss Ratio_Num', '4G_Cell_VOLTE DL Packet Loss Ratio_Den',
    '4G_Cell_VOLTE UL Packet Loss Ratio_Num', '4G_Cell_VOLTE UL Packet Loss Ratio_Den',
    '4G_Cell_Session Setup Success Rate_A_Num', '4G_Cell_Session Setup Success Rate_A_Den',
    '4G_Cell_Session Setup Success Rate_B_Num', '4G_Cell_Session Setup Success Rate_B_Den',
    '4G_Cell_Session Setup Success Rate_C_Num', '4G_Cell_Session Setup Success Rate_C_Den',
    '4G_Cell_VoLTE CSSR_Num 1', '4G_Cell_VoLTE CSSR_Denom 1',
    '4G_Cell_VoLTE CSSR_Num 2', '4G_Cell_VoLTE CSSR_Denom 2',
    '4G_Cell_VoLTE CSSR_Num 3', '4G_Cell_VoLTE CSSR_Denom 3',
    '4G_Cell_VoLTE CSSR_Num 4', '4G_Cell_VoLTE CSSR_Denom 4',
    '4G_LERABDropRate_Num', '4G_LERABDropRate_Den',
    '4G_Cell_Handover Success Rate Inter and Intra_Frequency_Num',
    '4G_Cell_Handover Success Rate Inter and Intra_Frequency_Den',
    '4G_Cell_CQI_Num', '4G_Cell_CQI_Den',
    '4G_Cell_QPSK Rate_Num', '4G_Cell_QPSK Rate_Den',
    '4G_Spectral_Efficiency_DL_Num', '4G_Spectral_Efficiency_DL_Den',
    '4G_Cell_DL Packet Loss (PDCP )_Num', '4G_Cell_DL Packet Loss (PDCP )_Den',
    '4G_Cell_UL Packet Loss (PDCP )_Num', '4G_Cell_UL Packet Loss (PDCP )_Den',
    '4G_Cell_Packet Latency_Num', '4G_Cell_Packet Latency_Den',
    '4G_Cell_MIMO Transmission Rank eq 2 Rate_Num',
    '4G_Cell_MIMO Transmission Rank eq 2 Rate_Den',
    '4G_UL RSSI_Num(dBm)', '4G_UL RSSI_Denom(dBm)',
    '4G_ULRSSI_KPI(dBm)', '4G_LRSSI_KPI(dBm)',
    '4G_Cell_Last TTI Ratio_Num', '4G_Cell_Last TTI Ratio_Den',
    '4G_Average TA Num_MPI', '4G_Average TA Den_MPI',
    '4G_Connected User_KPI', '4G_Connected User Max_KPI',
    '4G_VoLTE User_KPI', '4G_VoLTE User Max_KPI',
    'SQM_EUT_PRB_Avail(#)', 'Cap_RAN_4G_DL PRB Utilization_KPI',
    '4G_Spectral_Efficiency_DL_KPI', '4G_Spectral_Efficiency_DL_KPI_V2',
    '4G_Spectral_Efficiency_DL_Num_V2', '4G_Spectral_Efficiency_DL_Den_V2',
    '4G_DL Resource Block Utilizing Rate Den_MPI',
    '4G_DL Resource Block Utilizing Rate Num_MPI',
    '4G_UL Resource Block Utilizing Rate Num_MPI',
    '4G_UL Resource Block Utilizing Rate Den_MPI',
]

assert len(HEADERS_4G) == 81, f"HEADERS_4G harus 81 kolom, dapat {len(HEADERS_4G)}"

CHUNK_SIZE = 300_000

# ══════════════════════════════════════════════════════════════════════════════
#  PATHS
# ══════════════════════════════════════════════════════════════════════════════

def get_app_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR      = get_app_base_dir()
SETTINGS_PATH = os.path.join(BASE_DIR, 'app_settings.json')
CONFIG_DIR    = os.path.join(BASE_DIR, 'config')
STORAGE_DIR   = os.path.join(BASE_DIR, 'storage')
EXPORTS_DIR   = os.path.join(BASE_DIR, 'exports')
LOGS_DIR      = os.path.join(BASE_DIR, 'logs')
DB_PATH       = os.path.join(STORAGE_DIR, 'rno_index.db')
# Legacy SQLite index (DB_PATH / table rno_index) is kept only for rollback
# safety. Since Sprint 3 the Data Library's real storage backend is Parquet —
# these two constants are the single source of truth for that path, reused by
# import_to_parquet(), reindex_all_files(), get_index_stats(), and _clear_index().
PARQUET_BASE   = os.path.join(STORAGE_DIR, 'parquet')
LIB_INDEX_PATH = os.path.join(STORAGE_DIR, 'library_index.json')
BUILDER_SCRIPT = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    'build_safe_mocn_siteref_zmg_v11.py'
)
KPI_JSON_PATH = os.path.join(CONFIG_DIR, 'kpi_aliases.json')
HISTORY_PATH  = os.path.join(STORAGE_DIR, 'export_history.json')

for _d in (CONFIG_DIR, STORAGE_DIR, EXPORTS_DIR, LOGS_DIR):
    os.makedirs(_d, exist_ok=True)

# ══════════════════════════════════════════════════════════════════════════════
#  PERSISTENT SETTINGS
# ══════════════════════════════════════════════════════════════════════════════

def load_settings():
    defaults = {
        'cache_path': '', 'input_dir': '', 'output_dir': '',
        'siteref_xlsx': '', 'library_dir': '', 'date_mode': 'No Split / Keep Full Input Range',
        'siteref_mode': 'snapshot',
    }
    if os.path.exists(SETTINGS_PATH):
        try:
            with open(SETTINGS_PATH, 'r', encoding='utf-8') as f:
                defaults.update(json.load(f))
        except Exception:
            pass
    return defaults


def save_settings(settings: dict):
    try:
        with open(SETTINGS_PATH, 'w', encoding='utf-8') as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ══════════════════════════════════════════════════════════════════════════════
#  KPI ALIASES
# ══════════════════════════════════════════════════════════════════════════════

def get_default_kpi_aliases():
    """Return the built-in default KPI alias dictionary."""
    return {
        "PRB": {
            "technology": "4G",
            "preferred_direct": ["Cap_RAN_4G_DL PRB Utilization_KPI"],
            "fallback_numerator": ["4G_DL Resource Block Utilizing Rate Num_MPI"],
            "fallback_denominator": ["4G_DL Resource Block Utilizing Rate Den_MPI"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 100, "unit": "%"
        },
        "TA": {
            "technology": "4G",
            "preferred_direct": [],
            "fallback_numerator": ["4G_Average TA Num_MPI"],
            "fallback_denominator": ["4G_Average TA Den_MPI"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 1, "unit": ""
        },
        "SE": {
            "technology": "4G",
            "preferred_direct": ["4G_Spectral_Efficiency_DL_KPI", "4G_Spectral_Efficiency_DL_KPI_V2"],
            "fallback_numerator": ["4G_Spectral_Efficiency_DL_Num", "4G_Spectral_Efficiency_DL_Num_V2"],
            "fallback_denominator": ["4G_Spectral_Efficiency_DL_Den", "4G_Spectral_Efficiency_DL_Den_V2"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 1, "unit": ""
        },
        "TNL": {
            "technology": "4G",
            "preferred_direct": [], "fallback_numerator": [], "fallback_denominator": [],
            "formula": "avg", "aggregation": "avg", "multiplier": 1, "unit": "",
            "search_keywords": ["TNL", "Transport"]
        },
        "Payload": {
            "technology": "4G",
            "preferred_direct": ["4G_Total Payload GB_KPI"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "sum", "aggregation": "sum", "multiplier": 1, "unit": "GB"
        },
        "RRC User": {
            "technology": "4G",
            "preferred_direct": ["4G_Connected User_KPI", "4G_Connected User Max_KPI"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "avg", "aggregation": "avg", "multiplier": 1, "unit": ""
        },
        "VoLTE Traffic": {
            "technology": "4G",
            "preferred_direct": ["4G_VoLTE Traffic (Erl)_KPI"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "sum", "aggregation": "sum", "multiplier": 1, "unit": "Erl"
        },
        "CSSR 2G": {
            "technology": "2G",
            "preferred_direct": [],
            "fallback_numerator": ["2G_Cell_Call Setup Success Rate_Num"],
            "fallback_denominator": ["2G_Cell_Call Setup Success Rate_Den"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 100, "unit": "%"
        },
        "Drop Rate 2G": {
            "technology": "2G",
            "preferred_direct": [],
            "fallback_numerator": ["2G_Cell_Perceive Drop Rate_Num"],
            "fallback_denominator": ["2G_Cell_Perceive Drop Rate_Den"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 100, "unit": "%"
        },
        "SDCCH SR 2G": {
            "technology": "2G",
            "preferred_direct": [],
            "fallback_numerator": ["2G_Cell_SDCCH Success Rate_Num"],
            "fallback_denominator": ["2G_Cell_SDCCH Success Rate_Den"],
            "formula": "weighted_ratio", "aggregation": "weighted_ratio",
            "multiplier": 100, "unit": "%"
        },
        "TCH Traffic": {
            "technology": "2G",
            "preferred_direct": ["2G_Tch Traffic_KPI"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "sum", "aggregation": "sum", "multiplier": 1, "unit": ""
        },
        "Voice Traffic": {
            "technology": "2G",
            "preferred_direct": ["2G_Voice Traffic Volume_KPI"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "sum", "aggregation": "sum", "multiplier": 1, "unit": ""
        },
        "NAV 2G": {
            "technology": "2G",
            "preferred_direct": ["NAV 2G KPI(%)"],
            "fallback_numerator": [], "fallback_denominator": [],
            "formula": "avg", "aggregation": "avg", "multiplier": 1, "unit": "%"
        },
    }


def load_kpi_aliases():
    """Load KPI aliases from JSON. Creates default if missing/corrupt/empty."""
    if os.path.exists(KPI_JSON_PATH):
        try:
            with open(KPI_JSON_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if data:  # non-empty dict
                return data
        except Exception:
            pass
    # Missing, corrupt, or empty — create defaults
    defaults = get_default_kpi_aliases()
    save_kpi_aliases(defaults)
    return defaults


def save_kpi_aliases(data: dict):
    try:
        with open(KPI_JSON_PATH, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT HISTORY
# ══════════════════════════════════════════════════════════════════════════════

def load_export_history():
    if os.path.exists(HISTORY_PATH):
        try:
            with open(HISTORY_PATH, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return []


def save_export_history(history: list):
    try:
        with open(HISTORY_PATH, 'w', encoding='utf-8') as f:
            json.dump(history, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
#  BACKUP / MERGE — bundle all built outputs into one folder or zip
# ══════════════════════════════════════════════════════════════════════════════

def create_backup_bundle(dest_dir, sources, as_zip=True, timestamp='',
                          log_fn=None):
    """Gather every built artifact into ONE place for backup.

    Args:
      dest_dir  : folder to write the bundle into.
      sources   : list of (label, path). Path may be a file or a directory.
                  Directories are copied recursively under <label>/…; files
                  under <label>/<basename>. Missing paths are skipped (logged).
      as_zip    : True → one <bundle>.zip; False → a plain <bundle>/ folder.
      timestamp : 'YYYYMMDD_HHMMSS' tag (caller supplies — Date.now not used here).

    Returns dict: {ok, output, n_files, total_bytes, included, skipped, error}.
    """
    import zipfile
    import shutil

    def _log(m, k='info'):
        if log_fn:
            log_fn(m, k)

    ts = timestamp or datetime.now().strftime('%Y%m%d_%H%M%S')
    base_name = f'ClusterSiteref_backup_{ts}'
    included, skipped = [], []

    # Build the flat file list first: (arcname, absolute_path, size)
    entries = []
    seen_arc = set()
    for label, path in sources:
        if not path or not os.path.exists(path):
            skipped.append((label, path or '(unset)'))
            continue
        if os.path.isdir(path):
            n0 = len(entries)
            for root, _dirs, files in os.walk(path):
                for fn in files:
                    ap  = os.path.join(root, fn)
                    rel = os.path.relpath(ap, path)
                    arc = os.path.join(base_name, label, rel)
                    if arc in seen_arc:
                        continue
                    seen_arc.add(arc)
                    try:
                        entries.append((arc, ap, os.path.getsize(ap)))
                    except OSError:
                        pass
            included.append((label, f'{len(entries) - n0} file(s)'))
        else:
            arc = os.path.join(base_name, label, os.path.basename(path))
            if arc not in seen_arc:
                seen_arc.add(arc)
                try:
                    entries.append((arc, path, os.path.getsize(path)))
                except OSError:
                    entries.append((arc, path, 0))
            included.append((label, os.path.basename(path)))

    if not entries:
        return {'ok': False, 'output': None, 'n_files': 0, 'total_bytes': 0,
                'included': included, 'skipped': skipped,
                'error': 'Nothing to back up — no source files found.'}

    total_bytes = sum(sz for _, _, sz in entries)
    try:
        os.makedirs(dest_dir, exist_ok=True)
        if as_zip:
            out_path = os.path.join(dest_dir, base_name + '.zip')
            with zipfile.ZipFile(out_path, 'w',
                                 compression=zipfile.ZIP_DEFLATED,
                                 allowZip64=True) as zf:
                for i, (arc, ap, _sz) in enumerate(entries, 1):
                    zf.write(ap, arcname=arc)
                    if log_fn and (i % 200 == 0 or i == len(entries)):
                        _log(f'  …zipped {i}/{len(entries)} files', 'info')
        else:
            out_path = os.path.join(dest_dir, base_name)
            for i, (arc, ap, _sz) in enumerate(entries, 1):
                # arc starts with base_name/… ; strip it, we already root at out_path
                rel = os.path.relpath(arc, base_name)
                dst = os.path.join(out_path, rel)
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                shutil.copy2(ap, dst)
                if log_fn and (i % 200 == 0 or i == len(entries)):
                    _log(f'  …copied {i}/{len(entries)} files', 'info')
    except Exception as e:
        return {'ok': False, 'output': None, 'n_files': len(entries),
                'total_bytes': total_bytes, 'included': included,
                'skipped': skipped, 'error': str(e)}

    return {'ok': True, 'output': out_path, 'n_files': len(entries),
            'total_bytes': total_bytes, 'included': included,
            'skipped': skipped, 'error': None}


# ══════════════════════════════════════════════════════════════════════════════
#  5G PROCESSOR  (ported from standalone 5g_processor.py)
# ══════════════════════════════════════════════════════════════════════════════

_5G_RENAME_MAP = {
    'HTI_DL PRB Utilization,'            : 'HTI_DL PRB Utilization',
    'HTI_DL PRB Utilization,_Den'         : 'HTI_DL PRB Utilization_Den',
    'HTI_DL PRB Utilization,_Num'         : 'HTI_DL PRB Utilization_Num',
    'HTI_DL Spectrum Effectiveness,'      : 'HTI_DL Spectrum Effectiveness',
    'HTI_DL Spectrum Effectiveness,_Den'  : 'HTI_DL Spectrum Effectiveness_Den',
    'HTI_DL Spectrum Effectiveness,_Num'  : 'HTI_DL Spectrum Effectiveness_Num',
    'HTI_UL PRB Utilization,'             : 'HTI_UL PRB Utilization',
    'HTI_UL PRB Utilization,_Den'         : 'HTI_UL PRB Utilization_Den',
    'HTI_UL PRB Utilization,_Num'         : 'HTI_UL PRB Utilization_Num',
    'N.UL.NI.Avg(dBm)'                    : 'N_UL_NI_Avg(dBm)',
}

_5G_INT_COLS = [
    'NR Cell ID', 'HTI_5G Active User Max',
    'HTI_DL User Throughput(Mbps)_Den',
    'HTI_SgNB Add Success Rate_Den', 'HTI_SgNB Add Success Rate_Num',
    'HTI_SgNB Drop Rate_Den', 'HTI_SgNB Drop Rate_Num',
    'HTI_PSSector change success rate (Intra-gNB)(%)_Den',
    'HTI_PSSector change success rate (Intra-gNB)(%)_Num',
    'HTI_PSSector change success rate (Inter-gNB)(%)_Den',
    'HTI_PSSector change success rate (Inter-gNB)(%)_Num',
    'Avg_TA_Den', 'HTI_Average CQI_Den', 'HTI_Average CQI_Num',
    'HTI_Cell Availability Rate_Den', 'HTI_Cell Availability Rate_Num',
    'HTI_Cell DL Average Throughput_Den',
    'HTI_Cell UL Average Throughput_Den', 'HTI_Cell UL Average Throughput_Num',
    'HTI_UL User Throughput(Mbps)_Den', 'HTI_UL User Throughput(Mbps)_Num',
]

_5G_RINJANI_SHEET      = 'RINJANI Sitelist DB'
_5G_RINJANI_DATA_START = 6
_5G_RINJANI_KEY_COL    = 1    # column B — New XL ID
_5G_RINJANI_CLUSTER_COL = 14  # column O — Cluster Name
_5G_RAW_SKIPROWS       = 6


def load_rinjani_5g_lookup(rinjani_path):
    """New XL ID (Tower Id) -> Cluster Name  from Rinjani Excel."""
    if not HAS_OPENPYXL:
        raise ImportError("openpyxl is required for 5G Rinjani lookup")
    import openpyxl
    wb = openpyxl.load_workbook(rinjani_path, data_only=True, read_only=True)
    if _5G_RINJANI_SHEET not in wb.sheetnames:
        raise ValueError(f"Sheet '{_5G_RINJANI_SHEET}' not found in {os.path.basename(rinjani_path)}")
    ws = wb[_5G_RINJANI_SHEET]
    lu = {}
    for row in ws.iter_rows(min_row=_5G_RINJANI_DATA_START,
                             max_col=_5G_RINJANI_CLUSTER_COL + 1):
        v = [c.value for c in row]
        key = v[_5G_RINJANI_KEY_COL]
        val = v[_5G_RINJANI_CLUSTER_COL]
        if key and str(key).strip() not in ('None', ''):
            lu[str(key).strip()] = val
    wb.close()
    return lu


def _5g_extract_tower_id(gnb_name):
    """#JAW-JK-KYB-1234#MC  ->  JAW-JK-KYB-1234"""
    m = re.search(r'#(JAW-[^#]+)#_?MC', str(gnb_name))
    return m.group(1) if m else None


def _5g_parse_cluster_name(cluster_val):
    """Parse 'H_31.73_CL15_Kota Jakarta Barat' -> {cl_num, cl_label, kota}."""
    s = str(cluster_val).strip()
    m = re.search(r'CL\s*0*(\d+)', s, re.IGNORECASE)
    if not m:
        safe_kota = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', s).strip()[:80] or 'UNKNOWN_AREA'
        return {'cluster_raw': s, 'cl_num': None, 'cl_label': 'CL_UNKNOWN', 'kota': safe_kota}
    cl_num  = int(m.group(1))
    after   = s[m.end():].strip(' _-')
    kota    = after if after else 'UNKNOWN_AREA'
    return {'cluster_raw': s, 'cl_num': cl_num, 'cl_label': f'CL{cl_num}', 'kota': kota}


def _5g_sanitize_filename(s):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', s).strip()


def _5g_make_cluster_filename(cluster_val, date_start, date_end, suffix=''):
    parsed = _5g_parse_cluster_name(cluster_val)
    label  = parsed['cl_label']
    kota   = parsed['kota']
    d1, d2 = date_start.strftime('%Y%m%d'), date_end.strftime('%Y%m%d')
    raw    = f'5G Trend_{label}_{kota}_{d1}-{d2}{suffix}.csv'
    s      = _5g_sanitize_filename(raw)
    return s[:195] + f'{suffix}.csv' if len(s) > 200 else s


def _5g_make_area_filename(kota_name, cl_numbers, date_start, date_end):
    cl_str = ','.join(str(c) for c in sorted(cl_numbers))
    d1, d2 = date_start.strftime('%Y%m%d'), date_end.strftime('%Y%m%d')
    return f'5G Trend_CL({cl_str})_{kota_name}_{d1}-{d2}.csv'


def process_5g_csv(csv_path, rinjani_lu):
    """
    Process one raw 5G CSV (Hourly or Daily).
    Daily files have 'Date' column; Hourly files have 'Time'.
    Returns (df, date_start, date_end, n_matched, n_unmatched, n_summary, period_type).
    """
    df = pd.read_csv(csv_path, skiprows=_5G_RAW_SKIPROWS,
                     encoding='utf-8-sig', low_memory=False)
    raw_rows = len(df)

    # 3a — Normalize time column: Daily 5G has 'Date', Hourly has 'Time'
    if 'Date' in df.columns and 'Time' not in df.columns:
        df = df.rename(columns={'Date': 'Time'})
        period_type = 'DAILY'
    elif 'Time' in df.columns:
        period_type = detect_period_type(df)
    else:
        raise KeyError('No Time or Date column found in 5G CSV')

    # Filter summary rows
    df = df[df['Time'].astype(str).str.match(r'\d{4}-\d{2}-\d{2}', na=False)].copy()
    n_summary = raw_rows - len(df)

    # Rename columns
    df = df.rename(columns=_5G_RENAME_MAP)

    # Extract Tower Id
    tower_series = df['gNodeB Name'].apply(_5g_extract_tower_id)

    # Lookup Cluster
    cluster_series = tower_series.map(rinjani_lu)
    n_matched   = int(cluster_series.notna().sum())
    n_unmatched = int(cluster_series.isna().sum())

    # Insert Cluster and Tower Id as first two columns
    df.insert(0, 'Tower Id', tower_series)
    df.insert(0, 'Cluster',  cluster_series)

    # 3b — Format Time: period-aware strftime
    if period_type == 'DAILY':
        df['Time'] = pd.to_datetime(df['Time']).dt.strftime('%Y-%m-%d')
    else:
        df['Time'] = pd.to_datetime(df['Time']).dt.strftime('%Y-%m-%d %H:%M')

    # Cast counter columns to Int64
    for col in _5G_INT_COLS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').astype('Int64')

    dates      = pd.to_datetime(df['Time']).dt.date
    date_start = dates.min()
    date_end   = dates.max()

    # 3c — Return includes period_type
    return df, date_start, date_end, n_matched, n_unmatched, n_summary, period_type


def export_5g_per_cluster(df, output_dir, log_fn=None):
    """
    Export one CSV per Cluster value.
    Returns list of result dicts: {cluster, kota, rows, status, output}.
    """
    results = []

    df_unmatched = df[df['Cluster'].isna() | (df['Cluster'].astype(str).str.strip() == '')]
    if len(df_unmatched) > 0:
        if log_fn:
            log_fn(f"  ⚠ WARNING: {len(df_unmatched):,} rows unmatched (no Rinjani cluster)", 'warn')
        dates_u = pd.to_datetime(df_unmatched['Time']).dt.date
        try:
            d1u = dates_u.min().strftime('%Y%m%d')
            d2u = dates_u.max().strftime('%Y%m%d')
        except Exception:
            d1u = d2u = datetime.now().strftime('%Y%m%d')
        unmatched_name = f'5G Trend_UNMATCHED_CLUSTER_{d1u}-{d2u}.csv'
        unmatched_path = os.path.join(output_dir, unmatched_name)
        df_unmatched.to_csv(unmatched_path, index=False, encoding='utf-8-sig')
        if log_fn:
            log_fn(f"  Unmatched rows exported: {unmatched_name}", 'warn')
        results.append({'cluster': 'UNMATCHED', 'kota': '-',
                        'rows': len(df_unmatched), 'status': 'WARN',
                        'output': unmatched_name})

    df_matched = df[df['Cluster'].notna() & (df['Cluster'].astype(str).str.strip() != '')]
    if df_matched.empty:
        return results

    cluster_groups = list(df_matched.groupby('Cluster', sort=True))
    seen_names = {}
    filename_map = {}

    for cluster_val, df_cl in cluster_groups:
        dates_cl = pd.to_datetime(df_cl['Time']).dt.date
        base_name = _5g_make_cluster_filename(cluster_val, dates_cl.min(), dates_cl.max())
        if base_name not in seen_names:
            seen_names[base_name] = 0
            filename_map[cluster_val] = base_name
        else:
            seen_names[base_name] += 1
            suffix = f'_{seen_names[base_name]:03d}'
            filename_map[cluster_val] = _5g_make_cluster_filename(
                cluster_val, dates_cl.min(), dates_cl.max(), suffix=suffix)

    for cluster_val, df_cl in cluster_groups:
        parsed   = _5g_parse_cluster_name(cluster_val)
        out_name = filename_map[cluster_val]
        out_path = os.path.join(output_dir, out_name)
        try:
            df_cl.to_csv(out_path, index=False, encoding='utf-8-sig')
            status = 'OK'
        except Exception as exc:
            if log_fn:
                log_fn(f"  ✗ Export error {out_name}: {exc}", 'err')
            status = 'FAIL'
        results.append({
            'cluster': f"{parsed['cl_label']} {parsed['kota']}",
            'kota': parsed['kota'], 'rows': len(df_cl),
            'status': status, 'output': out_name,
        })
        if log_fn:
            log_fn(f"  {parsed['cl_label']:<8} {parsed['kota']:<28} "
                   f"{len(df_cl):>7,} rows  {out_name}", 'ok' if status == 'OK' else 'err')
    return results


def export_5g_per_area(df, output_dir, log_fn=None):
    """
    Export one CSV per kota/area (derived from Cluster column).
    Returns list of output filenames.
    """
    from collections import defaultdict
    outputs = []
    area_frames = defaultdict(list)
    for _, row in df.iterrows():
        cv = row.get('Cluster')
        if pd.isna(cv) or str(cv).strip() == '':
            area_frames['UNKNOWN_AREA'].append(row)
            continue
        parsed = _5g_parse_cluster_name(cv)
        area_frames[parsed['kota']].append(row)

    for kota, rows in sorted(area_frames.items()):
        df_kota = pd.DataFrame(rows).reset_index(drop=True)
        # derive CL numbers for filename
        cl_set = set()
        for cv in df_kota['Cluster'].dropna().unique():
            p = _5g_parse_cluster_name(cv)
            if p['cl_num'] is not None:
                cl_set.add(p['cl_num'])
        dates_k = pd.to_datetime(df_kota['Time']).dt.date
        out_name = _5g_make_area_filename(kota, cl_set, dates_k.min(), dates_k.max())
        out_path = os.path.join(output_dir, out_name)
        try:
            df_kota.to_csv(out_path, index=False, encoding='utf-8-sig')
            if log_fn:
                log_fn(f"  {kota:<30} {len(df_kota):>7,} rows  {out_name}", 'ok')
            outputs.append(out_name)
        except Exception as exc:
            if log_fn:
                log_fn(f"  ✗ Export error {out_name}: {exc}", 'err')
    return outputs


def run_5g_processing(csv_path_or_list, rinjani_path, output_dir,
                      export_level, msg_queue):
    """
    Entry point for 5G processing called from the GUI thread.
    csv_path_or_list: single path or list of paths.
    export_level: 'per_cluster' or 'per_area'.
    Sends messages to msg_queue with type prefix '5g_'.
    """
    def log(text, kind='info'):
        msg_queue.put({'type': 'log', 'text': text, 'kind': kind})

    try:
        log("━━ 5G Processor ━━", 'info')
        log(f"  Rinjani: {os.path.basename(rinjani_path)}", 'info')

        rinjani_lu = load_rinjani_5g_lookup(rinjani_path)
        log(f"  ✓ Rinjani loaded: {len(rinjani_lu):,} entries", 'ok')

        csv_paths = [csv_path_or_list] if isinstance(csv_path_or_list, str) else csv_path_or_list
        os.makedirs(output_dir, exist_ok=True)

        total_matched = 0
        total_unmatched = 0
        total_rows = 0
        all_results = []
        all_dfs = []

        for csv_path in csv_paths:
            bname = os.path.basename(csv_path)
            log(f"\n  Processing: {bname}", 'info')
            df, ds, de, n_mat, n_unmat, n_sum, period_type = process_5g_csv(csv_path, rinjani_lu)
            total_rows     += len(df)
            total_matched  += n_mat
            total_unmatched += n_unmat
            log(f"  Period type 5G: {period_type}", 'info')
            log(f"  Rows: {len(df):,}  |  Matched: {n_mat:,}  |  "
                f"Unmatched: {n_unmat:,}  |  Summary skipped: {n_sum}", 'info')
            log(f"  Date range: {ds} → {de}", 'info')
            if n_unmat > 0:
                log(f"  ⚠ {n_unmat:,} rows have no Cluster mapping (Rinjani miss)", 'warn')
            all_dfs.append(df)

        # Merge all dataframes
        df_all = pd.concat(all_dfs, ignore_index=True) if len(all_dfs) > 1 else all_dfs[0]

        log(f"\n  Export level: {export_level}", 'info')

        if export_level == 'per_cluster':
            results = export_5g_per_cluster(df_all, output_dir, log_fn=log)
            n_ok    = sum(1 for r in results if r['status'] == 'OK')
            n_warn  = sum(1 for r in results if r['status'] == 'WARN')
            clusters_gen = sum(1 for r in results if r['status'] in ('OK', 'WARN'))
            log(f"\n  ✓ Export complete: {n_ok} cluster files, {n_warn} unmatched warnings", 'ok')
        else:
            out_files = export_5g_per_area(df_all, output_dir, log_fn=log)
            results = [{'output': f, 'status': 'OK'} for f in out_files]
            clusters_gen = len(out_files)
            log(f"\n  ✓ Export complete: {len(out_files)} area files", 'ok')

        report = {
            'tech': '5G',
            'n_rows': total_rows,
            'n_matched': total_matched,
            'n_unmatched': total_unmatched,
            'n_output_files': len([r for r in results if r['status'] in ('OK',)]),
            'export_level': export_level,
            'results': results,
        }
        msg_queue.put({'type': '5g_done', 'report': report, 'out_dir': output_dir})

    except Exception as exc:
        msg_queue.put({'type': '5g_error', 'text': traceback.format_exc()})


# ══════════════════════════════════════════════════════════════════════════════
#  SITEREF CACHE
# ══════════════════════════════════════════════════════════════════════════════

def load_cache(cache_path):
    if not os.path.exists(cache_path):
        raise FileNotFoundError(f"Cache tidak ditemukan:\n{cache_path}")
    with open(cache_path, 'r', encoding='utf-8') as f:
        cache = json.load(f)
    required = {'lookup', 'mo_to_cluster', 'clusters'}
    missing  = required - set(cache.keys())
    if missing:
        raise ValueError(f"Cache rusak — key hilang: {missing}")
    return cache['lookup'], cache['mo_to_cluster'], cache['clusters'], cache.get('_meta', {})


def make_resolver(lookup):
    def resolve(mo):
        s = str(mo).strip()
        if s in lookup:
            return lookup[s]
        try:
            k = str(int(float(s)))
            if k in lookup:
                return lookup[k]
        except Exception:
            pass
        return None
    return resolve

# ══════════════════════════════════════════════════════════════════════════════
#  CORE PROCESSING HELPERS  (preserved from v13)
# ══════════════════════════════════════════════════════════════════════════════

def _rss_mb():
    try:
        with open('/proc/self/status') as f:
            return int(f.read().split('VmRSS:')[1].split()[0]) / 1024
    except Exception:
        return None


def lepas_memori(log_fn=None):
    """Kembalikan memori yang sudah dilepas Python ke sistem operasi.

    gc.collect() melepas objek Python, tapi halamannya tetap dipegang arena
    glibc. malloc_trim(0) yang benar-benar mengembalikannya. Di Windows dan
    macOS libc-nya berbeda, jadi bagian itu dilewati diam-diam.
    """
    import gc
    sebelum = _rss_mb()
    gc.collect()
    try:
        ctypes.CDLL("libc.so.6").malloc_trim(0)
    except Exception:
        pass
    sesudah = _rss_mb()
    if log_fn and sebelum and sesudah and sebelum - sesudah > 20:
        log_fn(f"  Memori dilepas: {sebelum:,.0f} MB -> {sesudah:,.0f} MB", 'dim')
    return sebelum, sesudah


def _coerce_val(val):
    """Ubah satu nilai jadi sesuatu yang pasti bisa ditulis xlsxwriter.

    Versi lama hanya memeriksa isinstance(val, float) — menutup float bawaan
    dan np.float64 (subclass float), tapi melewatkan np.float32, np.float16,
    Decimal('NaN'), pd.NA, dan pd.NaT. Nilai-nilai itu lolos ke write_column()
    dan menjatuhkan seluruh penulisan file.
    """
    if val is None:
        return None
    if isinstance(val, str):
        return val
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(val, bool):
        return val
    if isinstance(val, numbers.Number):
        try:
            f = float(val)
        except (TypeError, ValueError, OverflowError):
            return None
        if not math.isfinite(f):
            return None
        if f == int(f) and abs(f) < 2**53:
            return int(f)
        return f
    return val


def _apply_rename_4g(df):
    rename = {s: d for s, d in RENAME_COLS_4G.items()
              if s in df.columns and d not in df.columns}
    return df.rename(columns=rename) if rename else df


def _normalize_sf_headers(df):
    """Rename SF-specific column headers to XL standard
    before pd.concat. Fixes SF MOEntity lookup failure.

    Also deduplicates after rename: RENAME_COLS_4G_SF maps
    both '(4G Cell FDD_SF)Band' and '(4G Cell FDD_SF)BAND'
    to '(4G Cell FDD)BAND'. If an SF CSV contains both source
    columns, the rename produces duplicate column names which
    crash pd.concat. Keep first occurrence, drop subsequent.
    """
    rename = {k: v for k, v in RENAME_COLS_4G_SF.items()
              if k in df.columns}
    if rename:
        df = df.rename(columns=rename)
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated(keep='first')]
    return df


def _apply_lookup_2g(df, resolve, lookup=None, siteref_mode='snapshot'):
    """Join siteref fields onto df_2g. See _apply_lookup_4g() docstring for
    siteref_mode semantics — same guarantee: output column 'VENDOR' is
    unchanged in name/position either way, only its value differs."""
    for c in LOOKUP_COLS_2G:
        if c in df.columns:
            df = df.drop(columns=[c])
    entries = df['MOEntity'].map(resolve)
    new_cols = pd.DataFrame({
        'TowerID': entries.map(lambda x: x.get('tower')  if x else None),
        'VENDOR' : entries.map(lambda x: x.get('vendor') if x else None),
        'Band'   : entries.map(lambda x: x.get('band')   if x else None),
    }, index=df.index)
    df = pd.concat([df, new_cols], axis=1)

    if siteref_mode == 'historical' and lookup is not None and 'Time' in df.columns:
        period_df = resolve_mocn_period(df[['MOEntity', 'Time']], lookup)
        df['VENDOR'] = period_df['vendor_used'].where(
            period_df['vendor_used'].notna(), df['VENDOR'])
    return df


def _apply_lookup_4g(df, resolve, lookup=None, siteref_mode='snapshot'):
    """Join siteref fields onto df_4g.

    siteref_mode:
      'snapshot'   — (default, unchanged behavior) each MOEntity gets ONE
                     vendor value: whatever is in the siteref right now.
                     This is what the app has always done.
      'historical' — Vendor is resolved per-ROW via resolve_mocn_period(),
                     comparing that row's own Time against mocn_datetime, so
                     a row from before the MOCN cutover gets vendor_before
                     and a row from after gets vendor_after. Requires a
                     cache built with vendor_before/vendor_after/mocn_datetime
                     (v11 CSV pipeline) — see run_processing() for the
                     fallback-to-snapshot guard when the cache doesn't have
                     these fields. OUTPUT COLUMN IS UNCHANGED: still writes
                     to '(4G Cell FDD)Vendor', same name/position — only the
                     value differs. See HEADERS_4G: no schema change either way.
    """
    col_map = {c.strip().lower(): c for c in df.columns}
    asli = {}
    for target in LOOKUP_COLS_4G:
        key = target.strip().lower()
        if key in col_map:
            asli[target] = df[col_map[key]].copy()   # simpan sebelum dibuang
            df      = df.drop(columns=[col_map[key]])
            col_map = {c.strip().lower(): c for c in df.columns}
    entries = df['MOEntity'].map(resolve)
    new_cols = pd.DataFrame({
        '(4G eNodeB FDD)MSC'   : entries.map(lambda x: x.get('tower')  if x else None),
        '(4G Cell FDD)System'  : entries.map(lambda x: x.get('system') if x else None),
        '(4G Cell FDD)TxRxMode': entries.map(lambda x: x.get('txrx')   if x else None),
        '(4G Cell FDD)Vendor'  : entries.map(lambda x: x.get('vendor') if x else None),
        '(4G Cell FDD)BAND'    : entries.map(lambda x: x.get('band')   if x else None),
    }, index=df.index)
    # Siteref tetap menang. Kalau ia tidak punya jawaban, pakai nilai dari CSV
    # daripada mengosongkan sel. MSC sengaja tidak dicadangkan — kolom itu
    # memang kosong total di tarikan cell PMOWS.
    _sel = {}
    for _k in ('(4G Cell FDD)System', '(4G Cell FDD)TxRxMode',
               '(4G Cell FDD)Vendor', '(4G Cell FDD)BAND'):
        if _k in asli:
            _kos = new_cols[_k].isna()
            _n = int((_kos & asli[_k].notna()).sum())
            if _n:
                _sel[_k] = _n
            new_cols[_k] = new_cols[_k].where(~_kos, asli[_k])
    df = pd.concat([df, new_cols], axis=1)
    df.attrs['lookup_fallback'] = _sel

    if siteref_mode == 'historical' and lookup is not None and 'Time' in df.columns:
        period_df = resolve_mocn_period(df[['MOEntity', 'Time']], lookup)
        df['(4G Cell FDD)Vendor'] = period_df['vendor_used'].where(
            period_df['vendor_used'].notna(), df['(4G Cell FDD)Vendor'])

    # FIX (SF data-loss bug): if this row came from an SF file, it carries a
    # real Tower/Site ID in '__sf_tower_hint__' (see RENAME_COLS_4G_SF) even
    # when the cell-level MOEntity isn't in siteref yet. Use it to backfill
    # MSC instead of leaving it None — this is exactly the case the earlier
    # "raw MSC column comes back empty" investigation ran into, except SF
    # happens to carry the value under a different raw column name.
    if '__sf_tower_hint__' in df.columns:
        df['(4G eNodeB FDD)MSC'] = df['(4G eNodeB FDD)MSC'].where(
            df['(4G eNodeB FDD)MSC'].notna(), df['__sf_tower_hint__'])
        df = df.drop(columns=['__sf_tower_hint__'])

    return df


def has_time_component(series):
    """Return True if any raw string value in series contains HH:MM or HH:MM:SS pattern."""
    import re as _re
    _pat = _re.compile(r'\d{1,2}:\d{2}')
    for v in series.dropna().astype(str).head(50):
        if _pat.search(v):
            return True
    return False


def hash_file(path: str) -> str:
    """Return MD5 hex digest of file at path.
    Used by import_excel_to_parquet() for skip-if-unchanged logic.
    """
    import hashlib
    h = hashlib.md5()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(8192), b''):
            h.update(chunk)
    return h.hexdigest()


def get_operational_day(ts) -> str:
    """Return operational day string YYYY-MM-DD.
    Operational Day = 06:00 to 05:59 next calendar day.
    2026-06-12 03:00 → '2026-06-11'
    2026-06-12 06:00 → '2026-06-12'
    """
    t = pd.Timestamp(ts)
    if t.hour < 6:
        return (t - pd.Timedelta(days=1)).strftime('%Y-%m-%d')
    return t.strftime('%Y-%m-%d')


def detect_period_type(df, filename=''):
    """
    Detect whether the data is HOURLY, DAILY, WEEKLY, PICO, BUSY_HOUR, or UNKNOWN.
    Uses Time column content as primary signal; filename as secondary.
    Returns one of: 'HOURLY', 'BUSY_HOUR', 'DAILY', 'WEEKLY', 'PICO', 'UNKNOWN'
    """
    fname_upper = os.path.basename(filename).upper() if filename else ''

    # Primary: check Time column content
    if 'Time' in df.columns:
        if has_time_component(df['Time']):
            # Has real HH:MM — could be HOURLY or BUSY_HOUR
            if 'BUSY' in fname_upper or '_BH' in fname_upper or 'BH_' in fname_upper:
                return 'BUSY_HOUR'
            return 'HOURLY'
        else:
            # Date-only Time values
            if 'WEEKLY' in fname_upper:
                return 'WEEKLY'
            if 'PICO' in fname_upper:
                return 'PICO'
            if 'DAILY' in fname_upper:
                return 'DAILY'
            return 'DAILY'   # date-only → treat as DAILY

    # Fallback: filename only
    if 'HOURLY' in fname_upper or '_HOURLY' in fname_upper:
        return 'HOURLY'
    if 'BUSY' in fname_upper or '_BH' in fname_upper:
        return 'BUSY_HOUR'
    if 'WEEKLY' in fname_upper:
        return 'WEEKLY'
    if 'PICO' in fname_upper:
        return 'PICO'
    if 'DAILY' in fname_upper:
        return 'DAILY'
    return 'UNKNOWN'


def _add_date_hour(df, period_type=None):
    """
    Add Date and Hour columns from Time.
    - If real time component exists (HOURLY/BUSY_HOUR): Hour = parsed hour integer.
    - If date-only (DAILY/WEEKLY/PICO/UNKNOWN): Hour = None (do not fake 0).
    period_type is optional; if None it is auto-detected from the dataframe.
    """
    df = df.copy()
    if period_type is None:
        period_type = detect_period_type(df)

    _is_hourly = period_type in ('HOURLY', 'BUSY_HOUR')

    # Always parse Time to datetime for Date extraction
    df['Time'] = pd.to_datetime(df['Time'], errors='coerce')
    df['Date'] = df['Time'].dt.strftime('%m/%d/%Y')

    if _is_hourly:
        df['Hour'] = df['Time'].dt.hour.where(df['Time'].notna(), other=None)
    else:
        # Date-only data: do NOT force Hour = 0
        df['Hour'] = None

    return df


def _make_headers_2g(df):
    fixed = ['Date', 'Hour', 'Time', 'MOEntity', 'TowerID', 'VENDOR', 'Band']
    extra = [c for c in df.columns if c not in set(fixed) and c not in _INTERNAL_COLS]
    return fixed + extra


def _group_by_cluster(df, mo_to_cluster):
    df = df.copy()
    df['__cluster__'] = df['MOEntity'].map(
        lambda x: mo_to_cluster.get(str(x).strip()))
    n_miss  = int(df['__cluster__'].isna().sum())
    grouped = {
        cname: sub.reset_index(drop=True)
        for cname, sub in df.dropna(subset=['__cluster__']).groupby('__cluster__')
    }
    return grouped, n_miss


def _cluster_label(cname, clusters):
    return clusters.get(cname, cname)


def _read_csv_chunked(path, log_fn=None):
    chunks = []
    try:
        for chunk in pd.read_csv(path, low_memory=False, chunksize=CHUNK_SIZE,
                                 encoding='utf-8', on_bad_lines='skip'):
            chunks.append(chunk)
    except UnicodeDecodeError:
        if log_fn:
            log_fn("  ⚠ UTF-8 gagal, coba latin-1...", 'warn')
        for chunk in pd.read_csv(path, low_memory=False, chunksize=CHUNK_SIZE,
                                 encoding='latin-1', on_bad_lines='skip'):
            chunks.append(chunk)
    if not chunks:
        return pd.DataFrame()
    return pd.concat(chunks, ignore_index=True)


def _write_excel(df, headers, out_path, log_fn=None):
    EPOCH  = pd.Timestamp('1899-12-30')
    wb     = xlsxwriter.Workbook(out_path, {'constant_memory': False})
    wb.set_properties({'created': GOLDEN_EPOCH})
    wb.use_zip64()
    ws     = wb.add_worksheet('Sheet1')
    base   = {'font_name': FONT_NAME, 'font_size': FONT_SIZE}
    std    = wb.add_format(base)
    dt_fmt = wb.add_format({**base, 'num_format': 'm/d/yy h:mm'})
    for ci, col in enumerate(headers):
        ws.write(0, ci, col, std)
    n_rows = len(df)
    col_arrays = {}
    for col in headers:
        if col == 'Time':
            raw = df['Time'].dt.to_pydatetime().tolist() if 'Time' in df.columns else [None]*n_rows
            serials = []
            for v in raw:
                try:
                    _s = (pd.Timestamp(v) - EPOCH).total_seconds() / 86400
                except Exception:
                    _s = None
                # NaT tidak melempar exception — ia menghasilkan nan diam-diam,
                # jadi hasilnya harus diperiksa, bukan cuma dibungkus try.
                if _s is not None and not (isinstance(_s, float) and math.isfinite(_s)):
                    _s = None
                serials.append(_s)
            col_arrays[col] = serials
        elif col in df.columns:
            col_arrays[col] = [_coerce_val(v) for v in df[col].tolist()]
        else:
            col_arrays[col] = [None] * n_rows
    # Jaring terakhir: nilai bermasalah bisa lahir DI DALAM pipeline (setelah
    # lookup, setelah concat), bukan cuma dari file sumber. Disaring di titik
    # terakhir, dan kolomnya disebut supaya kejadian berikutnya berupa
    # peringatan bernama, bukan traceback tanpa petunjuk.
    _rusak = {}
    for _col, _arr in col_arrays.items():
        _bersih = []
        _n = 0
        for _v in _arr:
            _ok = _coerce_val(_v)
            if _ok is not None and isinstance(_ok, float) and not math.isfinite(_ok):
                _ok = None
            if _ok is None and _v is not None and not (
                    isinstance(_v, float) and math.isnan(_v)):
                _n += 1
            _bersih.append(_ok)
        if _n:
            _rusak[_col] = _n
        col_arrays[_col] = _bersih
    if _rusak and log_fn:
        _rinci = ", ".join(f"{_c} ({_n:,})" for _c, _n in
                           sorted(_rusak.items(), key=lambda x: -x[1])[:6])
        log_fn(f"  \u26a0 Nilai tak tertulis dikosongkan pada {len(_rusak)} kolom: "
               f"{_rinci}. File tetap ditulis.", 'warn')

    for ci, col in enumerate(headers):
        ws.write_column(1, ci, col_arrays[col], dt_fmt if col == 'Time' else std)
    wb.close()


# ── Filename keyword sets for CSV detection ───────────────────────────────────
# Tier-1: exact known patterns
_2G_KW_TIER1 = ('2G_HOURLY', '2G HOURLY', '2G_DAILY', '2G DAILY',
                 '2G_WEEKLY', '2G WEEKLY', '2G_PICO', '2G PICO',
                 '2G_BH', '2G_BUSY', '2G_TREND', '2G TREND',
                 '2G_MACRO', '2G MACRO')
_4G_KW_TIER1 = ('4G_HOURLY', '4G HOURLY', '4G_DAILY', '4G DAILY',
                 '4G_WEEKLY', '4G WEEKLY', '4G_PICO', '4G PICO',
                 '4G_BH', '4G_BUSY', '4G_TREND', '4G TREND',
                 '4G_MACRO', '4G MACRO')
# Tier-2: bare technology tag — needs column validation before accepting
_2G_KW_TIER2 = ('_2G_', ' 2G ', '2G_', '-2G-')
_4G_KW_TIER2 = ('_4G_', ' 4G ', '4G_', '-4G-')

# Required columns that must exist in a valid performance CSV
_REQUIRED_COLS = {'MOEntity', 'Time'}


def _csv_has_required_cols(fpath):
    """Peek at header row only; return True if MOEntity and Time columns found."""
    try:
        hdr = pd.read_csv(fpath, nrows=0, encoding='utf-8',
                          on_bad_lines='skip').columns.tolist()
    except Exception:
        try:
            hdr = pd.read_csv(fpath, nrows=0, encoding='latin-1',
                              on_bad_lines='skip').columns.tolist()
        except Exception:
            return False
    hdr_set = set(hdr)
    return _REQUIRED_COLS.issubset(hdr_set)


def _classify_csv(fpath, log_fn=None):
    """
    Classify a CSV as '2G', '4G_XL', '4G_SF', or None.
    Strategy:
      1. Filename tier-1 keywords (most specific)
      2. Filename tier-2 keywords + column validation
      3. Column inspection alone as last resort
    Returns (tech_class, is_sf) where tech_class in ('2G','4G',None).
    """
    name = os.path.basename(fpath).upper()
    is_sf = '_SF' in name or ' SF ' in name

    # Tier-1 — reliable keyword match
    if any(p in name for p in _2G_KW_TIER1):
        return '2G', False
    if any(p in name for p in _4G_KW_TIER1):
        return '4G', is_sf

    # Tier-2 — bare tech tag, validate columns before accepting
    is_2g_t2 = any(p in name for p in _2G_KW_TIER2) or name.startswith('2G')
    is_4g_t2 = any(p in name for p in _4G_KW_TIER2) or name.startswith('4G')

    if is_2g_t2 or is_4g_t2:
        if not _csv_has_required_cols(fpath):
            if log_fn:
                log_fn(f"  ⚠ Skipped (missing MOEntity/Time columns): "
                       f"{os.path.basename(fpath)}", 'warn')
            return None, False
        if is_2g_t2 and not is_4g_t2:
            return '2G', False
        if is_4g_t2 and not is_2g_t2:
            return '4G', is_sf
        # Both match — inspect columns to disambiguate
        try:
            hdr = pd.read_csv(fpath, nrows=0, encoding='utf-8',
                              on_bad_lines='skip').columns.tolist()
        except Exception:
            hdr = []
        has_4g_col = any('4G' in c or '4g' in c.lower() for c in hdr)
        if has_4g_col:
            return '4G', is_sf
        return '2G', False

    return None, False


def find_csvs(input_dir, log_fn=None):
    """
    Scan input_dir for 2G and 4G CSV files.
    Detects HOURLY, DAILY, WEEKLY, PICO, BUSY_HOUR and other gRawDataTools output.
    Returns dict with keys: '2g', '4g', '4g_xl', '4g_sf'.
    """
    csv_2g, csv_4g_xl, csv_4g_sf = None, None, None
    all_4g = []
    skipped = []

    for f in sorted(glob.glob(os.path.join(input_dir, '*.csv'))):
        tech, is_sf = _classify_csv(f, log_fn=log_fn)
        bname = os.path.basename(f)
        if tech == '2G':
            if csv_2g is None:
                csv_2g = f
            else:
                # Prefer the file whose name has more specific keywords
                if log_fn:
                    log_fn(f"  ⚠ Multiple 2G CSVs found; using first: "
                           f"{os.path.basename(csv_2g)}", 'warn')
        elif tech == '4G':
            all_4g.append(f)
            if is_sf:
                if csv_4g_sf is None:
                    csv_4g_sf = f
                elif log_fn:
                    log_fn(f"  ⚠ Multiple 4G SF CSVs; using first: "
                           f"{os.path.basename(csv_4g_sf)}", 'warn')
            else:
                if csv_4g_xl is None:
                    csv_4g_xl = f
                elif log_fn:
                    log_fn(f"  ⚠ Multiple 4G XL CSVs; using first: "
                           f"{os.path.basename(csv_4g_xl)}", 'warn')
        else:
            skipped.append(bname)

    if skipped and log_fn:
        log_fn(f"  ℹ Skipped unrecognised CSV(s): {', '.join(skipped)}", 'info')

    return {'2g': csv_2g, '4g': all_4g, '4g_xl': csv_4g_xl, '4g_sf': csv_4g_sf}


def find_5g_csv(input_dir):
    """Detect a 5G raw KPI CSV inside input_dir by peeking column headers.

    A 5G export has 'Cell Name' + 'gNodeB Name' and NO 'MOEntity' column (same
    rule import_to_parquet uses). Returns the first matching path, or None.
    Lets Tab 1 use a SINGLE input folder for 2G/4G/5G instead of forcing a
    separate manual 5G file picker.
    """
    if not input_dir or not os.path.isdir(input_dir):
        return None
    for f in sorted(glob.glob(os.path.join(input_dir, '*.csv'))):
        try:
            hdr = pd.read_csv(f, nrows=0, encoding='utf-8').columns
        except Exception:
            try:
                hdr = pd.read_csv(f, nrows=0, encoding='latin-1').columns
            except Exception:
                continue
        cols = set(hdr)
        if 'Cell Name' in cols and 'gNodeB Name' in cols and 'MOEntity' not in cols:
            return f
    return None


def find_rinjani_xlsx(*dirs):
    """Find a Rinjani sitelist workbook (Rinjani*.xlsx / *Rinjani*Clean*) in any
    of the given directories. Returns the first match or None."""
    for d in dirs:
        if not d or not os.path.isdir(d):
            continue
        for pat in ('Rinjani*.xlsx', '*Rinjani*.xlsx', '*injani*Clean*.xlsx'):
            hits = sorted(glob.glob(os.path.join(d, pat)))
            if hits:
                return hits[0]
    return None



# ══════════════════════════════════════════════════════════════════════════════
#  OPERATIONAL DAY SPLITTING  (06:00 – 05:59:59 next day)
# ══════════════════════════════════════════════════════════════════════════════

OP_DAY_START_HOUR = 6


def _get_op_day(ts):
    if pd.isna(ts):
        return None
    if ts.hour < OP_DAY_START_HOUR:
        return (ts - timedelta(days=1)).date()
    return ts.date()


def _split_by_op_day(df):
    df = df.copy()
    df['__op_day__'] = df['Time'].apply(_get_op_day)
    days = sorted(d for d in df['__op_day__'].unique() if d is not None)
    if len(days) <= 1:
        clean = df.drop(columns=['__op_day__'])
        return {days[0]: clean} if days else {}
    result = {}
    for day in days:
        sub = df[df['__op_day__'] == day].drop(columns=['__op_day__']).copy()
        sub = sub.reset_index(drop=True)
        result[day] = sub
    return result


def _op_day_label(day):
    return day.strftime('%Y%m%d')


# ══════════════════════════════════════════════════════════════════════════════
#  DERIVED SECTOR
# ══════════════════════════════════════════════════════════════════════════════

def derive_sector(moentity):
    """Derive sector from last numeric digit of MOEntity."""
    s = str(moentity).strip()
    digits = re.findall(r'\d', s)
    if not digits:
        return 'Unknown'
    last = int(digits[-1])
    if last in (1, 4, 7):
        return 'Sector 1'
    elif last in (2, 5, 8):
        return 'Sector 2'
    elif last in (3, 6, 9):
        return 'Sector 3'
    return 'Unknown'


# ══════════════════════════════════════════════════════════════════════════════
#  COMPLETENESS LOGGING
# ══════════════════════════════════════════════════════════════════════════════

# ══════════════════════════════════════════════════════════════════════════════
#  ZMG TRACKER — cross-check PMOWS template completeness against the
#  ZMG XLSMART site tracker Google Sheet (feature request: detect sites
#  missing from a PMOWS query template right after Tab 1 processing).
# ══════════════════════════════════════════════════════════════════════════════

ZMG_TRACKER_CSV_URL = (
    "https://docs.google.com/spreadsheets/d/1-Y5f_NLz7RkUa4DATFq-vhpY3D1IqzHmxElQ2MJZ09k"
    "/export?format=csv&gid=1851828471"
)


def fetch_zmg_expected_sites(logfn=None, timeout=15):
    """Fetch the ZMG XLSMART Tracker sheet and return {cluster: {site_id_xl, ...}}.

    Uses 'Site ID XL' (not 'Site ID') — confirmed against real sheet data
    that pre-MOCN Smartfren/ZTE sites keep their old ZTE-style code
    ('ZJKT_4520') under 'Site ID', while 'Site ID XL' consistently uses the
    canonical XL Tower ID format that matches siteref's 'tower' field.
    Rows where 'Keep/Drop Final' is DROP are excluded (case/whitespace-safe
    match, same lesson as the earlier 'Drop'/'DROP'/'Drop ' siteref anomaly).

    This is a SUPPLEMENTARY QC check, not a pipeline-critical step — never
    raises. Any failure (network, unexpected sheet format, missing
    columns) logs a warning and returns {}, so Tab 1 processing itself
    never fails because this external sheet happened to be unreachable.
    """
    def log(msg, kind='warn'):
        if logfn:
            logfn(msg, kind)

    try:
        raw = pd.read_csv(ZMG_TRACKER_CSV_URL, header=None, dtype=str,
                          on_bad_lines='skip')
    except Exception as e:
        log(f"  ⚠ Gagal mengambil ZMG Tracker sheet ({e}) — pengecekan site "
             f"dilewati untuk run ini.", 'warn')
        return {}

    # Locate the real header row by content, not position — sheet exports can
    # have title/total rows above the actual header (same defensive pattern
    # as profile_and_sample.py's --header-row-index).
    header_row_idx = None
    col_map = {}
    for i in range(min(10, len(raw))):
        row_vals = [str(x).strip().lower() for x in raw.iloc[i].tolist()]
        if any('site id xl' in v for v in row_vals):
            header_row_idx = i
            for j, v in enumerate(row_vals):
                if 'new cluster name' in v:
                    col_map['cluster'] = j
                elif 'site id xl' in v:
                    col_map['site_id_xl'] = j
                elif 'keep' in v and 'drop' in v:
                    col_map['keep_drop'] = j
            break

    if header_row_idx is None or 'cluster' not in col_map or 'site_id_xl' not in col_map:
        log("  ⚠ Format ZMG Tracker sheet tidak dikenali (kolom 'New Cluster "
             "Name' / 'Site ID XL' tidak ditemukan) — pengecekan site dilewati.", 'warn')
        return {}

    data = raw.iloc[header_row_idx + 1:]
    result = {}
    n_total, n_dropped = 0, 0
    for _, row in data.iterrows():
        cluster = row.get(col_map['cluster'])
        site    = row.get(col_map['site_id_xl'])
        if pd.isna(cluster) or pd.isna(site):
            continue
        cluster = str(cluster).strip()
        site    = str(site).strip()
        if not cluster or not site:
            continue
        if 'keep_drop' in col_map:
            kd = row.get(col_map['keep_drop'])
            if pd.notna(kd) and 'DROP' in str(kd).strip().upper():
                n_dropped += 1
                continue
        result.setdefault(cluster, set()).add(site)
        n_total += 1

    log(f"  ✓ ZMG Tracker: {n_total:,} site aktif di {len(result)} cluster "
         f"({n_dropped:,} baris DROP di-exclude)", 'ok')
    return result


def _pr_moentity_sets_by_cluster(grouped):
    """{cluster: set(MOEntity)} from a grouped_2g/grouped_4g dict. Must be
    called BEFORE the Phase 2 write loops drain that dict (they `del` each
    cluster's dataframe as they go)."""
    return {cname: set(df['MOEntity'].astype(str).str.strip())
            for cname, df in grouped.items()}


def _pr_check_zmg_missing_sites(cluster_completeness, lookup, moentity_sets_2g,
                                moentity_sets_4g, zmg_expected, logboth):
    """Cross-check: for each cluster actually processed this run, which
    'Site ID XL' from the ZMG tracker never appeared in the raw data at
    all (i.e. the PMOWS query template is missing that site).

    A site counts as PRESENT if any of its MOEntity (per siteref's 'tower'
    field) shows up in EITHER the 2G or 4G data for that cluster — this
    check doesn't care which tech saw it, only whether the template pulled
    it at all. A site with zero MOEntity in siteref for its Tower ID is
    reported with a distinct reason ('site not in siteref either') per the
    user's confirmed design: same "missing" bucket, but visibly annotated,
    since that's a different root cause (siteref gap, not template gap).

    Returns a list of dict rows: [{'cluster','site_id_xl','reason'}, ...].
    Never raises — see fetch_zmg_expected_sites() for why this is best-effort.
    """
    if not zmg_expected:
        return []

    # Reverse index: Tower ID -> [MOEntity, ...], built from siteref lookup.
    tower_to_mos: dict = {}
    for mo, rec in lookup.items():
        if isinstance(rec, dict):
            tower = rec.get('tower')
            if tower:
                tower_to_mos.setdefault(str(tower).strip(), []).append(mo)

    rows = []
    for cname, cc in sorted(cluster_completeness.items()):
        cluster_label = cc['cluster']
        expected_sites = zmg_expected.get(cname) or zmg_expected.get(cluster_label)
        if not expected_sites:
            continue  # cluster not tracked in the ZMG sheet — nothing to compare
        seen_mo = (moentity_sets_2g.get(cname, set()) |
                   moentity_sets_4g.get(cname, set()))
        for site in sorted(expected_sites):
            mos_for_site = tower_to_mos.get(site)
            if not mos_for_site:
                rows.append({'cluster': cluster_label, 'site_id_xl': site,
                            'reason': 'Site tidak ada di siteref juga — cek siteref, bukan cuma template PMOWS'})
                continue
            if not any(mo in seen_mo for mo in mos_for_site):
                rows.append({'cluster': cluster_label, 'site_id_xl': site,
                            'reason': 'Tidak ada di data PMOWS — update template query'})

    if rows:
        n_clusters = len(set(r['cluster'] for r in rows))
        logboth(f"  ⚠ ZMG check: {len(rows):,} site hilang dari template PMOWS "
                 f"di {n_clusters} cluster — lihat sheet 'ZMG Missing Sites' di "
                 f"completeness report.", 'warn')
    else:
        logboth("  ✓ ZMG check: semua site tertrack lengkap di template PMOWS.", 'ok')

    return rows


def _write_completeness_report(report_data, run_date, logs_dir):
    """Write completeness_report_YYYYMMDD.xlsx to logs dir."""
    try:
        out_path = os.path.join(logs_dir, f'completeness_report_{run_date}.xlsx')
        wb = xlsxwriter.Workbook(out_path)
        wb.set_properties({'created': GOLDEN_EPOCH})
        bold  = wb.add_format({'bold': True, 'font_name': 'Segoe UI', 'font_size': 10})
        norm  = wb.add_format({'font_name': 'Segoe UI', 'font_size': 10})
        green = wb.add_format({'font_name': 'Segoe UI', 'font_size': 10, 'font_color': '#2e7d32'})
        red   = wb.add_format({'font_name': 'Segoe UI', 'font_size': 10, 'font_color': '#c62828'})
        yel   = wb.add_format({'font_name': 'Segoe UI', 'font_size': 10, 'font_color': '#f57f17'})

        # ── Sheet 1: Summary ──
        ws = wb.add_worksheet('Summary')
        rows = [
            ['Generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')],
            ['Run Date', run_date],
            ['2G Clusters Generated', report_data.get('n_2g_ok', 0)],
            ['4G Clusters Generated', report_data.get('n_4g_ok', 0)],
            ['Complete Clusters', report_data.get('n_complete', 0)],
            ['Missing 4G SF', report_data.get('n_missing_4g_sf', 0)],
            ['Missing 2G', report_data.get('n_missing_2g', 0)],
            ['Unmatched MOEntity rows', report_data.get('n_unmatched', 0)],
            ['ZMG Tracker: Missing Sites', len(report_data.get('zmg_missing_sites', []))],
        ]
        for r, (k, v) in enumerate(rows):
            ws.write(r, 0, k, bold)
            ws.write(r, 1, v, norm)
        ws.set_column(0, 0, 30)
        ws.set_column(1, 1, 20)

        # ── Sheet 2: Cluster Completeness ──
        ws2 = wb.add_worksheet('Cluster Completeness')
        hdr = ['Cluster', '2G Rows', '4G XL Rows', '4G SF Rows', '4G Combined',
               'Has 2G Output', 'Has 4G Output', 'Status']
        for ci, h in enumerate(hdr):
            ws2.write(0, ci, h, bold)
        for ri, row in enumerate(report_data.get('cluster_rows', []), start=1):
            status = row.get('status', '')
            fmt = green if status == 'COMPLETE' else (red if status in ('NO_VALID_ROWS', 'MISSING_4G_ALL') else yel)
            for ci, val in enumerate(row.values()):
                ws2.write(ri, ci, val, fmt if ci == len(row)-1 else norm)
        ws2.set_column(0, 0, 30)
        ws2.set_column(1, 7, 14)
        ws2.autofilter(0, 0, 0, len(hdr)-1)

        # ── Sheet 3: Source Files ──
        ws3 = wb.add_worksheet('Source Files')
        for ci, h in enumerate(['File Type', 'Filename', 'Status']):
            ws3.write(0, ci, h, bold)
        for ri, sf in enumerate(report_data.get('source_files', []), start=1):
            for ci, val in enumerate(sf):
                ws3.write(ri, ci, val, norm)

        # ── Sheet 4: Unmatched MOEntity ──
        ws4 = wb.add_worksheet('Unmatched MOEntity')
        hdr4 = ['Technology', 'Source File', 'MOEntity', 'Row Count', 'Suggested Action']
        for ci, h in enumerate(hdr4):
            ws4.write(0, ci, h, bold)
        for ri, row in enumerate(report_data.get('unmatched_rows', []), start=1):
            for ci, val in enumerate(row):
                ws4.write(ri, ci, val, norm)
        ws4.set_column(0, 4, 18)

        # ── Sheet 5: Missing Cluster ──
        ws5 = wb.add_worksheet('Missing Cluster')
        ws5.write(0, 0, 'Cluster', bold)
        ws5.write(0, 1, 'Missing What', bold)
        for ri, row in enumerate(report_data.get('missing_clusters', []), start=1):
            ws5.write(ri, 0, row[0], norm)
            ws5.write(ri, 1, row[1], norm)

        # ── Sheet 6: ZMG Missing Sites (site in ZMG tracker, absent from
        #    the PMOWS template query used to pull this run's raw data) ──
        zmg_rows = report_data.get('zmg_missing_sites', [])
        if zmg_rows:
            ws6 = wb.add_worksheet('ZMG Missing Sites')
            hdr6 = ['Cluster', 'Site ID XL', 'Reason']
            for ci, h in enumerate(hdr6):
                ws6.write(0, ci, h, bold)
            for ri, row in enumerate(zmg_rows, start=1):
                ws6.write(ri, 0, row['cluster'], norm)
                ws6.write(ri, 1, row['site_id_xl'], norm)
                ws6.write(ri, 2, row['reason'], red if 'siteref' in row['reason'] else yel)
            ws6.set_column(0, 0, 30)
            ws6.set_column(1, 1, 20)
            ws6.set_column(2, 2, 55)
            ws6.autofilter(0, 0, 0, len(hdr6)-1)

        wb.close()
        return out_path
    except Exception as e:
        return None


def _write_unmatched_report(unmatched_list, run_date, logs_dir):
    """Write unmatched_moentity_YYYYMMDD.xlsx."""
    try:
        out_path = os.path.join(logs_dir, f'unmatched_moentity_{run_date}.xlsx')
        wb = xlsxwriter.Workbook(out_path)
        wb.set_properties({'created': GOLDEN_EPOCH})
        bold = wb.add_format({'bold': True, 'font_name': 'Segoe UI', 'font_size': 10})
        norm = wb.add_format({'font_name': 'Segoe UI', 'font_size': 10})
        ws   = wb.add_worksheet('Unmatched')
        hdr  = ['Technology', 'Source File', 'MOEntity', 'Row Count', 'Suggested Action']
        for ci, h in enumerate(hdr):
            ws.write(0, ci, h, bold)
        for ri, row in enumerate(unmatched_list, start=1):
            for ci, val in enumerate(row):
                ws.write(ri, ci, val, norm)
        ws.set_column(0, 4, 20)
        ws.autofilter(0, 0, 0, 4)
        wb.close()
        return out_path
    except Exception:
        return None


def _write_process_log(log_lines, run_date, logs_dir):
    """Write process_log_YYYYMMDD.txt."""
    try:
        out_path = os.path.join(logs_dir, f'process_log_{run_date}.txt')
        with open(out_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(log_lines))
        return out_path
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════════════════
#  PROCESSING ENGINE (worker thread)
# ══════════════════════════════════════════════════════════════════════════════

def _pr_load_siteref(cache_path, siteref_mode, logboth, prog):
    """Load the siteref cache and resolve the effective siteref_mode.

    Extracted from run_processing() (was inline) — pure function, no
    behavior change. Returns (lookup, mo_to_cluster, clusters, meta,
    resolve, siteref_mode) where siteref_mode may have been downgraded
    from 'historical' to 'snapshot' if the cache doesn't support it.
    """
    logboth("Memuat siteref cache...", 'info')
    prog(2, "Memuat cache...")
    lookup, mo_to_cluster, clusters, meta = load_cache(cache_path)
    resolve = make_resolver(lookup)
    logboth(f"  ✓ Cache: {meta.get('n_entries','?'):,} entries, "
            f"{meta.get('n_clusters','?')} cluster — Build: {meta.get('built_at','?')}", 'ok')

    # FIX (siteref temporal-awareness gap): only fall through to
    # 'historical' if the cache actually has vendor_before/vendor_after
    # populated for at least some entries — a cache built via the legacy
    # xlsx loader (run_build_siteref) only has a single 'vendor' field,
    # so resolve_mocn_period() would silently return vendor_used=None
    # for everyone. Auto-fallback here means a stale UI toggle can never
    # produce a report with a blank Vendor column.
    cache_supports_historical = any(
        isinstance(v, dict) and (v.get('vendor_before') or v.get('vendor_after'))
        for v in list(lookup.values())[:2000]  # sample is enough; whole dict can be large
    )
    if siteref_mode == 'historical' and not cache_supports_historical:
        logboth(
            "  ⚠ Historical (MOCN-aware) vendor requested, but this cache has "
            "no vendor_before/vendor_after data (built from a snapshot-only "
            "siteref). Falling back to Snapshot mode for this run — rebuild "
            "the cache from the v11 CSV pipeline (safe_siteref_cell_level.csv) "
            "to enable historical vendor resolution.", 'warn')
        siteref_mode = 'snapshot'
    elif siteref_mode == 'historical':
        logboth("  ✓ Historical (MOCN-aware) vendor resolution active for this run.", 'ok')

    return lookup, mo_to_cluster, clusters, meta, resolve, siteref_mode


def _pr_check_source_files(csvs, logboth):
    """Log FOUND/MISSING status for 2G/4G XL/4G SF source files and build the
    source_files_report table. Extracted from run_processing() — pure
    function, no behavior change."""
    source_files_report = []
    logboth("\n━━ Source File Check ━━", 'info')
    if csvs['2g']:
        logboth(f"  2G CSV      : FOUND  ({os.path.basename(csvs['2g'])})", 'ok')
        source_files_report.append(['2G CSV', os.path.basename(csvs['2g']), 'FOUND'])
    else:
        logboth("  2G CSV      : MISSING", 'warn')
        logboth("  WARNING: 2G file not found. 2G output will be skipped.", 'warn')
        source_files_report.append(['2G CSV', '-', 'MISSING'])

    if csvs['4g_xl']:
        logboth(f"  4G XL CSV   : FOUND  ({os.path.basename(csvs['4g_xl'])})", 'ok')
        source_files_report.append(['4G XL CSV', os.path.basename(csvs['4g_xl']), 'FOUND'])
    else:
        logboth("  4G XL CSV   : MISSING", 'warn')
        source_files_report.append(['4G XL CSV', '-', 'MISSING'])

    if csvs['4g_sf']:
        logboth(f"  4G SF CSV   : FOUND  ({os.path.basename(csvs['4g_sf'])})", 'ok')
        source_files_report.append(['4G SF CSV', os.path.basename(csvs['4g_sf']), 'FOUND'])
    else:
        logboth("  4G SF CSV   : MISSING", 'warn')
        if csvs['4g_xl']:
            logboth("  WARNING: 4G SF file not found. 4G output will only use available 4G source data.", 'warn')
        source_files_report.append(['4G SF CSV', '-', 'MISSING'])

    return source_files_report


def _pr_load_2g(csv_2g_path, resolve, lookup, siteref_mode, mo_to_cluster,
                unmatched_all, logboth, prog):
    """Load, lookup-enrich, and cluster-group the 2G CSV (if present).
    Extracted from run_processing() — pure function, no behavior change.
    Mutates unmatched_all in place (same pattern as the original inline
    code) and returns (grouped_2g, raw_2g_rows, unmatched_2g_mo)."""
    grouped_2g  = {}
    raw_2g_rows = 0
    unmatched_2g_mo = {}
    if not csv_2g_path:
        return grouped_2g, raw_2g_rows, unmatched_2g_mo

    prog(8, "Loading 2G...")
    logboth(f"  Loading 2G ({os.path.basename(csv_2g_path)})...", 'info')
    df_2g = _read_csv_chunked(csv_2g_path, log_fn=logboth)
    raw_2g_rows = len(df_2g)
    logboth(f"  Loaded: {raw_2g_rows:,} rows", 'info')
    if 'MOEntity' not in df_2g.columns:
        logboth("  ⚠ Kolom MOEntity tidak ditemukan di 2G CSV — skip", 'warn')
    else:
        prog(12, "Lookup 2G siteref...")
        # Track unmatched before lookup
        miss_mask = df_2g['MOEntity'].map(lambda x: resolve(x) is None)
        if miss_mask.any():
            miss_df = df_2g[miss_mask]
            counts  = miss_df['MOEntity'].value_counts()
            for mo, cnt in counts.items():
                unmatched_2g_mo[str(mo)] = cnt
                unmatched_all.append(['2G', os.path.basename(csv_2g_path),
                                      str(mo), cnt, 'Check siteref cache'])
        df_2g = _apply_lookup_2g(df_2g, resolve, lookup=lookup, siteref_mode=siteref_mode)
        grouped_2g, n_miss = _group_by_cluster(df_2g, mo_to_cluster)
        if n_miss:
            logboth(f"  ⚠ {n_miss:,} rows tidak match siteref — dilewati", 'warn')
        logboth(f"  ✓ 2G: {len(grouped_2g)} cluster ditemukan", 'ok')
    del df_2g
    return grouped_2g, raw_2g_rows, unmatched_2g_mo


def _pr_load_4g(csv_4g_paths, resolve, lookup, siteref_mode, mo_to_cluster,
                unmatched_all, logboth, prog):
    """Load, rename, lookup-enrich, and cluster-group the 4G CSV(s) — XL
    and/or SF, 1 or 2 files. Extracted from run_processing() — pure
    function, no behavior change (this is the single biggest contributor to
    run_processing()'s pre-refactor cyclomatic complexity of 85).

    Mutates unmatched_all in place (same pattern as the original inline
    code). Returns (grouped_4g, raw_4g_rows, raw_4g_xl, raw_4g_sf,
    unmatched_4g_mo, cluster_4g_xl_rows, cluster_4g_sf_rows).
    """
    grouped_4g  = {}
    raw_4g_rows = 0
    raw_4g_xl   = 0
    raw_4g_sf   = 0
    unmatched_4g_mo = {}
    # Per-cluster XL/SF row counts (populated after grouping)
    cluster_4g_xl_rows: dict = {}
    cluster_4g_sf_rows: dict = {}
    if not csv_4g_paths:
        return (grouped_4g, raw_4g_rows, raw_4g_xl, raw_4g_sf,
                unmatched_4g_mo, cluster_4g_xl_rows, cluster_4g_sf_rows)

    if len(csv_4g_paths) == 1:
        logboth("  ⚠ 4G: hanya 1 file (idealnya 2: XL + SF)", 'warn')
    dfs = []
    for i, p in enumerate(csv_4g_paths):
        tag = '[SF]' if '_SF' in os.path.basename(p).upper() else '[XL]'
        prog(15 + i*7, f"Loading 4G {tag}...")
        logboth(f"  Loading 4G {tag} ({os.path.basename(p)})...", 'info')
        chunk_df = _read_csv_chunked(p, log_fn=logboth)
        logboth(f"  Loaded: {len(chunk_df):,} rows", 'info')
        filename_tag = 'SF' if '_SF' in os.path.basename(p).upper() else 'XL'
        if filename_tag == 'SF':
            chunk_df = _normalize_sf_headers(chunk_df)
            raw_4g_sf += len(chunk_df)
        else:
            # FIX (XL+SF rename collision, found via Site-by-Request tab
            # testing): _apply_rename_4g() was applied to the COMBINED
            # dataframe AFTER concat. But it defensively skips a rename
            # when the target column already exists (to avoid creating a
            # duplicate) — and since SF's OWN rename (above) already
            # produces 3 of the same target names (Downlink User
            # Throughput_Num/_Den, Cap_RAN_4G_DL PRB Utilization_KPI)
            # before concat, XL's raw columns for those 3 KPIs were
            # silently never renamed once an SF file was present in the
            # same run — XL rows lost those 3 KPIs entirely, SF rows kept
            # theirs. Renaming XL per-chunk, same timing as SF, means both
            # techs' data lands in the target column before concat ever
            # sees both raw and target names at once — no collision possible.
            chunk_df = _apply_rename_4g(chunk_df)
            raw_4g_xl += len(chunk_df)
        # FIX (Operator mislabeling anomaly): __source_type__ used to be
        # set for the WHOLE file from its filename alone. But a file
        # named plainly "4G_Hourly.csv" (no "_SF") can still contain
        # rows whose own '(4G Cell FDD)Operator' value is 'SF' — those
        # rows were being silently counted as XL in the per-cluster
        # completeness report (cluster_4g_xl_rows/cluster_4g_sf_rows),
        # purely because of the filename, not their actual content.
        # Now content wins: use the row's own Operator value when
        # present, and only fall back to the filename-based tag for
        # rows where Operator is blank/missing.
        op_col = '(4G Cell FDD)Operator'
        if op_col in chunk_df.columns:
            op_upper = chunk_df[op_col].astype(str).str.strip().str.upper()
            row_tag  = op_upper.where(op_upper.isin(['XL', 'SF']), filename_tag)
            n_mismatch = int((row_tag != filename_tag).sum())
            if n_mismatch:
                logboth(f"  ⚠ {n_mismatch:,} row(s) in this file have Operator="
                         f"'{'SF' if filename_tag=='XL' else 'XL'}' despite the "
                         f"filename saying {filename_tag} — counted by their actual "
                         f"Operator value, not the filename.", 'warn')
            chunk_df['__source_type__'] = row_tag
        else:
            chunk_df['__source_type__'] = filename_tag
        dfs.append(chunk_df)
    prog(30, "Concat 4G XL + SF...")
    df_4g = pd.concat(dfs, ignore_index=True) if len(dfs) > 1 else dfs[0]
    del dfs
    raw_4g_rows = len(df_4g)
    logboth(f"  Total 4G: {raw_4g_rows:,} rows  (XL: {raw_4g_xl:,}  SF: {raw_4g_sf:,})", 'info')
    if 'MOEntity' not in df_4g.columns:
        logboth("  ⚠ Kolom MOEntity tidak ditemukan di 4G CSV — skip", 'warn')
    else:
        prog(35, "Rename + Lookup 4G...")
        miss_mask = df_4g['MOEntity'].map(lambda x: resolve(x) is None)
        if miss_mask.any():
            miss_df = df_4g[miss_mask]
            counts  = miss_df['MOEntity'].value_counts()
            for mo, cnt in counts.items():
                unmatched_4g_mo[str(mo)] = cnt
                src = os.path.basename(csv_4g_paths[0])
                unmatched_all.append(['4G', src, str(mo), int(cnt), 'Check siteref cache'])
        # NOTE: XL rename now happens per-chunk above (before concat), not
        # here — see the collision fix in the loading loop's comment.
        df_4g = _apply_lookup_4g(df_4g, resolve, lookup=lookup, siteref_mode=siteref_mode)
        # Group by cluster; preserve __source_type__ for per-cluster stats
        df_4g_tmp = df_4g.copy()
        df_4g_tmp['__cluster__'] = df_4g_tmp['MOEntity'].map(
            lambda x: mo_to_cluster.get(str(x).strip()))
        # Calculate per-cluster XL/SF row counts
        for cname_g, grp in df_4g_tmp.dropna(subset=['__cluster__']).groupby('__cluster__'):
            cluster_4g_xl_rows[cname_g] = int((grp['__source_type__'] == 'XL').sum())
            cluster_4g_sf_rows[cname_g] = int((grp['__source_type__'] == 'SF').sum())
        del df_4g_tmp
        # Remove __source_type__ before normal grouping
        if '__source_type__' in df_4g.columns:
            df_4g = df_4g.drop(columns=['__source_type__'])
        grouped_4g, n_miss = _group_by_cluster(df_4g, mo_to_cluster)
        if n_miss:
            logboth(f"  ⚠ {n_miss:,} rows tidak match siteref — dilewati", 'warn')
        logboth(f"  ✓ 4G: {len(grouped_4g)} cluster ditemukan", 'ok')
    del df_4g
    return (grouped_4g, raw_4g_rows, raw_4g_xl, raw_4g_sf,
            unmatched_4g_mo, cluster_4g_xl_rows, cluster_4g_sf_rows)


def _pr_detect_periods(csv_2g_path, csv_4g_paths, logboth):
    """Detect HOURLY/DAILY/BUSY_HOUR/... period type for the 2G and 4G
    source files by sampling their 'Time' column. Extracted from
    run_processing() — pure function, no behavior change. Note: the
    original code's first _2g_period assignment (via an empty DataFrame)
    was always immediately overwritten by the real sample-based detection
    below when csvs['2g'] is set — preserved here in the same harmless
    no-op form for exact behavioral parity."""
    _2g_period = detect_period_type(
        pd.DataFrame({'Time': []}), filename=csv_2g_path or '') if csv_2g_path else 'UNKNOWN'
    _4g_period = 'UNKNOWN'
    if csv_4g_paths:
        # Read a tiny sample to detect period
        try:
            _sample = pd.read_csv(csv_4g_paths[0], nrows=20, usecols=['Time'],
                                  encoding='utf-8', on_bad_lines='skip')
        except Exception:
            try:
                _sample = pd.read_csv(csv_4g_paths[0], nrows=20, usecols=['Time'],
                                      encoding='latin-1', on_bad_lines='skip')
            except Exception:
                _sample = pd.DataFrame({'Time': []})
        _4g_period = detect_period_type(_sample, filename=csv_4g_paths[0])
    if csv_2g_path:
        try:
            _sample2 = pd.read_csv(csv_2g_path, nrows=20, usecols=['Time'],
                                   encoding='utf-8', on_bad_lines='skip')
        except Exception:
            try:
                _sample2 = pd.read_csv(csv_2g_path, nrows=20, usecols=['Time'],
                                       encoding='latin-1', on_bad_lines='skip')
            except Exception:
                _sample2 = pd.DataFrame({'Time': []})
        _2g_period = detect_period_type(_sample2, filename=csv_2g_path)
    logboth(f"  Period type  2G: {_2g_period}  |  4G: {_4g_period}", 'info')
    return _2g_period, _4g_period


def _pr_warn_non_hourly_split(tech, period, logboth):
    """Extracted from run_processing() (was a nested closure) — pure
    function, no behavior change; run_date/logboth were the only closure
    captures, now explicit parameters."""
    logboth(
        f"  ⚠ WARNING [{tech}]: Split by Operational Day requires hourly timestamp data. "
        f"This file appears to be {period} (date-only/non-hourly) data, "
        f"so output will be kept as full input range.", 'warn')


PERIOD_SUFFIX = {"HOURLY":"", "DAILY":"_Daily", "BUSY_HOUR":"_BH",
                 "WEEKLY":"_Weekly", "PICO":"_Pico", "UNKNOWN":""}


def period_suffix(period):
    return PERIOD_SUFFIX.get(str(period or "").strip().upper(), "")


def _pr_build_no_split_output(df, tech_prefix, short, out_dir, headers, run_date, logfn, period=None):
    """Write one Excel file per cluster with full date range in filename.
    Extracted from run_processing() (was a nested closure) — pure function,
    no behavior change; run_date was the only closure capture, now an
    explicit parameter."""
    valid_times = df['Time'].dropna()
    if len(valid_times):
        d_start = valid_times.min().strftime('%Y%m%d')
        d_end   = valid_times.max().strftime('%Y%m%d')
    else:
        d_start = d_end = run_date
    fname = f'{tech_prefix} {short}_{d_start}-{d_end}{period_suffix(period)}.xlsx'
    _write_excel(df, headers, os.path.join(out_dir, fname))
    logfn(f"    📄 {tech_prefix} {short} [{d_start}→{d_end}]: {len(df):,} rows", 'ok')
    return 1, len(df)  # n_files, total_rows


def _pr_build_op_day_output(df, tech_prefix, short, out_dir, headers, logfn):
    """Split by 06:00–05:59 operational day and write one file per day.
    Extracted from run_processing() (was a nested closure) — pure
    function, no behavior change."""
    day_map = _split_by_op_day(df)
    total_rows = 0
    n_files    = 0
    for day, ddf in sorted(day_map.items()):
        end_day = day + timedelta(days=1)
        fname   = (f'{tech_prefix} {short}_'
                   f'{_op_day_label(day)}-{_op_day_label(end_day)}.xlsx')
        _write_excel(ddf, headers, os.path.join(out_dir, fname))
        total_rows += len(ddf)
        n_files    += 1
        logfn(f"    📄 {tech_prefix} {short} [op-day {day}→{end_day}]: {len(ddf):,} rows", 'ok')
    return n_files, total_rows


def _pr_write_no_split_combined(grouped_2g, grouped_4g, _2g_period, _4g_period,
                                out_subdir, run_date, summary, logboth):
    """'No Split' mode: write ALL clusters combined into one file per
    technology. Extracted from run_processing() — pure function, no
    behavior change. Mutates `summary` in place (same pattern as the
    original inline code)."""
    date_range = run_date
    if grouped_2g:
        df_all_2g = pd.concat(grouped_2g.values(), ignore_index=True)
        df_all_2g = _add_date_hour(df_all_2g, period_type=_2g_period)
        df_all_2g = df_all_2g[df_all_2g['TowerID'].notna()].copy()
        if not df_all_2g.empty:
            valid_times = df_all_2g['Time'].dropna()
            if len(valid_times):
                date_range = (f"{valid_times.min().strftime('%Y%m%d')}-"
                              f"{valid_times.max().strftime('%Y%m%d')}")
            output_path = os.path.join(
                out_subdir, f"2G Trend Macro ALL_CLUSTERS_{date_range}.xlsx")
            _write_excel(df_all_2g, _make_headers_2g(df_all_2g), output_path)
            logboth(f"  ✓ 2G ALL_CLUSTERS: {len(df_all_2g):,} rows → {os.path.basename(output_path)}", 'ok')
            summary.append({'cluster':'ALL_CLUSTERS','type':'2G','rows':len(df_all_2g),'drop':0,'status':'OK','days':1})
    if grouped_4g:
        df_all_4g = pd.concat(grouped_4g.values(), ignore_index=True)
        df_all_4g = _add_date_hour(df_all_4g, period_type=_4g_period)
        df_all_4g = df_all_4g[df_all_4g['(4G Cell FDD)System'].notna()].copy()
        if not df_all_4g.empty:
            valid_times = df_all_4g['Time'].dropna()
            if len(valid_times):
                date_range = (f"{valid_times.min().strftime('%Y%m%d')}-"
                              f"{valid_times.max().strftime('%Y%m%d')}")
            output_path = os.path.join(
                out_subdir, f"4G Trend Macro ALL_CLUSTERS_{date_range}.xlsx")
            _write_excel(df_all_4g, HEADERS_4G, output_path)
            logboth(f"  ✓ 4G ALL_CLUSTERS: {len(df_all_4g):,} rows → {os.path.basename(output_path)}", 'ok')
            summary.append({'cluster':'ALL_CLUSTERS','type':'4G','rows':len(df_all_4g),'drop':0,'status':'OK','days':1})


def _pr_write_2g_clusters(grouped_2g, clusters, _2g_period, split_mode, _OP_SPLIT, _NO_SPLIT,
                          out_subdir, run_date, cluster_completeness, summary,
                          done_count, total_jobs, logboth, prog, job_done):
    """Per-cluster 2G write loop (the 'else' / per-cluster branch, 2G half).
    Extracted from run_processing() — pure function, no behavior change.
    Mutates grouped_2g (drains it), cluster_completeness, and summary in
    place (same pattern as the original inline code). Returns the updated
    done_count (shared counter, also incremented by the 4G loop)."""
    for cname in sorted(grouped_2g.keys()):
        short    = _cluster_label(cname, clusters)
        base_pct = 40 + int(done_count / total_jobs * 55)
        prog(base_pct, f"[2G] {short}")
        cc = cluster_completeness.setdefault(cname, {
            'cluster': short, '2g_rows': 0, '4g_xl_rows': 0, '4g_sf_rows': 0,
            '4g_combined': 0, 'has_2g_output': 'No', 'has_4g_output': 'No', 'status': 'NO_VALID_ROWS',
        })
        try:
            df     = _add_date_hour(grouped_2g[cname].copy(), period_type=_2g_period)
            before = len(df)
            df     = df[df['TowerID'].notna()].copy()
            n_drop = before - len(df)
            cc['2g_rows'] = len(df)

            if df.empty:
                logboth(f"  SKIP 2G {short} — 0 rows valid", 'warn')
                summary.append({'cluster':short,'type':'2G','rows':0,'drop':n_drop,'status':'SKIP','days':0})
                job_done(short, ok=False)
            else:
                df = df.sort_values('Time').reset_index(drop=True)
                _effective_split = split_mode
                if split_mode == _OP_SPLIT and _2g_period not in ('HOURLY', 'BUSY_HOUR'):
                    _pr_warn_non_hourly_split('2G', _2g_period, logboth)
                    _effective_split = _NO_SPLIT

                if _effective_split == _OP_SPLIT:
                    n_files, total_rows = _pr_build_op_day_output(
                        df, '2G Trend Macro', short, out_subdir, _make_headers_2g(df), logboth)
                else:
                    n_files, total_rows = _pr_build_no_split_output(
                        df, '2G Trend Macro', short, out_subdir, _make_headers_2g(df), run_date, logboth, period=_2g_period)

                split_info = f"{n_files} file(s)"
                logboth(f"  ✓ 2G {short}: {total_rows:,} rows total ({n_drop:,} dibuang) → {split_info}", 'ok')
                summary.append({'cluster':short,'type':'2G','rows':total_rows,'drop':n_drop,'status':'OK','days':n_files})
                cc['has_2g_output'] = 'Yes'
                job_done(short, ok=True)
        except Exception as e:
            logboth(f"  ✗ GAGAL 2G {short}: {e}", 'err')
            summary.append({'cluster':short,'type':'2G','rows':0,'drop':0,'status':'GAGAL','days':0})
            job_done(short, ok=False)
        finally:
            del grouped_2g[cname]; done_count += 1
    return done_count


def _pr_write_4g_clusters(grouped_4g, clusters, _4g_period, split_mode, _OP_SPLIT, _NO_SPLIT,
                          out_subdir, run_date, cluster_completeness, cluster_4g_xl_rows,
                          cluster_4g_sf_rows, summary, done_count, total_jobs,
                          logboth, prog, job_done):
    """Per-cluster 4G write loop (the 'else' / per-cluster branch, 4G half).
    Extracted from run_processing() — pure function, no behavior change.
    Mutates grouped_4g (drains it), cluster_completeness, and summary in
    place (same pattern as the original inline code). Returns the updated
    done_count (shared counter, also incremented by the 2G loop)."""
    for cname in sorted(grouped_4g.keys()):
        short    = _cluster_label(cname, clusters)
        base_pct = 40 + int(done_count / total_jobs * 55)
        prog(base_pct, f"[4G] {short}")
        cc = cluster_completeness.setdefault(cname, {
            'cluster': short, '2g_rows': 0,
            '4g_xl_rows': cluster_4g_xl_rows.get(cname, 0),
            '4g_sf_rows': cluster_4g_sf_rows.get(cname, 0),
            '4g_combined': 0, 'has_2g_output': 'No', 'has_4g_output': 'No', 'status': 'NO_VALID_ROWS',
        })
        # Backfill per-cluster XL/SF if pre-initialized with zeros
        if cc.get('4g_xl_rows', 0) == 0 and cname in cluster_4g_xl_rows:
            cc['4g_xl_rows'] = cluster_4g_xl_rows[cname]
        if cc.get('4g_sf_rows', 0) == 0 and cname in cluster_4g_sf_rows:
            cc['4g_sf_rows'] = cluster_4g_sf_rows[cname]
        try:
            df     = _add_date_hour(grouped_4g[cname].copy(), period_type=_4g_period)
            before = len(df)
            df     = df[df['(4G Cell FDD)System'].notna()].copy()
            n_drop = before - len(df)
            cc['4g_combined'] = len(df)

            if df.empty:
                logboth(f"  SKIP 4G {short} — 0 rows valid", 'warn')
                summary.append({'cluster':short,'type':'4G','rows':0,'drop':n_drop,'status':'SKIP','days':0})
                job_done(short, ok=False)
            else:
                df = df.sort_values('Time').reset_index(drop=True)
                _effective_split = split_mode
                if split_mode == _OP_SPLIT and _4g_period not in ('HOURLY', 'BUSY_HOUR'):
                    _pr_warn_non_hourly_split('4G', _4g_period, logboth)
                    _effective_split = _NO_SPLIT

                if _effective_split == _OP_SPLIT:
                    n_files, total_rows = _pr_build_op_day_output(
                        df, '4G Trend Macro', short, out_subdir, HEADERS_4G, logboth)
                else:
                    n_files, total_rows = _pr_build_no_split_output(
                        df, '4G Trend Macro', short, out_subdir, HEADERS_4G, run_date, logboth, period=_4g_period)

                split_info = f"{n_files} file(s)"
                logboth(f"  ✓ 4G {short}: {total_rows:,} rows total ({n_drop:,} dibuang) → {split_info}", 'ok')
                summary.append({'cluster':short,'type':'4G','rows':total_rows,'drop':n_drop,'status':'OK','days':n_files})
                cc['has_4g_output'] = 'Yes'
                job_done(short, ok=True)
        except Exception as e:
            logboth(f"  ✗ GAGAL 4G {short}: {e}", 'err')
            summary.append({'cluster':short,'type':'4G','rows':0,'drop':0,'status':'GAGAL','days':0})
            job_done(short, ok=False)
        finally:
            del grouped_4g[cname]; done_count += 1
    return done_count


def _pr_compute_cluster_status(cluster_completeness, raw_4g_xl, raw_4g_sf, csvs):
    """Compute the final COMPLETE/PARTIAL/MISSING_*/NO_VALID_ROWS status for
    every cluster. Extracted from run_processing() — pure function, no
    behavior change. Mutates cc['status'] on each cluster_completeness
    entry in place (same pattern as the original inline code). Returns
    (n_2g_ok, n_4g_ok, n_complete, n_miss_sf, n_miss_2g, cluster_report_rows,
    missing_clusters)."""
    n_2g_ok = n_4g_ok = n_complete = n_miss_sf = n_miss_2g = 0
    cluster_report_rows = []
    missing_clusters = []

    for cname, cc in sorted(cluster_completeness.items()):
        has2 = cc['has_2g_output'] == 'Yes'
        has4 = cc['has_4g_output'] == 'Yes'
        has_xl = raw_4g_xl > 0
        has_sf = raw_4g_sf > 0

        if has2: n_2g_ok += 1
        if has4: n_4g_ok += 1

        if has2 and has4:
            st = 'COMPLETE'
            n_complete += 1
        elif has2 and not has4 and not csvs['4g']:
            st = 'MISSING_4G_ALL'
            missing_clusters.append([cc['cluster'], 'MISSING_4G'])
        elif has4 and not has2 and not csvs['2g']:
            st = 'MISSING_2G'
            n_miss_2g += 1
            missing_clusters.append([cc['cluster'], 'MISSING_2G'])
        elif has4 and not csvs['4g_sf']:
            st = 'MISSING_4G_SF'
            n_miss_sf += 1
        elif not has2 and not has4:
            st = 'NO_VALID_ROWS'
            missing_clusters.append([cc['cluster'], 'NO_VALID_ROWS'])
        else:
            st = 'PARTIAL'

        cc['status'] = st
        cluster_report_rows.append({
            'cluster'       : cc['cluster'],
            '2g_rows'       : cc['2g_rows'],
            '4g_xl_rows'    : cc.get('4g_xl_rows', '-'),
            '4g_sf_rows'    : cc.get('4g_sf_rows', '-'),
            '4g_combined'   : cc['4g_combined'],
            'has_2g_output' : cc['has_2g_output'],
            'has_4g_output' : cc['has_4g_output'],
            'status'        : st,
        })

    return (n_2g_ok, n_4g_ok, n_complete, n_miss_sf, n_miss_2g,
            cluster_report_rows, missing_clusters)


# ══════════════════════════════════════════════════════════════════════════════
#  SITE BY REQUEST  (ad-hoc RNO request — NOT the daily Tab 1 pipeline)
#
#  Context: RNO sometimes asks for KPI on sites XL Smartfren doesn't operate
#  (e.g. site pairing with another operator), so they're genuinely absent
#  from siteref — not a data-completeness bug to fix, just out of scope for
#  the master siteref. The workaround: pull raw data by MSC filter directly
#  from PMOWS, manually identify which MOEntity(s) belong to which
#  requested Site, and paste that mapping here. This ONLY backfills
#  '(4G eNodeB FDD)MSC' for 4G XL rows that siteref left blank — 2G and 4G
#  SF are untouched (2G has its own TowerID source; SF's Site is already
#  filled via '__sf_tower_hint__', see _apply_lookup_4g/RENAME_COLS_4G_SF).
#  Unlike Tab 1, this does NOT group or filter by cluster/siteref-match —
#  every requested row is kept regardless of match status, since the whole
#  point is these sites may never resolve via siteref at all.
# ══════════════════════════════════════════════════════════════════════════════

_SITE_CODE_RE = re.compile(r'^[A-Z]{2,4}-[A-Z]{2,4}-[A-Z]{2,4}-\d{3,6}$', re.IGNORECASE)


def parse_site_moentity_paste(text: str) -> dict:
    """Parse a paste like:

        JAW-JB-CBI-0568
        JK4G18_4438379E_4
        JK4G18_4438379E_5
        JAW-JB-CBI-0130
        JK4G09_...

    into {MOEntity: Site}. A line is treated as a Site header if it matches
    the XX-XX-XXX-#### pattern (2-4 uppercase letter segments + numeric
    tail); every non-blank line after it, up to the next Site header, is
    that Site's MOEntity. Lines before the first recognized Site header are
    ignored (defensive against stray blank lines / accidental paste of a
    label like "Site:" — no special marker syntax is required).

    Never raises on malformed input — worst case returns a partial or empty
    mapping; the caller should show how many Sites/MOEntity were parsed so
    the person can sanity-check before running.
    """
    mapping = {}
    current_site = None
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if _SITE_CODE_RE.match(line):
            current_site = line.upper()
            continue
        if current_site:
            mapping[line] = current_site
    return mapping


def run_site_request_processing(cache_path, input_dir, output_dir, msg_queue,
                                request_label, moentity_site_map):
    """Simplified ad-hoc pipeline for 'Site by Request'. Unlike
    run_processing(): no cluster grouping, no dropping of siteref-unmatched
    rows (every requested row is kept), single combined output file per
    tech (2G / 4G) — matches the 'No Split' behavior in Tab 1 by design,
    since this is inherently a flat, cross-cluster request.

    Output schema is IDENTICAL to Tab 1's normal output (HEADERS_4G /
    _make_headers_2g) — this is not a new file format, just a different
    fill-in-the-MSC-column path within the same schema.
    """
    def log(text, kind='info'):
        msg_queue.put({'type': 'log', 'text': text, 'kind': kind})
    def prog(pct, label=''):
        msg_queue.put({'type': 'progress', 'pct': pct, 'label': label})

    log_lines = []
    def logboth(text, kind='info'):
        log(text, kind)
        log_lines.append(text)

    try:
        t0 = time.time()
        run_date = datetime.now().strftime('%Y%m%d')
        logboth(f"Run: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  Site by Request: {request_label}", 'info')

        n_sites = len(set(moentity_site_map.values()))
        logboth(f"  Manual mapping: {len(moentity_site_map):,} MOEntity → {n_sites} site(s)", 'info')

        lookup, mo_to_cluster, clusters, meta, resolve, _ = \
            _pr_load_siteref(cache_path, 'snapshot', logboth, prog)

        prog(10, "Mencari file CSV...")
        csvs = find_csvs(input_dir, log_fn=logboth)
        if not csvs['2g'] and not csvs['4g']:
            msg_queue.put({'type': 'error', 'text':
                'Tidak ada file CSV ditemukan di folder input.'})
            return

        os.makedirs(output_dir, exist_ok=True)
        summary = []

        # ── 2G: normal lookup, keep ALL rows (no TowerID filter) ──
        if csvs['2g']:
            prog(20, "Loading 2G...")
            logboth(f"  Loading 2G ({os.path.basename(csvs['2g'])})...", 'info')
            df_2g = _read_csv_chunked(csvs['2g'], log_fn=logboth)
            logboth(f"  Loaded: {len(df_2g):,} rows", 'info')
            if 'MOEntity' in df_2g.columns:
                df_2g = _apply_lookup_2g(df_2g, resolve, lookup=lookup, siteref_mode='snapshot')
                df_2g = _add_date_hour(df_2g, period_type=detect_period_type(df_2g, filename=csvs['2g']))
                fname = f"2G Trend Macro {request_label}_{run_date}.xlsx"
                _write_excel(df_2g, _make_headers_2g(df_2g), os.path.join(output_dir, fname))
                logboth(f"  ✓ 2G: {len(df_2g):,} rows → {fname}", 'ok')
                summary.append({'type': '2G', 'rows': len(df_2g), 'file': fname})
            del df_2g

        # ── 4G (XL + SF): normal lookup, then backfill MSC for 4G XL rows
        #    only, from the manual Site-by-Request map, keep ALL rows ──
        if csvs['4g']:
            dfs = []
            for i, p in enumerate(csvs['4g']):
                is_sf = '_SF' in os.path.basename(p).upper()
                prog(35 + i*10, f"Loading 4G {'SF' if is_sf else 'XL'}...")
                logboth(f"  Loading 4G {'[SF]' if is_sf else '[XL]'} ({os.path.basename(p)})...", 'info')
                chunk_df = _read_csv_chunked(p, log_fn=logboth)
                logboth(f"  Loaded: {len(chunk_df):,} rows", 'info')
                if is_sf:
                    chunk_df = _normalize_sf_headers(chunk_df)
                else:
                    # FIX (XL+SF rename collision — same bug as Tab 1, see
                    # _pr_load_4g): rename XL per-chunk, before concat, so
                    # its raw columns never coexist with SF's already-
                    # renamed target columns in the same dataframe.
                    chunk_df = _apply_rename_4g(chunk_df)
                chunk_df['__is_xl__'] = not is_sf
                dfs.append(chunk_df)
            df_4g = pd.concat(dfs, ignore_index=True) if len(dfs) > 1 else dfs[0]
            del dfs
            logboth(f"  Total 4G: {len(df_4g):,} rows", 'info')

            if 'MOEntity' in df_4g.columns:
                is_xl_mask = df_4g['__is_xl__']
                df_4g = df_4g.drop(columns=['__is_xl__'])
                df_4g = _apply_lookup_4g(df_4g, resolve, lookup=lookup, siteref_mode='snapshot')

                # FIX (this feature's whole point): backfill '(4G eNodeB
                # FDD)MSC' from the manual Site-by-Request map, but ONLY for
                # 4G XL rows where siteref lookup left it blank — never
                # overwrite a value siteref already resolved, and never
                # touch SF rows (those already get their Site filled via
                # __sf_tower_hint__, see _apply_lookup_4g).
                msc_col = '(4G eNodeB FDD)MSC'
                if moentity_site_map and msc_col in df_4g.columns:
                    manual_site = df_4g['MOEntity'].astype(str).str.strip().map(moentity_site_map)
                    fillable = is_xl_mask & df_4g[msc_col].isna() & manual_site.notna()
                    n_filled = int(fillable.sum())
                    df_4g.loc[fillable, msc_col] = manual_site[fillable]
                    if n_filled:
                        logboth(f"  ✓ Manual MSC fill: {n_filled:,} baris 4G XL diisi dari mapping "
                                 f"({n_sites} site)", 'ok')
                    still_missing = int((is_xl_mask & df_4g[msc_col].isna()).sum())
                    if still_missing:
                        unmapped_mo = sorted(set(
                            df_4g.loc[is_xl_mask & df_4g[msc_col].isna(), 'MOEntity'].astype(str)))
                        logboth(f"  ⚠ {still_missing:,} baris 4G XL masih tanpa Site — MOEntity ini "
                                 f"tidak ada di siteref MAUPUN di mapping manual: "
                                 f"{', '.join(unmapped_mo[:10])}"
                                 f"{'...' if len(unmapped_mo) > 10 else ''}", 'warn')

                df_4g = _add_date_hour(df_4g, period_type=detect_period_type(df_4g, filename=csvs['4g'][0]))
                fname = f"4G Trend Macro {request_label}_{run_date}.xlsx"
                _write_excel(df_4g, HEADERS_4G, os.path.join(output_dir, fname))
                logboth(f"  ✓ 4G: {len(df_4g):,} rows → {fname}", 'ok')
                summary.append({'type': '4G', 'rows': len(df_4g), 'file': fname})
            del df_4g

        elapsed = time.time() - t0
        prog(100, "Selesai!")
        msg_queue.put({'type': 'done', 'elapsed': elapsed, 'summary': summary, 'out_dir': output_dir})

    except Exception as e:
        msg_queue.put({'type': 'error', 'text': str(e) + '\n\n' + traceback.format_exc()})


def run_processing(cache_path, input_dir, output_dir, msg_queue,
                   date_mode='No Split / Keep Full Input Range',
                   no_split=False, siteref_mode='snapshot'):
    """siteref_mode: 'snapshot' (default, unchanged legacy behavior — one
    current vendor per MOEntity) or 'historical' (per-row Before/After MOCN
    vendor via resolve_mocn_period() — see _apply_lookup_4g/_2g). Output
    column names/count are IDENTICAL in both modes; only the Vendor value
    differs. If 'historical' is requested but the loaded cache doesn't carry
    vendor_before/vendor_after (e.g. built from the legacy xlsx loader
    without those fields), this automatically falls back to 'snapshot' with
    a logged warning — never silently produces all-blank vendor columns.

    STRUCTURE (post-refactor — see maintainability audit): this function is
    an orchestrator over named phase functions (_pr_load_siteref,
    _pr_check_source_files, _pr_load_2g, _pr_load_4g, _pr_detect_periods),
    each independently testable. This split changed NO behavior — verified
    against a golden-master run (identical messages + identical output file
    hashes, before vs after) — it only gives names to what was previously
    525 lines of inline logic (cyclomatic complexity 85, radon grade F).
    """
    def log(text, kind='info'):
        msg_queue.put({'type':'log','text':text,'kind':kind})
    def prog(pct, label=''):
        msg_queue.put({'type':'progress','pct':pct,'label':label})
    def job_done(label, ok=True):
        msg_queue.put({'type':'job_done','label':label,'ok':ok})

    log_lines     = []
    unmatched_all = []

    def logboth(text, kind='info'):
        log(text, kind)
        log_lines.append(text)

    try:
        t0 = time.time()
        run_date = datetime.now().strftime('%Y%m%d')
        logboth(f"Run: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  Output Split Mode: {date_mode}", 'info')

        lookup, mo_to_cluster, clusters, meta, resolve, siteref_mode = \
            _pr_load_siteref(cache_path, siteref_mode, logboth, prog)

        prog(5, "Mencari file CSV...")
        csvs = find_csvs(input_dir, log_fn=logboth)

        # ── Source file completeness check ──
        source_files_report = _pr_check_source_files(csvs, logboth)

        if not csvs['2g'] and not csvs['4g']:
            msg_queue.put({'type':'error','text':
                'Tidak ada file CSV ditemukan di folder input.\n\n'
                'Pastikan ada file dengan nama:\n'
                '  • 2G_Hourly_xxx.csv\n  • 4G_Hourly_xxx.csv  (+ _SF opsional)'})
            return

        os.makedirs(output_dir, exist_ok=True)

        logboth("\n━━ Phase 1: Muat & lookup CSV ━━", 'info')
        grouped_2g, raw_2g_rows, unmatched_2g_mo = _pr_load_2g(
            csvs['2g'], resolve, lookup, siteref_mode, mo_to_cluster,
            unmatched_all, logboth, prog)

        (grouped_4g, raw_4g_rows, raw_4g_xl, raw_4g_sf, unmatched_4g_mo,
         cluster_4g_xl_rows, cluster_4g_sf_rows) = _pr_load_4g(
            csvs['4g'], resolve, lookup, siteref_mode, mo_to_cluster,
            unmatched_all, logboth, prog)

        # FIX (ZMG tracker cross-check, new feature): capture which MOEntity
        # actually made it into this run's raw data, per cluster, BEFORE
        # Phase 2's write loops drain grouped_2g/grouped_4g (they `del` each
        # cluster's dataframe once written) — needed later to tell whether a
        # ZMG-tracked site was pulled by the PMOWS template or not.
        moentity_sets_2g = _pr_moentity_sets_by_cluster(grouped_2g)
        moentity_sets_4g = _pr_moentity_sets_by_cluster(grouped_4g)

        total_jobs = len(grouped_2g) + len(grouped_4g)
        if total_jobs == 0:
            msg_queue.put({'type':'error','text':
                'Tidak ada cluster yang bisa diproses.\n\n'
                'Periksa:\n  • Apakah siteref_cache.json sesuai?\n'
                '  • Apakah MOEntity di CSV cocok dengan cache?'})
            return

        logboth(f"\n  Total: {total_jobs} jobs ({len(grouped_2g)} 2G + {len(grouped_4g)} 4G)\n", 'info')
        msg_queue.put({'type':'total_jobs','count':total_jobs})

        logboth("━━ Phase 2: Proses & tulis Excel per cluster ━━", 'info')
        logboth(f"  Output Split Mode: {date_mode}", 'info')
        summary    = []
        done_count = 0
        out_subdir = os.path.join(output_dir, run_date)
        os.makedirs(out_subdir, exist_ok=True)

        # Detect period type from source files (used by both 2G and 4G)
        _2g_period, _4g_period = _pr_detect_periods(csvs['2g'], csvs['4g'], logboth)

        # Warn if user selected Split by Operational Day on non-hourly data
        _split_mode = date_mode  # alias
        _OP_SPLIT  = 'Split by Operational Day 06:00\u201305:59'
        _NO_SPLIT  = 'No Split / Keep Full Input Range'

        # Track per-cluster completeness
        all_clusters = set(list(grouped_2g.keys()) + list(grouped_4g.keys()))
        cluster_completeness = {}
        for cname in all_clusters:
            cluster_completeness[cname] = {
                'cluster': _cluster_label(cname, clusters),
                '2g_rows': 0,
                '4g_xl_rows': cluster_4g_xl_rows.get(cname, 0),
                '4g_sf_rows': cluster_4g_sf_rows.get(cname, 0),
                '4g_combined': 0,
                'has_2g_output': 'No', 'has_4g_output': 'No', 'status': 'NO_VALID_ROWS',
            }

        if no_split:
            _pr_write_no_split_combined(grouped_2g, grouped_4g, _2g_period, _4g_period,
                                        out_subdir, run_date, summary, logboth)
        else:
            done_count = _pr_write_2g_clusters(
                grouped_2g, clusters, _2g_period, _split_mode, _OP_SPLIT, _NO_SPLIT,
                out_subdir, run_date, cluster_completeness, summary,
                done_count, total_jobs, logboth, prog, job_done)
            done_count = _pr_write_4g_clusters(
                grouped_4g, clusters, _4g_period, _split_mode, _OP_SPLIT, _NO_SPLIT,
                out_subdir, run_date, cluster_completeness, cluster_4g_xl_rows,
                cluster_4g_sf_rows, summary, done_count, total_jobs, logboth, prog, job_done)

        # ── Compute cluster status ──
        (n_2g_ok, n_4g_ok, n_complete, n_miss_sf, n_miss_2g,
         cluster_report_rows, missing_clusters) = _pr_compute_cluster_status(
            cluster_completeness, raw_4g_xl, raw_4g_sf, csvs)

        # ── ZMG Tracker cross-check (supplementary QC, never blocks the run) ──
        logboth("\n━━ ZMG Tracker Check ━━", 'info')
        zmg_expected      = fetch_zmg_expected_sites(logboth)
        zmg_missing_sites = _pr_check_zmg_missing_sites(
            cluster_completeness, lookup, moentity_sets_2g, moentity_sets_4g,
            zmg_expected, logboth)

        report_data = {
            'n_2g_ok'          : n_2g_ok,
            'n_4g_ok'          : n_4g_ok,
            'n_complete'       : n_complete,
            'n_missing_4g_sf'  : n_miss_sf,
            'n_missing_2g'     : n_miss_2g,
            'n_unmatched'      : len(unmatched_all),
            'cluster_rows'     : cluster_report_rows,
            'source_files'     : source_files_report,
            'unmatched_rows'   : unmatched_all,
            'missing_clusters' : missing_clusters,
            'output_split_mode': date_mode,
            'period_type_2g'   : _2g_period,
            'period_type_4g'   : _4g_period,
            'zmg_missing_sites': zmg_missing_sites,
        }

        # ── Write logs ──
        logs_dir_abs = os.path.join(output_dir, 'logs') if False else LOGS_DIR
        _write_process_log(log_lines, run_date, logs_dir_abs)
        comp_path    = _write_completeness_report(report_data, run_date, logs_dir_abs)
        unmatch_path = _write_unmatched_report(unmatched_all, run_date, logs_dir_abs) if unmatched_all else None

        elapsed = time.time() - t0
        prog(100, "Selesai!")
        msg_queue.put({
            'type'         : 'done',
            'elapsed'      : elapsed,
            'summary'      : summary,
            'out_dir'      : out_subdir,
            'report_data'  : report_data,
            'comp_path'    : comp_path,
            'unmatch_path' : unmatch_path,
        })

    except Exception as e:
        msg_queue.put({'type':'error','text': str(e)+'\n\n'+traceback.format_exc()})


# ══════════════════════════════════════════════════════════════════════════════
#  SITEREF BUILD  xlsx → json  (worker thread)
# ══════════════════════════════════════════════════════════════════════════════

def cluster_to_short(cs: str) -> str:
    """Convert 'H_32.01_CL17_Bogor' → 'CL17 Bogor'. Module-level for reuse."""
    m = re.search(r'(CL\d+)_(.*)', cs)
    return m.group(1) + ' ' + m.group(2) if m else cs


def run_build_siteref(xlsx_path, out_json_path, msg_queue):
    import openpyxl

    def log(text, kind='info'):
        msg_queue.put({'type':'build_log','text':text,'kind':kind})

    try:
        t0 = time.time()
        log(f"Membaca: {os.path.basename(xlsx_path)}", 'info')
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)

        sheet_name = None
        for s in wb.sheetnames:
            if 'site reference' in s.lower() or 'site ref' in s.lower():
                sheet_name = s
                break
        if not sheet_name:
            msg_queue.put({'type':'build_error',
                'text': f'Sheet "Site Reference" tidak ditemukan.\nSheet tersedia: {", ".join(wb.sheetnames)}'})
            return

        ws = wb[sheet_name]
        log(f'Sheet: "{sheet_name}"', 'ok')

        # FIX (MOCN-awareness gap, found via cross-check against actual
        # Complete_Site_Ref_All_Cluster.xlsx): this loader previously only
        # read columns 1,2,4,5,6,7,10 (MOEntity/tower/system/txrx/vendor/
        # band/cluster) and silently ignored column 20 ("MOCN Date Auto"),
        # even though it's right there in the real file. The MOCN-awareness
        # feature added earlier (mocn_summary → RNO Request warnings) only
        # worked when the cache was built from the v11 CSV pipeline
        # (load_safe_siteref_csv, which reads a separate mocn_status /
        # mocn_datetime pair from a different source file entirely) — it did
        # nothing when the cache came from this xlsx loader instead, which is
        # what Tab 1 actually uses day-to-day per user confirmation. This
        # file has no separate status column for MOCN, only a date — so the
        # inferred rule is: date populated and <= today → status 'DONE';
        # date populated and in the future (scheduled) → left as None,
        # which _build_mocn_cluster_summary already treats as 'transition'
        # (has a date, not yet done) — same semantics as the v11 CSV path.
        MOCN_DATE_COL_IDX = 20  # 0-indexed position of "MOCN Date Auto"
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        has_mocn_col = (header_row is not None
                        and len(header_row) > MOCN_DATE_COL_IDX
                        and header_row[MOCN_DATE_COL_IDX]
                        and 'mocn' in str(header_row[MOCN_DATE_COL_IDX]).lower())
        if not has_mocn_col:
            log('  (No "MOCN Date Auto" column detected at the expected '
                'position — MOCN-aware warnings will be unavailable for '
                'this siteref)', 'warn')

        now_ts = pd.Timestamp.now()
        lookup = {}; mo_to_cluster = {}; clusters = {}; n_rows = 0
        mocn_rows = []  # (cluster_str, status_or_None, mocn_datetime_iso) for summary
        for row in ws.iter_rows(min_row=2, values_only=True):
            mo = row[1]
            if mo is None: continue
            mo_str      = str(mo).strip()
            tower       = row[2]; system = row[4]; txrx = row[5]
            vendor      = row[6]; band   = row[7]; cluster = row[10]
            vendor_norm = str(vendor).upper().strip() if vendor else None
            if isinstance(band, float) and band == int(band): band = int(band)
            cluster_str = str(cluster).strip() if cluster else None

            mocn_status_val, mocn_datetime_iso = None, None
            if has_mocn_col:
                raw_dt = row[MOCN_DATE_COL_IDX] if len(row) > MOCN_DATE_COL_IDX else None
                if raw_dt:
                    try:
                        dt = pd.Timestamp(raw_dt)
                        mocn_datetime_iso = dt.isoformat()
                        mocn_status_val = 'DONE' if dt <= now_ts else None
                    except Exception:
                        pass

            lookup[mo_str] = {'tower':tower,'system':system,'txrx':txrx,'vendor':vendor_norm,
                               'band':band, 'mocn_status': mocn_status_val,
                               'mocn_datetime': mocn_datetime_iso, 'old_cluster': None}
            mo_to_cluster[mo_str] = cluster_str
            if cluster_str and cluster_str not in clusters:
                clusters[cluster_str] = cluster_to_short(cluster_str)
            if cluster_str and has_mocn_col:
                mocn_rows.append((cluster_str, mocn_status_val, mocn_datetime_iso))
            n_rows += 1

        wb.close()
        mocn_summary = _build_mocn_cluster_summary(mocn_rows) if has_mocn_col else {}
        if mocn_summary:
            n_flagged = sum(1 for v in mocn_summary.values() if v['flag'])
            log(f'  MOCN status tracked for {len(mocn_summary)} cluster(s), '
                f'{n_flagged} flagged (transition/recently done)', 'info')
        cache = {
            '_meta': {'source':os.path.basename(xlsx_path),
                      'built_at':time.strftime('%Y-%m-%d %H:%M:%S'),
                      'n_entries':n_rows, 'n_clusters':len(clusters),
                      'mocn_summary': mocn_summary},
            'lookup': lookup, 'mo_to_cluster': mo_to_cluster, 'clusters': clusters,
        }
        with open(out_json_path, 'w', encoding='utf-8') as f:
            json.dump(cache, f, ensure_ascii=False, separators=(',',':'))

        elapsed = time.time() - t0
        size_kb = os.path.getsize(out_json_path) // 1024
        log(f"✓ Cache berhasil dibuat!", 'ok')
        log(f"  Entries  : {n_rows:,}", 'info')
        log(f"  Clusters : {len(clusters)}", 'info')
        log(f"  Ukuran   : {size_kb:,} KB", 'info')
        log(f"  Waktu    : {elapsed:.1f}s", 'info')
        msg_queue.put({'type':'build_done','json_path':out_json_path,
                       'n_entries':n_rows,'n_clusters':len(clusters)})
    except Exception as e:
        msg_queue.put({'type':'build_error','text':str(e)+'\n\n'+traceback.format_exc()})


# ══════════════════════════════════════════════════════════════════════════════
#  DATA LIBRARY / INDEXER
# ══════════════════════════════════════════════════════════════════════════════

def load_safe_siteref_csv(csv_path: str, msg_queue=None) -> dict:
    """Build lookup + mo_to_cluster dicts from v11 safe_siteref_cell_level.csv.

    Produces the same dict structure as run_build_siteref() so the result
    can be written to a JSON cache and consumed by load_cache() / run_processing().

    FIX (fundamental MOCN-awareness gap, flagged in RNO Request audit):
    previously this function read the CSV but silently DROPPED
    mocn_status / mocn_datetime / old_cluster — the cache built from it had
    zero temporal awareness, so day-to-day tabs (RNO Request, Data Library)
    had no way to know a cluster had already gone through MOCN. Only Tab 8
    (Pre/Post MOCN Lookup), used rarely and per-file, ever looked at these
    columns. Now:
      - each lookup record also carries 'mocn_status' and 'mocn_datetime'
        (ISO string) and 'old_cluster', when those columns exist in the CSV
        (they are OPTIONAL — older siteref CSVs without them still load fine,
        just with no MOCN awareness, same as before).
      - a per-cluster summary is computed (see _build_mocn_cluster_summary)
        and returned as 'mocn_summary', for cache _meta and UI warnings.

    Returns:
      {'lookup': dict, 'mo_to_cluster': dict, 'clusters': dict,
       'n_rows': int, 'n_aliases': int, 'vendor_fallback_count': int,
       'mocn_summary': dict}  # cluster_full -> {...} ; see _build_mocn_cluster_summary

    Raises:
      ValueError if required columns are missing (AC-33).
    """
    df = pd.read_csv(csv_path, dtype=str)

    required = ['moentity_primary', 'tower_id', 'system', 'txrxmode', 'cluster']
    missing  = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(
            f'Missing required columns in safe_siteref CSV: {missing}')

    has_mocn_cols = 'mocn_status' in df.columns and 'mocn_datetime' in df.columns

    lookup               = {}
    mo_to_cluster        = {}
    clusters             = {}
    n_aliases            = 0
    vendor_fallback_count = 0
    # per-cluster MOCN rollup, keyed by the CURRENT cluster name (row['cluster'])
    mocn_rows = []  # list of (cluster_str, mocn_status, mocn_datetime_iso) for summary pass

    for _, row in df.iterrows():
        primary = row.get('moentity_primary')
        if pd.isna(primary) or not str(primary).strip():
            continue
        primary = str(primary).strip()

        # Vendor: prefer vendor_before, fall back to vendor_after (AC-35)
        vendor = row.get('vendor_before')
        if pd.isna(vendor) or not str(vendor).strip():
            vendor = row.get('vendor_after')
            if pd.notna(vendor) and str(vendor).strip():
                vendor_fallback_count += 1
        vendor = str(vendor).upper().strip() if pd.notna(vendor) else None

        band_val = row.get('band')
        try:
            band_val = int(float(band_val))
        except Exception:
            band_val = str(band_val).strip() if pd.notna(band_val) else None

        # MOCN fields (optional — older siteref CSVs may not have them)
        mocn_status_val   = None
        mocn_datetime_iso = None
        old_cluster_val    = None
        if has_mocn_cols:
            ms = row.get('mocn_status')
            mocn_status_val = str(ms).strip() if pd.notna(ms) and str(ms).strip() else None
            raw_dt = row.get('mocn_datetime')
            if pd.notna(raw_dt) and str(raw_dt).strip():
                try:
                    mocn_datetime_iso = pd.Timestamp(raw_dt).isoformat()
                except Exception:
                    mocn_datetime_iso = None
            oc = row.get('old_cluster')
            old_cluster_val = str(oc).strip() if pd.notna(oc) and str(oc).strip() else None

        record = {
            'tower' : str(row.get('tower_id')).strip()  if pd.notna(row.get('tower_id'))  else None,
            'system': str(row.get('system')).strip()     if pd.notna(row.get('system'))     else None,
            'txrx'  : str(row.get('txrxmode')).strip()  if pd.notna(row.get('txrxmode'))  else None,
            'vendor': vendor,   # collapsed (vendor_before-with-fallback) — kept for snapshot mode
            'band'  : band_val,
            'mocn_status':   mocn_status_val,
            'mocn_datetime': mocn_datetime_iso,
            'old_cluster':   old_cluster_val,
        }
        # FIX (siteref historical-mode gap): previously only the collapsed
        # 'vendor' field above was stored, so resolve_mocn_period() — which
        # needs vendor_before/vendor_after SEPARATELY to reconstruct history —
        # always found both None for any cache built here, silently forcing
        # every "Historical" run back to Snapshot regardless of source data.
        # A third, uncached function (build_mocn_lookup(), used only by
        # Tab 8) already re-read this same CSV correctly — this just carries
        # the same two fields into the cache everyone else actually uses.
        if has_mocn_cols:
            vb = row.get('vendor_before')
            va = row.get('vendor_after')
            record['vendor_before'] = str(vb).upper().strip() if pd.notna(vb) and str(vb).strip() else None
            record['vendor_after']  = str(va).upper().strip() if pd.notna(va) and str(va).strip() else None

        cluster_val = row.get('cluster')
        cluster_str = str(cluster_val).strip() if pd.notna(cluster_val) else None

        # Register primary + aliases as separate lookup keys → same record (AC-34)
        keys = [primary]
        for alias_col in ('moentity_alias_1', 'moentity_alias_2'):
            alias = row.get(alias_col)
            if pd.notna(alias) and str(alias).strip():
                keys.append(str(alias).strip())
                n_aliases += 1

        for key in keys:
            lookup[key] = record
            if cluster_str:
                mo_to_cluster[key] = cluster_str

        if cluster_str and cluster_str not in clusters:
            clusters[cluster_str] = cluster_to_short(cluster_str)

        if cluster_str and has_mocn_cols:
            mocn_rows.append((cluster_str, mocn_status_val, mocn_datetime_iso))

    mocn_summary = _build_mocn_cluster_summary(mocn_rows) if has_mocn_cols else {}

    if msg_queue:
        msg_queue.put({
            'type': 'build_info',
            'text': (
                f'Loaded safe siteref: {len(df)} rows, '
                f'{len(lookup)} lookup keys ({n_aliases} aliases), '
                f'{vendor_fallback_count} rows used vendor_after fallback'
                + (f', MOCN status tracked for {len(mocn_summary)} cluster(s)'
                   if has_mocn_cols else
                   ', no mocn_status/mocn_datetime columns found — MOCN-aware '
                   'warnings will be unavailable for this siteref')
            ),
        })

    return {
        'lookup':               lookup,
        'mo_to_cluster':        mo_to_cluster,
        'clusters':             clusters,
        'n_rows':               len(df),
        'n_aliases':            n_aliases,
        'vendor_fallback_count': vendor_fallback_count,
        'mocn_summary':         mocn_summary,
    }


# Recent-MOCN warning threshold: a cluster that finished MOCN within this many
# days gets the louder "done_recent" flag instead of the quiet "done_old" one,
# on the theory that old habits/workflows are most likely to still be in use
# shortly after a cluster transitions.
MOCN_RECENT_DAYS_THRESHOLD = 30


def _build_mocn_cluster_summary(mocn_rows: list) -> dict:
    """Roll up per-row (cluster, mocn_status, mocn_datetime_iso) into a
    per-cluster MOCN summary used to warn in RNO Request / Data Library.

    Returns: {cluster_full: {
        'total': int, 'done': int, 'transition': int, 'no_date': int,
        'most_recent_done_date': str|None,  # ISO date of the latest DONE mocn_datetime
        'flag': 'transition' | 'done_recent' | 'done_old' | None,
        'days_since_mocn': int|None,
    }}

    Priority for 'flag' (worst case wins, since even one bad row in a cluster
    should be visible): transition > done_recent > done_old > None.
    """
    from collections import defaultdict
    agg = defaultdict(lambda: {'total': 0, 'done': 0, 'transition': 0,
                                'no_date': 0, 'most_recent_done_date': None})

    for cluster_str, status, dt_iso in mocn_rows:
        a = agg[cluster_str]
        a['total'] += 1
        is_done = bool(status) and 'DONE' in status.upper()
        if dt_iso is None:
            a['no_date'] += 1
        elif is_done:
            a['done'] += 1
            if a['most_recent_done_date'] is None or dt_iso > a['most_recent_done_date']:
                a['most_recent_done_date'] = dt_iso
        else:
            # has a date but status isn't DONE yet -> transition (time already passed
            # mocn_datetime is decided elsewhere per-row against Time; here we can only
            # flag "has a mocn_datetime but status not DONE" as a transition signal)
            a['transition'] += 1

    now = pd.Timestamp.now()
    summary = {}
    for cluster_str, a in agg.items():
        days_since = None
        if a['most_recent_done_date']:
            try:
                days_since = (now - pd.Timestamp(a['most_recent_done_date'])).days
            except Exception:
                days_since = None

        if a['transition'] > 0:
            flag = 'transition'
        elif a['done'] > 0 and days_since is not None and days_since <= MOCN_RECENT_DAYS_THRESHOLD:
            flag = 'done_recent'
        elif a['done'] > 0:
            flag = 'done_old'
        else:
            flag = None

        summary[cluster_str] = {
            **a,
            'flag': flag,
            'days_since_mocn': days_since,
        }
    return summary


def build_mocn_lookup(csv_path: str) -> dict:
    """Build temporal lookup dict from v11 safe_siteref_cell_level.csv.

    Extends load_safe_siteref_csv() with temporal fields needed for
    Pre/Post MOCN period resolution.

    Key  : moentity_primary + alias_1 + alias_2 (all pointing to same record)
    Value: {vendor_before, vendor_after, cluster, old_cluster,
            mocn_datetime (pd.Timestamp|None), mocn_status,
            system, txrxmode, band, tower}

    Raises ValueError if required columns are missing.
    """
    required = ['moentity_primary', 'vendor_before', 'vendor_after',
                'cluster', 'old_cluster', 'mocn_datetime', 'mocn_status',
                'system', 'txrxmode', 'band', 'tower_id']
    df = pd.read_csv(csv_path, dtype=str)
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f'Missing columns in siteref CSV: {missing}')

    lookup = {}
    for _, row in df.iterrows():
        primary = row.get('moentity_primary')
        if pd.isna(primary) or not str(primary).strip():
            continue
        primary = str(primary).strip()

        # Parse mocn_datetime → pd.Timestamp or None
        raw_dt = row.get('mocn_datetime')
        try:
            mocn_dt = pd.Timestamp(raw_dt) if pd.notna(raw_dt) and str(raw_dt).strip() else None
        except Exception:
            mocn_dt = None

        def _s(col):
            v = row.get(col)
            return str(v).strip() if pd.notna(v) and str(v).strip() else None

        record = {
            'vendor_before':  _s('vendor_before'),
            'vendor_after':   _s('vendor_after'),
            'cluster':        _s('cluster'),
            'old_cluster':    _s('old_cluster'),
            'mocn_datetime':  mocn_dt,
            'mocn_status':    _s('mocn_status'),
            'system':         _s('system'),
            'txrxmode':       _s('txrxmode'),
            'tower':          _s('tower_id'),
            'band':           _s('band'),
        }

        # Register primary + aliases
        keys = [primary]
        for alias_col in ('moentity_alias_1', 'moentity_alias_2'):
            alias = row.get(alias_col)
            if pd.notna(alias) and str(alias).strip():
                keys.append(str(alias).strip())
        for key in keys:
            lookup[key] = record

    return lookup


def resolve_mocn_period(df: pd.DataFrame, lookup: dict) -> pd.DataFrame:
    """Vectorized Pre/Post MOCN period resolution.

    Adds columns to df:
      period       — 'before' | 'after' | 'transition' |
                     'no_mocn_date' | 'unresolved'
      vendor_used  — vendor_before / vendor_after / None
      cluster_used — cluster / old_cluster / None
      old_cluster  — always the old_cluster for reference
      qc_flag      — None / 'TRANSITION_UNCONFIRMED' /
                     'NO_MOCN_DATE' / 'NO_SITEREF'

    Period assignment rules:
      before       → Time < mocn_datetime
                     → vendor_before, old_cluster, qc_flag=None
      after        → Time >= mocn_datetime AND mocn_status contains 'DONE'
                     → vendor_after, cluster, qc_flag=None
      transition   → Time >= mocn_datetime AND mocn_status != DONE
                     → vendor_after, cluster, qc_flag='TRANSITION_UNCONFIRMED'
      no_mocn_date → MOEntity in lookup but mocn_datetime is null
                     → vendor_before (fallback), old_cluster, qc_flag='NO_MOCN_DATE'
      unresolved   → MOEntity not in lookup
                     → None, None, qc_flag='NO_SITEREF'
    """
    if 'MOEntity' not in df.columns or 'Time' not in df.columns:
        raise ValueError("DataFrame must have 'MOEntity' and 'Time' columns")

    mo_series   = df['MOEntity']
    time_series = pd.to_datetime(df['Time'], errors='coerce')

    # Vectorized lookup — map each column separately for performance
    mocn_dt_map      = mo_series.map(lambda m: lookup.get(m, {}).get('mocn_datetime'))
    mocn_status_map  = mo_series.map(lambda m: lookup.get(m, {}).get('mocn_status') or '')
    vendor_before_map= mo_series.map(lambda m: lookup.get(m, {}).get('vendor_before'))
    vendor_after_map = mo_series.map(lambda m: lookup.get(m, {}).get('vendor_after'))
    cluster_map      = mo_series.map(lambda m: lookup.get(m, {}).get('cluster'))
    old_cluster_map  = mo_series.map(lambda m: lookup.get(m, {}).get('old_cluster'))
    in_lookup        = mo_series.map(lambda m: m in lookup)

    # Convert mocn_datetime series to timestamps for comparison
    mocn_dt_ts = pd.to_datetime(mocn_dt_map, errors='coerce')
    has_mocn   = mocn_dt_ts.notna()
    is_done    = mocn_status_map.str.upper().str.contains('DONE', na=False)
    time_after = time_series >= mocn_dt_ts   # NaT comparisons → False

    # Build period column using np.select
    conditions = [
        ~in_lookup,                                          # unresolved
        in_lookup & ~has_mocn,                              # no_mocn_date
        in_lookup & has_mocn & ~time_after,                 # before
        in_lookup & has_mocn & time_after & is_done,        # after
        in_lookup & has_mocn & time_after & ~is_done,       # transition
    ]
    choices_period = ['unresolved', 'no_mocn_date', 'before', 'after', 'transition']
    period = np.select(conditions, choices_period, default='unresolved')

    # vendor_used
    vendor_used = np.select(
        [
            period == 'before',
            period == 'no_mocn_date',
            np.isin(period, ['after', 'transition']),
        ],
        [vendor_before_map, vendor_before_map, vendor_after_map],
        default=None,
    )

    # cluster_used
    cluster_used = np.select(
        [
            period == 'before',
            period == 'no_mocn_date',
            np.isin(period, ['after', 'transition']),
        ],
        [old_cluster_map, old_cluster_map, cluster_map],
        default=None,
    )

    # qc_flag
    # Use '' as default then convert so 'before'/'after' rows get None not numpy nan
    _qc_raw = np.select(
        [
            period == 'unresolved',
            period == 'no_mocn_date',
            period == 'transition',
        ],
        ['NO_SITEREF', 'NO_MOCN_DATE', 'TRANSITION_UNCONFIRMED'],
        default='',
    )
    qc_flag = pd.array(
        [v if v else None for v in _qc_raw], dtype=object)

    out = df.copy()
    out['period']       = period
    out['vendor_used']  = vendor_used
    out['cluster_used'] = cluster_used
    out['old_cluster']  = old_cluster_map.values
    out['qc_flag']      = qc_flag
    return out


def _mp_run_worker(csv_path: str, siteref_path: str, output_dir: str,
                   msg_queue: queue.Queue) -> None:
    """Worker thread for Tab 8 Pre/Post MOCN Lookup."""
    def log(text, kind='info'):
        msg_queue.put({'type': 'mp_log', 'text': text, 'kind': kind})
    def prog(pct, label=''):
        msg_queue.put({'type': 'mp_prog', 'pct': pct, 'label': label})

    try:
        # ── Load siteref ──────────────────────────────────────────────────
        log(f'Loading siteref: {os.path.basename(siteref_path)}', 'info')
        prog(5, 'Loading siteref...')
        lookup = build_mocn_lookup(siteref_path)
        log(f'  ✓ {len(lookup):,} lookup keys', 'ok')

        # ── Read and classify CSV ─────────────────────────────────────────
        log(f'Reading CSV: {os.path.basename(csv_path)}', 'info')
        prog(15, 'Reading CSV...')
        tech_class, is_sf = _classify_csv(csv_path)
        if tech_class is None:
            raise ValueError(
                f'Cannot classify CSV as 2G/4G — '
                f'check filename or MOEntity/Time columns.')
        log(f'  Detected: {tech_class}{"_SF" if is_sf else ""}', 'info')

        df = _read_csv_chunked(csv_path, log_fn=log)
        if df.empty:
            raise ValueError('CSV read returned 0 rows.')
        log(f'  ✓ {len(df):,} rows loaded', 'ok')
        prog(35, 'Normalising headers...')

        # Normalise SF headers before processing
        if is_sf:
            df = _normalize_sf_headers(df)
            log('  SF headers normalised', 'info')

        if 'MOEntity' not in df.columns:
            raise ValueError(
                'MOEntity column not found after header normalisation. '
                'Check CSV format.')

        # ── Resolve periods ───────────────────────────────────────────────
        log('Resolving Pre/Post MOCN periods...', 'info')
        prog(55, 'Resolving periods...')
        result = resolve_mocn_period(df, lookup)

        # ── Summary stats ─────────────────────────────────────────────────
        period_counts = result['period'].value_counts().to_dict()
        log(f'  Period breakdown:', 'info')
        for p in ['before', 'after', 'transition', 'no_mocn_date', 'unresolved']:
            n = period_counts.get(p, 0)
            if n:
                tag = 'ok' if p in ('before', 'after') else \
                      'warn' if p in ('transition', 'no_mocn_date') else 'err'
                log(f'    {p:22s}: {n:,}', tag)
        prog(70, 'Writing output...')

        # ── Write output ──────────────────────────────────────────────────
        os.makedirs(output_dir, exist_ok=True)
        base   = os.path.splitext(os.path.basename(csv_path))[0]
        ts_str = time.strftime('%Y%m%d_%H%M%S')
        out_path = os.path.join(output_dir,
                                f'MOCN_Lookup_{base}_{ts_str}.xlsx')

        # Column order: original cols + 5 new cols at the front after Time/MOEntity
        orig_cols = [c for c in result.columns
                     if c not in ('period','vendor_used','cluster_used',
                                  'old_cluster','qc_flag')]
        new_cols  = ['period', 'vendor_used', 'cluster_used',
                     'old_cluster', 'qc_flag']
        ordered   = new_cols + [c for c in orig_cols if c not in new_cols]

        result[ordered].to_excel(out_path, index=False, engine='openpyxl')
        log(f'  ✓ Output: {out_path}', 'ok')
        prog(100, 'Done.')
        msg_queue.put({'type': 'mp_done', 'path': out_path,
                       'rows': len(result)})

    except Exception as e:
        msg_queue.put({'type': 'mp_error',
                       'text': str(e) + '\n' + traceback.format_exc()})


def _get_db_conn():
    """Get SQLite connection."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Create tables if needed. Never drops existing data."""
    conn = _get_db_conn()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS rno_index (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            file_id      INTEGER,
            source_file  TEXT,
            technology   TEXT,
            cluster      TEXT,
            moentity     TEXT,
            site_id      TEXT,
            system       TEXT,
            txrx_mode    TEXT,
            vendor       TEXT,
            band         TEXT,
            derived_sector TEXT,
            timestamp    TEXT,
            calendar_date TEXT,
            report_date  TEXT,
            hour         INTEGER,
            kpi_json     TEXT
        )
    """)
    # Add file_id column to existing rno_index tables that don't have it
    try:
        conn.execute("ALTER TABLE rno_index ADD COLUMN file_id INTEGER")
    except Exception:
        pass  # Column already exists

    conn.execute("""
        CREATE TABLE IF NOT EXISTS indexed_files (
            file_id       INTEGER PRIMARY KEY AUTOINCREMENT,
            file_path     TEXT UNIQUE,
            file_name     TEXT,
            file_size     INTEGER,
            modified_time REAL,
            technology    TEXT,
            cluster       TEXT,
            row_count     INTEGER DEFAULT 0,
            status        TEXT DEFAULT 'PENDING',
            imported_at   TEXT,
            error_message TEXT
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS index_meta (
            key   TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_site   ON rno_index(site_id)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_tech   ON rno_index(technology)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_date   ON rno_index(calendar_date)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mo     ON rno_index(moentity)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_fileid ON rno_index(file_id)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_if_path ON indexed_files(file_path)")
    conn.commit()
    conn.close()


def _parse_cluster_from_filename(fname):
    """Extract cluster label from filename like '4G Trend Macro CL02 Kota Tangerang_...' or '5G Trend_CL15_...'."""
    # 5G pattern: 5G Trend_CL15_Kota Jakarta Barat_...
    m5 = re.search(r'5G Trend_(.+?)_\d{8}', fname)
    if m5:
        return m5.group(1).strip()
    # 2G/4G pattern
    m = re.search(r'(?:2G|4G) Trend Macro (.+?)_\d{8}', fname)
    return m.group(1).strip() if m else ''


def _get_technology_from_filename(fname):
    upper = fname.upper()
    if upper.startswith('5G'):
        return '5G'
    if upper.startswith('2G'):
        return '2G'
    if upper.startswith('4G'):
        return '4G'
    return 'Unknown'


def _collect_excel_files(folder):
    """Return sorted list of processed Excel file paths in folder (2G/4G only)."""
    files = (glob.glob(os.path.join(folder, '**', '*.xlsx'), recursive=True) +
             glob.glob(os.path.join(folder, '*.xlsx')))
    files = [f for f in files if re.search(r'(2G|4G) Trend Macro', os.path.basename(f))]
    return sorted(set(files))


def _collect_5g_csv_files(folder):
    """Return sorted list of processed 5G Trend CSV file paths in folder."""
    files = (glob.glob(os.path.join(folder, '**', '5G Trend*.csv'), recursive=True) +
             glob.glob(os.path.join(folder, '5G Trend*.csv')))
    return sorted(set(files))


def _file_key(fpath):
    """Return (size, mtime) for change detection."""
    try:
        st = os.stat(fpath)
        return int(st.st_size), st.st_mtime
    except Exception:
        return 0, 0.0


def scan_excel_folder(folder, msg_queue):
    """
    SCAN only — compare disk files vs the Parquet library's manifest
    (library_index.json). Does NOT delete data, does NOT import anything.
    Returns scan_result dict via lib_scan_done message.

    FIX (self-audit, post Reindex-All/Clear-Index Parquet migration): this
    used to compare against the legacy SQLite `indexed_files` table. Once
    import_new_changed() was migrated to Parquet (Sprint 3) that table
    stopped being written to entirely — so every Scan silently reported
    EVERY file as "New", regardless of whether it had already been imported.
    The Import step itself was never actually broken (import_to_parquet()
    has its own independent hash-based skip-if-unchanged check and
    import_new_changed() doesn't even consume this function's output — it
    re-globs the folder itself), so no data was corrupted. But the Scan
    preview the user sees before clicking Import was actively misleading —
    e.g. showing "500 new files" when 498 of them were already imported and
    unchanged. Now reads from library_index.json (same manifest
    import_to_parquet() maintains) and uses the same MD5 hash_file() check
    for "changed", so the preview matches what Import will actually do.
    """
    def log(text, kind='info'):
        msg_queue.put({'type': 'lib_log', 'text': text, 'kind': kind})

    try:
        disk_files = _collect_excel_files(folder) + _collect_5g_csv_files(folder)
        disk_files = sorted(set(disk_files))
        log(f"Scan folder: {folder}", 'info')
        n_xlsx = len(_collect_excel_files(folder))
        n_5g   = len(_collect_5g_csv_files(folder))
        log(f"Found {n_xlsx} processed Excel files + {n_5g} 5G Trend CSVs on disk.", 'info')

        # Load the live manifest (library_index.json), keyed by file_path -> {hash, ...}
        manifest = {}
        if os.path.exists(LIB_INDEX_PATH):
            with open(LIB_INDEX_PATH) as f:
                manifest = json.load(f).get('files', {})

        new_files        = []
        changed_files    = []
        unchanged_files  = []
        missing_files    = []  # in manifest but not on disk

        for fpath in disk_files:
            if fpath not in manifest:
                new_files.append(fpath)
            else:
                # Same check import_to_parquet() itself uses to skip-if-unchanged.
                if manifest[fpath].get('hash') != hash_file(fpath):
                    changed_files.append(fpath)
                else:
                    unchanged_files.append(fpath)

        disk_set = set(disk_files)
        for fpath in manifest:
            if fpath not in disk_set:
                missing_files.append(fpath)

        log(f"  New files     : {len(new_files)}", 'ok' if new_files else 'info')
        log(f"  Changed files : {len(changed_files)}", 'warn' if changed_files else 'info')
        log(f"  Unchanged     : {len(unchanged_files)}", 'info')
        log(f"  Missing/deleted: {len(missing_files)}", 'warn' if missing_files else 'info')

        result = {
            'new': new_files,
            'changed': changed_files,
            'unchanged': unchanged_files,
            'missing': missing_files,
            'folder': folder,
        }
        msg_queue.put({'type': 'lib_scan_done', 'result': result})

    except Exception as e:
        msg_queue.put({'type': 'lib_error', 'text': str(e) + '\n\n' + traceback.format_exc()})


def _import_single_file(conn, fpath, file_id, BATCH=2000):
    """
    Import one Excel file into rno_index.
    v18: fully vectorised — no iterrows(). 10-50× faster for large files.
    Returns (row_count, error_message_or_None).
    """
    fname   = os.path.basename(fpath)
    cluster = _parse_cluster_from_filename(fname)
    tech    = _get_technology_from_filename(fname)

    df = pd.read_excel(fpath, engine='openpyxl')
    if df.empty:
        return 0, None

    # ── Column resolution ─────────────────────────────────────────────────
    def _col(name):
        return name if name in df.columns else None

    time_col  = _col('Time')
    date_col  = _col('Date')
    hour_col  = _col('Hour')
    mo_col    = _col('MOEntity')

    if tech == '2G':
        site_col   = _col('TowerID')
        sys_col    = None
        txrx_col   = None
        vendor_col = _col('VENDOR')
        band_col   = _col('Band')
    else:
        site_col   = _col('(4G eNodeB FDD)MSC')
        sys_col    = _col('(4G Cell FDD)System')
        txrx_col   = _col('(4G Cell FDD)TxRxMode')
        vendor_col = _col('(4G Cell FDD)Vendor')
        band_col   = _col('(4G Cell FDD)BAND')

    meta_cols = {
        'Date', 'Hour', 'Time', 'MOEntity', 'TowerID', 'VENDOR', 'Band',
        '(4G eNodeB FDD)MSC', '(4G Cell FDD)System', '(4G Cell FDD)TxRxMode',
        '(4G Cell FDD)Vendor', '(4G Cell FDD)BAND', '(4G Cell FDD)Operator',
    }
    kpi_cols = [c for c in df.columns if c not in meta_cols]

    # ── Vectorised time parsing ──────────────────────────────────────────
    if time_col:
        ts_series = pd.to_datetime(df[time_col], errors='coerce')
        ts_str_s  = ts_series.dt.strftime('%Y-%m-%d %H:%M:%S').fillna('')
        cal_dt_s  = ts_series.dt.date.astype(str).where(ts_series.notna(), '')
        # Determine if source has real time component (not date-only)
        _has_real_time = has_time_component(df[time_col])
        if _has_real_time:
            hour_s = ts_series.dt.hour.where(ts_series.notna(), pd.NA)
        else:
            # Date-only: do not fake hour = 0
            hour_s = pd.Series(pd.NA, index=df.index)
        # report_date: hours 0-5 belong to previous calendar day (only meaningful for hourly)
        rep_dt_s  = cal_dt_s.copy()
        if _has_real_time:
            night_mask = ts_series.notna() & (ts_series.dt.hour < 6)
            rep_dt_s.loc[night_mask] = (
                (ts_series.loc[night_mask] - timedelta(days=1))
                .dt.date.astype(str)
            )
    else:
        ts_str_s  = pd.Series(df[date_col].astype(str) if date_col else '', index=df.index)
        cal_dt_s  = pd.Series('', index=df.index)
        rep_dt_s  = pd.Series('', index=df.index)
        hour_s    = pd.to_numeric(df[hour_col], errors='coerce') if hour_col else pd.Series(pd.NA, index=df.index)

    # ── Vectorised meta columns ──────────────────────────────────────────
    mo_s     = df[mo_col].astype(str).str.strip()   if mo_col     else pd.Series('', index=df.index)
    site_s   = df[site_col].astype(str).str.strip() if site_col   else pd.Series('', index=df.index)
    sys_s    = df[sys_col].astype(str).str.strip()  if sys_col    else pd.Series('', index=df.index)
    txrx_s   = df[txrx_col].astype(str).str.strip() if txrx_col  else pd.Series('', index=df.index)
    vendor_s = df[vendor_col].astype(str).str.strip() if vendor_col else pd.Series('', index=df.index)
    band_s   = df[band_col].astype(str).str.strip() if band_col   else pd.Series('', index=df.index)

    # Derive sector vectorised
    # Last digit of MOEntity → sector
    def _sector_vec(mo_series):
        last_digit = mo_series.str.extract(r'(\d)(?=\D*$)', expand=False).fillna('')
        s = pd.Series('Unknown', index=mo_series.index)
        for digits, label in [('147', 'Sector 1'), ('258', 'Sector 2'), ('369', 'Sector 3')]:
            s.loc[last_digit.isin(list(digits))] = label
        return s

    sec_s = _sector_vec(mo_s)

    # ── Build KPI JSON column ─────────────────────────────────────────────
    # Only include non-null KPI values; use fast dict construction
    kpi_df = df[kpi_cols].copy()
    # Convert to numeric where possible; keep original value for non-numeric strings.
    # errors='ignore' was removed — it raises ValueError on some pandas versions.
    for kc in kpi_cols:
        original = kpi_df[kc]
        numeric  = pd.to_numeric(original, errors='coerce')
        kpi_df[kc] = numeric.where(numeric.notna(), original)

    def _row_kpi_json(row):
        d = {}
        for kc in kpi_cols:
            v = row[kc]
            if v is not None and not (isinstance(v, float) and math.isnan(v)):
                d[kc] = v
        return json.dumps(d, separators=(',', ':')) if d else '{}'

    kpi_json_s = kpi_df.apply(_row_kpi_json, axis=1)

    # ── Build final records list ──────────────────────────────────────────
    n = len(df)
    records = list(zip(
        [file_id]  * n,
        [fname]    * n,
        [tech]     * n,
        [cluster]  * n,
        mo_s.tolist(),
        site_s.tolist(),
        sys_s.tolist(),
        txrx_s.tolist(),
        vendor_s.tolist(),
        band_s.tolist(),
        sec_s.tolist(),
        ts_str_s.tolist(),
        cal_dt_s.tolist(),
        rep_dt_s.tolist(),
        [None if (isinstance(h, float) and math.isnan(h)) else
         (None if h is pd.NA else int(h)) for h in hour_s.tolist()],
        kpi_json_s.tolist(),
    ))

    # ── Batch insert ──────────────────────────────────────────────────────
    sql = """
        INSERT INTO rno_index
        (file_id,source_file,technology,cluster,moentity,site_id,system,txrx_mode,
         vendor,band,derived_sector,timestamp,calendar_date,report_date,hour,kpi_json)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    """
    total = 0
    for start in range(0, len(records), BATCH):
        batch = records[start:start + BATCH]
        conn.executemany(sql, batch)
        conn.commit()
        total += len(batch)

    return total, None


def _import_5g_csv_file(conn, fpath, file_id, BATCH=2000):
    """
    Import one processed 5G Trend CSV into rno_index.
    Returns (row_count, error_message_or_None).
    """
    fname   = os.path.basename(fpath)
    cluster = _parse_cluster_from_filename(fname)
    tech    = '5G'

    try:
        df = pd.read_csv(fpath, encoding='utf-8-sig', low_memory=False)
    except Exception:
        df = pd.read_csv(fpath, encoding='utf-8', low_memory=False)
    if df.empty:
        return 0, None

    def _col(name):
        return name if name in df.columns else None

    time_col    = _col('Time')
    cluster_col = _col('Cluster')
    tower_col   = _col('Tower Id')
    gnb_col     = _col('gNodeB Name')
    nr_cell_col = _col('NR Cell ID')

    meta_cols_set = {'Cluster', 'Tower Id', 'Time', 'gNodeB Name', 'NR Cell ID', 'Date', 'Hour'}
    kpi_cols = [c for c in df.columns if c not in meta_cols_set]

    # Time parsing
    if time_col:
        ts_series = pd.to_datetime(df[time_col], errors='coerce')
        ts_str_s  = ts_series.dt.strftime('%Y-%m-%d %H:%M:%S').fillna('')
        cal_dt_s  = ts_series.dt.date.astype(str).where(ts_series.notna(), '')
        rep_dt_s  = cal_dt_s.copy()
        night_mask = ts_series.notna() & (ts_series.dt.hour < 6)
        rep_dt_s.loc[night_mask] = (
            (ts_series.loc[night_mask] - timedelta(days=1)).dt.date.astype(str))
        hour_s = ts_series.dt.hour.where(ts_series.notna(), pd.NA)
    else:
        n = len(df)
        ts_str_s = cal_dt_s = rep_dt_s = pd.Series('', index=df.index)
        hour_s   = pd.Series(pd.NA, index=df.index)

    # Use Cluster column as cluster & site_id
    cl_s    = df[cluster_col].astype(str).str.strip() if cluster_col else pd.Series('', index=df.index)
    tower_s = df[tower_col].astype(str).str.strip()   if tower_col  else pd.Series('', index=df.index)
    mo_s    = df[gnb_col].astype(str).str.strip()     if gnb_col    else pd.Series('', index=df.index)

    # KPI JSON
    kpi_df = df[kpi_cols].copy()
    for kc in kpi_cols:
        kpi_df[kc] = pd.to_numeric(kpi_df[kc], errors='coerce').where(
            pd.to_numeric(kpi_df[kc], errors='coerce').notna(), kpi_df[kc])

    def _row_kpi_json(row):
        d = {kc: row[kc] for kc in kpi_cols
             if row[kc] is not None and not (isinstance(row[kc], float) and math.isnan(row[kc]))}
        return json.dumps(d, separators=(',', ':')) if d else '{}'

    kpi_json_s = kpi_df.apply(_row_kpi_json, axis=1)

    n = len(df)
    empty_s = pd.Series('', index=df.index)
    records = list(zip(
        [file_id] * n,
        [fname]   * n,
        [tech]    * n,
        cl_s.tolist(),       # cluster
        mo_s.tolist(),       # moentity = gNodeB Name
        tower_s.tolist(),    # site_id  = Tower Id
        empty_s.tolist(),    # system
        empty_s.tolist(),    # txrx_mode
        empty_s.tolist(),    # vendor
        empty_s.tolist(),    # band
        empty_s.tolist(),    # derived_sector
        ts_str_s.tolist(),
        cal_dt_s.tolist(),
        rep_dt_s.tolist(),
        [None if (isinstance(h, float) and math.isnan(h)) else
         (None if h is pd.NA else int(h)) for h in hour_s.tolist()],
        kpi_json_s.tolist(),
    ))

    sql = """
        INSERT INTO rno_index
        (file_id,source_file,technology,cluster,moentity,site_id,system,txrx_mode,
         vendor,band,derived_sector,timestamp,calendar_date,report_date,hour,kpi_json)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    """
    total = 0
    for start in range(0, len(records), BATCH):
        conn.executemany(sql, records[start:start + BATCH])
        conn.commit()
        total += len(records[start:start + BATCH])

    return total, None


def import_new_changed(folder, scan_result, msg_queue):
    """Import new/changed files into Parquet storage.
    Replaces SQLite pipeline (v11-S3-T5).

    Signature kept compatible with _start_import_new threading call:
      threading.Thread(target=import_new_changed,
                       args=(d, self._scan_result, self._msg_queue))
    log_cb and progress_cb are wired to msg_queue internally.
    """
    import glob as _glob

    def log(text, kind='info'):
        msg_queue.put({'type': 'lib_log', 'text': text, 'kind': kind})
    def prog(pct, label=''):
        msg_queue.put({'type': 'lib_prog', 'pct': pct, 'label': label})

    # Collect all Excel and CSV files in the folder
    exts  = ('*.xlsx', '*.xls', '*.csv')
    files = []
    for ext in exts:
        files.extend(_glob.glob(os.path.join(folder, ext)))
    files = sorted(files)

    if not files:
        log(f'No Excel/CSV files found in {folder}', 'warn')
        prog(100, 'Nothing to import.')
        msg_queue.put({'type': 'lib_done',
                       'total_files': 0, 'total_rows': 0,
                       'skipped': 0, 'failed': 0})
        return

    total        = len(files)
    skipped      = 0
    imported     = 0
    failed       = 0
    total_rows   = 0

    log(f'Importing {total} file(s) from {folder}...', 'info')

    for i, fpath in enumerate(files):
        fname = os.path.basename(fpath)
        prog(int((i / total) * 95), f'Importing {fname[:50]}...')
        log(f'  [{i+1}/{total}] {fname}', 'info')

        result = import_to_parquet(
            file_path=fpath,
            parquet_base=PARQUET_BASE,
            index_path=LIB_INDEX_PATH,
        )

        if result['skipped']:
            log(f'  SKIP (unchanged): {fname}', 'info')
            skipped += 1
        elif result['success']:
            log(
                f"  OK [{result['tech'].upper()} "
                f"{result['period_type']}]: {fname}"
                f" → {result['rows']:,} rows"
                f" → {result['op_days']}",
                'ok'
            )
            imported   += 1
            total_rows += result['rows']
        else:
            log(f"  ERROR: {fname}: {result['error']}", 'err')
            failed += 1

    prog(100, 'Import complete.')
    log(
        f'\n✓ Import done: {imported} imported, '
        f'{skipped} skipped (unchanged), {failed} failed. '
        f'Total rows: {total_rows:,}',
        'ok'
    )
    msg_queue.put({'type': 'lib_done',
                   'total_files': imported,
                   'total_rows':  total_rows,
                   'skipped':     skipped,
                   'failed':      failed})


def reindex_all_files(folder, msg_queue):
    """
    REINDEX ALL — clear everything and re-import all files from scratch.
    Only called when user explicitly confirms.

    FIX (post-Sprint-8 audit): this used to clear/rebuild the legacy SQLite
    `rno_index` table while the normal "Import New/Changed" button (see
    import_new_changed()) had already been migrated to Parquet storage since
    Sprint 3. That left two disconnected backends on the same tab — Reindex
    All wrote to SQLite, real queries (query_library()) read from Parquet —
    so a Reindex All run looked successful but the Data Library / RNO Request
    tabs would still see stale or empty data. This now clears and rebuilds
    the *Parquet* store, using the exact same import_to_parquet() pipeline as
    normal import, so both buttons write to one place.
    """
    def log(text, kind='info'):
        msg_queue.put({'type': 'lib_log', 'text': text, 'kind': kind})
    def prog(pct, label=''):
        msg_queue.put({'type': 'lib_prog', 'pct': pct, 'label': label})

    try:
        log("Clearing all indexed data (Parquet store)...", 'warn')
        _clear_parquet_store()

        files = sorted(set(_collect_excel_files(folder) + _collect_5g_csv_files(folder)))
        if not files:
            log("No processed output files found in folder (2G/4G Excel or 5G Trend CSV).", 'warn')
            msg_queue.put({'type': 'lib_done', 'total_files': 0, 'total_rows': 0, 'skipped': 0, 'failed': 0})
            return

        log(f"Reindexing {len(files)} files...", 'info')
        total_rows   = 0
        done_count   = 0
        failed_count = 0

        for fi, fpath in enumerate(files):
            fname = os.path.basename(fpath)
            prog(int(fi / len(files) * 95), f"Reindexing {fname[:50]}...")
            log(f"  [{fi+1}/{len(files)}] {fname}", 'info')

            result = import_to_parquet(
                file_path=fpath,
                parquet_base=PARQUET_BASE,
                index_path=LIB_INDEX_PATH,
            )
            if result['success']:
                log(f"    ✓ [{result['tech'].upper()} {result['period_type']}] "
                    f"{result['rows']:,} rows → {result['op_days']}", 'ok')
                total_rows += result['rows']
                done_count += 1
            else:
                log(f"    ✗ Error: {result['error']}", 'err')
                failed_count += 1

        prog(100, "Reindex complete!")
        log(f"\n✓ Reindex done: {done_count} files, {total_rows:,} rows"
            + (f", {failed_count} failed" if failed_count else ""), 'ok')
        msg_queue.put({'type': 'lib_done',
                       'total_files': done_count,
                       'total_rows': total_rows,
                       'skipped': 0,
                       'failed': failed_count})

    except Exception as e:
        msg_queue.put({'type': 'lib_error', 'text': str(e) + '\n\n' + traceback.format_exc()})


def _clear_parquet_store():
    """Delete the Parquet Data Library store + its file index (library_index.json).

    Companion to _clear_parquet_store()'s callers (_clear_index / reindex_all_files).
    Does NOT touch source Excel/CSV files — only the derived index/storage.
    """
    import shutil as _shutil
    for sub in ('4g_hourly', '4g_daily', '5g_hourly'):
        d = os.path.join(PARQUET_BASE, sub)
        if os.path.isdir(d):
            _shutil.rmtree(d)
    if os.path.exists(LIB_INDEX_PATH):
        os.remove(LIB_INDEX_PATH)


# Keep old name as alias for backward compat (called nowhere else now)
def _legacy_index_excel_files(folder, msg_queue):
    """Legacy alias — calls reindex_all_files. Preserved for rollback safety (v11-S3)."""
    reindex_all_files(folder, msg_queue)


def _legacy_import_excel_to_parquet(excel_path: str,
                                     parquet_base: str,
                                     index_path: str) -> dict:
    """Preserved for rollback safety (v11-S3).
    Superseded by import_to_parquet() which adds tech detection,
    CSV support, and correct 3-folder routing (4g_hourly / 4g_daily / 5g_hourly).
    """
    pass


def import_to_parquet(file_path: str,
                      parquet_base: str,
                      index_path: str) -> dict:
    """Import Excel or CSV file into tech+period-separated Parquet storage.

    Storage layout:
      parquet_base/4g_hourly/YYYY-MM-DD.parquet  ← 4G HOURLY
      parquet_base/4g_daily/YYYY-MM-DD.parquet   ← 4G DAILY / BH / WEEKLY
      parquet_base/5g_hourly/YYYY-MM-DD.parquet  ← 5G (any period)

    Tech detection:
      'Cell Name' in cols AND 'gNodeB Name' in cols AND 'MOEntity' NOT in cols
      → tech='5g', else tech='4g'

    Deduplication key:
      4G: (Time, MOEntity)
      5G: (Time, Cell Name)

    Returns dict: {success, tech, period_type, rows, op_days, error, skipped}
    """
    import json as _json
    import pyarrow as pa
    import pyarrow.parquet as pq
    from datetime import datetime as _dt

    # ── Load index ──
    index = {}
    if os.path.exists(index_path):
        with open(index_path) as _f:
            index = _json.load(_f)
    if 'files' not in index:
        index['files'] = {}

    # ── Hash check — skip if file unchanged ──
    file_hash = hash_file(file_path)
    existing  = index['files'].get(file_path, {})
    if existing.get('hash') == file_hash:
        return {
            'success':     True,
            'rows':        0,
            'op_days':     [],
            'tech':        existing.get('tech', '?'),
            'period_type': existing.get('period_type', '?'),
            'error':       None,
            'skipped':     True,
        }

    # ── Read file (Excel or CSV) ──
    try:
        ext = os.path.splitext(file_path)[1].lower()
        if ext == '.csv':
            df = pd.read_csv(file_path, low_memory=False)
        else:
            df = pd.read_excel(file_path, engine='openpyxl')
    except Exception as e:
        return {
            'success':     False,
            'rows':        0,
            'op_days':     [],
            'tech':        '?',
            'period_type': 'UNKNOWN',
            'error':       str(e),
            'skipped':     False,
        }

    if df.empty or 'Time' not in df.columns:
        return {
            'success':     False,
            'rows':        0,
            'op_days':     [],
            'tech':        '?',
            'period_type': 'UNKNOWN',
            'error':       'Empty or no Time column',
            'skipped':     False,
        }

    # ── Detect tech ──
    is_5g = (
        'Cell Name'   in df.columns and
        'gNodeB Name' in df.columns and
        'MOEntity'    not in df.columns
    )
    tech   = '5g' if is_5g else '4g'
    id_col = 'Cell Name' if is_5g else 'MOEntity'

    # ── Detect period type ──
    period_type = detect_period_type(df)
    if period_type == 'UNKNOWN':
        return {
            'success':     False,
            'rows':        0,
            'op_days':     [],
            'tech':        tech,
            'period_type': 'UNKNOWN',
            'error':       (f'Cannot detect period: '
                            f'{os.path.basename(file_path)}'),
            'skipped':     False,
        }

    # ── Route to subfolder ──
    if tech == '5g':
        subdir = os.path.join(parquet_base, '5g_hourly')
    elif period_type == 'HOURLY':
        subdir = os.path.join(parquet_base, '4g_hourly')
    else:                              # DAILY, BH, WEEKLY
        subdir = os.path.join(parquet_base, '4g_daily')
    os.makedirs(subdir, exist_ok=True)

    # ── Add operational day column ──
    df['op_day'] = df['Time'].apply(
        lambda x: get_operational_day(x) if pd.notna(x) else None
    )
    df = df.dropna(subset=['op_day'])

    op_days    = sorted(df['op_day'].unique().tolist())
    total_rows = 0

    for day in op_days:
        day_df  = df[df['op_day'] == day].copy()
        pq_path = os.path.join(subdir, f'{day}.parquet')

        if os.path.exists(pq_path):
            existing_df = pd.read_parquet(pq_path)
            combined    = pd.concat([existing_df, day_df],
                                    ignore_index=True)
            if id_col in combined.columns:
                combined = combined.drop_duplicates(
                    subset=['Time', id_col], keep='last'
                )
        else:
            combined = day_df

        table = pa.Table.from_pandas(combined, preserve_index=False)
        pq.write_table(table, pq_path, compression='snappy')
        total_rows += len(day_df)

    # ── Update index (includes both tech and period_type — AC-24) ──
    index['files'][file_path] = {
        'hash':        file_hash,
        'tech':        tech,
        'period_type': period_type,
        'imported_at': _dt.now().isoformat(),
        'op_days':     op_days,
        'row_count':   total_rows,
    }
    with open(index_path, 'w') as _f:
        _json.dump(index, _f, indent=2)

    return {
        'success':     True,
        'rows':        total_rows,
        'op_days':     op_days,
        'tech':        tech,
        'period_type': period_type,
        'error':       None,
        'skipped':     False,
    }


def get_index_stats(cache_path: str = None):
    """Return stats dict describing the Data Library (Parquet store).

    FIX (post-Sprint-8 audit): previously read exclusively from the legacy
    SQLite `rno_index` table. Since Sprint 3 the real storage backend for
    normal imports (import_new_changed() -> import_to_parquet()) is Parquet,
    so `rno_index` stayed empty under normal use and this always reported
    "No index data" even right after a successful import. This now reads
    directly from the Parquet store + library_index.json (same source
    query_library() uses), so the numbers shown match what queries will
    actually return.

    cache_path (optional): if a SiteRef cache is provided, cluster/site
    counts are computed by joining the *actual* MOEntity values present in
    the Parquet library against the cache's mo_to_cluster / tower map — this
    tells you how much of what you just imported the SiteRef cache actually
    recognizes (a stale/out-of-sync cache shows up here as a low match count,
    which is the same root cause behind RNO Request queries silently
    returning 0 rows — see diagnose_library_query()).
    """
    import glob as _glob
    try:
        stats = {}

        if not os.path.isdir(PARQUET_BASE):
            return {}

        # ── File-level info from library_index.json (imported_at etc.) ──
        file_index = {}
        if os.path.exists(LIB_INDEX_PATH):
            with open(LIB_INDEX_PATH) as f:
                file_index = json.load(f).get('files', {})

        stats['mf_total']   = len(file_index)
        stats['mf_done']    = len(file_index)   # only successfully-imported files are recorded
        stats['mf_failed']  = 0                 # failed files aren't persisted to the index (see import_to_parquet)
        stats['mf_pending'] = 0
        if file_index:
            stats['last_imported'] = max(
                (v.get('imported_at', '') for v in file_index.values()), default=''
            )
        techs_from_index = sorted({v.get('tech', '') for v in file_index.values() if v.get('tech')})

        # ── Row-level / date-range info via DuckDB over all Parquet files ──
        import duckdb as _duckdb
        parts = []
        id_lists = {}  # tech -> id_col, used below for the cache join
        for sub, id_col in (('4g_hourly', 'MOEntity'), ('4g_daily', 'MOEntity'), ('5g_hourly', 'Cell Name')):
            files = sorted(_glob.glob(os.path.join(PARQUET_BASE, sub, '*.parquet')))
            if files:
                file_list = '[' + ', '.join(f"'{f}'" for f in files) + ']'
                parts.append(
                    f"SELECT \"{id_col}\" AS id_val, op_day FROM read_parquet({file_list})"
                )
                id_lists[sub] = (file_list, id_col)

        if not parts:
            stats['total_rows_actual'] = 0
            stats['technologies'] = techs_from_index
            stats['n_clusters']   = '—'
            stats['n_sites']      = '—'
            stats['n_moentities'] = 0
            stats['date_min']     = ''
            stats['date_max']     = ''
            return stats

        union_sql = ' UNION ALL '.join(parts)
        con = _duckdb.connect()
        try:
            row = con.execute(
                f"SELECT COUNT(*), COUNT(DISTINCT id_val), MIN(op_day), MAX(op_day) FROM ({union_sql})"
            ).fetchone()

            stats['total_rows_actual'] = row[0] or 0
            stats['n_moentities']      = row[1] or 0
            stats['date_min']          = row[2] or ''
            stats['date_max']          = row[3] or ''
            stats['technologies']      = techs_from_index

            # ── Join distinct MOEntity/Cell Name in the library against the
            #    SiteRef cache, so "Clusters"/"Sites" reflect what the cache
            #    actually recognizes right now — not a stale/guessed count. ──
            stats['n_clusters']       = '—'
            stats['n_sites']          = '—'
            stats['cache_match_pct']  = None
            if cache_path and os.path.isfile(cache_path):
                try:
                    _lu, mo_to_cluster, _cl, _meta = load_cache(cache_path)
                    # distinct 2G/4G MOEntity actually present in the library
                    lib_mo = set()
                    if '4g_hourly' in id_lists or '4g_daily' in id_lists:
                        fl, idc = id_lists.get('4g_hourly') or id_lists.get('4g_daily')
                        # union both 4g subfolders' ids if both present
                        sel_parts = []
                        for key in ('4g_hourly', '4g_daily'):
                            if key in id_lists:
                                f2, c2 = id_lists[key]
                                sel_parts.append(f"SELECT DISTINCT \"{c2}\" AS mo FROM read_parquet({f2})")
                        mo_rows = con.execute(' UNION '.join(sel_parts)).fetchall()
                        lib_mo = {r[0] for r in mo_rows if r[0]}

                    matched_clusters = {mo_to_cluster.get(mo) for mo in lib_mo if mo_to_cluster.get(mo)}
                    stats['n_clusters'] = len(matched_clusters)
                    n_matched = sum(1 for mo in lib_mo if mo_to_cluster.get(mo))
                    stats['n_sites'] = '—'  # tower/site count needs the reverse tower map, not tracked here
                    if lib_mo:
                        stats['cache_match_pct'] = round(100 * n_matched / len(lib_mo), 1)
                except Exception:
                    pass  # cache join is best-effort/diagnostic only, never block the main stats
        finally:
            con.close()

        return stats
    except Exception:
        return {}


def get_all_sites():
    try:
        init_db()
        conn = _get_db_conn()
        rows = conn.execute("SELECT DISTINCT site_id FROM rno_index WHERE site_id!='' AND site_id!='nan' ORDER BY site_id").fetchall()
        conn.close()
        return [r[0] for r in rows]
    except Exception:
        return []


def get_all_moentities():
    try:
        conn = _get_db_conn()
        rows = conn.execute("SELECT DISTINCT moentity FROM rno_index WHERE moentity!='' AND moentity!='nan' ORDER BY moentity").fetchall()
        conn.close()
        return [r[0] for r in rows]
    except Exception:
        return []


# ══════════════════════════════════════════════════════════════════════════════
#  RNO REQUEST BUILDER — DATA QUERY
# ══════════════════════════════════════════════════════════════════════════════

def _parse_input_list(raw_text):
    """Parse multiline/comma/semicolon separated values, deduplicated."""
    items = re.split(r'[\n,;|\t\s]+', raw_text.strip())
    seen, result = set(), []
    for item in items:
        item = item.strip()
        if item and item not in seen:
            seen.add(item)
            result.append(item)
    return result


# ══════════════════════════════════════════════════════════════════════════════
#  RNO REQUEST — CLUSTER / SITE RESOLUTION LAYER
#
#  Root-cause context: the RNO Request historically forced the user to paste raw
#  MOEntity / Cell Name strings, which contradicts the whole purpose of this
#  application (adding the human-readable cluster/site context that PMOWS raw
#  data lacks). The siteref cache already holds the exact mapping needed
#  (mo_to_cluster, lookup[mo]['tower']). This layer turns human-readable filters
#  — cluster(s) and/or site/tower id(s) — into the concrete identifier list that
#  query_library() consumes, so users can request data the way they actually
#  think about the network.
#
#  Scope: cluster/site resolution is available for 2G/4G only, because the
#  cell-level siteref (safe_siteref_cell_level.csv) contains only 2G/4G rows —
#  5G cluster provenance comes from the Rinjani lookup used in Tab 1, not the
#  siteref. For 5G the layer is a pass-through of explicit Cell Names
#  (backward compatible). Never silently resolve 5G from the siteref — that
#  would produce misleadingly-attributed output (false positive).
# ══════════════════════════════════════════════════════════════════════════════

def get_cache_clusters(cache_path):
    """Return the clusters available for filtering, sourced from the siteref cache.

    Returns a list of (cluster_full, cluster_short, n_moentities, mocn_flag),
    sorted by the canonical cluster name. mocn_flag is one of
    'transition' | 'done_recent' | 'done_old' | None (see
    _build_mocn_cluster_summary — None means either no MOCN data for this
    cluster, or the siteref CSV predates mocn_status/mocn_datetime columns).
    Returns [] (never raises) when the cache is missing, unset, or unreadable
    — the caller treats an empty list as "no cluster filter available" and
    falls back to explicit identifiers (backward compatible).
    """
    if not cache_path or not os.path.isfile(cache_path):
        return []
    try:
        lookup, mo_to_cluster, clusters, meta = load_cache(cache_path)
    except Exception:
        return []

    mocn_summary = meta.get('mocn_summary', {}) if meta else {}

    counts = {}
    for cl in mo_to_cluster.values():
        if cl:
            counts[cl] = counts.get(cl, 0) + 1

    # Union of clusters known to the cache dict and any cluster that appears in
    # mo_to_cluster but is missing from the clusters dict (defensive).
    all_names = set(clusters.keys()) | set(counts.keys())
    out = []
    for cl in sorted(all_names):
        short = clusters.get(cl) or cluster_to_short(cl)
        flag  = mocn_summary.get(cl, {}).get('flag')
        out.append((cl, short, counts.get(cl, 0), flag))
    return out


def _rno_resolve_core(mo_to_cluster, tower_to_mos,
                      clusters=None, sites=None, mo_list=None):
    """Pure resolution core (no I/O) — kept separate so it can be unit tested
    against maps derived from real siteref data without a JSON cache file.

    Args:
      mo_to_cluster : {moentity: cluster_full}
      tower_to_mos  : {tower_id: [moentity, ...]}
      clusters      : list of cluster_full to include (exact match)
      sites         : list of tower/site ids to include (exact match)
      mo_list       : explicit MOEntity list to include (pass-through)

    Returns dict — see resolve_rno_identifiers() for the schema. Identifier
    order is stable: clusters first (in the order given), then sites, then
    explicit MOEntities, with duplicates removed.
    """
    clusters = clusters or []
    sites    = sites or []
    mo_list  = mo_list or []

    # Reverse index cluster -> [moentity]. Built lazily only if clusters given.
    cluster_to_mos = {}
    if clusters:
        for mo, cl in mo_to_cluster.items():
            if cl:
                cluster_to_mos.setdefault(cl, []).append(mo)

    identifiers   = []
    seen          = set()
    matched_clust = []
    missing_clust = []
    matched_sites = []
    missing_sites = []

    def _add(mo):
        if mo not in seen:
            seen.add(mo)
            identifiers.append(mo)

    for cl in clusters:
        mos = cluster_to_mos.get(cl)
        if mos:
            matched_clust.append(cl)
            for mo in mos:
                _add(mo)
        else:
            missing_clust.append(cl)

    for s in sites:
        s = str(s).strip()
        if not s:
            continue
        mos = tower_to_mos.get(s)
        if mos:
            matched_sites.append(s)
            for mo in mos:
                _add(mo)
        else:
            missing_sites.append(s)

    for mo in mo_list:
        mo = str(mo).strip()
        if mo:
            _add(mo)

    # Group the FINAL identifier set by cluster (from mo_to_cluster) so the
    # caller can split per-cluster on export regardless of how each identifier
    # was selected. Identifiers with no cluster land under 'UNCLUSTERED'.
    per_cluster = {}
    for mo in identifiers:
        cl = mo_to_cluster.get(mo) or 'UNCLUSTERED'
        per_cluster.setdefault(cl, []).append(mo)

    return {
        'identifiers':      identifiers,
        'per_cluster':      per_cluster,
        'mo_to_cluster':    {mo: (mo_to_cluster.get(mo) or 'UNCLUSTERED')
                             for mo in identifiers},
        'matched_clusters': matched_clust,
        'missing_clusters': missing_clust,
        'matched_sites':    matched_sites,
        'unmatched_sites':  missing_sites,
        'select_all':       not (clusters or sites or mo_list),
        'warnings':         [],
        'cache_ok':         True,
    }


def resolve_rno_identifiers(cache_path, clusters=None, sites=None,
                            mo_list=None, tech='4g'):
    """Resolve RNO filters (clusters + sites + explicit MOEntity/Cell Name) into
    the identifier list query_library() needs.

    tech='5g'      : siteref has no 5G rows — only explicit mo_list (Cell Names)
                     is used; any clusters/sites are ignored with a warning.
    tech='4g'/'2g' : resolve clusters & sites via the siteref cache, unioned with
                     any explicit mo_list.

    Returns dict:
      identifiers, per_cluster, mo_to_cluster, matched_clusters,
      missing_clusters, matched_sites, unmatched_sites, select_all,
      warnings, cache_ok
    """
    clusters = clusters or []
    sites    = sites or []
    mo_list  = mo_list or []
    tech     = (tech or '4g').lower()

    def _empty(cache_ok, warnings):
        return {
            'identifiers':      list(dict.fromkeys(str(m).strip()
                                     for m in mo_list if str(m).strip())),
            'per_cluster':      {},
            'mo_to_cluster':    {},
            'matched_clusters': [],
            'missing_clusters': list(clusters),
            'matched_sites':    [],
            'unmatched_sites':  list(sites),
            'select_all':       not (clusters or sites or mo_list),
            'warnings':         warnings,
            'cache_ok':         cache_ok,
        }

    # 5G: pass-through of explicit Cell Names only.
    if tech == '5g':
        warnings = []
        if clusters or sites:
            warnings.append(
                'Cluster/Site filter is not available for 5G (the cell-level '
                'siteref covers 2G/4G only). Using explicit Cell Names only.')
        res = _empty(cache_ok=True, warnings=warnings)
        return res

    # 2G/4G: resolve via siteref cache.
    if (clusters or sites) and (not cache_path or not os.path.isfile(cache_path)):
        return _empty(cache_ok=False, warnings=[
            'SiteRef cache is not set — cannot resolve cluster/site filters. '
            'Set the SiteRef cache (Tab 1 / Tab 7) or paste MOEntity directly.'])

    if not (clusters or sites):
        # Nothing to resolve — explicit MOEntity path (fully backward compatible).
        res = _empty(cache_ok=True, warnings=[])
        # Still attach cluster context if the cache is available.
        if cache_path and os.path.isfile(cache_path) and res['identifiers']:
            try:
                _lu, mo_to_cluster, _cl, _m = load_cache(cache_path)
                res['mo_to_cluster'] = {
                    mo: (mo_to_cluster.get(mo) or 'UNCLUSTERED')
                    for mo in res['identifiers']}
                pc = {}
                for mo in res['identifiers']:
                    pc.setdefault(res['mo_to_cluster'][mo], []).append(mo)
                res['per_cluster'] = pc
            except Exception:
                pass
        return res

    try:
        lookup, mo_to_cluster, clusters_dict, meta = load_cache(cache_path)
    except Exception as e:
        return _empty(cache_ok=False,
                      warnings=[f'Failed to load siteref cache: {e}'])

    # tower_id -> [moentity] index (only needed when site filter is used)
    tower_to_mos = {}
    if sites:
        for mo, info in lookup.items():
            tower = str(info.get('tower', '') or '').strip()
            if tower:
                tower_to_mos.setdefault(tower, []).append(mo)

    res = _rno_resolve_core(mo_to_cluster, tower_to_mos,
                            clusters=clusters, sites=sites, mo_list=mo_list)
    if res['missing_clusters']:
        res['warnings'].append(
            f"{len(res['missing_clusters'])} selected cluster(s) had no "
            f"MOEntity in the siteref.")
    if res['unmatched_sites']:
        res['warnings'].append(
            f"{len(res['unmatched_sites'])} site(s) not found in the siteref: "
            f"{', '.join(res['unmatched_sites'][:5])}"
            + (' …' if len(res['unmatched_sites']) > 5 else ''))
    return res


def _legacy_build_rno_request(sites, mo_entities, kpi_aliases_sel, date_start, date_end,
                      technology, granularity, date_mode, msg_queue):
    """Query SQLite index and build RNO request Excel.
    Preserved for rollback safety (v11-S3). Superseded by query_library()."""
    def log(text, kind='info'):
        msg_queue.put({'type':'rno_log','text':text,'kind':kind})
    def prog(pct, label=''):
        msg_queue.put({'type':'rno_prog','pct':pct,'label':label})

    try:
        kpi_config = load_kpi_aliases()
        init_db()
        conn = _get_db_conn()

        prog(5, "Querying index...")
        log(f"Sites: {len(sites)} | MOEntities: {len(mo_entities)} | KPIs: {kpi_aliases_sel}", 'info')
        log(f"Date: {date_start} → {date_end} | Tech: {technology} | Granularity: {granularity}", 'info')

        # Build WHERE
        conditions = []
        params     = []
        if technology != 'All':
            conditions.append("technology=?")
            params.append(technology)
        if date_mode in ('Operational Date 06:00\u201305:59',
                         'Split by Operational Day 06:00\u201305:59'):  # back-compat
            date_col_q = "report_date"
        else:
            date_col_q = "calendar_date"
        if date_start:
            conditions.append(f"{date_col_q}>=?")
            params.append(str(date_start))
        if date_end:
            conditions.append(f"{date_col_q}<=?")
            params.append(str(date_end))

        site_matched, site_unmatched = [], []
        all_sites_in_db = set(get_all_sites())
        for s in sites:
            (site_matched if s in all_sites_in_db else site_unmatched).append(s)
        if site_unmatched:
            log(f"⚠ Sites not in index ({len(site_unmatched)}): {', '.join(site_unmatched[:10])}", 'warn')
        if not site_matched and sites:
            log("✗ No matched sites. Exporting empty result.", 'warn')
            msg_queue.put({'type':'rno_done','filepath':None,'row_count':0,
                           'warning':'No matched sites found in index.'})
            return

        mo_matched, mo_unmatched = [], []
        if mo_entities:
            all_mo_in_db = set(get_all_moentities())
            for m in mo_entities:
                (mo_matched if m in all_mo_in_db else mo_unmatched).append(m)
            if mo_unmatched:
                log(f"⚠ MOEntities not in index ({len(mo_unmatched)}): {', '.join(mo_unmatched[:10])}", 'warn')

        if site_matched:
            ph = ','.join('?' * len(site_matched))
            conditions.append(f"site_id IN ({ph})")
            params.extend(site_matched)
        if mo_matched:
            ph = ','.join('?' * len(mo_matched))
            conditions.append(f"moentity IN ({ph})")
            params.extend(mo_matched)

        where = ("WHERE " + " AND ".join(conditions)) if conditions else ""
        query = f"""
            SELECT source_file, technology, cluster, moentity, site_id,
                   system, txrx_mode, vendor, band, derived_sector,
                   timestamp, calendar_date, report_date, hour, kpi_json
            FROM rno_index
            {where}
            ORDER BY calendar_date, hour, site_id, moentity
        """
        prog(15, "Fetching rows...")
        cursor = conn.execute(query, params)
        rows   = cursor.fetchall()
        conn.close()

        if not rows:
            log("⚠ No data found for given filters.", 'warn')
            msg_queue.put({'type':'rno_done','filepath':None,'row_count':0,
                           'warning':'No data found for given filters.'})
            return

        log(f"  Fetched {len(rows):,} rows from index.", 'ok')
        prog(30, "Building DataFrame...")

        records = []
        for r in rows:
            kpi_dict = {}
            try:
                kpi_dict = json.loads(r['kpi_json']) if r['kpi_json'] else {}
            except Exception:
                pass
            rec = {
                'report_date'    : r['report_date'],
                'calendar_date'  : r['calendar_date'],
                'Date'           : r['calendar_date'],
                'Hour'           : r['hour'],
                'Time'           : r['timestamp'],
                'technology'     : r['technology'],
                'cluster'        : r['cluster'],
                'site_id'        : r['site_id'],
                'moentity'       : r['moentity'],
                'band'           : r['band'],
                'derived_sector' : r['derived_sector'],
                'txrx_mode'      : r['txrx_mode'],
                'vendor'         : r['vendor'],
                'system'         : r['system'],
            }
            rec.update(kpi_dict)
            records.append(rec)

        df = pd.DataFrame(records)
        prog(45, "Computing KPIs...")

        # Resolve KPIs
        for alias in kpi_aliases_sel:
            cfg = kpi_config.get(alias, {})
            col_result = f'_kpi_{alias}'

            direct_cols = cfg.get('preferred_direct', [])
            num_cols    = cfg.get('fallback_numerator', [])
            den_cols    = cfg.get('fallback_denominator', [])
            agg         = cfg.get('aggregation', 'avg')
            mult        = cfg.get('multiplier', 1)
            kw_search   = cfg.get('search_keywords', [])

            # Try to find column in df
            found_direct = next((c for c in direct_cols if c in df.columns), None)
            if not found_direct and kw_search:
                found_direct = next((c for c in df.columns
                                     if any(kw.lower() in c.lower() for kw in kw_search)), None)

            found_num = next((c for c in num_cols if c in df.columns), None)
            found_den = next((c for c in den_cols if c in df.columns), None)

            if found_direct:
                df[col_result] = pd.to_numeric(df[found_direct], errors='coerce')
            elif found_num and found_den:
                n_s = pd.to_numeric(df[found_num], errors='coerce')
                d_s = pd.to_numeric(df[found_den], errors='coerce')
                with pd.option_context('mode.chained_assignment', None):
                    df[col_result] = n_s.where(d_s > 0) / d_s.where(d_s > 0) * mult
            else:
                df[col_result] = None
                log(f"  ⚠ KPI '{alias}' not available in indexed data.", 'warn')

        # Aggregate if daily
        if granularity == 'Daily':
            prog(60, "Aggregating daily...")
            grp_cols = ['report_date', 'calendar_date', 'technology', 'cluster',
                        'site_id', 'moentity', 'band', 'derived_sector', 'txrx_mode', 'vendor', 'system']
            grp_cols = [c for c in grp_cols if c in df.columns]
            agg_dict = {}
            for alias in kpi_aliases_sel:
                col_r = f'_kpi_{alias}'
                cfg   = kpi_config.get(alias, {})
                agg   = cfg.get('aggregation', 'avg')
                num_c = next((c for c in cfg.get('fallback_numerator', []) if c in df.columns), None)
                den_c = next((c for c in cfg.get('fallback_denominator', []) if c in df.columns), None)
                if num_c and den_c and agg == 'weighted_ratio':
                    agg_dict[num_c] = 'sum'
                    agg_dict[den_c] = 'sum'
                elif agg == 'sum':
                    agg_dict[col_r] = 'sum'
                elif agg == 'max':
                    agg_dict[col_r] = 'max'
                else:
                    agg_dict[col_r] = 'mean'

            # Also include Date as first date
            if 'calendar_date' in df.columns:
                agg_dict['Date'] = 'first'

            df_agg = df.groupby(grp_cols, as_index=False).agg(agg_dict)

            # Recompute weighted ratios
            for alias in kpi_aliases_sel:
                col_r = f'_kpi_{alias}'
                cfg   = kpi_config.get(alias, {})
                agg_t = cfg.get('aggregation', 'avg')
                num_c = next((c for c in cfg.get('fallback_numerator', []) if c in df_agg.columns), None)
                den_c = next((c for c in cfg.get('fallback_denominator', []) if c in df_agg.columns), None)
                mult  = cfg.get('multiplier', 1)
                if num_c and den_c and agg_t == 'weighted_ratio':
                    n_s = pd.to_numeric(df_agg[num_c], errors='coerce')
                    d_s = pd.to_numeric(df_agg[den_c], errors='coerce')
                    df_agg[col_r] = n_s.where(d_s > 0) / d_s.where(d_s > 0) * mult
            df = df_agg
        else:
            # Raw hourly: keep Hour column
            if 'Hour' not in df.columns and 'hour' in df.columns:
                df['Hour'] = df['hour']

        prog(75, "Writing Excel...")

        # Build output columns
        dim_cols = ['report_date', 'calendar_date', 'Date', 'Hour', 'Time',
                    'technology', 'cluster', 'site_id', 'moentity', 'band',
                    'derived_sector', 'txrx_mode', 'vendor', 'system']
        kpi_out_cols = [f'_kpi_{a}' for a in kpi_aliases_sel]
        out_cols = [c for c in dim_cols if c in df.columns] + \
                   [c for c in kpi_out_cols if c in df.columns]
        df_out = df[out_cols].copy()
        # Rename kpi cols back to alias names
        rename_kpi = {f'_kpi_{a}': a for a in kpi_aliases_sel}
        df_out.rename(columns=rename_kpi, inplace=True)

        # Generate filename
        safe_kpis = '_'.join(kpi_aliases_sel)[:40].replace(' ', '')
        ts_str    = datetime.now().strftime('%Y%m%d_%H%M%S')
        tech_str  = technology.replace(' ','')
        fname     = f"RNO_Request_{tech_str}_{safe_kpis}_{ts_str}.xlsx"
        out_path  = os.path.join(EXPORTS_DIR, fname)

        _write_rno_excel(df_out, out_path, kpi_aliases_sel)

        # Save history
        history = load_export_history()
        history.insert(0, {
            'filename'    : fname,
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'technology'  : technology,
            'sites'       : site_matched[:20],
            'kpis'        : kpi_aliases_sel,
            'date_start'  : str(date_start),
            'date_end'    : str(date_end),
            'date_mode'   : date_mode,
            'granularity' : granularity,
            'row_count'   : len(df_out),
            'output_path' : out_path,
        })
        save_export_history(history[:200])

        prog(100, "Selesai!")
        log(f"✓ Export: {fname}  ({len(df_out):,} rows)", 'ok')
        msg_queue.put({'type':'rno_done','filepath':out_path,'row_count':len(df_out),'warning':''})

    except Exception as e:
        msg_queue.put({'type':'rno_error','text':str(e)+'\n\n'+traceback.format_exc()})


def query_library(identifiers: list,
                  date_start: str,
                  date_end: str,
                  parquet_base: str,
                  tech: str = '4g',
                  period: str = 'hourly',
                  kpi_cols: list = None,
                  convert_to_daily: bool = False) -> pd.DataFrame:
    """Query Parquet library by identifier list and date range.

    Args:
      identifiers    : MOEntity list (4G) or Cell Name list (5G)
      date_start     : 'YYYY-MM-DD' operational day (inclusive)
      date_end       : 'YYYY-MM-DD' operational day (inclusive)
      parquet_base   : base storage path
      tech           : '4g' or '5g'
      period         : 'hourly' or 'daily' (ignored for 5G — always 5g_hourly)
      kpi_cols       : columns to return beyond identity cols (None = all)
      convert_to_daily: if True and tech='4g' and period='hourly',
                        aggregate to daily grain using correct KPI formulas:
                          _KPI_SUM_COLS_4G    → SUM
                          _KPI_SIMPLE_RATIO_4G Num/Den → SUM (ratio computed by caller)
                          Other _Num/_Den/_Denom cols  → SUM
                          SSSR                         → product of 3 A/B/C ratios
                          Packet Loss                  → combined DL+UL Num/Den

    Returns: DataFrame wide format, empty if no data found.
    """
    import duckdb as _duckdb
    import glob   as _glob

    # ── Determine subfolder and identity column ──
    if tech == '5g':
        subdir = os.path.join(parquet_base, '5g_hourly')
        id_col = 'Cell Name'
    elif period == 'hourly':
        subdir = os.path.join(parquet_base, '4g_hourly')
        id_col = 'MOEntity'
    else:
        subdir = os.path.join(parquet_base, '4g_daily')
        id_col = 'MOEntity'

    if not os.path.exists(subdir):
        return pd.DataFrame()

    # ── Filter parquet files to date range ──
    all_files = sorted(_glob.glob(os.path.join(subdir, '*.parquet')))
    in_range  = [
        f for f in all_files
        if date_start <= os.path.basename(f).replace('.parquet', '') <= date_end
    ]
    if not in_range:
        return pd.DataFrame()

    # ── Build SQL ──
    id_list   = "', '".join(str(i).replace("'", "''") for i in identifiers)
    file_list = '[' + ', '.join(f"'{f}'" for f in in_range) + ']'

    if kpi_cols:
        base_cols = [id_col, 'Time', 'op_day']
        all_sel   = base_cols + [c for c in kpi_cols if c not in base_cols]
        sel       = ', '.join(f'"{c}"' for c in all_sel)
    else:
        sel = '*'

    sql = f"""
        SELECT {sel}
        FROM read_parquet({file_list})
        WHERE "{id_col}" IN ('{id_list}')
          AND op_day BETWEEN '{date_start}' AND '{date_end}'
        ORDER BY "{id_col}", Time
    """

    con = _duckdb.connect()
    try:
        result = con.execute(sql).df()
    finally:
        con.close()

    if result.empty:
        return result

    # ── Hourly → Daily conversion with correct KPI formulas (4G only) ──
    if convert_to_daily and tech == '4g' and period == 'hourly':

        group_cols = [
            c for c in [
                'op_day', 'MOEntity',
                '(4G Cell FDD)Operator', '(4G eNodeB FDD)MSC',
                '(4G Cell FDD)System', '(4G Cell FDD)TxRxMode',
                '(4G Cell FDD)Vendor', '(4G Cell FDD)BAND',
            ] if c in result.columns
        ]
        agg = {}

        # Rule 1: direct SUM cols (traffic/user accumulators)
        for c in _KPI_SUM_COLS_4G:
            if c in result.columns:
                agg[c] = 'sum'

        # Rule 2: sum Num and Den separately for simple ratios
        for num_c, den_c in _KPI_SIMPLE_RATIO_4G:
            for c in (num_c, den_c):
                if c in result.columns:
                    agg[c] = 'sum'

        # Rule 2b: catch any remaining _Num/_Den/_Denom cols not in the list
        for c in result.columns:
            if c not in agg and (
                c.endswith('_Num')      or c.endswith('_Den')    or
                c.endswith('_Num_V2')   or c.endswith('_Den_V2') or
                c.endswith('_Denom')    or '_Num ' in c          or
                '_Den ' in c            or '_Denom(' in c
            ):
                agg[c] = 'sum'

        if agg:
            result = result.groupby(group_cols, as_index=False).agg(agg)

        # Rule 3: SSSR = (A_Num/A_Den) × (B_Num/B_Den) × (C_Num/C_Den) × 100
        _SSSR_PARTS = [
            ('4G_Cell_Session Setup Success Rate_A_Num',
             '4G_Cell_Session Setup Success Rate_A_Den'),
            ('4G_Cell_Session Setup Success Rate_B_Num',
             '4G_Cell_Session Setup Success Rate_B_Den'),
            ('4G_Cell_Session Setup Success Rate_C_Num',
             '4G_Cell_Session Setup Success Rate_C_Den'),
        ]
        if all(n in result.columns and d in result.columns
               for n, d in _SSSR_PARTS):
            sssr = pd.Series(1.0, index=result.index)
            for n_col, d_col in _SSSR_PARTS:
                sssr = sssr * (
                    pd.to_numeric(result[n_col], errors='coerce') /
                    pd.to_numeric(result[d_col], errors='coerce')
                      .replace(0, float('nan'))
                )
            result['SSSR_calc'] = sssr * 100

        # Rule 4: Packet Loss = (DL_Num + UL_Num) / (DL_Den + UL_Den)
        _PL_NUM = ['4G_Cell_DL Packet Loss (PDCP )_Num',
                   '4G_Cell_UL Packet Loss (PDCP )_Num']
        _PL_DEN = ['4G_Cell_DL Packet Loss (PDCP )_Den',
                   '4G_Cell_UL Packet Loss (PDCP )_Den']
        if all(c in result.columns for c in _PL_NUM + _PL_DEN):
            result['Packet_Loss_calc'] = (
                (pd.to_numeric(result[_PL_NUM[0]], errors='coerce') +
                 pd.to_numeric(result[_PL_NUM[1]], errors='coerce'))
                /
                (pd.to_numeric(result[_PL_DEN[0]], errors='coerce') +
                 pd.to_numeric(result[_PL_DEN[1]], errors='coerce'))
                .replace(0, float('nan'))
            )

    return result


def diagnose_library_query(identifiers: list, date_start: str, date_end: str,
                           parquet_base: str, tech: str = '4g',
                           period: str = 'hourly') -> dict:
    """Explain *why* an RNO query returned 0 rows, instead of failing silently.

    Root cause this exists for: RNO Request filters clusters/sites through the
    SiteRef cache (Tab 7), which is built/updated independently from the Data
    Library Parquet import (Tab 3). The two can drift out of sync — e.g. a
    freshly-imported KPI file contains MOEntities for a cluster the SiteRef
    cache hasn't been rebuilt for yet — so a query can resolve identifiers
    successfully and still match zero rows, with no indication of which side
    is the mismatch.

    Checks, in order (returns as soon as a cause is found):
      1. Is there ANY Parquet data at all for this tech/period?
      2. Does the requested date range overlap the dates actually stored?
      3. Do ANY of the resolved identifiers exist anywhere in this tech/period
         library (regardless of date)? If not → SiteRef cache is likely stale
         relative to the imported data (or tech/period selection is wrong).
      4. If identifiers DO exist in the library, but not within the requested
         date range → the file for that identifier just hasn't been imported
         for those dates yet, or dates are outside the operational-day window.

    Returns: {'reason': str, 'detail': str, 'available_date_min': str,
              'available_date_max': str, 'n_ids_found_anywhere': int}
    """
    import glob as _glob
    import duckdb as _duckdb

    if tech == '5g':
        subdir, id_col = os.path.join(parquet_base, '5g_hourly'), 'Cell Name'
    elif period == 'hourly':
        subdir, id_col = os.path.join(parquet_base, '4g_hourly'), 'MOEntity'
    else:
        subdir, id_col = os.path.join(parquet_base, '4g_daily'), 'MOEntity'

    all_files = sorted(_glob.glob(os.path.join(subdir, '*.parquet')))
    if not all_files:
        return {
            'reason': 'no_data_for_tech_period',
            'detail': (f"No Parquet files exist yet for {tech.upper()} / {period}. "
                       f"Check the import went to the right subfolder — 5G always goes "
                       f"to 5g_hourly, 4G HOURLY files go to 4g_hourly, everything else "
                       f"(DAILY/BH/WEEKLY) goes to 4g_daily. If you imported an HOURLY "
                       f"4G file but are querying period='daily' (or vice versa), that "
                       f"is the mismatch."),
            'available_date_min': '', 'available_date_max': '',
            'n_ids_found_anywhere': 0,
        }

    avail_days = sorted(os.path.basename(f).replace('.parquet', '') for f in all_files)
    dmin, dmax = avail_days[0], avail_days[-1]

    if date_end < dmin or date_start > dmax:
        return {
            'reason': 'date_range_no_overlap',
            'detail': (f"Requested range {date_start} → {date_end} does not overlap "
                       f"any imported operational day. Data available: {dmin} → {dmax}. "
                       f"Note: operational day is 06:00–05:59, so a file timestamped "
                       f"e.g. 2026-07-04 02:00 belongs to op_day 2026-07-03, not "
                       f"2026-07-04 — this trips people up right after importing "
                       f"early-morning data."),
            'available_date_min': dmin, 'available_date_max': dmax,
            'n_ids_found_anywhere': 0,
        }

    if not identifiers:
        return {
            'reason': 'no_identifiers', 'detail': 'No identifiers were resolved to query.',
            'available_date_min': dmin, 'available_date_max': dmax,
            'n_ids_found_anywhere': 0,
        }

    id_list   = "', '".join(str(i).replace("'", "''") for i in identifiers)
    file_list = '[' + ', '.join(f"'{f}'" for f in all_files) + ']'
    con = _duckdb.connect()
    try:
        n_found = con.execute(
            f"SELECT COUNT(DISTINCT \"{id_col}\") FROM read_parquet({file_list}) "
            f"WHERE \"{id_col}\" IN ('{id_list}')"
        ).fetchone()[0]
    finally:
        con.close()

    if n_found == 0:
        return {
            'reason': 'identifiers_not_in_library',
            'detail': (f"None of the {len(identifiers):,} resolved identifier(s) exist "
                       f"anywhere in the {tech.upper()}/{period} library (any date). "
                       f"This usually means the SiteRef cache (used to resolve "
                       f"cluster/site → MOEntity) is out of sync with what was actually "
                       f"imported — e.g. the cache was built before this cluster's data "
                       f"existed, or the MOEntity naming differs between the SiteRef "
                       f"source and the raw KPI file. Try pasting an MOEntity/Cell Name "
                       f"directly (bypassing cluster/site resolution) to confirm whether "
                       f"the identifier itself is really absent from the library."),
            'available_date_min': dmin, 'available_date_max': dmax,
            'n_ids_found_anywhere': 0,
        }

    return {
        'reason': 'identifiers_exist_but_not_in_date_range',
        'detail': (f"{n_found:,} of the resolved identifier(s) DO exist in the "
                   f"{tech.upper()}/{period} library, but not within "
                   f"{date_start} → {date_end}. The file(s) covering that "
                   f"MOEntity/Cell Name for those specific operational days may not "
                   f"have been imported yet."),
        'available_date_min': dmin, 'available_date_max': dmax,
        'n_ids_found_anywhere': n_found,
    }



    """Write wide-format RNO Excel with formatting.

    meta: optional dict written to an "Info" sheet (label → value) so the export
          is self-documenting (filters used, date range, row count, etc.).
    """
    wb  = xlsxwriter.Workbook(out_path)
    wb.set_properties({'created': GOLDEN_EPOCH})
    ws  = wb.add_worksheet('Data')
    fnt = {'font_name': 'Segoe UI', 'font_size': 10}
    hdr_fmt = wb.add_format({**fnt, 'bold': True, 'bg_color': '#1a3f52',
                              'font_color': '#60cdff', 'border': 1})
    num_fmt = wb.add_format({**fnt, 'num_format': '#,##0.00'})
    int_fmt = wb.add_format({**fnt, 'num_format': '0'})
    std_fmt = wb.add_format(fnt)
    dt_fmt  = wb.add_format({**fnt, 'num_format': 'yyyy-mm-dd'})

    cols = list(df.columns)
    kpi_set = set(kpi_aliases)

    for ci, col in enumerate(cols):
        ws.write(0, ci, col, hdr_fmt)

    # Use positional row counter (ri) — never the DataFrame index label, which
    # may be non-sequential after filtering/groupby and would leave gaps/overwrites.
    for ri, (_, row) in enumerate(df.iterrows()):
        for ci, col in enumerate(cols):
            val = row[col]
            if val is None or (isinstance(val, float) and math.isnan(val)):
                ws.write_blank(ri+1, ci, None, std_fmt)
            elif col in kpi_set:
                ws.write(ri+1, ci, val, num_fmt)
            elif col in ('Hour',):
                ws.write(ri+1, ci, val, int_fmt)
            else:
                ws.write(ri+1, ci, str(val) if val is not None else '', std_fmt)

    # Freeze header, autofilter
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, 0, len(cols)-1)
    # Set column widths
    for ci, col in enumerate(cols):
        if col in kpi_set:
            ws.set_column(ci, ci, 16)
        elif col in ('moentity', 'site_id', 'MOEntity', 'Cell Name'):
            ws.set_column(ci, ci, 22)
        elif col in ('calendar_date', 'report_date', 'Date', 'Cluster'):
            ws.set_column(ci, ci, 24 if col == 'Cluster' else 14)
        else:
            ws.set_column(ci, ci, 12)

    # ── Optional self-documenting Info sheet ──
    if meta:
        info = wb.add_worksheet('Info')
        lbl_fmt = wb.add_format({**fnt, 'bold': True, 'font_color': '#60cdff'})
        info.set_column(0, 0, 26)
        info.set_column(1, 1, 80)
        info.write(0, 0, 'RNO Request — Export Metadata', lbl_fmt)
        r = 2
        for k, v in meta.items():
            info.write(r, 0, str(k), lbl_fmt)
            info.write(r, 1, str(v), std_fmt)
            r += 1

    wb.close()


# ══════════════════════════════════════════════════════════════════════════════
#  TQL GENERATOR ENGINE
# ══════════════════════════════════════════════════════════════════════════════

# Patterns that identify a MOEntity as 4G
_4G_PATTERNS = re.compile(
    r'(^[A-Z]{2}4G\d|4G|_4G|LTE|FDD|TDD)', re.IGNORECASE
)
# Patterns that look like 2G (BTS, GSM, etc.)
_2G_PATTERNS = re.compile(
    r'(^[A-Z]{2}2G\d|2G|_2G|GSM|BTS)', re.IGNORECASE
)
_SF_CELL_PREFIX = re.compile(
    r'^[ZNH][A-Z]{2,6}[\d_]',
    re.IGNORECASE
)


def _is_4g_cell(moentity: str) -> bool:
    """Heuristic: does this MOEntity belong to a 4G cell?"""
    # Common Huawei 4G cell naming: JK4G18_..., SR4G21_..., BT4G09_...
    if re.match(r'^[A-Z]{2}4G\d', moentity, re.IGNORECASE):
        return True
    if _SF_CELL_PREFIX.match(moentity):
        return True
    return bool(_4G_PATTERNS.search(moentity))


def _is_2g_cell(moentity: str) -> bool:
    """Heuristic: does this MOEntity belong to a 2G cell?"""
    if re.match(r'^[A-Z]{2}2G\d', moentity, re.IGNORECASE):
        return True
    return bool(_2G_PATTERNS.search(moentity))


def extract_base_entity(cell_name: str):
    """
    Extract the normalized 4G XL base entity ID from a full cell name.

    Supports pure-numeric and alphanumeric eNodeB IDs:
        JK4G18_4412956E_4        →  4412956E
        JK4G21_4412956E21_7      →  4412956E
        JK4G85_4412956E85_131    →  4412956E
        JK4G23_4412956E23_111_MM →  4412956E
        SR4G18_441PL040E_4       →  441PL040E
        BT4G09_441A291E_1        →  441A291E
        JK4G05_443PX417E_7       →  443PX417E

    Strategy:
    1. Split on '_'; check each segment for pattern: starts with digits,
       contains at least one letter, ends with 'E', length >= 6.
       Strip trailing digit-only suffix that represents band/sector.
    2. Fallback: search for the pattern anywhere in the full name.

    Returns (base_entity_str, warning_str | None).
    """
    parts = cell_name.split('_')

    for part in parts:
        # Pure numeric base: digits + E + optional digit suffix
        # e.g. "4412956E", "4412956E21"
        m = re.match(r'^(\d+E)(\d*)$', part, re.IGNORECASE)
        if m:
            base = m.group(1).upper()
            return base, None

        # Alphanumeric base: starts with digits, has mixed alnum chars, ends in E
        # e.g. "441PL040E", "441A291E", "443PX417E", "441PL040E4" (with band suffix)
        # Pattern: 3+ leading digits, some alphanumeric chars, ends with E,
        # optionally followed by trailing digit-only band suffix
        m2 = re.match(r'^(\d{3}[A-Z0-9]*?[A-Z][A-Z0-9]*E)\d*$', part, re.IGNORECASE)
        if m2:
            base = m2.group(1).upper()
            if len(base) >= 6:
                return base, None

    # Fallback 1: pure numeric anywhere in name
    m3 = re.search(r'(\d{5,}E)\d*', cell_name, re.IGNORECASE)
    if m3:
        base = m3.group(1).upper()
        return base, None

    # Fallback 2: alphanumeric pattern anywhere
    m4 = re.search(r'(\d{3}[A-Z0-9]*?[A-Z][A-Z0-9]*E)\d*', cell_name, re.IGNORECASE)
    if m4:
        base = m4.group(1).upper()
        if len(base) >= 6:
            return base, None

    return None, f"Could not extract base entity from: {cell_name}"


def generate_tql(sites: list, cache_path: str):
    """
    Core TQL generation logic.

    Returns a dict:
    {
        'tql_2g'           : str,
        'tql_4g_xl'        : str,
        'tql_4g_sf'        : str,
        'sites_requested'  : int,
        'sites_matched'    : list[str],
        'sites_unmatched'  : list[str],
        'cells_4g_found'   : int,
        'xl_base_ids'      : int,
        'sf_cells'         : int,
        '2g_filters'       : int,
        'warnings'         : list[str],
    }
    """
    warnings_out = []

    # ── Load cache ──────────────────────────────────────────────────────────
    if not cache_path or not os.path.isfile(cache_path):
        return {
            'tql_2g': '', 'tql_4g_xl': '', 'tql_4g_sf': '',
            'sites_requested': len(sites), 'sites_matched': [], 'sites_unmatched': sites,
            'cells_4g_found': 0, 'xl_base_ids': 0, 'sf_cells': 0, '2g_filters': 0,
            'warnings': ['No siteref cache found. Please configure the cache first.'],
        }

    try:
        lookup, mo_to_cluster, clusters, meta = load_cache(cache_path)
    except Exception as e:
        return {
            'tql_2g': '', 'tql_4g_xl': '', 'tql_4g_sf': '',
            'sites_requested': len(sites), 'sites_matched': [], 'sites_unmatched': sites,
            'cells_4g_found': 0, 'xl_base_ids': 0, 'sf_cells': 0, '2g_filters': 0,
            'warnings': [f'Failed to load siteref cache: {e}'],
        }

    # ── Build reverse index: tower → [moentity, ...] ─────────────────────
    tower_to_cells: dict[str, list] = {}
    for mo, info in lookup.items():
        tower = str(info.get('tower', '') or '').strip()
        if tower:
            tower_to_cells.setdefault(tower, []).append(mo)

    # ── Match requested sites ─────────────────────────────────────────────
    sites_matched   = []
    sites_unmatched = []
    for s in sites:
        s = s.strip()
        if not s:
            continue
        if s in tower_to_cells:
            sites_matched.append(s)
        else:
            sites_unmatched.append(s)
            warnings_out.append(f"Site not found in siteref: {s}")

    if not sites_matched and sites:
        return {
            'tql_2g': '', 'tql_4g_xl': '', 'tql_4g_sf': '',
            'sites_requested': len(sites), 'sites_matched': [], 'sites_unmatched': sites_unmatched,
            'cells_4g_found': 0, 'xl_base_ids': 0, 'sf_cells': 0, '2g_filters': 0,
            'warnings': warnings_out or ['No sites matched in siteref.'],
        }

    # ── Classify cells per matched site ──────────────────────────────────
    cells_4g_all  = []   # full MOEntity names for 4G
    xl_base_set   = []   # deduplicated base entity IDs (ordered insertion)
    xl_base_seen  = set()

    for site in sites_matched:
        cells = tower_to_cells.get(site, [])
        site_4g = [c for c in cells if _is_4g_cell(c)]
        if not site_4g:
            warnings_out.append(f"No 4G cells found in siteref for site: {site}")

        for cell in site_4g:
            cells_4g_all.append(cell)
            base, warn = extract_base_entity(cell)
            if base:
                if base not in xl_base_seen:
                    xl_base_seen.add(base)
                    xl_base_set.append(base)
            elif warn:
                warnings_out.append(warn)

    # ── Build 2G TQL ────────────────────────────────────────────────────
    # Format: "[MSC]MO Entity Name" in ('SITE1','SITE2')
    site_literals = ','.join(f"'{s}'" for s in sites_matched)
    tql_2g = f'"[MSC]MO Entity Name" in ({site_literals})'

    # ── Build 4G XL TQL ─────────────────────────────────────────────────
    if xl_base_set:
        xl_parts = [f'"[4G Cell FDD]MO Entity ID" contains \'{b}\'' for b in xl_base_set]
        tql_4g_xl = ' or\n'.join(xl_parts)
    else:
        tql_4g_xl = ''
        warnings_out.append("No 4G XL base entity IDs could be generated.")

    # ── Build 4G SF TQL ─────────────────────────────────────────────────
    if cells_4g_all:
        sf_parts = [f'"[4G Cell FDD_SF]MO Entity Name" contains \'{c}\'' for c in cells_4g_all]
        tql_4g_sf = ' or\n'.join(sf_parts)
        if len(cells_4g_all) > 200:
            warnings_out.append(
                f"4G SF TQL is long ({len(cells_4g_all)} cells) because it uses full cell names. "
                "This is expected."
            )
    else:
        tql_4g_sf = ''
        warnings_out.append("No 4G SF cells found for given sites.")

    return {
        'tql_2g'          : tql_2g,
        'tql_4g_xl'       : tql_4g_xl,
        'tql_4g_sf'       : tql_4g_sf,
        'sites_requested' : len(sites),
        'sites_matched'   : sites_matched,
        'sites_unmatched' : sites_unmatched,
        'cells_4g_found'  : len(cells_4g_all),
        'xl_base_ids'     : len(xl_base_set),
        'sf_cells'        : len(cells_4g_all),
        '2g_filters'      : len(sites_matched),
        'warnings'        : warnings_out,
    }


def export_tql_txt(result: dict, sites: list, out_path: str):
    """Write all TQL outputs to a formatted TXT file."""
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    lines = [
        f"Generated At: {now}",
        f"Requested Sites:",
    ]
    for s in sites:
        lines.append(f"  - {s}")
    lines += [
        "",
        "=" * 60,
        "2G TQL",
        "=" * 60,
        result.get('tql_2g', '(none)'),
        "",
        "=" * 60,
        "4G XL TQL",
        "=" * 60,
        result.get('tql_4g_xl', '(none)'),
        "",
        "=" * 60,
        "4G SF TQL",
        "=" * 60,
        result.get('tql_4g_sf', '(none)'),
        "",
        "=" * 60,
        "Summary",
        "=" * 60,
        f"Sites requested         : {result.get('sites_requested', 0)}",
        f"Sites matched           : {len(result.get('sites_matched', []))}",
        f"Sites unmatched         : {len(result.get('sites_unmatched', []))}",
        f"4G cells found          : {result.get('cells_4g_found', 0)}",
        f"4G XL base IDs generated: {result.get('xl_base_ids', 0)}",
        f"4G SF cells generated   : {result.get('sf_cells', 0)}",
        f"2G site filters         : {result.get('2g_filters', 0)}",
        "",
    ]
    unmatched = result.get('sites_unmatched', [])
    if unmatched:
        lines.append("Unmatched Sites:")
        for s in unmatched:
            lines.append(f"  - {s}")
        lines.append("")
    warnings = result.get('warnings', [])
    if warnings:
        lines.append("Warnings:")
        for w in warnings:
            lines.append(f"  - {w}")
        lines.append("")

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))


# ══════════════════════════════════════════════════════════════════════════════
#  DESIGN SYSTEM  — v19  "Clean Dark" palette
#  Inspired by VS Code / Linear / Windows 11 dark mode
# ══════════════════════════════════════════════════════════════════════════════

C = {
    # Backgrounds  — 3-level depth
    'bg'      : '#181818',   # page background (deepest)
    'bg2'     : '#1f1f1f',   # subtle panel lift
    'bg3'     : '#141414',   # log / code surface
    'card'    : '#242424',   # card / section background
    'card2'   : '#2a2a2a',   # card header / row hover

    # Borders
    'border'  : '#333333',
    'border2' : '#444444',

    # Foreground
    'fg'      : '#f0f0f0',   # primary text
    'fg2'     : '#c0c0c0',   # secondary text
    'fg3'     : '#6b6b6b',   # muted / placeholder

    # Accent — Electric Blue (matches Huawei OSS feel)
    'acc'     : '#4fc3f7',
    'acc_bg'  : '#0d2a38',
    'acc2'    : '#29b6f6',

    # Status
    'grn'     : '#66bb6a',
    'grn_bg'  : '#1a2e1b',
    'yel'     : '#ffca28',
    'yel_bg'  : '#2e2700',
    'red'     : '#ef5350',
    'red_bg'  : '#2e1515',
    'orn'     : '#ffa726',   # orange — warnings

    # Whites
    'wht'     : '#ffffff',

    # Button surfaces
    'btn'     : '#2e2e2e',
    'btn_hov' : '#3a3a3a',
    'btn_acc' : '#0277bd',   # primary action — deep blue
    'btn_ah'  : '#0288d1',
    'btn_dan' : '#5d1a1a',
    'btn_dah' : '#7b2222',

    # Chrome
    'titlebar': '#111111',
    'sidebar' : '#1a1a1a',
    'tab_sel' : '#0d2a38',
}

# Typography — clear hierarchy
FONT_UI    = ('Segoe UI', 10)
FONT_UIS   = ('Segoe UI', 9)
FONT_UIB   = ('Segoe UI', 10, 'bold')
FONT_TITLE = ('Segoe UI', 14, 'bold')
FONT_H2    = ('Segoe UI', 12, 'bold')
FONT_H3    = ('Segoe UI', 10, 'bold')
FONT_MONO  = ('Cascadia Code', 9) if sys.platform == 'win32' else ('Consolas', 9)
FONT_TINY  = ('Segoe UI', 8)
FONT_CAP   = ('Segoe UI', 9)
FONT_BADGE = ('Segoe UI', 8, 'bold')

# ══════════════════════════════════════════════════════════════════════════════
#  PRS 5G ENGINE  (ported from REFERENCE/script for prs (5g)/generate_input_prs.py)
#
#  Same context as the TQL generator: turn a site/gNodeB/cluster selection into an
#  OSS import file — but the PRS output is the "Input PRS 5G" format
#  (NE Type=5GBTS, Object Type=NR Cell; columns gNodeB Name(*) + NR Cell ID(*)),
#  not a TQL filter string. Functions are prefixed `prs_` to keep the monolith
#  namespace clean. Logic is a faithful port of the mature standalone tool.
# ══════════════════════════════════════════════════════════════════════════════

PRS_COL_GNB_NAME   = "gNodeB Name(*)"
PRS_COL_NR_CELL_ID = "NR Cell ID(*)"
PRS_COL_OG_NAME    = "Name(*)"
PRS_SITEREF_COL_SITE_CODE    = 1    # "New XL ID"
PRS_SITEREF_COL_CLUSTER_NAME = 14   # "Cluster Name"
PRS_SITE_CODE_RE = re.compile(r"#([^#]+)#")
PRS_GNBCSV_STRIP_PREFIXES = ["All_Cluster_5G_", "All_City_5G_", "Batch_3_HTI_"]


def prs_extract_site_code(gnb_name):
    m = PRS_SITE_CODE_RE.search(gnb_name)
    return m.group(1) if m else None


def prs_strip_og_prefix(name):
    """Strip known Object Group prefixes for fuzzy matching (case-insensitive)."""
    nl = name.lower()
    for pfx in PRS_GNBCSV_STRIP_PREFIXES:
        pl = pfx.lower()
        if nl.startswith(pl):
            return name[len(pl):]
    return name


def prs_normalize(s):
    return str(s).strip().lower()


def prs_load_master_nrcell(path, log_fn=None):
    """Read 5GBTS@NR Cell.csv (rows 1-2 metadata, row 3 header, row 4+ data).

    FIX (silent-hang bug): this file can be 200-300+ MB (confirmed via real
    profiling — 5GBTS@NR Cell.csv was 285.4 MB in one real folder). Reading
    it via `list(csv.reader(f))` plus a full-file loop can legitimately take
    several minutes, and previously did so with ZERO log output during that
    time — the caller only logs once *before* this call and once *after* it
    returns, so a long real read looked indistinguishable from a hang. Now
    reports file size upfront and progress every 200,000 rows so "still
    running" is visible, not silent.
    """
    def log(msg, kind='info'):
        if log_fn:
            log_fn(msg, kind)

    size_mb = os.path.getsize(path) / (1024 * 1024)
    log(f"    Membaca file ({size_mb:,.0f} MB)"
        + (" — file besar, bisa makan waktu beberapa menit..." if size_mb > 50 else "..."))

    import csv as _csv
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(_csv.reader(f))
    log(f"    File terbaca ({len(rows):,} baris) — memproses...")

    if len(rows) < 4:
        raise ValueError(f"Master NR Cell '{path}' tidak valid.")
    header = rows[2]
    ncols  = len(header)
    try:
        gnb_idx  = header.index(PRS_COL_GNB_NAME)
        cell_idx = header.index(PRS_COL_NR_CELL_ID)
    except ValueError as exc:
        raise ValueError(f"Kolom wajib tidak ada di master NR Cell: {exc}") from exc
    records = []
    n_data_rows = len(rows) - 3
    for i, r in enumerate(rows[3:]):
        if log_fn and n_data_rows > 200_000 and i and i % 200_000 == 0:
            log(f"    ...{i:,} / {n_data_rows:,} baris diproses")
        if len(r) < ncols or not r[gnb_idx].strip():
            continue
        if r[gnb_idx] == PRS_COL_GNB_NAME:      # duplicate header block
            continue
        cell_raw = r[cell_idx].strip()
        if not cell_raw.isdigit():
            continue
        gnb_name = r[gnb_idx].strip()
        records.append({"gnb_name": gnb_name, "cell_id": int(cell_raw),
                        "site_code": prs_extract_site_code(gnb_name)})
    return records


def prs_load_master_from_excel(path, log_fn=None):
    """Read RAN 5G Excel (sheet 'RAN 5G'): 'NR NE Name' + 'NR Cell ID'.
    Filters out 4G/LTE gNodeB and non-standard NR Cell IDs; dedups."""
    def log(msg, kind='info'):
        if log_fn:
            log_fn(msg, kind)

    size_mb = os.path.getsize(path) / (1024 * 1024)
    log(f"    Membaca file ({size_mb:,.0f} MB)"
        + (" — file besar, bisa makan waktu beberapa menit..." if size_mb > 50 else "..."))

    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    SHEET_NAME = "RAN 5G"
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"Sheet '{SHEET_NAME}' tidak ditemukan pada '{path}'.\n"
                         f"Sheet tersedia: {wb.sheetnames}")
    ws   = wb[SHEET_NAME]
    rows = list(ws.iter_rows(values_only=True))
    log(f"    File terbaca ({len(rows):,} baris) — memproses...")
    if len(rows) < 2:
        raise ValueError(f"File Excel '{path}' tidak memiliki data yang cukup.")
    header = rows[0]
    col    = {str(h): i for i, h in enumerate(header) if h is not None}
    GNB_COL, CELL_COL = "NR NE Name", "NR Cell ID"
    if GNB_COL not in col:
        raise ValueError(f"Kolom '{GNB_COL}' tidak ditemukan di sheet '{SHEET_NAME}'.")
    if CELL_COL not in col:
        raise ValueError(f"Kolom '{CELL_COL}' tidak ditemukan di sheet '{SHEET_NAME}'.")
    gnb_idx, cell_idx = col[GNB_COL], col[CELL_COL]
    VALID_CELL_IDS = set(range(500, 700))
    IS_5G_RE = re.compile(r"N23|_5G_|5G_")
    IS_4G_RE = re.compile(r"_LTE_|ELTE_")
    seen, records = set(), []
    for r in rows[1:]:
        gnb, cid = r[gnb_idx], r[cell_idx]
        if not gnb or cid is None:
            continue
        gnb_str = str(gnb).strip()
        if IS_4G_RE.search(gnb_str) and not IS_5G_RE.search(gnb_str):
            continue
        try:
            cell_int = int(cid)
        except (ValueError, TypeError):
            continue
        if cell_int not in VALID_CELL_IDS:
            continue
        pair = (gnb_str, cell_int)
        if pair in seen:
            continue
        seen.add(pair)
        records.append({"gnb_name": gnb_str, "cell_id": cell_int,
                        "site_code": prs_extract_site_code(gnb_str)})
    return records


def prs_load_master(path, log_fn=None):
    """Auto-detect master format by extension (.xlsx/.xls → Excel, else CSV)."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls"):
        return prs_load_master_from_excel(path, log_fn=log_fn)
    return prs_load_master_nrcell(path, log_fn=log_fn)


def prs_load_gnb_csv(path, log_fn=None):
    """Read 5GBTS@gNodeB.csv → (full_map, full_display, strip_map, strip_display)."""
    def log(msg, kind='info'):
        if log_fn:
            log_fn(msg, kind)

    size_mb = os.path.getsize(path) / (1024 * 1024)
    log(f"    Membaca file ({size_mb:,.0f} MB)"
        + (" — file besar, bisa makan waktu beberapa menit..." if size_mb > 50 else "..."))

    import csv as _csv
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(_csv.reader(f))
    log(f"    File terbaca ({len(rows):,} baris) — memproses...")

    if len(rows) < 4:
        raise ValueError(f"gNodeB CSV '{path}' tidak valid.")
    header = rows[2]
    try:
        og_idx  = header.index(PRS_COL_OG_NAME)
        gnb_idx = header.index(PRS_COL_GNB_NAME)
    except ValueError as exc:
        raise ValueError(f"Kolom wajib tidak ada di gNodeB CSV: {exc}") from exc
    full_map, full_display, strip_map, strip_display = {}, {}, {}, {}
    for r in rows[3:]:
        if len(r) < len(header) or not r[og_idx].strip():
            continue
        og_name  = r[og_idx].strip()
        gnb_name = r[gnb_idx].strip()
        if not gnb_name:
            continue
        nk = prs_normalize(og_name)
        full_map.setdefault(nk, []).append(gnb_name)
        full_display[nk] = og_name
        sk = prs_normalize(prs_strip_og_prefix(og_name))
        strip_map.setdefault(sk, []).append(gnb_name)
        strip_display[sk] = og_name
    return full_map, full_display, strip_map, strip_display


def prs_load_siteref(path, log_fn=None):
    """Read Rinjani 'RINJANI Sitelist DB' → (cluster_map, cluster_display)."""
    def log(msg, kind='info'):
        if log_fn:
            log_fn(msg, kind)

    size_mb = os.path.getsize(path) / (1024 * 1024)
    log(f"    Membaca file ({size_mb:,.0f} MB)...")

    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if "RINJANI Sitelist DB" not in wb.sheetnames:
        raise ValueError("Sheet 'RINJANI Sitelist DB' tidak ditemukan pada file siteref.")
    ws   = wb["RINJANI Sitelist DB"]
    rows = list(ws.iter_rows(values_only=True))
    log(f"    File terbaca ({len(rows):,} baris) — memproses...")
    cluster_map, cluster_display = {}, {}
    SITE_CODE_VALID_RE = re.compile(r'^[A-Z]{2,4}-[A-Z]{2}-[A-Z]{2,4}-\d{4}$')
    for r in rows[5:]:
        if r[0] is None:
            continue
        site_code    = r[PRS_SITEREF_COL_SITE_CODE]
        cluster_name = r[PRS_SITEREF_COL_CLUSTER_NAME]
        if not site_code or not cluster_name:
            continue
        sc_str = str(site_code).strip()
        if not SITE_CODE_VALID_RE.match(sc_str):
            continue
        nk = prs_normalize(str(cluster_name))
        cluster_map.setdefault(nk, []).append(sc_str)
        cluster_display[nk] = str(cluster_name).strip()
    return cluster_map, cluster_display


def prs_parse_input_list(raw_text):
    """Parse one item per line, ignoring blanks and '#' comments, deduped."""
    items, seen = [], set()
    for line in raw_text.splitlines():
        line = line.strip()
        if line and not line.startswith("#"):
            nk = line.lower()
            if nk not in seen:
                seen.add(nk)
                items.append(line)
    return items


def prs_resolve_cluster_via_gnb_csv(cluster_name, full_map, full_display,
                                    strip_map, strip_display):
    nk = prs_normalize(cluster_name)
    if nk in full_map:
        return full_display[nk], list(set(full_map[nk]))
    sk = prs_normalize(prs_strip_og_prefix(cluster_name))
    if sk in strip_map:
        return strip_display[sk], list(set(strip_map[sk]))
    if nk in strip_map:
        return strip_display[nk], list(set(strip_map[nk]))
    return None, []


def prs_resolve_cluster_via_siteref(cluster_name, cluster_map, cluster_display):
    nk = prs_normalize(cluster_name)
    if nk in cluster_map:
        return cluster_display[nk], cluster_map[nk]
    return None, []


def prs_match_records(records, site_codes, gnb_names):
    """Match master records against site_codes and gnb_names.
    Return (sorted_matched_rows, report_dict)."""
    sc_set  = {prs_normalize(s) for s in site_codes}
    gnb_set = {prs_normalize(g) for g in gnb_names}
    matched_set, found_sc, found_gnb, gnb_per_sc = set(), set(), set(), {}
    for rec in records:
        gnb_n  = rec["gnb_name"]
        gnb_nl = prs_normalize(gnb_n)
        sc     = rec["site_code"] or ""
        scl    = prs_normalize(sc)
        by_sc  = scl in sc_set
        by_gnb = gnb_nl in gnb_set
        if by_sc or by_gnb:
            matched_set.add((gnb_n, rec["cell_id"]))
        if by_sc:
            found_sc.add(scl)
            gnb_per_sc.setdefault(sc, set()).add(gnb_n)
        if by_gnb:
            found_gnb.add(gnb_nl)
    matched_rows = sorted(matched_set, key=lambda x: (x[0], x[1]))
    return matched_rows, {
        "total_input_site_codes": len(site_codes),
        "total_input_gnb_names":  len(gnb_names),
        "not_found_site_codes": [s for s in site_codes if prs_normalize(s) not in found_sc],
        "not_found_gnb_names":  [g for g in gnb_names if prs_normalize(g) not in found_gnb],
        "gnb_per_site_code":    {k: sorted(v) for k, v in gnb_per_sc.items()},
        "total_matched_rows":   len(matched_rows),
        "total_unique_gnb":     len({g for g, _ in matched_rows}),
    }


def prs_write_input_prs_xlsx(matched_rows, output_path, sheet_name="Input PRS 5G"):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws["A1"] = "NE Type Name";     ws["B1"] = "5GBTS"
    ws["A2"] = "Object Type Name"; ws["B2"] = "NR Cell"
    ws["A3"] = PRS_COL_GNB_NAME;   ws["B3"] = PRS_COL_NR_CELL_ID
    for i, (gnb_name, cell_id) in enumerate(matched_rows, start=4):
        ws.cell(row=i, column=1, value=gnb_name)
        ws.cell(row=i, column=2, value=cell_id)
    ws.column_dimensions["A"].width = 72
    ws.column_dimensions["B"].width = 16
    wb.save(output_path)


def prs_write_combined_xlsx(cluster_results, output_path):
    """Combine all clusters' matched rows (deduped, sorted) into one file."""
    combined_set = set()
    for res in cluster_results:
        for pair in res["matched_rows"]:
            combined_set.add(pair)
    combined_rows = sorted(combined_set, key=lambda x: (x[0], x[1]))
    prs_write_input_prs_xlsx(combined_rows, output_path)


def prs_write_rootcause_txt(report, site_codes, gnb_names, master_path,
                            output_xlsx, txt_path, cluster_name=None,
                            cluster_source=None, cluster_gnbs=None,
                            cluster_sites=None, siteref_path=None,
                            gnb_csv_path=None):
    L, sep, dash = [], "=" * 78, "-" * 78
    L += [sep, "ROOTCAUSE / DOKUMENTASI GENERATE INPUT SCRIPT PRS 5G"]
    if cluster_name:
        L.append(f"CLUSTER : {cluster_name}")
        L.append(f"SOURCE  : {cluster_source or '-'}")
    L += [sep, ""]
    L += ["1. SUMBER DATA RUN INI", dash, f"Master NR Cell : {master_path}"]
    if gnb_csv_path:
        L.append(f"gNodeB CSV     : {gnb_csv_path}")
    if siteref_path:
        L.append(f"Siteref        : {siteref_path}")
    L.append("")
    if cluster_name:
        L += ["2. DETAIL CLUSTER", dash, f"Cluster Name  : {cluster_name}",
              f"Resolved via  : {cluster_source}"]
        if cluster_gnbs:
            L.append(f"gNodeB ({len(cluster_gnbs)}):")
            L += [f"  - {g}" for g in sorted(cluster_gnbs)]
        if cluster_sites:
            L.append(f"Site Code ({len(cluster_sites)}):")
            L += [f"  - {s}" for s in sorted(set(cluster_sites))]
        L.append("")
    L += ["3. HASIL MATCHING", dash,
          f"Total pasangan (gNodeB, NR Cell ID) : {report['total_matched_rows']}",
          f"Total gNodeB unik                   : {report['total_unique_gnb']}", ""]
    L += ["4. INPUT TIDAK DITEMUKAN", dash]
    if report["not_found_site_codes"]:
        L.append(f"Site Code tidak ditemukan ({len(report['not_found_site_codes'])}):")
        L += [f"  - {s}" for s in report["not_found_site_codes"]]
    else:
        L.append("Semua site code ditemukan.")
    if report["not_found_gnb_names"]:
        L.append(f"gNodeB Name tidak ditemukan ({len(report['not_found_gnb_names'])}):")
        L += [f"  - {g}" for g in report["not_found_gnb_names"]]
    else:
        L.append("Semua gNodeB Name ditemukan.")
    L += ["", sep]
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


# ══════════════════════════════════════════════════════════════════════════════
#  CUSTOM WIDGETS  — v19
# ══════════════════════════════════════════════════════════════════════════════

class Win11Button(tk.Button):
    """Styled flat button — primary, danger, or default."""
    def __init__(self, parent, accent=False, danger=False, **kwargs):
        if accent:
            bg, ab = C['btn_acc'], C['btn_ah']
        elif danger:
            bg, ab = C['btn_dan'], C['btn_dah']
        else:
            bg, ab = C['btn'], C['btn_hov']
        defaults = dict(
            bg=bg, fg=C['wht'],
            activebackground=ab, activeforeground=C['wht'],
            relief='flat', bd=0, cursor='hand2',
            padx=14, pady=6, font=FONT_UI,
        )
        defaults.update(kwargs)
        super().__init__(parent, **defaults)
        self._bg, self._ab = bg, ab
        self.bind('<Enter>', self._on_enter)
        self.bind('<Leave>', self._on_leave)

    def _on_enter(self, _):
        if str(self['state']) != 'disabled':
            self.config(bg=self._ab)

    def _on_leave(self, _):
        self.config(bg=self._bg)


class Win11Entry(tk.Entry):
    """Single-line styled text entry."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card2'], fg=C['fg'],
            insertbackground=C['acc'],
            relief='flat', bd=0,
            highlightthickness=1,
            highlightbackground=C['border'],
            highlightcolor=C['acc'],
            font=FONT_UI,
            **kwargs,
        )


class Win11Text(tk.Text):
    """Multi-line styled text area."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card2'], fg=C['fg'],
            insertbackground=C['acc'],
            relief='flat', bd=0,
            highlightthickness=1,
            highlightbackground=C['border'],
            highlightcolor=C['acc'],
            font=FONT_UI,
            selectbackground=C['acc_bg'],
            selectforeground=C['fg'],
            **kwargs,
        )


class SectionCard(tk.Frame):
    """Raised card with 1-px border."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card'],
            highlightthickness=1,
            highlightbackground=C['border'],
            **kwargs,
        )


class Divider(tk.Frame):
    """Thin horizontal rule."""
    def __init__(self, parent, color=None, **kwargs):
        super().__init__(parent, bg=color or C['border'], height=1, **kwargs)


class StatusPill(tk.Label):
    """Coloured pill badge — e.g. OK / WARN / ERR."""
    _STYLES = {
        'ok'  : (C['grn_bg'], C['grn']),
        'warn': (C['yel_bg'], C['yel']),
        'err' : (C['red_bg'], C['red']),
        'info': (C['acc_bg'], C['acc']),
    }
    def __init__(self, parent, kind='info', **kwargs):
        bg, fg = self._STYLES.get(kind, (C['card2'], C['fg3']))
        super().__init__(
            parent,
            bg=bg, fg=fg,
            font=FONT_BADGE,
            padx=7, pady=2,
            relief='flat',
            **kwargs,
        )


class SectionHeader(tk.Frame):
    """Full-width section header with title and optional sub-label."""
    def __init__(self, parent, title, sub='', **kwargs):
        super().__init__(parent, bg=C['bg'], **kwargs)
        tk.Label(self, text=title, bg=C['bg'], fg=C['fg2'],
                 font=FONT_H3).pack(side='left')
        if sub:
            tk.Label(self, text=sub, bg=C['bg'], fg=C['fg3'],
                     font=FONT_TINY).pack(side='right')


class ScrollableFrame(tk.Frame):
    """Vertically scrollable container with mousewheel support."""
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=C['bg'], **kwargs)
        self.canvas    = tk.Canvas(self, bg=C['bg'], highlightthickness=0, bd=0)
        self.scrollbar = ttk.Scrollbar(self, orient='vertical',
                                       command=self.canvas.yview)
        self.inner     = tk.Frame(self.canvas, bg=C['bg'])
        self._win_id   = self.canvas.create_window(
            (0, 0), window=self.inner, anchor='nw')
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        self.scrollbar.pack(side='right', fill='y')
        self.inner.bind('<Configure>', self._on_frame_configure)
        self.canvas.bind('<Configure>', self._on_canvas_configure)
        self.canvas.bind_all('<MouseWheel>', self._on_mousewheel)

    def _on_frame_configure(self, _):
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def _on_canvas_configure(self, e):
        self.canvas.itemconfig(self._win_id, width=e.width)

    def _on_mousewheel(self, e):
        # Only scroll if this canvas is under cursor
        try:
            self.canvas.yview_scroll(int(-1 * (e.delta / 120)), 'units')
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
#  SITEREF SETUP DIALOG
# ══════════════════════════════════════════════════════════════════════════════

class SiterefSetupDialog(tk.Toplevel):
    def __init__(self, parent, on_done_callback, initial_xlsx='', initial_json=''):
        super().__init__(parent)
        self.title("Setup Siteref Cache")
        self.geometry("620x520")
        self.resizable(False, False)
        self.configure(bg=C['bg'])
        self.grab_set()
        self.transient(parent)

        self._on_done      = on_done_callback
        self._xlsx_var     = tk.StringVar(value=initial_xlsx)
        self._json_var     = tk.StringVar(value=initial_json)
        self._msg_queue    = queue.Queue()

        self._build_ui()
        self.after(80, self._poll_queue)

        self.update_idletasks()
        px = parent.winfo_x() + (parent.winfo_width()  - self.winfo_width())  // 2
        py = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f'+{max(0,px)}+{max(0,py)}')

        if self._json_var.get() and os.path.isfile(self._json_var.get()):
            self._btn_use.config(state='normal')

    def _build_ui(self):
        hdr = tk.Frame(self, bg=C['titlebar'], padx=24, pady=16)
        hdr.pack(fill='x')
        tk.Label(hdr, text="🔧  Setup Siteref Cache",
                 bg=C['titlebar'], fg=C['fg'], font=FONT_H2).pack(anchor='w')
        tk.Label(hdr, text="Upload file Excel Site Reference → dikonversi otomatis ke cache JSON",
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_CAP).pack(anchor='w', pady=(4,0))
        tk.Frame(self, bg=C['acc'], height=2).pack(fill='x')

        body = tk.Frame(self, bg=C['bg'], padx=24, pady=16)
        body.pack(fill='both', expand=True)

        self._step_row(body, "1", "📊  File Excel Site Reference",
                       "Pilih file Complete_Site_Ref_All_Cluster_xxx.xlsx",
                       self._xlsx_var, "Pilih File .xlsx", self._pick_xlsx)
        Divider(body).pack(fill='x', pady=12)
        self._step_row(body, "2", "💾  Lokasi Cache JSON",
                       "File siteref_cache.json akan disimpan di sini",
                       self._json_var, "Pilih Lokasi", self._pick_json)
        Divider(body).pack(fill='x', pady=12)

        log_card = SectionCard(body)
        log_card.pack(fill='x', pady=(0, 12))
        log_hdr = tk.Frame(log_card, bg=C['card2'], padx=12, pady=6)
        log_hdr.pack(fill='x')
        tk.Label(log_hdr, text="Log Konversi", bg=C['card2'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left')
        log_inner = tk.Frame(log_card, bg=C['bg3'])
        log_inner.pack(fill='x', padx=1, pady=(0, 1))
        self._build_log = tk.Text(
            log_inner, bg=C['bg3'], fg=C['fg2'], font=FONT_MONO,
            relief='flat', bd=0, wrap='word', state='disabled', height=6)
        self._build_log.pack(fill='x', padx=10, pady=6)
        self._build_log.tag_config('ok',   foreground=C['grn'])
        self._build_log.tag_config('err',  foreground=C['red'])
        self._build_log.tag_config('warn', foreground=C['yel'])
        self._build_log.tag_config('info', foreground=C['fg2'])

        btn_row = tk.Frame(body, bg=C['bg'])
        btn_row.pack(fill='x')
        Win11Button(btn_row, accent=True, text="⚡  Konversi Excel → Cache",
                    command=self._start_build).pack(side='left')
        self._btn_use = Win11Button(btn_row, text="✓  Gunakan Cache Ini",
                                    command=self._use_existing, state='disabled')
        self._btn_use.pack(side='left', padx=(8,0))
        Win11Button(btn_row, text="Tutup", command=self.destroy).pack(side='right')

    def _step_row(self, parent, num, title, hint, var, btn_text, cmd):
        row = tk.Frame(parent, bg=C['bg']); row.pack(fill='x', pady=4)
        badge = tk.Frame(row, bg=C['btn_acc'], width=28, height=28)
        badge.pack_propagate(False)
        badge.pack(side='left', padx=(0,12), anchor='n', pady=4)
        tk.Label(badge, text=num, bg=C['btn_acc'], fg=C['wht'], font=FONT_UIB).pack(expand=True)
        col = tk.Frame(row, bg=C['bg']); col.pack(side='left', fill='x', expand=True)
        tk.Label(col, text=title, bg=C['bg'], fg=C['fg'], font=FONT_UIB, anchor='w').pack(fill='x')
        tk.Label(col, text=hint,  bg=C['bg'], fg=C['fg3'], font=FONT_UIS, anchor='w').pack(fill='x', pady=(2,4))
        entry_row = tk.Frame(col, bg=C['bg']); entry_row.pack(fill='x')
        Win11Entry(entry_row, textvariable=var).pack(side='left', fill='x', expand=True, ipady=5, padx=(0,8))
        Win11Button(entry_row, text=btn_text, command=cmd).pack(side='right')

    def _pick_xlsx(self):
        p = filedialog.askopenfilename(
            title="Pilih File Site Reference Excel",
            filetypes=[("Excel Worksheet", "*.xlsx *.xlsm"), ("Semua file", "*.*")])
        if p:
            self._xlsx_var.set(p)
            if not self._json_var.get():
                self._json_var.set(os.path.join(os.path.dirname(p), 'siteref_cache.json'))

    def _pick_json(self):
        p = filedialog.asksaveasfilename(
            title="Simpan Cache Sebagai",
            defaultextension='.json',
            filetypes=[("JSON Cache", "*.json")],
            initialfile='siteref_cache.json')
        if p:
            self._json_var.set(p)

    def _start_build(self):
        xlsx = self._xlsx_var.get().strip()
        jout = self._json_var.get().strip()
        if not xlsx or not os.path.isfile(xlsx):
            messagebox.showerror("Error", "Pilih file Excel terlebih dahulu.", parent=self)
            return
        if not jout:
            messagebox.showerror("Error", "Tentukan lokasi penyimpanan cache JSON.", parent=self)
            return
        self._btn_use.config(state='disabled')
        self._log_clear()
        self._log("Memulai konversi...\n", 'info')
        threading.Thread(target=run_build_siteref,
                         args=(xlsx, jout, self._msg_queue), daemon=True).start()

    def _use_existing(self):
        jp = self._json_var.get().strip()
        xp = self._xlsx_var.get().strip()
        if jp and os.path.isfile(jp):
            self._on_done(jp, xp)
            self.destroy()
        else:
            messagebox.showerror("Error",
                "File cache tidak ditemukan.\nLakukan konversi terlebih dahulu.", parent=self)

    def _poll_queue(self):
        try:
            while True:
                msg = self._msg_queue.get_nowait()
                t = msg['type']
                if   t == 'build_log':   self._log(msg['text'], msg.get('kind','info'))
                elif t == 'build_done':  self._on_build_done(msg)
                elif t == 'build_error': self._on_build_error(msg['text'])
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(80, self._poll_queue)

    def _on_build_done(self, msg):
        self._btn_use.config(state='normal')
        messagebox.showinfo("Berhasil! ✓",
            f"Cache berhasil dibuat!\n\nEntries  : {msg['n_entries']:,}\n"
            f"Clusters : {msg['n_clusters']}\n\nDisimpan di:\n{msg['json_path']}", parent=self)

    def _on_build_error(self, text):
        self._log(f"\n✗ ERROR:\n{text}", 'err')
        messagebox.showerror("Konversi Gagal", text[:400], parent=self)

    def _log(self, text, kind='info'):
        self._build_log.config(state='normal')
        self._build_log.insert('end', text+'\n', kind)
        self._build_log.see('end')
        self._build_log.config(state='disabled')

    def _log_clear(self):
        self._build_log.config(state='normal')
        self._build_log.delete('1.0','end')
        self._build_log.config(state='disabled')


# ══════════════════════════════════════════════════════════════════════════════
#  TAB HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _make_log_widget(parent, height=10):
    card = SectionCard(parent)
    lh = tk.Frame(card, bg=C['card2'], padx=14, pady=8)
    lh.pack(fill='x')
    tk.Label(lh, text="📋  Log", bg=C['card2'], fg=C['fg2'], font=FONT_UIS).pack(side='left')
    li = tk.Frame(card, bg=C['bg3'])
    li.pack(fill='both', expand=True, padx=1, pady=(0,1))
    log_w = tk.Text(li, bg=C['bg3'], fg=C['fg2'], font=FONT_MONO,
                    relief='flat', bd=0, wrap='word', state='disabled',
                    selectbackground=C['border'], height=height)
    sc = ttk.Scrollbar(li, orient='vertical', command=log_w.yview)
    log_w.configure(yscrollcommand=sc.set)
    log_w.pack(side='left', fill='both', expand=True, padx=(10,0), pady=6)
    sc.pack(side='right', fill='y', pady=6)
    log_w.tag_config('ok',   foreground=C['grn'])
    log_w.tag_config('err',  foreground=C['red'])
    log_w.tag_config('warn', foreground=C['yel'])
    log_w.tag_config('info', foreground=C['fg2'])
    log_w.tag_config('head', foreground=C['acc'],
                     font=(FONT_MONO[0], FONT_MONO[1], 'bold'))
    return card, log_w


def _log_append(log_w, text, kind='info'):
    log_w.config(state='normal')
    log_w.insert('end', text+'\n', kind)
    log_w.see('end')
    log_w.config(state='disabled')


def _log_clear(log_w):
    log_w.config(state='normal')
    log_w.delete('1.0','end')
    log_w.config(state='disabled')


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN APPLICATION
# ══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cluster Siteref Processor")
        self.geometry("1000x920")
        self.minsize(900, 750)
        self.configure(bg=C['bg'])
        self.resizable(True, True)

        self._settings   = load_settings()
        self._cache_path = tk.StringVar(value=self._settings.get('cache_path',''))
        self._input_dir  = tk.StringVar(value=self._settings.get('input_dir',''))
        self._output_dir = tk.StringVar(value=self._settings.get('output_dir',''))
        self._xlsx_path  = self._settings.get('siteref_xlsx','')
        self._lib_dir    = tk.StringVar(value=self._settings.get('library_dir',''))
        # Migrate legacy date_mode values to new names
        _raw_dm = self._settings.get('date_mode', 'No Split / Keep Full Input Range')
        if _raw_dm == 'Calendar Day':
            _raw_dm = 'No Split / Keep Full Input Range'
        elif _raw_dm == 'Split Day':
            _raw_dm = 'Split by Operational Day 06:00\u201305:59'
        self._date_mode  = tk.StringVar(value=_raw_dm)
        self.no_split_var = tk.BooleanVar(value=False)
        # FIX (siteref temporal-awareness gap): toggle between the legacy
        # snapshot vendor lookup (unchanged default — always was the only
        # option) and historical MOCN-aware vendor resolution (per-row
        # Before/After via resolve_mocn_period()). Defaults to 'snapshot' so
        # existing behavior/output is 100% unchanged unless explicitly opted in.
        self._siteref_mode = tk.StringVar(
            value=self._settings.get('siteref_mode', 'snapshot'))

        self._is_running = False
        self._msg_queue  = queue.Queue()
        self._total_jobs = 0
        self._jobs_done  = 0
        self._t_start    = 0.0
        self._last_rep_data = {}

        for var in (self._cache_path, self._input_dir, self._output_dir,
                    self._lib_dir, self._date_mode, self._siteref_mode):
            var.trace_add('write', self._autosave)

        self._apply_style()
        self._build_ui()
        self.after(100, self._poll_queue)
        self._refresh_cache_status()
        init_db()
        # Show warning if there are failed files from a previous session
        self.after(500, self._check_failed_files_on_startup)

    def _autosave(self, *_):
        save_settings({
            'cache_path'  : self._cache_path.get(),
            'input_dir'   : self._input_dir.get(),
            'output_dir'  : self._output_dir.get(),
            'siteref_xlsx': self._xlsx_path,
            'library_dir' : self._lib_dir.get(),
            'date_mode'   : self._date_mode.get(),
            'siteref_mode': self._siteref_mode.get(),
        })

    def _apply_style(self):
        sty = ttk.Style(self)
        sty.theme_use('default')

        # Progress bars
        for name, color in [
            ('Horizontal.TProgressbar',         C['acc']),
            ('Overall.Horizontal.TProgressbar', C['grn']),
        ]:
            sty.configure(name,
                troughcolor=C['bg3'], background=color,
                darkcolor=color, lightcolor=color,
                borderwidth=0, relief='flat', thickness=5)
        sty.layout('Overall.Horizontal.TProgressbar',
                   sty.layout('Horizontal.TProgressbar'))

        # Notebook (tabs)
        sty.configure('TNotebook',
                      background=C['titlebar'], borderwidth=0, tabmargins=[0, 0, 0, 0])
        sty.configure('TNotebook.Tab',
                      background=C['titlebar'], foreground=C['fg3'],
                      padding=[16, 9], font=FONT_UI, borderwidth=0)
        sty.map('TNotebook.Tab',
                background=[('selected', C['tab_sel'])],
                foreground=[('selected', C['acc'])],
                expand=[('selected', [0, 0, 0, 0])])

        # Treeview
        sty.configure('Treeview',
                      background=C['card'], foreground=C['fg2'],
                      fieldbackground=C['card'], rowheight=24,
                      font=FONT_UIS, borderwidth=0)
        sty.configure('Treeview.Heading',
                      background=C['card2'], foreground=C['fg3'],
                      font=FONT_BADGE, relief='flat', borderwidth=0)
        sty.map('Treeview',
                background=[('selected', C['acc_bg'])],
                foreground=[('selected', C['acc'])])

        # Scrollbar
        sty.configure('TScrollbar',
                      background=C['card2'], troughcolor=C['bg3'],
                      borderwidth=0, arrowcolor=C['fg3'], width=10)

        # Combobox
        sty.configure('TCombobox',
                      fieldbackground=C['card2'], background=C['card2'],
                      foreground=C['fg'], arrowcolor=C['fg3'], borderwidth=0)
        sty.map('TCombobox',
                fieldbackground=[('readonly', C['card2'])],
                foreground=[('readonly', C['fg'])])

    # ── UI BUILD ──────────────────────────────────────────────────────────

    def _build_ui(self):
        # ── App Chrome ───────────────────────────────────────────────────
        self.configure(bg=C['titlebar'])

        # Titlebar
        tb = tk.Frame(self, bg=C['titlebar'], height=56)
        tb.pack(fill='x'); tb.pack_propagate(False)

        # App icon + name
        left_chrome = tk.Frame(tb, bg=C['titlebar'])
        left_chrome.pack(side='left', padx=(16, 0), fill='y')
        tk.Label(left_chrome, text='⚙', bg=C['titlebar'], fg=C['acc'],
                 font=('Segoe UI', 18)).pack(side='left', padx=(0, 10))
        name_col = tk.Frame(left_chrome, bg=C['titlebar'])
        name_col.pack(side='left', fill='y', pady=8)
        tk.Label(name_col, text='Cluster Siteref Processor',
                 bg=C['titlebar'], fg=C['fg'], font=FONT_TITLE, anchor='w').pack(anchor='w')
        tk.Label(name_col,
                 text='Process CSV  ·  TQL Generator  ·  Data Library  ·  RNO Request',
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY, anchor='w').pack(anchor='w')

        # Right: version badge + author
        right_chrome = tk.Frame(tb, bg=C['titlebar'])
        right_chrome.pack(side='right', padx=16, fill='y')
        tk.Label(right_chrome, text='appByNathanael',
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY).pack(side='right', padx=(8, 0))
        v_badge = tk.Label(right_chrome, text=f' {APP_VERSION} ',
                           bg=C['acc_bg'], fg=C['acc'], font=FONT_BADGE,
                           padx=6, pady=3, relief='flat')
        v_badge.pack(side='right')

        # Accent line under titlebar
        tk.Frame(self, bg=C['acc'], height=2).pack(fill='x')

        # ── Tab notebook ─────────────────────────────────────────────────
        nb_host = tk.Frame(self, bg=C['titlebar'])
        nb_host.pack(fill='both', expand=True)

        self._nb = ttk.Notebook(nb_host)
        self._nb.pack(fill='both', expand=True, padx=0, pady=0)

        self._tab_proc = tk.Frame(self._nb, bg=C['bg'])
        self._tab_tql  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_lib  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_rno  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_hist = tk.Frame(self._nb, bg=C['bg'])
        self._tab_kpi  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_bs   = tk.Frame(self._nb, bg=C['bg'])
        self._tab_mp   = tk.Frame(self._nb, bg=C['bg'])
        self._tab_prs  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_sbr  = tk.Frame(self._nb, bg=C['bg'])

        self._nb.add(self._tab_proc, text='  ⚙  Process CSV  ')
        self._nb.add(self._tab_tql,  text='  🔍  TQL Generator  ')
        self._nb.add(self._tab_prs,  text='  📡  PRS 5G  ')
        self._nb.add(self._tab_lib,  text='  📚  Data Library  ')
        self._nb.add(self._tab_rno,  text='  📋  RNO Request  ')
        self._nb.add(self._tab_hist, text='  🕐  Export History  ')
        self._nb.add(self._tab_kpi,  text='  📖  KPI Dictionary  ')
        self._nb.add(self._tab_bs,   text='  🏗  Build SiteRef  ')
        self._nb.add(self._tab_mp,   text='  🕐  MOCN Lookup  ')
        self._nb.add(self._tab_sbr,  text='  🎯  Site by Request  ')

        self._build_tab_processor(self._tab_proc)
        self._build_tab_tql(self._tab_tql)
        self._build_tab_prs(self._tab_prs)
        self._build_tab_library(self._tab_lib)
        self._build_tab_rno(self._tab_rno)
        self._build_tab_history(self._tab_hist)
        self._build_tab_kpi(self._tab_kpi)
        self._build_tab_buildsiteref(self._tab_bs)
        self._build_tab_mocn_lookup(self._tab_mp)
        self._build_tab_site_request(self._tab_sbr)

        # ── Status footer ────────────────────────────────────────────────
        ft = tk.Frame(self, bg=C['titlebar'])
        ft.pack(fill='x', side='bottom')
        tk.Frame(ft, bg=C['border'], height=1).pack(fill='x')
        tk.Label(ft,
                 text=(f'Cluster Siteref Processor {APP_VERSION}  ·  appByNathanael  '
                       f'·  Incremental indexer  ·  Settings auto-saved'),
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY).pack(pady=4)

    # ═══════════════════════════════════════════════════════════════════════
    # SHARED HELPERS
    # ═══════════════════════════════════════════════════════════════════════

    def _sec_hdr(self, parent, title, sub=''):
        """Section label row."""
        row = tk.Frame(parent, bg=C['bg'])
        row.pack(fill='x', pady=(0, 4))
        tk.Label(row, text=title, bg=C['bg'], fg=C['fg2'],
                 font=FONT_H3).pack(side='left')
        if sub:
            tk.Label(row, text=sub, bg=C['bg'], fg=C['fg3'],
                     font=FONT_TINY).pack(side='right')

    def _card_inner(self, card, padx=16, pady=12):
        """Convenience: return inner frame of a SectionCard."""
        f = tk.Frame(card, bg=C['card'], padx=padx, pady=pady)
        f.pack(fill='x')
        return f

    def _log_section(self, parent, title='📋  Log', height=10):
        """Reusable log panel — returns (card, log_widget)."""
        card = SectionCard(parent)
        hdr  = tk.Frame(card, bg=C['card2'], padx=14, pady=7)
        hdr.pack(fill='x')
        tk.Label(hdr, text=title, bg=C['card2'],
                 fg=C['fg2'], font=FONT_H3).pack(side='left')
        Win11Button(hdr, text='Clear', padx=8, pady=3,
                    command=lambda: _log_clear(log_w)).pack(side='right')
        inner = tk.Frame(card, bg=C['bg3'])
        inner.pack(fill='both', expand=True, padx=1, pady=(0, 1))
        log_w = tk.Text(inner, bg=C['bg3'], fg=C['fg2'],
                        font=FONT_MONO, relief='flat', bd=0,
                        wrap='word', state='disabled',
                        selectbackground=C['border'], height=height)
        sc = ttk.Scrollbar(inner, orient='vertical', command=log_w.yview)
        log_w.configure(yscrollcommand=sc.set)
        log_w.pack(side='left', fill='both', expand=True, padx=(10, 0), pady=6)
        sc.pack(side='right', fill='y', pady=6)
        for tag, fg in [('ok', C['grn']), ('err', C['red']),
                        ('warn', C['yel']), ('info', C['fg2']),
                        ('head', C['acc'])]:
            kw = {'foreground': fg}
            if tag == 'head':
                kw['font'] = (FONT_MONO[0], FONT_MONO[1], 'bold')
            log_w.tag_config(tag, **kw)
        return card, log_w

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 1 — PROCESS CSV
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_processor(self, parent):
        # Two-column layout: LEFT = config / controls, RIGHT = log
        outer = tk.Frame(parent, bg=C['bg'])
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=5)
        outer.columnconfigure(1, weight=4)
        outer.rowconfigure(0, weight=1)

        # ── LEFT: scrollable config ──────────────────────────────────────
        lf = tk.Frame(outer, bg=C['bg'])
        lf.grid(row=0, column=0, sticky='nsew', padx=(16, 6), pady=14)
        lf.rowconfigure(0, weight=1)
        lf.columnconfigure(0, weight=1)

        scroll = ScrollableFrame(lf)
        scroll.grid(row=0, column=0, sticky='nsew')
        lf.rowconfigure(0, weight=1)
        p = scroll.inner
        p.configure(padx=2, pady=2)

        # ① Siteref Cache ────────────────────────────────────────────────
        self._sec_hdr(p, '① Siteref Cache', 'Required before processing')
        card = SectionCard(p); card.pack(fill='x', pady=(0, 12))
        inn  = self._card_inner(card)

        # Status row
        sr = tk.Frame(inn, bg=C['card']); sr.pack(fill='x', pady=(0, 8))
        self._csi = tk.Label(sr, text='○', bg=C['card'], fg=C['fg3'],
                             font=('Segoe UI', 16))
        self._csi.pack(side='left', padx=(0, 10))
        sc2 = tk.Frame(sr, bg=C['card']); sc2.pack(side='left', fill='x', expand=True)
        self._cst = tk.Label(sc2, text='Cache not configured',
                             bg=C['card'], fg=C['fg2'], font=FONT_UIB, anchor='w')
        self._cst.pack(fill='x')
        self._css = tk.Label(sc2,
                             text="Click 'Setup from Excel' to build cache from Site Reference file",
                             bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w',
                             wraplength=340)
        self._css.pack(fill='x')

        Divider(inn).pack(fill='x', pady=8)

        # Cache file path
        prow = tk.Frame(inn, bg=C['card']); prow.pack(fill='x', pady=(0, 8))
        tk.Label(prow, text='Cache file:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=10, anchor='w').pack(side='left')
        Win11Entry(prow, textvariable=self._cache_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))

        brow = tk.Frame(inn, bg=C['card']); brow.pack(fill='x')
        Win11Button(brow, accent=True, text='📊  Setup from Excel',
                    command=self._open_setup).pack(side='left')
        Win11Button(brow, text='📂  Choose .json',
                    command=self._pick_cache_json).pack(side='left', padx=(8, 0))
        Win11Button(brow, text='↺',
                    command=self._refresh_cache_status).pack(side='right')

        # ② Input / Output ───────────────────────────────────────────────
        self._sec_hdr(p, '② Input & Output')
        io_frame = tk.Frame(p, bg=C['bg']); io_frame.pack(fill='x', pady=(0, 12))
        io_frame.columnconfigure(0, weight=1); io_frame.columnconfigure(1, weight=1)

        def _folder_card(col, icon, title, hint, var, cmd):
            c2 = SectionCard(io_frame)
            c2.grid(row=0, column=col, sticky='nsew',
                    padx=(0, 5) if col == 0 else (5, 0))
            inn2 = tk.Frame(c2, bg=C['card'], padx=12, pady=10)
            inn2.pack(fill='both', expand=True)
            th = tk.Frame(inn2, bg=C['card']); th.pack(fill='x', pady=(0, 6))
            tk.Label(th, text=icon, bg=C['card'], fg=C['acc'],
                     font=('Segoe UI', 14)).pack(side='left', padx=(0, 6))
            tc = tk.Frame(th, bg=C['card']); tc.pack(side='left')
            tk.Label(tc, text=title, bg=C['card'], fg=C['fg'],
                     font=FONT_UIB, anchor='w').pack(anchor='w')
            tk.Label(tc, text=hint, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS, anchor='w').pack(anchor='w')
            Win11Entry(inn2, textvariable=var).pack(fill='x', ipady=5, pady=(0, 6))
            Win11Button(inn2, text='📂  Browse', command=cmd).pack(anchor='w')

        _folder_card(0, '📥', 'Input Folder', '2G / 4G / 5G CSV — all in one folder',
                     self._input_dir, self._pick_input)
        _folder_card(1, '📤', 'Output Folder', 'Excel per cluster saved here',
                     self._output_dir, self._pick_output)

        # ③ Source Detection ─────────────────────────────────────────────
        self._sec_hdr(p, '③ Source Files Detected')
        src_card = SectionCard(p); src_card.pack(fill='x', pady=(0, 12))
        src_inn  = self._card_inner(src_card, pady=10)

        src_grid = tk.Frame(src_inn, bg=C['card']); src_grid.pack(fill='x')
        src_grid.columnconfigure(1, weight=1)

        def _src_row(row_i, lbl_text):
            tk.Label(src_grid, text=lbl_text, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS, width=11, anchor='w').grid(
                row=row_i, column=0, sticky='w', pady=3)
            lbl = tk.Label(src_grid, text='—  (set Input Folder first)',
                           bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w')
            lbl.grid(row=row_i, column=1, sticky='w')
            return lbl

        self._src_2g_lbl = _src_row(0, '2G CSV')
        self._src_xl_lbl = _src_row(1, '4G XL CSV')
        self._src_sf_lbl = _src_row(2, '4G SF CSV')
        self._src_5g_lbl = _src_row(3, '5G CSV')

        sb = tk.Frame(src_inn, bg=C['card']); sb.pack(fill='x', pady=(8, 0))
        Win11Button(sb, text='🔎  Detect Files',
                    command=self._detect_source_files).pack(side='left')
        self._input_dir.trace_add('write',
                                  lambda *_: self.after(400, self._detect_source_files))

        # ③½ 5G Configuration ─────────────────────────────────────────────
        self._sec_hdr(p, '③½ 5G Processor',
                      'Auto-detected from the Input Folder — override only if needed')
        g5_card = SectionCard(p); g5_card.pack(fill='x', pady=(0, 12))
        g5_inn  = self._card_inner(g5_card)

        # 5G input CSV
        g5_r1 = tk.Frame(g5_inn, bg=C['card']); g5_r1.pack(fill='x', pady=(0, 6))
        tk.Label(g5_r1, text='5G CSV:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_csv_path = tk.StringVar()
        Win11Entry(g5_r1, textvariable=self._5g_csv_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))
        Win11Button(g5_r1, text='📂 Browse',
                    command=self._pick_5g_csv).pack(side='left')

        # Rinjani Excel
        g5_r2 = tk.Frame(g5_inn, bg=C['card']); g5_r2.pack(fill='x', pady=(0, 6))
        tk.Label(g5_r2, text='Rinjani Excel:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_rinjani_path = tk.StringVar()
        Win11Entry(g5_r2, textvariable=self._5g_rinjani_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))
        Win11Button(g5_r2, text='📂 Browse',
                    command=self._pick_5g_rinjani).pack(side='left')

        # Export level
        g5_r3 = tk.Frame(g5_inn, bg=C['card']); g5_r3.pack(fill='x', pady=(0, 4))
        tk.Label(g5_r3, text='Export Level:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_export_level = tk.StringVar(value='per_cluster')
        for v, lbl in (('per_cluster', 'Per Cluster (1 file/cluster)'),
                       ('per_area',    'Per Area/Kota (1 file/kota)')):
            tk.Radiobutton(g5_r3, text=lbl, variable=self._5g_export_level, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))

        tk.Label(g5_inn,
                 text='5G CSV and Rinjani are auto-filled from the Input Folder '
                      '(§②) when present — you normally leave these untouched. '
                      'Clear the 5G CSV to skip 5G. Rinjani is required when a 5G '
                      'CSV is set.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=620, anchor='w').pack(fill='x', pady=(2, 0))

        # ④ Run ──────────────────────────────────────────────────────────
        self._sec_hdr(p, '④ Run Processing')
        run_card = SectionCard(p); run_card.pack(fill='x', pady=(0, 12))
        run_inn  = self._card_inner(run_card)

        run_top = tk.Frame(run_inn, bg=C['card']); run_top.pack(fill='x', pady=(0, 10))

        self._btn_run = Win11Button(
            run_top, accent=True, text='▶  Run Processing',
            command=self._start_run,
            font=('Segoe UI', 11, 'bold'), padx=20, pady=9)
        self._btn_run.pack(side='left')
        Win11Button(run_top, text='🗂  Output',
                    command=self._open_output).pack(side='left', padx=(8, 0))
        Win11Button(run_top, text='📊  Logs',
                    command=self._open_logs).pack(side='left', padx=(8, 0))

        # Output Split Mode
        dm_f = tk.Frame(run_inn, bg=C['card']); dm_f.pack(fill='x', pady=(6, 0))
        tk.Label(dm_f, text='Output Split Mode:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        for v in ('No Split / Keep Full Input Range',
                  'Split by Operational Day 06:00\u201305:59'):
            tk.Radiobutton(dm_f, text=v, variable=self._date_mode, value=v,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        tk.Label(run_inn,
                 text='No Split keeps all input dates in one output file per cluster. '
                      'Split by Operational Day is only for hourly data.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=700, anchor='w').pack(fill='x', pady=(2, 4))

        tk.Checkbutton(
            run_inn,
            text='No Split — export all clusters to one file',
            variable=self.no_split_var,
            bg=C['card'], fg=C['fg2'],
            selectcolor=C['bg3'],
            activebackground=C['card'],
            activeforeground=C['acc'],
            font=FONT_UIS,
        ).pack(anchor='w', pady=(2, 4))

        # FIX (siteref temporal-awareness gap): Snapshot vs Historical vendor
        # resolution toggle. Snapshot = unchanged legacy behavior (default).
        # Historical = per-row Before/After MOCN vendor via resolve_mocn_period()
        # — auto-falls-back to Snapshot with a warning if the loaded cache
        # doesn't have vendor_before/vendor_after (see run_processing()).
        sr_f = tk.Frame(run_inn, bg=C['card']); sr_f.pack(fill='x', pady=(6, 2))
        tk.Label(sr_f, text='Vendor Resolution:', bg=C['card'], fg=C['fg2'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        for v, lbl in (('snapshot', 'Snapshot (current vendor, legacy behavior)'),
                       ('historical', 'Historical (MOCN-aware Before/After)')):
            tk.Radiobutton(sr_f, text=lbl, variable=self._siteref_mode, value=v,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        tk.Label(run_inn,
                 text='Historical requires a siteref cache built from the v11 CSV pipeline '
                      '(vendor_before/vendor_after/mocn_datetime) — a snapshot-only cache '
                      '(e.g. from the legacy Excel loader) will fall back to Snapshot mode '
                      'automatically for this run, with a warning in the log.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=700, anchor='w').pack(fill='x', pady=(0, 4))

        # ⑤ Progress ─────────────────────────────────────────────────────
        prog_card = SectionCard(p); prog_card.pack(fill='x', pady=(0, 12))
        prog_inn  = self._card_inner(prog_card, pady=10)

        pr1 = tk.Frame(prog_inn, bg=C['card']); pr1.pack(fill='x', pady=(0, 3))
        tk.Label(pr1, text='Overall', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left')
        self._lbl_jobs = tk.Label(pr1, text='—', bg=C['card'],
                                   fg=C['fg3'], font=FONT_UIS)
        self._lbl_jobs.pack(side='right')
        self._pbar_overall = ttk.Progressbar(prog_inn, mode='determinate',
                                              maximum=100,
                                              style='Overall.Horizontal.TProgressbar')
        self._pbar_overall.pack(fill='x', pady=(0, 8))

        pr2 = tk.Frame(prog_inn, bg=C['card']); pr2.pack(fill='x', pady=(0, 3))
        self._lbl_task = tk.Label(pr2, text='Waiting…', bg=C['card'],
                                   fg=C['fg2'], font=FONT_UIS)
        self._lbl_task.pack(side='left')
        self._lbl_eta = tk.Label(pr2, text='', bg=C['card'],
                                  fg=C['yel'], font=FONT_UIS)
        self._lbl_eta.pack(side='right')
        self._pbar_cur = ttk.Progressbar(prog_inn, mode='determinate', maximum=100)
        self._pbar_cur.pack(fill='x')

        # ⑥ Completeness table ───────────────────────────────────────────
        self._sec_hdr(p, '⑥ Completeness', 'Updated after each run')
        comp_card = SectionCard(p); comp_card.pack(fill='x', pady=(0, 12))
        comp_inn  = self._card_inner(comp_card, pady=10)

        self._comp_summary_lbl = tk.Label(comp_inn,
            text='No processing run yet.',
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w', justify='left')
        self._comp_summary_lbl.pack(fill='x', pady=(0, 8))

        tbl_f = tk.Frame(comp_inn, bg=C['bg3'])
        tbl_f.pack(fill='x')
        cols = ('Cluster', '2G', '4G', '5G', 'Status')
        self._comp_tree = ttk.Treeview(tbl_f, columns=cols,
                                       show='headings', height=5)
        widths = {'Cluster': 200, '2G': 55, '4G': 55, '5G': 55, 'Status': 160}
        for c in cols:
            self._comp_tree.heading(c, text=c)
            self._comp_tree.column(c, width=widths[c],
                                   anchor='w' if c == 'Cluster' else 'center')
        comp_sb = ttk.Scrollbar(tbl_f, orient='vertical',
                                command=self._comp_tree.yview)
        self._comp_tree.configure(yscrollcommand=comp_sb.set)
        self._comp_tree.pack(side='left', fill='x', expand=True)
        comp_sb.pack(side='right', fill='y')
        self._comp_tree.tag_configure('ok',   background=C['grn_bg'], foreground=C['grn'])
        self._comp_tree.tag_configure('warn', background=C['yel_bg'], foreground=C['yel'])
        self._comp_tree.tag_configure('err',  background=C['red_bg'], foreground=C['red'])

        tk.Frame(p, bg=C['bg'], height=10).pack()  # bottom padding

        # ── RIGHT: process log ───────────────────────────────────────────
        rf = tk.Frame(outer, bg=C['bg'])
        rf.grid(row=0, column=1, sticky='nsew', padx=(0, 16), pady=14)
        rf.rowconfigure(0, weight=1)
        rf.columnconfigure(0, weight=1)

        tk.Label(rf, text='Process Log', bg=C['bg'],
                 fg=C['fg2'], font=FONT_H3).pack(anchor='w', pady=(0, 6))
        log_card, self._proc_log = self._log_section(rf, title='📋  Run log', height=38)
        log_card.pack(fill='both', expand=True)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 2 — TQL GENERATOR
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_tql(self, parent):
        # Split: left (inputs + summary) | right (outputs)
        main = tk.Frame(parent, bg=C['bg'])
        main.pack(fill='both', expand=True)
        main.columnconfigure(0, weight=2)
        main.columnconfigure(1, weight=3)
        main.rowconfigure(0, weight=1)

        # ── LEFT PANEL ──────────────────────────────────────────────────
        left_outer = tk.Frame(main, bg=C['bg'])
        left_outer.grid(row=0, column=0, sticky='nsew', padx=(14, 6), pady=14)

        lscroll = ScrollableFrame(left_outer)
        lscroll.pack(fill='both', expand=True)
        lp = lscroll.inner

        tk.Label(lp, text="🔍  TQL Generator", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0, 4))
        tk.Label(lp, text="Generate Huawei query filters from site list",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 12))

        # Cache status indicator
        self._tql_cache_card = SectionCard(lp)
        self._tql_cache_card.pack(fill='x', pady=(0, 12))
        tcc_inner = tk.Frame(self._tql_cache_card, bg=C['card'], padx=12, pady=8)
        tcc_inner.pack(fill='x')
        self._tql_cache_lbl = tk.Label(tcc_inner,
            text="ℹ  Cache status will appear here after you configure it in the Processor tab.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w', wraplength=300, justify='left')
        self._tql_cache_lbl.pack(fill='x')

        # Site input
        tk.Label(lp, text="Site / Tower IDs", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(0, 2))
        tk.Label(lp, text="Paste one per line, or comma / semicolon separated:",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._tql_sites_txt = Win11Text(lp, height=9, width=36)
        self._tql_sites_txt.pack(fill='x', pady=(4, 8))

        # Action buttons
        btn_row = tk.Frame(lp, bg=C['bg']); btn_row.pack(fill='x', pady=(0, 12))
        Win11Button(btn_row, accent=True, text="⚡  Generate TQL",
                    command=self._run_tql_generate,
                    font=('Segoe UI', 10, 'bold'), padx=18, pady=8).pack(side='left')
        Win11Button(btn_row, text="✕  Clear",
                    command=self._tql_clear_all).pack(side='left', padx=(8, 0))

        # Summary card
        tk.Label(lp, text="Summary", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(0, 2))
        sum_card = SectionCard(lp); sum_card.pack(fill='x', pady=(0, 8))
        sum_inner = tk.Frame(sum_card, bg=C['card'], padx=12, pady=10)
        sum_inner.pack(fill='x')
        self._tql_summary_lbl = tk.Label(sum_inner,
            text="No TQL generated yet.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w')
        self._tql_summary_lbl.pack(fill='x')

        # Unmatched sites
        tk.Label(lp, text="Unmatched / Warnings", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(8, 2))
        self._tql_warn_txt = tk.Text(lp, bg=C['bg3'], fg=C['yel'],
                                     font=FONT_MONO, relief='flat', bd=0,
                                     height=5, state='disabled',
                                     highlightthickness=1,
                                     highlightbackground=C['border'])
        self._tql_warn_txt.pack(fill='x', pady=(0, 8))

        # Export all button (bottom of left)
        Win11Button(lp, text="💾  Export All TQL to TXT",
                    command=self._tql_export_txt).pack(anchor='w', pady=(0, 14))
        tk.Frame(lp, bg=C['bg'], height=10).pack()

        # ── RIGHT PANEL ─────────────────────────────────────────────────
        rp = tk.Frame(main, bg=C['bg'])
        rp.grid(row=0, column=1, sticky='nsew', padx=(6, 14), pady=14)
        rp.rowconfigure(0, weight=0)
        rp.rowconfigure(1, weight=1)
        rp.rowconfigure(2, weight=1)
        rp.rowconfigure(3, weight=1)

        # Inner notebook for 3 TQL outputs
        tk.Label(rp, text="TQL Outputs", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0, 8))

        self._tql_nb = ttk.Notebook(rp)
        self._tql_nb.pack(fill='both', expand=True)

        self._tql_tab_2g  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_tab_xl  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_tab_sf  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_nb.add(self._tql_tab_2g, text='  2G TQL  ')
        self._tql_nb.add(self._tql_tab_xl, text='  4G XL TQL  ')
        self._tql_nb.add(self._tql_tab_sf, text='  4G SF TQL  ')

        self._tql_text_2g  = self._make_tql_output_tab(self._tql_tab_2g,  '2G')
        self._tql_text_xl  = self._make_tql_output_tab(self._tql_tab_xl,  '4G XL')
        self._tql_text_sf  = self._make_tql_output_tab(self._tql_tab_sf,  '4G SF')

        # Store last result for export
        self._tql_last_result = None
        self._tql_last_sites  = []

        # Refresh cache label now
        self._tql_refresh_cache_label()

    def _make_tql_output_tab(self, parent, label):
        """Create a TQL output panel with text area + copy/save buttons."""
        p = tk.Frame(parent, bg=C['bg'], padx=0, pady=0)
        p.pack(fill='both', expand=True)

        # Button row
        br = tk.Frame(p, bg=C['bg'])
        br.pack(fill='x', pady=(8, 4), padx=8)
        tk.Label(br, text=f"{label} TQL", bg=C['bg'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left')

        txt = tk.Text(p, bg=C['bg3'], fg=C['acc'], font=FONT_MONO,
                      relief='flat', bd=0, wrap='word',
                      highlightthickness=1, highlightbackground=C['border'],
                      selectbackground=C['border'], padx=10, pady=8)
        sc = ttk.Scrollbar(p, orient='vertical', command=txt.yview)
        txt.configure(yscrollcommand=sc.set)
        txt.pack(side='left', fill='both', expand=True, padx=(8, 0), pady=(0, 8))
        sc.pack(side='right', fill='y', pady=(0, 8), padx=(0, 8))

        # Copy button at bottom
        bb = tk.Frame(p, bg=C['bg']); bb.pack(fill='x', padx=8, pady=(0, 8))

        def _copy(t=txt):
            content = t.get('1.0', 'end').strip()
            if content:
                self.clipboard_clear()
                self.clipboard_append(content)
                messagebox.showinfo("Copied ✓", f"{label} TQL copied to clipboard.", parent=self)

        def _save(lbl=label, t=txt):
            content = t.get('1.0', 'end').strip()
            if not content:
                messagebox.showwarning("Empty", f"No {lbl} TQL to save.", parent=self)
                return
            p_out = filedialog.asksaveasfilename(
                title=f"Save {lbl} TQL",
                defaultextension='.txt',
                filetypes=[("Text file", "*.txt")],
                initialfile=f'TQL_{lbl.replace(" ","_")}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt')
            if p_out:
                with open(p_out, 'w', encoding='utf-8') as f:
                    f.write(content)
                messagebox.showinfo("Saved ✓", f"Saved to:\n{p_out}", parent=self)

        Win11Button(bb, text="📋  Copy", command=_copy).pack(side='left')
        Win11Button(bb, text="💾  Save TXT", command=_save).pack(side='left', padx=(8, 0))

        return txt

    def _tql_refresh_cache_label(self):
        cp = self._cache_path.get().strip()
        if cp and os.path.isfile(cp):
            try:
                _, _, _, meta = load_cache(cp)
                ne = meta.get('n_entries', '?')
                nc = meta.get('n_clusters', '?')
                ne_fmt = f"{ne:,}" if isinstance(ne, int) else str(ne)
                self._tql_cache_lbl.config(
                    text=f"✅  Cache ready — {ne_fmt} entries, {nc} clusters\n{cp}",
                    fg=C['grn'])
            except Exception as e:
                self._tql_cache_lbl.config(
                    text=f"✗  Cache invalid: {e}", fg=C['red'])
        else:
            self._tql_cache_lbl.config(
                text="⚠  No cache configured. Go to Processor tab → Setup from Excel.",
                fg=C['yel'])

    def _tql_set_text(self, widget, content):
        widget.config(state='normal')
        widget.delete('1.0', 'end')
        widget.insert('end', content)
        widget.config(state='disabled')

    def _tql_set_warn(self, lines):
        self._tql_warn_txt.config(state='normal')
        self._tql_warn_txt.delete('1.0', 'end')
        if lines:
            self._tql_warn_txt.insert('end', '\n'.join(f'⚠  {w}' for w in lines))
        else:
            self._tql_warn_txt.insert('end', '✅  No warnings.')
        self._tql_warn_txt.config(state='disabled')

    def _run_tql_generate(self):
        # Refresh cache label every time (user may have changed cache)
        self._tql_refresh_cache_label()

        raw = self._tql_sites_txt.get('1.0', 'end').strip()
        if not raw:
            messagebox.showwarning("No Input",
                "Please paste at least one site/tower ID.", parent=self)
            return

        sites = _parse_input_list(raw)
        if not sites:
            messagebox.showwarning("No Valid Sites",
                "Could not parse any valid site IDs from input.", parent=self)
            return

        cp = self._cache_path.get().strip()

        # Run synchronously (fast — pure dict lookup, no IO)
        result = generate_tql(sites, cp)
        self._tql_last_result = result
        self._tql_last_sites  = sites

        # ── Populate output text areas ──
        self._tql_set_text(self._tql_text_2g,
            result['tql_2g'] if result['tql_2g'] else '(no 2G TQL generated)')
        self._tql_set_text(self._tql_text_xl,
            result['tql_4g_xl'] if result['tql_4g_xl'] else '(no 4G XL TQL generated)')
        self._tql_set_text(self._tql_text_sf,
            result['tql_4g_sf'] if result['tql_4g_sf'] else '(no 4G SF TQL generated)')

        # ── Summary ──
        matched   = result['sites_matched']
        unmatched = result['sites_unmatched']
        summary = (
            f"Sites requested         : {result['sites_requested']}\n"
            f"Sites matched           : {len(matched)}\n"
            f"Sites unmatched         : {len(unmatched)}\n"
            f"─────────────────────────\n"
            f"4G cells found          : {result['cells_4g_found']}\n"
            f"4G XL base IDs generated: {result['xl_base_ids']}\n"
            f"4G SF full cells        : {result['sf_cells']}\n"
            f"2G site filters         : {result['2g_filters']}"
        )
        self._tql_summary_lbl.config(text=summary,
            fg=C['grn'] if not unmatched else C['yel'])

        # ── Warnings ──
        warn_lines = list(result.get('warnings', []))
        if unmatched:
            warn_lines = [f"Site not in siteref: {s}" for s in unmatched] + warn_lines
        self._tql_set_warn(warn_lines)

        # Switch to appropriate output tab automatically
        if result['tql_2g']:
            self._tql_nb.select(0)

    def _tql_clear_all(self):
        self._tql_sites_txt.delete('1.0', 'end')
        for tw in (self._tql_text_2g, self._tql_text_xl, self._tql_text_sf):
            self._tql_set_text(tw, '')
        self._tql_summary_lbl.config(text="No TQL generated yet.", fg=C['fg3'])
        self._tql_set_warn([])
        self._tql_last_result = None
        self._tql_last_sites  = []

    def _tql_export_txt(self):
        if not self._tql_last_result:
            messagebox.showwarning("Nothing to Export",
                "Generate TQL first before exporting.", parent=self)
            return
        ts      = datetime.now().strftime('%Y%m%d_%H%M%S')
        fname   = f"TQL_Request_{ts}.txt"
        out_path = os.path.join(EXPORTS_DIR, fname)
        try:
            export_tql_txt(self._tql_last_result, self._tql_last_sites, out_path)
            if messagebox.askyesno("Exported ✓",
                    f"TQL exported to:\n{out_path}\n\nOpen file location?", parent=self):
                self._open_folder(EXPORTS_DIR)
        except Exception as e:
            messagebox.showerror("Export Error", str(e), parent=self)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB — PRS 5G  (Generate Input Script PRS 5G — OSS NR Cell import file)
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_prs(self, parent):
        # Two-column: left config (scrollable) | right log
        outer = tk.Frame(parent, bg=C['bg']); outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=5); outer.columnconfigure(1, weight=4)
        outer.rowconfigure(0, weight=1)

        lf = tk.Frame(outer, bg=C['bg'])
        lf.grid(row=0, column=0, sticky='nsew', padx=(16, 6), pady=14)
        lf.rowconfigure(0, weight=1); lf.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(lf); scroll.grid(row=0, column=0, sticky='nsew')
        p = scroll.inner; p.configure(padx=2, pady=2)

        self._sec_hdr(p, '📡  Generate Input PRS 5G',
                      'Cluster / Site / gNodeB → OSS "Input PRS 5G" file '
                      '(NE Type=5GBTS, Object Type=NR Cell)')

        # ① Source files
        self._sec_hdr(p, '① Source Files')
        sc = SectionCard(p); sc.pack(fill='x', pady=(0, 10))
        si = self._card_inner(sc)

        self._prs_master  = tk.StringVar()
        self._prs_gnbcsv  = tk.StringVar()
        self._prs_siteref = tk.StringVar()

        def _src_row(var, label, hint, cmd):
            tk.Label(si, text=label, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS).pack(anchor='w')
            r = tk.Frame(si, bg=C['card']); r.pack(fill='x', pady=(2, 2))
            Win11Entry(r, textvariable=var).pack(side='left', fill='x',
                                                 expand=True, ipady=4, padx=(0, 6))
            Win11Button(r, text='📂', command=cmd).pack(side='right')
            tk.Label(si, text=hint, bg=C['card'], fg=C['fg3'],
                     font=FONT_TINY).pack(anchor='w', pady=(0, 6))

        _src_row(self._prs_master, 'Master NR Cell *  (.csv / RAN 5G .xlsx)',
                 'Required — 5GBTS@NR Cell.csv or RAN 5G Excel.', self._prs_pick_master)
        _src_row(self._prs_gnbcsv, 'gNodeB CSV  (cluster source from OSS)',
                 'Optional — 5GBTS@gNodeB.csv. Priority 1 for cluster resolution.',
                 self._prs_pick_gnbcsv)
        _src_row(self._prs_siteref, 'Rinjani Siteref  (cluster fallback)',
                 'Optional — Rinjani_Internal_Clean_List.xlsx. Priority 2.',
                 self._prs_pick_siteref)
        Win11Button(si, text='🔎  Auto-detect from REFERENCE',
                    command=self._prs_autodetect).pack(anchor='w', pady=(2, 0))

        # ② Mode
        self._sec_hdr(p, '② Input Mode')
        self._prs_mode = tk.StringVar(value='cluster')
        mc = SectionCard(p); mc.pack(fill='x', pady=(0, 10))
        mi = self._card_inner(mc)
        mrow = tk.Frame(mi, bg=C['card']); mrow.pack(fill='x')
        for v, lbl in (('cluster', 'Per Cluster'),
                       ('manual', 'Site Code / gNodeB Name')):
            tk.Radiobutton(mrow, text=lbl, variable=self._prs_mode, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           command=self._prs_on_mode_change,
                           font=FONT_UI).pack(side='left', padx=(0, 14))

        # Cluster inputs
        self._prs_cluster_frame = tk.Frame(mi, bg=C['card'])
        tk.Label(self._prs_cluster_frame,
                 text='Cluster Name — one per line '
                      '(e.g. H_32.75_CL03_Kota Bekasi):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(8, 2))
        self._prs_cluster_txt = Win11Text(self._prs_cluster_frame, height=5, width=40)
        self._prs_cluster_txt.pack(fill='x')
        omode = tk.Frame(self._prs_cluster_frame, bg=C['card'])
        omode.pack(fill='x', pady=(6, 0))
        tk.Label(omode, text='Output:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        self._prs_cluster_mode = tk.StringVar(value='separate')
        for v, lbl in (('separate', 'File per cluster'),
                       ('combined', 'Combined (1 file)')):
            tk.Radiobutton(omode, text=lbl, variable=self._prs_cluster_mode, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 10))

        # Manual inputs
        self._prs_manual_frame = tk.Frame(mi, bg=C['card'])
        tk.Label(self._prs_manual_frame,
                 text='Site Code — one per line (e.g. JAW-JK-CKG-8213):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(8, 2))
        self._prs_site_txt = Win11Text(self._prs_manual_frame, height=4, width=40)
        self._prs_site_txt.pack(fill='x')
        tk.Label(self._prs_manual_frame,
                 text='gNodeB Name — one per line (exact match):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(6, 2))
        self._prs_gnb_txt = Win11Text(self._prs_manual_frame, height=4, width=40)
        self._prs_gnb_txt.pack(fill='x')

        # ③ Output folder
        self._sec_hdr(p, '③ Output Folder')
        oc = SectionCard(p); oc.pack(fill='x', pady=(0, 10))
        oi = self._card_inner(oc)
        self._prs_out_dir = tk.StringVar(value=os.path.join(EXPORTS_DIR, 'PRS_5G'))
        orow = tk.Frame(oi, bg=C['card']); orow.pack(fill='x')
        Win11Entry(orow, textvariable=self._prs_out_dir).pack(
            side='left', fill='x', expand=True, ipady=4, padx=(0, 6))
        Win11Button(orow, text='📂', command=self._prs_pick_outdir).pack(side='right')

        Win11Button(p, accent=True, text='▶  Generate Input PRS 5G',
                    command=self._prs_generate,
                    font=('Segoe UI', 11, 'bold'), padx=20, pady=9).pack(anchor='w', pady=(4, 10))

        # Right: log
        rf = tk.Frame(outer, bg=C['bg'])
        rf.grid(row=0, column=1, sticky='nsew', padx=(0, 16), pady=14)
        rf.rowconfigure(1, weight=1); rf.columnconfigure(0, weight=1)
        tk.Label(rf, text='Log & Status', bg=C['bg'], fg=C['fg2'],
                 font=FONT_UIB).grid(row=0, column=0, sticky='w', pady=(0, 6))
        self._prs_status = tk.Label(rf, text='Ready.', bg=C['bg'], fg=C['fg3'],
                                    font=FONT_UIS, anchor='w')
        self._prs_status.grid(row=2, column=0, sticky='ew', pady=(6, 0))
        log_c, self._prs_log = _make_log_widget(rf, height=24)
        log_c.grid(row=1, column=0, sticky='nsew')

        self._prs_last_out_dir = ''
        self._prs_on_mode_change()
        self.after(300, self._prs_autodetect)   # convenience: prefill if REFERENCE present

    def _prs_on_mode_change(self):
        if self._prs_mode.get() == 'cluster':
            self._prs_manual_frame.pack_forget()
            self._prs_cluster_frame.pack(fill='x')
        else:
            self._prs_cluster_frame.pack_forget()
            self._prs_manual_frame.pack(fill='x')

    def _prs_pick_master(self):
        p = filedialog.askopenfilename(
            title='Select Master NR Cell (CSV or RAN 5G Excel)',
            filetypes=[('CSV & Excel', '*.csv *.xlsx'), ('All', '*.*')])
        if p:
            self._prs_master.set(p)
            # auto-detect gNodeB CSV next to it
            sib = os.path.join(os.path.dirname(p), '5GBTS@gNodeB.csv')
            if os.path.isfile(sib) and not self._prs_gnbcsv.get():
                self._prs_gnbcsv.set(sib)

    def _prs_pick_gnbcsv(self):
        p = filedialog.askopenfilename(title='Select gNodeB CSV',
            filetypes=[('CSV', '*.csv'), ('All', '*.*')])
        if p: self._prs_gnbcsv.set(p)

    def _prs_pick_siteref(self):
        p = filedialog.askopenfilename(title='Select Rinjani Siteref Excel',
            filetypes=[('Excel', '*.xlsx *.xlsm'), ('All', '*.*')])
        if p: self._prs_siteref.set(p)

    def _prs_pick_outdir(self):
        p = filedialog.askdirectory(title='Select PRS 5G Output Folder')
        if p: self._prs_out_dir.set(p)

    def _prs_autodetect(self):
        """Prefill source files from REFERENCE/object_groups(5G) when present."""
        og = os.path.join(BASE_DIR, 'REFERENCE', 'object_groups(5G)')
        if not os.path.isdir(og):
            return
        master = os.path.join(og, '5GBTS@NR Cell.csv')
        gnb    = os.path.join(og, '5GBTS@gNodeB.csv')
        if not self._prs_master.get() and os.path.isfile(master):
            self._prs_master.set(master)
        if not self._prs_gnbcsv.get() and os.path.isfile(gnb):
            self._prs_gnbcsv.set(gnb)
        if not self._prs_siteref.get():
            rj = find_rinjani_xlsx(og)
            if rj:
                self._prs_siteref.set(rj)

    def _prs_generate(self):
        master  = self._prs_master.get().strip()
        gnbcsv  = self._prs_gnbcsv.get().strip()
        siteref = self._prs_siteref.get().strip()
        out_dir = self._prs_out_dir.get().strip() or os.path.join(EXPORTS_DIR, 'PRS_5G')
        mode    = self._prs_mode.get()

        if not master or not os.path.isfile(master):
            messagebox.showwarning('Master required',
                'Select a valid Master NR Cell file (CSV or RAN 5G Excel).')
            return

        if mode == 'cluster':
            clusters = prs_parse_input_list(self._prs_cluster_txt.get('1.0', 'end'))
            if not clusters:
                messagebox.showwarning('No cluster', 'Enter at least one Cluster Name.')
                return
            if not gnbcsv and not siteref:
                messagebox.showwarning('No cluster source',
                    'Cluster mode needs a gNodeB CSV and/or Rinjani siteref.')
                return
            payload = ('cluster', clusters, self._prs_cluster_mode.get())
        else:
            sites = prs_parse_input_list(self._prs_site_txt.get('1.0', 'end'))
            gnbs  = prs_parse_input_list(self._prs_gnb_txt.get('1.0', 'end'))
            if not sites and not gnbs:
                messagebox.showwarning('No input',
                    'Enter at least one Site Code or gNodeB Name.')
                return
            payload = ('manual', sites, gnbs)

        _log_clear(self._prs_log)
        self._prs_status.config(text='Processing…', fg=C['acc'])
        ts = datetime.now().strftime('%Y%m%d_%H%M%S')

        def logq(msg, kind='info'):
            self._msg_queue.put({'type': 'prs_log', 'text': msg, 'kind': kind})

        def _work():
            try:
                logq(f'[1] Loading master NR Cell: {os.path.basename(master)}')
                records = prs_load_master(master, log_fn=logq)
                logq(f'    → {len(records):,} cell records', 'ok')

                gnb_maps = None
                if gnbcsv and os.path.isfile(gnbcsv):
                    logq('[2] Loading gNodeB CSV…')
                    gnb_maps = prs_load_gnb_csv(gnbcsv, log_fn=logq)
                    logq(f'    → {len(gnb_maps[0]):,} object groups', 'ok')
                sr_maps = None
                if siteref and os.path.isfile(siteref):
                    logq('[3] Loading Rinjani siteref…')
                    sr_maps = prs_load_siteref(siteref, log_fn=logq)
                    logq(f'    → {len(sr_maps[0]):,} clusters', 'ok')

                os.makedirs(out_dir, exist_ok=True)
                out_files = []

                if payload[0] == 'manual':
                    _, sites, gnbs = payload
                    matched, rpt = prs_match_records(records, sites, gnbs)
                    for s in rpt['not_found_site_codes']:
                        logq(f'    WARN site not found: {s}', 'warn')
                    for g in rpt['not_found_gnb_names']:
                        logq(f'    WARN gNodeB not found: {g}', 'warn')
                    if not matched:
                        logq('No matching records.', 'err')
                        self._msg_queue.put({'type': 'prs_done', 'files': [],
                                             'pairs': 0, 'out_dir': out_dir})
                        return
                    ox = os.path.join(out_dir, f'Input_PRS_5G_{ts}.xlsx')
                    ot = os.path.join(out_dir, f'Input_PRS_5G_{ts}_rootcause.txt')
                    prs_write_input_prs_xlsx(matched, ox)
                    prs_write_rootcause_txt(rpt, sites, gnbs, master, ox, ot,
                                            gnb_csv_path=gnbcsv or None,
                                            siteref_path=siteref or None)
                    out_files = [ox, ot]
                    logq(f'    ✓ {rpt["total_matched_rows"]} pairs → '
                         f'{os.path.basename(ox)}', 'ok')
                else:
                    _, clusters, cmode = payload
                    is_combined = (cmode == 'combined')
                    cluster_results = []
                    total_pairs = 0
                    rc_dir = os.path.join(out_dir, 'rootcause')
                    os.makedirs(rc_dir, exist_ok=True)
                    for cn in clusters:
                        source, cl_gnbs, cl_sites = None, [], []
                        if gnb_maps is not None:
                            disp, gnbs = prs_resolve_cluster_via_gnb_csv(cn, *gnb_maps)
                            if gnbs:
                                source, cl_gnbs = f'gNodeB CSV ({disp})', gnbs
                        if not cl_gnbs and sr_maps is not None:
                            disp, sites = prs_resolve_cluster_via_siteref(cn, *sr_maps)
                            if sites:
                                source, cl_sites = f'Siteref ({disp})', sites
                        if not cl_gnbs and not cl_sites:
                            logq(f'    WARN "{cn}" not found in any source', 'warn')
                            continue
                        matched, rpt = prs_match_records(records, cl_sites, cl_gnbs)
                        n_miss = len(rpt['not_found_site_codes']) + len(rpt['not_found_gnb_names'])
                        src_short = 'gNodeB CSV' if 'gNodeB' in (source or '') else 'Siteref'
                        logq(f'    [{src_short}] {cn}: {rpt["total_matched_rows"]} pairs, '
                             f'{rpt["total_unique_gnb"]} gNodeB'
                             + (f' | {n_miss} miss' if n_miss else ''),
                             'warn' if n_miss else 'ok')
                        total_pairs += rpt['total_matched_rows']
                        safe = re.sub(r'[/\\:*?"<>|]', '_', cn)
                        otxt = os.path.join(rc_dir, f'{safe}_rootcause.txt')
                        prs_write_rootcause_txt(rpt, cl_sites, cl_gnbs, master,
                                                out_dir, otxt, cluster_name=cn,
                                                cluster_source=source,
                                                cluster_gnbs=cl_gnbs,
                                                cluster_sites=cl_sites,
                                                gnb_csv_path=gnbcsv or None,
                                                siteref_path=siteref or None)
                        if is_combined:
                            cluster_results.append({'cluster_name': cn,
                                                    'matched_rows': matched,
                                                    'report': rpt, 'source': source or ''})
                        else:
                            oxlsx = os.path.join(out_dir, f'{safe}.xlsx')
                            prs_write_input_prs_xlsx(matched, oxlsx)
                            out_files.append(oxlsx)
                    if is_combined and cluster_results:
                        oc = os.path.join(out_dir, f'Input_PRS_5G_AllCluster_{ts}.xlsx')
                        prs_write_combined_xlsx(cluster_results, oc)
                        out_files.append(oc)
                        logq(f'    ✓ combined {len(cluster_results)} clusters → '
                             f'{os.path.basename(oc)}', 'ok')

                self._msg_queue.put({'type': 'prs_done', 'files': out_files,
                                     'pairs': None, 'out_dir': out_dir})
            except Exception as e:
                self._msg_queue.put({'type': 'prs_error',
                                     'text': f'{e}\n{traceback.format_exc()}'})

        threading.Thread(target=_work, daemon=True).start()

    def _on_prs_done(self, msg):
        files   = msg.get('files') or []
        out_dir = msg.get('out_dir', '')
        self._prs_last_out_dir = out_dir     # picked up by the Backup feature
        xlsx = [f for f in files if f.lower().endswith('.xlsx')]
        if not files:
            self._prs_status.config(text='⚠ No output produced', fg=C['yel'])
            return
        self._prs_status.config(
            text=f'✓ Done — {len(xlsx)} xlsx in {os.path.basename(out_dir)}',
            fg=C['grn'])
        _log_append(self._prs_log,
                    f'\n✓ Selesai. {len(xlsx)} file → {out_dir}', 'ok')

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 3 — DATA LIBRARY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_library(self, parent):
        # FIX (missing scrollbar mirror bug — found via Site by Request
        # audit): stacked SectionCards, no Treeview/Listbox of its own, no
        # ScrollableFrame — same root cause as Site by Request / Build
        # SiteRef / MOCN Lookup tabs.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        self._sec_hdr(p, "📚  Data Library", "Index processed Excel files for RNO Request Builder")

        # Folder select
        card = SectionCard(p); card.pack(fill='x', pady=(0, 10))
        inn  = tk.Frame(card, bg=C['card'], padx=16, pady=12); inn.pack(fill='x')
        row  = tk.Frame(inn, bg=C['card']); row.pack(fill='x', pady=(0, 10))
        tk.Label(row, text="Processed Excel Folder:", bg=C['card'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left', padx=(0, 8))
        Win11Entry(row, textvariable=self._lib_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row, text="📂 Browse", command=self._pick_lib_dir).pack(side='right')

        # Action buttons — clearly separated purposes
        btn_outer = tk.Frame(inn, bg=C['card']); btn_outer.pack(fill='x')

        # Row 1: Scan + Import
        row1 = tk.Frame(btn_outer, bg=C['card']); row1.pack(fill='x', pady=(0, 6))
        Win11Button(row1, text="🔍  Scan Folder",
                    command=self._start_scan).pack(side='left')
        tk.Label(row1, text="  ← compare disk vs indexed (no data change)",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(side='left')

        row2 = tk.Frame(btn_outer, bg=C['card']); row2.pack(fill='x', pady=(0, 6))
        Win11Button(row2, accent=True, text="⬆  Import New / Changed",
                    command=self._start_import_new).pack(side='left')
        tk.Label(row2, text="  ← imports only new or changed files",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(side='left')

        # Row 2: Retry failed + Reindex All + Clear + Open DB
        row3 = tk.Frame(btn_outer, bg=C['card']); row3.pack(fill='x')
        Win11Button(row3, text="↺  Retry Failed",
                    command=self._retry_failed).pack(side='left')
        Win11Button(row3, text="🔄  Reindex All",
                    command=self._start_reindex_all).pack(side='left', padx=(8, 0))
        Win11Button(row3, danger=True, text="🗑  Clear Index",
                    command=self._clear_index).pack(side='left', padx=(8, 0))
        Win11Button(row3, text="📂  Open DB Folder",
                    command=lambda: self._open_folder(STORAGE_DIR)).pack(side='right')

        # Scan result panel (hidden until scan runs)
        self._scan_result_card = SectionCard(p)
        self._scan_result_card.pack(fill='x', pady=(0, 8))
        sr_hdr = tk.Frame(self._scan_result_card, bg=C['card2'], padx=12, pady=6)
        sr_hdr.pack(fill='x')
        tk.Label(sr_hdr, text="Scan Result", bg=C['card2'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left')
        sr_inner = tk.Frame(self._scan_result_card, bg=C['card'], padx=12, pady=8)
        sr_inner.pack(fill='x')
        self._scan_result_lbl = tk.Label(sr_inner,
            text="Run 'Scan Folder' to compare disk files against the indexed database.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w', wraplength=700)
        self._scan_result_lbl.pack(fill='x')
        self._scan_result = None  # store last scan result

        # Index progress
        self._lib_prog_frame = tk.Frame(p, bg=C['bg']); self._lib_prog_frame.pack(fill='x', pady=(0, 6))
        self._lib_pbar = ttk.Progressbar(self._lib_prog_frame, mode='determinate', maximum=100)
        self._lib_pbar.pack(fill='x')
        self._lib_lbl = tk.Label(self._lib_prog_frame, text="", bg=C['bg'],
                                  fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._lib_lbl.pack(fill='x', pady=(4, 0))

        # Stats
        self._sec_hdr(p, "📈  Index Statistics")
        stats_card = SectionCard(p); stats_card.pack(fill='x', pady=(0, 10))
        self._lib_stats_frame = tk.Frame(stats_card, bg=C['card'], padx=16, pady=12)
        self._lib_stats_frame.pack(fill='x')
        self._lib_stats_lbl = tk.Label(self._lib_stats_frame,
            text="No index available. Select a folder and click 'Scan Folder', then 'Import New / Changed'.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w')
        self._lib_stats_lbl.pack(fill='x')
        self._refresh_lib_stats()

        # Log
        log_c, self._lib_log = _make_log_widget(p, height=9)
        log_c.pack(fill='both', expand=True)

    def _refresh_lib_stats(self):
        cache_path = self._cache_path.get().strip() if hasattr(self, '_cache_path') else ''
        stats = get_index_stats(cache_path=cache_path)
        if not stats or not stats.get('total_rows_actual', 0):
            self._lib_stats_lbl.config(
                text="No index data. Select a folder, Scan, then Import New / Changed.",
                fg=C['fg3'])
            return
        n        = stats.get('total_rows_actual', 0)
        techs    = ', '.join(stats.get('technologies', [])) or '—'
        nclus    = stats.get('n_clusters', '?')
        nsite    = stats.get('n_sites', '?')
        nmo      = stats.get('n_moentities', '?')
        dmin     = stats.get('date_min', '?')
        dmax     = stats.get('date_max', '?')
        last     = stats.get('last_imported', stats.get('last_indexed', '—'))
        mf_done  = stats.get('mf_done', '?')
        mf_fail  = stats.get('mf_failed', 0)
        mf_pend  = stats.get('mf_pending', 0)
        fail_str = f"   ⚠ {mf_fail} file(s) FAILED" if mf_fail else ''
        pend_str = f"   ⏳ {mf_pend} PENDING/INDEXING" if mf_pend else ''
        match_pct = stats.get('cache_match_pct')
        # cache_match_pct = % of MOEntity actually in the library that the
        # SiteRef cache can map to a cluster. Low value here is the same root
        # cause as an RNO Request query silently returning 0 rows.
        cache_line = ''
        if match_pct is not None:
            warn = C['yel'] if match_pct < 90 else C['grn']
            cache_line = (f"\nSiteRef cache match: {match_pct}% of imported MOEntity "
                          f"recognized" + ("  ⚠ cache may be stale for RNO Request filters"
                          if match_pct < 90 else ""))
        text = (
            f"Total rows      : {n:,}\n"
            f"Files indexed   : {mf_done}{fail_str}{pend_str}\n"
            f"Technologies    : {techs}\n"
            f"Clusters (via SiteRef cache) : {nclus}\n"
            f"Sites / Towers  : {nsite}\n"
            f"MOEntities      : {nmo}\n"
            f"Date range      : {dmin}  →  {dmax}\n"
            f"Last import     : {last}"
            f"{cache_line}"
        )
        fg = C['yel'] if (mf_fail or (match_pct is not None and match_pct < 90)) else C['fg2']
        self._lib_stats_lbl.config(text=text, fg=fg)

    def _pick_lib_dir(self):
        p = filedialog.askdirectory(title="Select Processed Excel Folder")
        if p: self._lib_dir.set(p)

    def _start_scan(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder containing processed Excel files.")
            return
        _log_clear(self._lib_log)
        _log_append(self._lib_log, f"Scanning: {d}", 'info')
        self._lib_pbar['value'] = 0
        self._scan_result_lbl.config(text="Scanning...", fg=C['acc'])
        self._scan_result = None
        threading.Thread(target=scan_excel_folder,
                         args=(d, self._msg_queue), daemon=True).start()

    def _start_import_new(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        if self._scan_result is None:
            if not messagebox.askyesno("Scan Not Run",
                    "You haven't scanned the folder yet.\n\n"
                    "Run a scan first to detect new/changed files, "
                    "or proceed with a fresh scan + import now?"):
                return
            # Run scan inline then import
            self._scan_result = {'new': [], 'changed': [], 'unchanged': [], 'missing': [], 'folder': d}
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Importing new / changed files...", 'info')
        self._lib_pbar['value'] = 0
        threading.Thread(target=import_new_changed,
                         args=(d, self._scan_result, self._msg_queue), daemon=True).start()

    def _retry_failed(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        # Use empty scan_result; import_new_changed will pick up FAILED files from DB
        empty_result = {'new': [], 'changed': [], 'unchanged': [], 'missing': [], 'folder': d}
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Retrying failed files...", 'info')
        self._lib_pbar['value'] = 0
        threading.Thread(target=import_new_changed,
                         args=(d, empty_result, self._msg_queue), daemon=True).start()

    def _start_reindex_all(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        if not messagebox.askyesno("Confirm Reindex All",
                "This will DELETE all indexed data and re-import everything from scratch.\n\n"
                "This may take a long time for large libraries.\n\n"
                "Continue?"):
            return
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Starting full reindex...", 'warn')
        self._lib_pbar['value'] = 0
        self._scan_result = None
        threading.Thread(target=reindex_all_files,
                         args=(d, self._msg_queue), daemon=True).start()

    def _clear_index(self):
        # FIX (post-Sprint-8 audit): this used to only clear the legacy SQLite
        # rno_index tables, which do nothing for actual users since Sprint 3
        # (real storage is Parquet, see import_to_parquet()). It now clears the
        # Parquet store + library_index.json — the data that Data Library /
        # RNO Request actually read via query_library(). The legacy SQLite
        # tables are still cleared too, for rollback safety, but that is no
        # longer the primary effect of this button.
        if not messagebox.askyesno("Confirm Clear Index",
                "Delete the local index (Parquet store + library index)?\n\n"
                "Source Excel/CSV files are NOT deleted. You can re-import later."):
            return
        try:
            _clear_parquet_store()
            try:
                conn = _get_db_conn()
                conn.execute("DELETE FROM rno_index")
                conn.execute("DELETE FROM indexed_files")
                conn.execute("DELETE FROM index_meta")
                conn.commit()
                conn.close()
            except Exception:
                pass  # legacy SQLite tables are best-effort only, not the primary store
            self._scan_result = None
            self._scan_result_lbl.config(
                text="Index cleared. Select a folder and Scan to start fresh.", fg=C['yel'])
            _log_append(self._lib_log, "Index cleared (Parquet store + library index).", 'warn')
            self._refresh_lib_stats()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 3 — RNO REQUEST BUILDER
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_rno(self, parent):
        # Left panel (inputs) + Right panel (log)
        main = tk.Frame(parent, bg=C['bg']); main.pack(fill='both', expand=True)
        main.columnconfigure(0, weight=3); main.columnconfigure(1, weight=2)
        main.rowconfigure(0, weight=1)

        left = ScrollableFrame(main)
        left.grid(row=0, column=0, sticky='nsew', padx=(14,6), pady=14)
        lp = left.inner

        right = tk.Frame(main, bg=C['bg']); right.grid(row=0, column=1, sticky='nsew', padx=(6,14), pady=14)

        self._build_rno_inputs(lp)
        self._build_rno_right(right)

    def _build_rno_inputs(self, p):
        tk.Label(p, text="📋  RNO Request Builder", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,12))

        def section(title):
            f = tk.Frame(p, bg=C['bg']); f.pack(fill='x', pady=(8,2))
            tk.Label(f, text=title, bg=C['bg'], fg=C['acc'], font=FONT_UIB).pack(side='left')
            return f

        # tech_var mapping: _rno_tech '4G'/'5G'/'All'
        # is mapped to query_library '4g'/'5g' in
        # the query button handler → _run_query
        # Technology
        section("Technology")
        self._rno_tech = tk.StringVar(value='4G')
        tf = tk.Frame(p, bg=C['bg']); tf.pack(fill='x', pady=(0,8))
        for v in ('2G','4G','5G','All'):
            tk.Radiobutton(tf, text=v, variable=self._rno_tech, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], activeforeground=C['acc'],
                           command=self._refresh_rno_kpi_checkboxes,
                           font=FONT_UI).pack(side='left', padx=(0,12))

        # Sites
        section("Site / Tower IDs")
        tk.Label(p, text="Paste multiple (newline, comma, semicolon):",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._rno_sites_txt = Win11Text(p, height=4, width=40)
        self._rno_sites_txt.pack(fill='x', pady=(4,2))
        self._rno_sites_status = tk.Label(p, text="", bg=C['bg'],
                                           fg=C['fg3'], font=FONT_TINY)
        self._rno_sites_status.pack(anchor='w')
        Win11Button(p, text="✓ Validate Sites",
                    command=self._validate_rno_sites).pack(anchor='w', pady=(4,8))

        # MOEntity (optional)
        section("MOEntity (optional)")
        tk.Label(p, text="Filter by specific MOEntity (optional):",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._rno_mo_txt = Win11Text(p, height=3, width=40)
        self._rno_mo_txt.pack(fill='x', pady=(4,8))

        # ── Cluster Filter (2G/4G) ──────────────────────────────────────────
        section("Cluster Filter  (2G / 4G)")
        tk.Label(p,
                 text=("Pick one or more clusters from the SiteRef. The library is "
                       "queried by the MOEntity of every cell in those clusters — "
                       "no need to paste raw IDs. Leave empty to use Site/MOEntity "
                       "above (backward compatible)."),
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, justify='left').pack(anchor='w', pady=(0, 4))

        # Search box
        srow = tk.Frame(p, bg=C['bg']); srow.pack(fill='x', pady=(0, 4))
        tk.Label(srow, text="🔍", bg=C['bg'], fg=C['fg3'], font=FONT_UI).pack(side='left')
        self._rno_cluster_search = tk.StringVar()
        self._rno_cluster_search.trace_add('write', lambda *_: self._rno_filter_clusters())
        Win11Entry(srow, textvariable=self._rno_cluster_search).pack(
            side='left', fill='x', expand=True, ipady=3, padx=(6, 0))

        # Listbox + scrollbar (multi-select)
        lbrow = tk.Frame(p, bg=C['bg']); lbrow.pack(fill='x', pady=(0, 4))
        self._rno_cluster_listbox = tk.Listbox(
            lbrow, selectmode='extended', height=7, activestyle='none',
            bg=C['card'], fg=C['fg2'], selectbackground=C['acc'],
            selectforeground='#0b1a24', highlightthickness=0, bd=0,
            font=('Segoe UI', 9), exportselection=False)
        self._rno_cluster_listbox.pack(side='left', fill='x', expand=True)
        cl_sb = ttk.Scrollbar(lbrow, orient='vertical',
                              command=self._rno_cluster_listbox.yview)
        self._rno_cluster_listbox.configure(yscrollcommand=cl_sb.set)
        cl_sb.pack(side='right', fill='y')

        # State: all clusters (full, short, count) + currently displayed subset
        self._rno_cluster_data     = []   # full list from cache
        self._rno_cluster_filtered = []   # index-aligned with listbox rows

        cbtn = tk.Frame(p, bg=C['bg']); cbtn.pack(fill='x', pady=(0, 2))
        Win11Button(cbtn, text="↻ Load from SiteRef",
                    command=self._rno_load_clusters).pack(side='left')
        Win11Button(cbtn, text="Select shown",
                    command=lambda: self._rno_cluster_listbox.select_set(
                        0, 'end')).pack(side='left', padx=(6, 0))
        Win11Button(cbtn, text="Clear",
                    command=lambda: self._rno_cluster_listbox.selection_clear(
                        0, 'end')).pack(side='left', padx=(6, 0))
        self._rno_cluster_status = tk.Label(
            p, text="Not loaded — click 'Load from SiteRef'.",
            bg=C['bg'], fg=C['fg3'], font=FONT_TINY)
        self._rno_cluster_status.pack(anchor='w', pady=(2, 8))
        self._rno_load_clusters()   # auto-load if a cache is already configured

        # KPI selector
        section("KPI Selection")
        tk.Label(p, text="Filter by technology above to narrow the list.",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0,4))
        self._rno_kpi_frame = tk.Frame(p, bg=C['bg'])
        self._rno_kpi_frame.pack(fill='x', pady=(0,8))
        self._rno_kpi_vars = {}
        # Initial render — call helper
        self._refresh_rno_kpi_checkboxes()

        # Date range
        section("Date Range")
        dr_f = tk.Frame(p, bg=C['bg']); dr_f.pack(fill='x', pady=(4,4))
        self._rno_date_preset = tk.StringVar(value='Last 7 days')
        for v in ('Last 7 days', 'Last 14 days', 'Last 30 days', 'Custom range'):
            tk.Radiobutton(dr_f, text=v, variable=self._rno_date_preset, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], command=self._on_date_preset_change,
                           font=FONT_UI).pack(side='left', padx=(0,10))

        cust_f = tk.Frame(p, bg=C['bg']); cust_f.pack(fill='x', pady=(4,8))
        tk.Label(cust_f, text="Start:", bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(side='left')
        self._rno_start_var = tk.StringVar()
        self._rno_end_var   = tk.StringVar()
        Win11Entry(cust_f, textvariable=self._rno_start_var, width=12).pack(side='left', ipady=4, padx=(4,12))
        tk.Label(cust_f, text="End:", bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(side='left')
        Win11Entry(cust_f, textvariable=self._rno_end_var, width=12).pack(side='left', ipady=4, padx=(4,0))
        tk.Label(cust_f, text="(YYYY-MM-DD)", bg=C['bg'], fg=C['fg3'], font=FONT_TINY).pack(side='left', padx=(8,0))
        self._on_date_preset_change()

        # Granularity
        section("Granularity")
        self._rno_gran = tk.StringVar(value='Raw Hourly')
        gf = tk.Frame(p, bg=C['bg']); gf.pack(fill='x', pady=(4,8))
        for v in ('Raw Hourly', 'Daily'):
            tk.Radiobutton(gf, text=v, variable=self._rno_gran, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], font=FONT_UI).pack(side='left', padx=(0,12))

        # Date Filter Mode — controls which date column is used for filtering
        section("Date Filter Mode")
        tk.Label(p, text='Controls which date column is used when filtering by date range.',
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, anchor='w').pack(fill='x', pady=(0, 4))
        self._rno_date_mode = tk.StringVar(value='Calendar Date')
        dmf = tk.Frame(p, bg=C['bg']); dmf.pack(fill='x', pady=(0, 8))
        for v in ('Calendar Date', 'Operational Date 06:00\u201305:59'):
            tk.Radiobutton(dmf, text=v, variable=self._rno_date_mode, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], font=FONT_UI).pack(side='left', padx=(0, 12))

        # Generate button
        tk.Frame(p, bg=C['border'], height=1).pack(fill='x', pady=12)

        # ── Parquet period selector (v11-S3-T5) ──
        section("Parquet Query — Period")
        pf = tk.Frame(p, bg=C['bg']); pf.pack(fill='x', pady=(4, 4))
        self.period_var = tk.StringVar(value='hourly')
        for val, lbl in (('hourly', 'Hourly'), ('daily', 'Daily')):
            tk.Radiobutton(pf, text=lbl, variable=self.period_var, value=val,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'],
                           font=FONT_UI).pack(side='left', padx=(0, 12))

        self.convert_var = tk.BooleanVar(value=False)
        tk.Checkbutton(p,
                       text='Convert Hourly → Daily grain (correct KPI formulas — 4G only)',
                       variable=self.convert_var,
                       bg=C['bg'], fg=C['fg2'],
                       selectcolor=C['bg3'],
                       activebackground=C['bg'],
                       activeforeground=C['acc'],
                       font=FONT_UIS).pack(anchor='w', pady=(0, 8))

        # ── Export Mode ──────────────────────────────────────────────────
        section("Export Mode")
        tk.Label(p, text=('Combined = one Excel for the whole selection.  '
                          'Per-cluster = one Excel per cluster.'),
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, justify='left').pack(anchor='w', pady=(0, 4))
        self._rno_export_mode = tk.StringVar(value='Combined')
        emf = tk.Frame(p, bg=C['bg']); emf.pack(fill='x', pady=(0, 8))
        for v in ('Combined', 'Per-cluster'):
            tk.Radiobutton(emf, text=v, variable=self._rno_export_mode, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], activeforeground=C['acc'],
                           font=FONT_UI).pack(side='left', padx=(0, 12))

        Win11Button(p, accent=True, text="📊  Generate RNO Excel",
                    command=self._generate_rno,  # calls query_library() via _run_query
                    font=('Segoe UI', 11, 'bold'), padx=24, pady=10).pack(anchor='w')
        tk.Frame(p, bg=C['bg'], height=20).pack()

    def _refresh_rno_kpi_checkboxes(self, *_):
        """Rebuild KPI checkboxes filtered by the selected technology."""
        tech       = self._rno_tech.get()
        all_aliases = load_kpi_aliases()
        # Filter by technology; unknown-tech aliases show under 'All'
        if tech == 'All':
            filtered = all_aliases
        else:
            filtered = {k: v for k, v in all_aliases.items()
                        if v.get('technology', 'All') == tech or
                           v.get('technology', '') == ''}

        # Fallback: if tech filter returns nothing, show all
        if not filtered:
            filtered = all_aliases

        # Preserve currently ticked aliases
        was_checked = {alias for alias, var in self._rno_kpi_vars.items() if var.get()}

        # Clear old checkboxes
        for w in self._rno_kpi_frame.winfo_children():
            w.destroy()
        self._rno_kpi_vars.clear()

        if not filtered:
            tk.Label(self._rno_kpi_frame,
                     text="No KPI aliases found. Check config/kpi_aliases.json.",
                     bg=C['bg'], fg=C['red'], font=FONT_UIS).grid(row=0, column=0, sticky='w')
            return

        for i, alias in enumerate(sorted(filtered.keys())):
            var = tk.BooleanVar(value=(alias in was_checked))
            self._rno_kpi_vars[alias] = var
            col_idx = i % 3
            row_idx = i // 3
            cb = tk.Checkbutton(self._rno_kpi_frame, text=alias, variable=var,
                                bg=C['bg'], fg=C['fg2'],
                                selectcolor=C['card'],
                                activebackground=C['bg'], activeforeground=C['acc'],
                                font=FONT_UI)
            cb.grid(row=row_idx, column=col_idx, sticky='w', padx=4, pady=2)

    def _build_rno_right(self, p):
        tk.Label(p, text="Log & Status", bg=C['bg'],
                 fg=C['fg2'], font=FONT_UIB).pack(anchor='w', pady=(0,6))
        self._rno_pbar = ttk.Progressbar(p, mode='determinate', maximum=100)
        self._rno_pbar.pack(fill='x', pady=(0,6))
        self._rno_status = tk.Label(p, text="Waiting...", bg=C['bg'],
                                     fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._rno_status.pack(fill='x', pady=(0,8))

        log_c, self._rno_log = _make_log_widget(p, height=20)
        log_c.pack(fill='both', expand=True)

        # Result
        self._rno_result_frame = tk.Frame(p, bg=C['bg']); self._rno_result_frame.pack(fill='x', pady=8)

    def _on_date_preset_change(self):
        preset = self._rno_date_preset.get()
        today  = date.today()
        if preset == 'Last 7 days':
            self._rno_start_var.set(str(today - timedelta(days=6)))
            self._rno_end_var.set(str(today))
        elif preset == 'Last 14 days':
            self._rno_start_var.set(str(today - timedelta(days=13)))
            self._rno_end_var.set(str(today))
        elif preset == 'Last 30 days':
            self._rno_start_var.set(str(today - timedelta(days=29)))
            self._rno_end_var.set(str(today))

    def _validate_rno_sites(self):
        raw   = self._rno_sites_txt.get('1.0', 'end').strip()
        items = _parse_input_list(raw)
        if not items:
            self._rno_sites_status.config(text="No sites entered.", fg=C['fg3'])
            return
        # Validate against the SiteRef cache (the authoritative site/tower list),
        # falling back to the legacy index only if no cache is configured.
        cache_path = self._cache_path.get().strip()
        matched, unmatched = [], []
        try:
            if cache_path and os.path.isfile(cache_path):
                res = resolve_rno_identifiers(cache_path, sites=items, tech='4g')
                unmatched = res.get('unmatched_sites', [])
                matched   = res.get('matched_sites', [])
                n_ids     = len(res.get('identifiers', []))
            else:
                all_s     = set(get_all_sites())
                matched   = [s for s in items if s in all_s]
                unmatched = [s for s in items if s not in all_s]
                n_ids     = None
        except Exception as e:
            self._rno_sites_status.config(text=f"Validation error: {e}", fg=C['red'])
            return
        txt = f"✓ {len(matched)} site(s) matched"
        if n_ids is not None:
            txt += f" → {n_ids:,} MOEntity"
        if unmatched:
            txt += f"   ✗ {len(unmatched)} not in siteref: {', '.join(unmatched[:5])}"
        self._rno_sites_status.config(
            text=txt, fg=(C['grn'] if not unmatched else C['yel']))

    def _rno_load_clusters(self):
        """Load the cluster list from the SiteRef cache into the listbox."""
        cache_path = self._cache_path.get().strip()
        data = get_cache_clusters(cache_path)
        self._rno_cluster_data = data
        if not data:
            self._rno_cluster_status.config(
                text=("No clusters — set the SiteRef cache first (Tab 1 / Tab 7)."
                      if not (cache_path and os.path.isfile(cache_path))
                      else "SiteRef cache has no clusters."),
                fg=C['yel'])
        else:
            # FIX (MOCN-awareness gap): surface a summary the moment clusters
            # load, instead of staying silent until a stale query "just doesn't
            # work" — see _build_mocn_cluster_summary().
            n_transition = sum(1 for *_, flag in data if flag == 'transition')
            n_recent     = sum(1 for *_, flag in data if flag == 'done_recent')
            n_old        = sum(1 for *_, flag in data if flag == 'done_old')
            txt = f"{len(data)} clusters loaded. Ctrl/Shift-click to multi-select."
            fg = C['fg3']
            if n_transition:
                txt += (f"   ⚠ {n_transition} cluster(s) in MOCN TRANSITION "
                        f"(mocn_datetime set, status not yet DONE — data ambiguous)")
                fg = C['red']
            elif n_recent:
                txt += (f"   🔶 {n_recent} cluster(s) completed MOCN in the last "
                        f"{MOCN_RECENT_DAYS_THRESHOLD} days — double-check you're "
                        f"not still using pre-MOCN steps")
                fg = C['yel']
            elif n_old:
                txt += f"   ℹ {n_old} cluster(s) already MOCN (>{MOCN_RECENT_DAYS_THRESHOLD}d ago)"
            self._rno_cluster_status.config(text=txt, fg=fg)
        self._rno_filter_clusters()

    def _rno_filter_clusters(self):
        """Re-render the listbox from the current search text."""
        if not hasattr(self, '_rno_cluster_listbox'):
            return
        q = self._rno_cluster_search.get().strip().lower()
        self._rno_cluster_listbox.delete(0, 'end')
        shown = []
        # FIX (MOCN-awareness gap): mark clusters with a visible badge right in
        # the picker, since this is the moment a stale workflow gets chosen.
        badge = {'transition': '⚠ ', 'done_recent': '🔶 ', 'done_old': 'ℹ '}
        for full, short, count, flag in self._rno_cluster_data:
            if not q or q in full.lower() or q in short.lower():
                shown.append((full, short, count, flag))
                mark = badge.get(flag, '')
                self._rno_cluster_listbox.insert(
                    'end', f"{mark}{short}   ({count:,} cells)")
        self._rno_cluster_filtered = shown

    def _generate_rno(self):
        # ── Collect ALL inputs on the main thread (Tk widgets are not
        #    thread-safe — never read them from the worker thread) ──
        raw_sites = self._rno_sites_txt.get('1.0', 'end').strip()
        sites     = _parse_input_list(raw_sites) if raw_sites else []
        raw_mo    = self._rno_mo_txt.get('1.0', 'end').strip()
        mo_list   = _parse_input_list(raw_mo) if raw_mo else []
        kpis      = [a for a, v in self._rno_kpi_vars.items() if v.get()]
        d_start   = self._rno_start_var.get().strip()
        d_end     = self._rno_end_var.get().strip()

        rno_tech    = self._rno_tech.get().upper()
        tech        = '5g' if rno_tech == '5G' else ('2g' if rno_tech == '2G' else '4g')
        period      = self.period_var.get()
        convert     = self.convert_var.get()
        export_mode = self._rno_export_mode.get()
        cache_path  = self._cache_path.get().strip()

        # Selected clusters from the multi-select listbox (full canonical names)
        sel_clusters = []
        try:
            for i in self._rno_cluster_listbox.curselection():
                full = self._rno_cluster_filtered[i][0]
                sel_clusters.append(full)
        except Exception:
            sel_clusters = []

        # ── Validation (clear, actionable feedback) ──
        if not d_start or not d_end:
            messagebox.showwarning("Date range required",
                "Please set a Start and End date (YYYY-MM-DD).")
            return
        if not (sel_clusters or sites or mo_list):
            messagebox.showinfo("Nothing selected",
                "Select at least one cluster, or enter Site/Tower IDs, or paste "
                "MOEntity/Cell Name.\n\nThe library is queried by identifier, so a "
                "filter is required (there is no 'export everything' mode).")
            return
        if tech == '5g' and sel_clusters:
            messagebox.showinfo("5G cluster filter",
                "Cluster filtering is available for 2G/4G only (the cell-level "
                "SiteRef has no 5G rows). For 5G, paste Cell Names directly.\n\n"
                "The selected clusters will be ignored.")

        # FIX (MOCN-awareness gap): last line of defense before actually running
        # a query — if any selected cluster is mid-MOCN-transition, confirm with
        # the user rather than silently generating a report against ambiguous
        # vendor/cluster data. done_recent is a softer, non-blocking notice.
        # BUG FIX (self-audit): only check this for 2G/4G — for 5G, sel_clusters
        # is ignored entirely (see message above), so warning about MOCN status
        # of clusters that won't even be used was a confusing, contradictory
        # second dialog.
        if sel_clusters and tech != '5g':
            flag_by_cluster = {full: flag for full, _, _, flag in self._rno_cluster_data}
            transitioning = [c for c in sel_clusters if flag_by_cluster.get(c) == 'transition']
            recent        = [c for c in sel_clusters if flag_by_cluster.get(c) == 'done_recent']
            if transitioning:
                proceed = messagebox.askyesno(
                    "MOCN transition in progress",
                    f"{len(transitioning)} selected cluster(s) are mid-MOCN-transition "
                    f"(mocn_datetime is set but status isn't DONE yet):\n\n"
                    + ", ".join(transitioning[:5]) + ("..." if len(transitioning) > 5 else "") +
                    "\n\nVendor/cluster mapping for these is ambiguous right now. "
                    "Continue anyway?")
                if not proceed:
                    return
            elif recent:
                messagebox.showinfo(
                    "Recently completed MOCN",
                    f"{len(recent)} selected cluster(s) completed MOCN within the last "
                    f"{MOCN_RECENT_DAYS_THRESHOLD} days:\n\n"
                    + ", ".join(recent[:5]) + ("..." if len(recent) > 5 else "") +
                    "\n\nDouble-check you're using the post-MOCN workflow/config for these "
                    "before relying on this report.")

        _log_clear(self._rno_log)
        self._rno_pbar['value'] = 0
        self._rno_status.config(text="Resolving...", fg=C['acc'])

        def logboth(text, kind='info'):
            self._msg_queue.put({'type': 'rno_log', 'text': text, 'kind': kind})

        def prog(pct, label=''):
            self._msg_queue.put({'type': 'rno_prog', 'pct': pct, 'label': label})

        def _run_query():
            try:
                # ── Step 1: resolve human-readable filters → identifiers ──
                prog(10, "Resolving filters...")
                res = resolve_rno_identifiers(
                    cache_path, clusters=sel_clusters, sites=sites,
                    mo_list=mo_list, tech=tech)
                for w in res.get('warnings', []):
                    logboth(w, 'warn')

                identifiers = res['identifiers']
                mo_cluster  = res.get('mo_to_cluster', {})

                if sel_clusters or sites:
                    logboth(
                        f"Resolved {len(identifiers):,} identifier(s) from "
                        f"{len(res.get('matched_clusters', []))} cluster(s) + "
                        f"{len(res.get('matched_sites', []))} site(s)"
                        + (f" + {len(mo_list)} explicit MOEntity" if mo_list else ""),
                        'ok')

                if not identifiers:
                    logboth('No identifiers to query after resolution.', 'warn')
                    self._msg_queue.put({'type': 'rno_done', 'filepath': None,
                                         'row_count': 0,
                                         'warning': 'No identifiers resolved.'})
                    return

                # ── Step 2: query the Parquet library ──
                prog(40, f"Querying {tech.upper()} {period}...")
                logboth(
                    f'Querying [{tech.upper()} {period}]: {len(identifiers):,} '
                    f'identifiers, {d_start} → {d_end}', 'info')

                q_tech = '5g' if tech == '5g' else '4g'   # 2G shares 4G parquet path
                df = query_library(
                    identifiers=identifiers, date_start=d_start, date_end=d_end,
                    parquet_base=PARQUET_BASE, tech=q_tech, period=period,
                    convert_to_daily=convert)

                if df is None or df.empty:
                    # FIX (post-Sprint-8 audit): don't just say "no rows" — figure out
                    # *why*, since RNO's cluster/site resolution depends on the SiteRef
                    # cache while the actual data lives in Parquet, and those two can
                    # drift out of sync (see diagnose_library_query()).
                    diag = diagnose_library_query(
                        identifiers=identifiers, date_start=d_start, date_end=d_end,
                        parquet_base=PARQUET_BASE, tech=q_tech, period=period)
                    logboth(f'Query returned no rows. {diag["detail"]}', 'warn')
                    self._msg_queue.put({'type': 'rno_done', 'filepath': None,
                                         'row_count': 0,
                                         'warning': diag['detail']})
                    return

                logboth(f'Query OK: {len(df):,} rows, {len(df.columns)} cols.', 'ok')

                # ── Step 3: enrich with Cluster context (human-readable) ──
                id_col = 'Cell Name' if q_tech == '5g' else 'MOEntity'
                if id_col in df.columns and mo_cluster:
                    df.insert(0, 'Cluster',
                              df[id_col].astype(str).str.strip()
                                .map(lambda x: mo_cluster.get(x, 'UNCLUSTERED')))

                os.makedirs(EXPORTS_DIR, exist_ok=True)
                ts_str = datetime.now().strftime('%Y%m%d_%H%M%S')

                base_meta = {
                    'Generated at':  datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'Technology':    tech.upper(),
                    'Period':        period + (' → Daily' if convert else ''),
                    'Date range':    f'{d_start} → {d_end}',
                    'Clusters':      ', '.join(res.get('matched_clusters', [])) or '(none)',
                    'Sites':         ', '.join(res.get('matched_sites', [])) or '(none)',
                    'Explicit MOEntity/Cell': ', '.join(mo_list[:20]) or '(none)',
                    'Identifiers resolved':   len(identifiers),
                    'SiteRef cache':          cache_path or '(not set)',
                }

                # ── Step 4: export (per-cluster or combined) ──
                out_files = []
                if export_mode == 'Per-cluster' and 'Cluster' in df.columns:
                    prog(70, "Writing per-cluster files...")
                    groups = list(df.groupby('Cluster', sort=True))
                    for gi, (cl, sub) in enumerate(groups):
                        short = cluster_to_short(str(cl))
                        safe  = re.sub(r'[^A-Za-z0-9]+', '_', short).strip('_') or 'cluster'
                        fname = (f"RNO_{tech.upper()}_{period}_{safe}_"
                                 f"{d_start}_{d_end}_{ts_str}.xlsx")
                        fpath = os.path.join(EXPORTS_DIR, fname)
                        meta  = dict(base_meta)
                        meta['This file cluster'] = cl
                        meta['Rows in this file']  = len(sub)
                        _write_rno_excel(sub.reset_index(drop=True), fpath, kpis, meta=meta)
                        out_files.append(fpath)
                        logboth(f'  ✓ {cl}: {len(sub):,} rows → {fname}', 'info')
                        prog(70 + int(25 * (gi + 1) / max(1, len(groups))),
                             f"Wrote {gi+1}/{len(groups)} cluster files")
                    self._record_rno_history(out_files, tech, sel_clusters,
                                             sites, kpis, d_start, d_end, len(df))
                    prog(100, "Done")
                    self._msg_queue.put({
                        'type': 'rno_done', 'filepath': out_files[0] if out_files else None,
                        'files': out_files, 'row_count': len(df),
                        'warning': '' if out_files else 'No cluster groups to export.'})
                else:
                    prog(80, "Writing Excel...")
                    n_cl  = len(res.get('matched_clusters', []))
                    tag   = (re.sub(r'[^A-Za-z0-9]+', '_',
                                    cluster_to_short(res['matched_clusters'][0])).strip('_')
                             if n_cl == 1 else (f'{n_cl}clusters' if n_cl else 'custom'))
                    fname = (f"RNO_{tech.upper()}_{period}_{tag}_"
                             f"{d_start}_{d_end}_{ts_str}.xlsx")
                    fpath = os.path.join(EXPORTS_DIR, fname)
                    meta  = dict(base_meta)
                    meta['Rows'] = len(df)
                    _write_rno_excel(df.reset_index(drop=True), fpath, kpis, meta=meta)
                    out_files = [fpath]
                    logboth(f'Exported: {fpath}', 'ok')
                    self._record_rno_history(out_files, tech, sel_clusters,
                                             sites, kpis, d_start, d_end, len(df))
                    prog(100, "Done")
                    self._msg_queue.put({
                        'type': 'rno_done', 'filepath': fpath,
                        'files': out_files, 'row_count': len(df), 'warning': ''})

            except Exception as e:
                self._msg_queue.put({'type': 'rno_error',
                                     'text': f'{e}\n{traceback.format_exc()}'})

        threading.Thread(target=_run_query, daemon=True).start()

    def _record_rno_history(self, files, tech, clusters, sites, kpis,
                            d_start, d_end, row_count):
        """Append RNO export(s) to the export-history JSON (Tab 5)."""
        try:
            hist = load_export_history()
            for fp in files:
                hist.insert(0, {
                    'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'filename':     os.path.basename(fp),
                    'technology':   tech.upper(),
                    'sites':        (clusters or []) + (sites or []),
                    'kpis':         kpis or [],
                    'date_start':   d_start,
                    'date_end':     d_end,
                    'row_count':    row_count,
                    'output_path':  fp,
                })
            save_export_history(hist[:500])
        except Exception:
            pass

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 4 — EXPORT HISTORY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_history(self, parent):
        p = tk.Frame(parent, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        tk.Label(p, text="🕐  Export History", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,10))

        btns = tk.Frame(p, bg=C['bg']); btns.pack(fill='x', pady=(0,10))
        Win11Button(btns, text="↺  Refresh", command=self._refresh_history).pack(side='left')
        Win11Button(btns, text="Open Exports Folder",
                    command=lambda: self._open_folder(EXPORTS_DIR)).pack(side='left', padx=(8,0))

        # ── Backup / merge all built outputs ──────────────────────────────
        bk = SectionCard(p); bk.pack(fill='x', pady=(0, 10))
        bk_inn = self._card_inner(bk, pady=10)
        self._sec_hdr(bk_inn, '🗜  Backup all built outputs',
                      'Bundle exports, logs, config, siteref cache (+ optional '
                      'Parquet library) into one folder or .zip')
        bkr = tk.Frame(bk_inn, bg=C['card']); bkr.pack(fill='x', pady=(4, 4))
        self._bk_as_zip = tk.StringVar(value='zip')
        for val, lbl in (('zip', 'Zip (single .zip)'), ('folder', 'Folder (copy)')):
            tk.Radiobutton(bkr, text=lbl, variable=self._bk_as_zip, value=val,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        self._bk_heavy = tk.BooleanVar(value=False)
        tk.Checkbutton(bk_inn,
                       text='Include heavy stores (Parquet library + rno_index.db) '
                            '— larger backup',
                       variable=self._bk_heavy, bg=C['card'], fg=C['fg2'],
                       selectcolor=C['bg3'], activebackground=C['card'],
                       activeforeground=C['acc'], font=FONT_UIS).pack(anchor='w', pady=(0, 6))
        bkb = tk.Frame(bk_inn, bg=C['card']); bkb.pack(fill='x')
        Win11Button(bkb, accent=True, text='🗜  Create Backup',
                    command=self._run_backup).pack(side='left')
        self._bk_status = tk.Label(bkb, text='', bg=C['card'], fg=C['fg3'],
                                   font=FONT_UIS, anchor='w')
        self._bk_status.pack(side='left', padx=(12, 0))

        cols = ('Generated','Filename','Technology','Sites','KPIs','DateRange','Rows')
        self._hist_tree = ttk.Treeview(p, columns=cols, show='headings', height=20)
        widths = {'Generated':140,'Filename':260,'Technology':80,'Sites':100,'KPIs':140,'DateRange':130,'Rows':60}
        for c in cols:
            self._hist_tree.heading(c, text=c)
            self._hist_tree.column(c, width=widths.get(c,100), anchor='w')

        hs = ttk.Scrollbar(p, orient='vertical', command=self._hist_tree.yview)
        self._hist_tree.configure(yscrollcommand=hs.set)
        hs_h = ttk.Scrollbar(p, orient='horizontal', command=self._hist_tree.xview)
        self._hist_tree.configure(xscrollcommand=hs_h.set)
        self._hist_tree.pack(side='left', fill='both', expand=True)
        hs.pack(side='right', fill='y')
        hs_h.pack(side='bottom', fill='x')

        self._hist_tree.bind('<Double-1>', self._on_hist_double_click)
        self._refresh_history()

    def _refresh_history(self):
        for row in self._hist_tree.get_children():
            self._hist_tree.delete(row)
        hist = load_export_history()
        for h in hist:
            sites_str = ', '.join(h.get('sites',[])[:3])
            if len(h.get('sites',[])) > 3:
                sites_str += f" +{len(h['sites'])-3}"
            kpis_str  = ', '.join(h.get('kpis',[]))[:40]
            dr = f"{h.get('date_start','')} → {h.get('date_end','')}"
            self._hist_tree.insert('', 'end', values=(
                h.get('generated_at',''),
                h.get('filename',''),
                h.get('technology',''),
                sites_str,
                kpis_str,
                dr,
                h.get('row_count',''),
            ), tags=(h.get('output_path',''),))

    def _on_hist_double_click(self, e):
        item = self._hist_tree.focus()
        if not item: return
        tags = self._hist_tree.item(item, 'tags')
        if tags:
            fpath = tags[0]
            if os.path.isfile(fpath):
                if sys.platform == 'win32': os.startfile(fpath)
                else: os.system(f'xdg-open "{fpath}"')
            else:
                messagebox.showwarning("File not found", f"File not found:\n{fpath}")

    def _run_backup(self):
        """Bundle all built outputs into one folder/zip for backup."""
        dest = filedialog.askdirectory(title="Choose where to save the backup")
        if not dest:
            return
        sources = [
            ('exports',        EXPORTS_DIR),
            ('logs',           LOGS_DIR),
            ('config',         CONFIG_DIR),
            ('app_settings',   SETTINGS_PATH),
            ('export_history', HISTORY_PATH),
        ]
        cache = self._cache_path.get().strip()
        if cache and os.path.isfile(cache):
            sources.append(('siteref_cache', cache))
            # include the siteref CSV/XLSX sitting next to the cache, if any
            cdir = os.path.dirname(cache)
            for sib in ('safe_siteref_cell_level.csv', 'safe_siteref_cell_level.xlsx',
                        'qc_report.xlsx'):
                sp = os.path.join(cdir, sib)
                if os.path.isfile(sp):
                    sources.append(('siteref', sp))
        # PRS 5G outputs, if that tab has produced any this session
        prs_dir = getattr(self, '_prs_last_out_dir', '')
        if prs_dir and os.path.isdir(prs_dir):
            sources.append(('prs_5g', prs_dir))
        if self._bk_heavy.get():
            sources.append(('storage', STORAGE_DIR))

        as_zip = (self._bk_as_zip.get() == 'zip')
        self._bk_status.config(text='Backing up…', fg=C['acc'])
        self.update_idletasks()

        ts = datetime.now().strftime('%Y%m%d_%H%M%S')

        def _work():
            res = create_backup_bundle(dest, sources, as_zip=as_zip, timestamp=ts)
            self._msg_queue.put({'type': 'backup_done', 'res': res})

        threading.Thread(target=_work, daemon=True).start()

    def _on_backup_done(self, res):
        if not res.get('ok'):
            self._bk_status.config(text=f"✗ {res.get('error', 'Backup failed')}",
                                   fg=C['red'])
            messagebox.showerror("Backup failed",
                                 res.get('error', 'Unknown error'))
            return
        mb = res['total_bytes'] / (1024 * 1024)
        skipped = res.get('skipped', [])
        self._bk_status.config(
            text=f"✓ {res['n_files']} files, {mb:,.1f} MB", fg=C['grn'])
        msg = (f"Backup created:\n{res['output']}\n\n"
               f"{res['n_files']} files  ({mb:,.1f} MB)")
        if skipped:
            msg += "\n\nSkipped (not present): " + \
                   ', '.join(lbl for lbl, _ in skipped)
        if messagebox.askyesno("Backup complete", msg + "\n\nOpen folder?"):
            self._open_folder(os.path.dirname(res['output']))

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 5 — KPI DICTIONARY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_kpi(self, parent):
        p = tk.Frame(parent, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        tk.Label(p, text="📖  KPI Dictionary", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,10))

        btns = tk.Frame(p, bg=C['bg']); btns.pack(fill='x', pady=(0,10))
        Win11Button(btns, text="↺  Refresh", command=self._refresh_kpi_tab).pack(side='left')
        Win11Button(btns, text="📂  Open kpi_aliases.json",
                    command=lambda: self._open_file(KPI_JSON_PATH)).pack(side='left', padx=(8,0))
        Win11Button(btns, text="✓  Check vs Index",
                    command=self._check_kpi_vs_index).pack(side='left', padx=(8,0))

        cols = ('Alias','Technology','Aggregation','Unit','Direct Column(s)','Num Column(s)','In Index')
        self._kpi_tree = ttk.Treeview(p, columns=cols, show='headings', height=22)
        ws2 = {'Alias':100,'Technology':80,'Aggregation':110,'Unit':60,
               'Direct Column(s)':240,'Num Column(s)':200,'In Index':70}
        for c in cols:
            self._kpi_tree.heading(c, text=c)
            self._kpi_tree.column(c, width=ws2.get(c,100), anchor='w')
        ks = ttk.Scrollbar(p, orient='vertical', command=self._kpi_tree.yview)
        self._kpi_tree.configure(yscrollcommand=ks.set)
        ksh = ttk.Scrollbar(p, orient='horizontal', command=self._kpi_tree.xview)
        self._kpi_tree.configure(xscrollcommand=ksh.set)
        self._kpi_tree.pack(side='left', fill='both', expand=True)
        ks.pack(side='right', fill='y')
        ksh.pack(side='bottom', fill='x')

        self._kpi_tree.tag_configure('ok',  foreground=C['grn'])
        self._kpi_tree.tag_configure('na',  foreground=C['fg3'])
        self._kpi_tree.tag_configure('unk', foreground=C['yel'])
        self._refresh_kpi_tab()

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 7 — BUILD SITEREF
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_buildsiteref(self, parent):
        """Tab 7: Run build_safe_mocn_siteref_zmg_v11.py as subprocess."""
        # Per-tab message queue and state
        self._bs_msg_queue = queue.Queue()
        self._bs_last_output_dir = ''

        # FIX (missing scrollbar mirror bug — found via Site by Request audit):
        # this tab has 4 stacked SectionCards + a log widget, no Treeview/
        # Listbox providing its own scroll, and no ScrollableFrame — content
        # below the fold was unreachable on typical window sizes, same root
        # cause as the Site by Request tab.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "🏗  Build SiteRef",
                      "Run v11 SiteRef builder → safe_siteref_cell_level.csv")

        # ── Input directory ──────────────────────────────────────────────
        card_in = SectionCard(p); card_in.pack(fill='x', pady=(0, 8))
        inn = self._card_inner(card_in)

        row_in = tk.Frame(inn, bg=C['card']); row_in.pack(fill='x', pady=(0, 8))
        tk.Label(row_in, text="Input Dir  (EP JABO + GCell + Pairing files):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_in2 = tk.Frame(inn, bg=C['card']); row_in2.pack(fill='x', pady=(0, 4))
        self._bs_input_dir = tk.StringVar()
        Win11Entry(row_in2, textvariable=self._bs_input_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_in2, text="📂 Browse",
                    command=self._bs_pick_input).pack(side='right')

        row_out = tk.Frame(inn, bg=C['card']); row_out.pack(fill='x', pady=(0, 4))
        tk.Label(row_out, text="Output Dir  (siteref CSV/XLSX written here):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out2 = tk.Frame(inn, bg=C['card']); row_out2.pack(fill='x')
        self._bs_output_dir = tk.StringVar()
        Win11Entry(row_out2, textvariable=self._bs_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out2, text="📂 Browse",
                    command=self._bs_pick_output).pack(side='right')

        # ── Options ──────────────────────────────────────────────────────
        card_opt = SectionCard(p); card_opt.pack(fill='x', pady=(0, 8))
        opt_inn = self._card_inner(card_opt)
        self._sec_hdr(opt_inn, "Options")

        self._bs_write_xlsx        = tk.BooleanVar(value=False)
        self._bs_all_clusters      = tk.BooleanVar(value=False)
        self._bs_write_intermediate = tk.BooleanVar(value=False)

        for var, label in [
            (self._bs_write_xlsx,        "Write SiteRef XLSX  (in addition to CSV)"),
            (self._bs_all_clusters,      "All Clusters  (disable cluster filter)"),
            (self._bs_write_intermediate,"Write Intermediate Files  (debug norm CSVs)"),
        ]:
            tk.Checkbutton(opt_inn, text=label, variable=var,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(anchor='w', pady=(2, 0))

        # ── Detect files panel ───────────────────────────────────────────
        card_det = SectionCard(p); card_det.pack(fill='x', pady=(0, 8))
        det_inn = self._card_inner(card_det)
        det_top = tk.Frame(det_inn, bg=C['card']); det_top.pack(fill='x', pady=(0, 6))
        self._sec_hdr(det_top, "Detected Input Files")
        Win11Button(det_top, text="🔍 Detect Input Files",
                    command=self._bs_detect_files).pack(side='right')

        self._bs_detect_lbl = tk.Label(
            det_inn,
            text="Click 'Detect Input Files' to preview what v11 will use.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS,
            justify='left', anchor='w', wraplength=800)
        self._bs_detect_lbl.pack(fill='x')

        # ── Action buttons ───────────────────────────────────────────────
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn = self._card_inner(card_act)
        btn_row = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x')

        self._bs_run_btn = Win11Button(
            btn_row, accent=True,
            text="▶  Run Builder",
            command=self._bs_run_builder)
        self._bs_run_btn.pack(side='left')

        self._bs_load_btn = Win11Button(
            btn_row,
            text="📥  Load Result into App",
            command=self._bs_load_result)
        self._bs_load_btn.pack(side='left', padx=(12, 0))
        self._bs_load_btn.config(state='disabled')

        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._bs_output_dir.get() or BASE_DIR)
                    ).pack(side='right')

        # ── Progress bar ─────────────────────────────────────────────────
        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._bs_progress = ttk.Progressbar(
            prog_frame, mode='determinate', maximum=100)
        self._bs_progress.pack(fill='x')
        self._bs_status_lbl = tk.Label(
            prog_frame, text="", bg=C['bg'],
            fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._bs_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──────────────────────────────────────────────────────────
        log_card, self._bs_log = self._log_section(p, "📋  Builder Log", height=14)
        log_card.pack(fill='both', expand=True)

    def _bs_pick_input(self):
        d = filedialog.askdirectory(title="Select Input Directory (EP JABO + GCell)")
        if d:
            self._bs_input_dir.set(d)

    def _bs_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self._bs_output_dir.set(d)

    def _bs_log_write(self, text, kind='info'):
        """Append text to the builder log widget."""
        _log_append(self._bs_log, text.rstrip('\n'), kind)

    def _bs_detect_files(self):
        """Preview which files v11's detect_files() would pick up — no subprocess needed."""
        input_dir = self._bs_input_dir.get().strip()
        if not os.path.isdir(input_dir):
            self._bs_log_write('Input directory not found.', 'err')
            return

        patterns = {
            '4G GCell': [['4G', 'GCell'], ['4GGcell'], '4G Gcell'],
            '2G GCell': [['2G', 'GCell'], ['2G_GCell'], '2G GCell'],
            'EP JABO':  [['EP JABO', 'Complete'], 'EP JABO', 'Complete All Month'],
            'Pairing':  [['PAIRING JABO', 'SITELIST_ISD'], 'Pairing Jabo'],
        }

        try:
            files = os.listdir(input_dir)
        except Exception as e:
            self._bs_log_write(f'Cannot list directory: {e}', 'err')
            return

        lines = [f'\n--- Detected files in {input_dir} ---']
        found_all = True
        for label, pats in patterns.items():
            found = None
            for fname in files:
                fl = fname.upper()
                for pat in pats:
                    if isinstance(pat, list):
                        if all(p.upper() in fl for p in pat):
                            found = fname; break
                    else:
                        if pat.upper() in fl:
                            found = fname; break
                if found:
                    break
            status = found if found else 'NOT FOUND ⚠'
            if not found:
                found_all = False
            lines.append(f'  {label:12s}: {status}')
        lines.append('')

        summary = '\n'.join(lines)
        self._bs_detect_lbl.config(
            text='\n'.join(lines[1:]),
            fg=C['fg2'] if found_all else C['yel'])
        _log_clear(self._bs_log)
        self._bs_log_write(summary, 'info' if found_all else 'warn')

    def _bs_run_builder(self):
        """Launch v11 as subprocess, stream output to log in real time."""
        input_dir  = self._bs_input_dir.get().strip()
        output_dir = self._bs_output_dir.get().strip()

        if not os.path.isdir(input_dir):
            messagebox.showerror('Error', 'Input directory not found.')
            return
        if not output_dir:
            messagebox.showerror('Error', 'Output directory is required.')
            return
        if not os.path.isfile(BUILDER_SCRIPT):
            messagebox.showerror(
                'Error',
                f'Builder script not found:\n{BUILDER_SCRIPT}\n\n'
                'Ensure build_safe_mocn_siteref_zmg_v11.py is in the same '
                'folder as app_gui.py.')
            return

        cmd = [sys.executable, BUILDER_SCRIPT,
               '--input-dir',  input_dir,
               '--output-dir', output_dir]
        if self._bs_all_clusters.get():
            cmd.append('--all-clusters')
        if self._bs_write_xlsx.get():
            cmd.append('--write-siteref-xlsx')
        if self._bs_write_intermediate.get():
            cmd.append('--write-intermediate')

        _log_clear(self._bs_log)
        self._bs_log_write(f'Running: {" ".join(cmd)}\n', 'head')
        self._bs_progress['value'] = 0
        self._bs_status_lbl.config(text='Running...', fg=C['acc'])
        self._bs_run_btn.config(state='disabled')
        self._bs_load_btn.config(state='disabled')
        self._bs_last_output_dir = output_dir

        def _worker():
            try:
                proc = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True, bufsize=1)
                for line in proc.stdout:
                    self._bs_msg_queue.put(('log', line))
                proc.wait()
                if proc.returncode == 0:
                    self._bs_msg_queue.put(('done', output_dir))
                else:
                    self._bs_msg_queue.put(
                        ('error', f'Builder exited with code {proc.returncode}'))
            except Exception as e:
                self._bs_msg_queue.put(('error', str(e)))

        threading.Thread(target=_worker, daemon=True).start()
        self.after(100, self._bs_poll_queue)

    def _bs_poll_queue(self):
        """Drain _bs_msg_queue and update UI. Reschedule until done/error."""
        running = True
        try:
            while True:
                kind, payload = self._bs_msg_queue.get_nowait()
                if kind == 'log':
                    # Stream each line; detect progress hints from v11 output
                    line = payload.rstrip('\n')
                    tag = 'ok'  if line.startswith('✓') or '[OK]' in line else \
                          'err' if ('[ERROR]' in line or 'FAILED' in line) else \
                          'warn' if '[WARN]' in line else 'info'
                    _log_append(self._bs_log, line, tag)
                    # Rough progress: advance bar while running
                    cur = self._bs_progress['value']
                    if cur < 90:
                        self._bs_progress['value'] = cur + 0.5
                elif kind == 'done':
                    self._bs_progress['value'] = 100
                    self._bs_status_lbl.config(
                        text=f'✓ Build complete → {payload}', fg=C['grn'])
                    self._bs_run_btn.config(state='normal')
                    self._bs_load_btn.config(state='normal')   # AC-31
                    self._bs_log_write(
                        f'\n✓ Build finished. Output: {payload}', 'ok')
                    running = False
                elif kind == 'error':
                    self._bs_progress['value'] = 0
                    self._bs_status_lbl.config(
                        text=f'✗ Error: {payload}', fg=C['red'])
                    self._bs_run_btn.config(state='normal')
                    # Load button stays disabled on failure (AC-32)
                    self._bs_log_write(f'\n✗ {payload}', 'err')
                    running = False
        except Exception:
            pass  # queue empty
        if running:
            self.after(100, self._bs_poll_queue)

    def _bs_load_result(self):
        """Load v11 CSV into app: build JSON cache → set self._cache_path (AC-33–36)."""
        output_dir = self._bs_last_output_dir or self._bs_output_dir.get().strip()
        csv_path   = os.path.join(output_dir, 'safe_siteref_cell_level.csv')

        if not os.path.exists(csv_path):
            messagebox.showerror(
                'Error',
                f'safe_siteref_cell_level.csv not found in:\n{output_dir}')
            return

        self._bs_log_write(f'\nLoading siteref from: {csv_path}', 'info')
        try:
            result = load_safe_siteref_csv(csv_path, self._bs_msg_queue)
        except ValueError as e:
            self._bs_log_write(f'ERROR: {e}', 'err')
            messagebox.showerror('Schema Error', str(e))
            return
        except Exception as e:
            self._bs_log_write(f'ERROR reading CSV: {e}', 'err')
            messagebox.showerror('Load Error', str(e))
            return

        # Write JSON cache in same format as run_build_siteref() — AC-36
        cache = {
            '_meta': {
                'source':      os.path.basename(csv_path),
                'built_at':    time.strftime('%Y-%m-%d %H:%M:%S'),
                'n_entries':   result['n_rows'],
                'n_clusters':  len(result['clusters']),
                'n_aliases':   result['n_aliases'],
                'vendor_fallback': result['vendor_fallback_count'],
                'loader':      'load_safe_siteref_csv / v11',
                # FIX (MOCN-awareness gap): carry the per-cluster MOCN rollup
                # into the cache _meta so any tab that loads this cache (RNO
                # Request, Data Library, ...) can warn without needing Tab 8.
                'mocn_summary': result.get('mocn_summary', {}),
            },
            'lookup':        result['lookup'],
            'mo_to_cluster': result['mo_to_cluster'],
            'clusters':      result['clusters'],
        }
        cache_path = os.path.join(output_dir, 'safe_siteref_cache.json')
        try:
            with open(cache_path, 'w', encoding='utf-8') as f:
                # NOTE: No default= handler needed here.
                # load_safe_siteref_csv() reads CSV with
                # dtype=str + explicit pd.isna() guards, so
                # only str/int/None reach this dict.
                # If load_safe_siteref_csv is ever changed to
                # pass pd.Timestamp/set/ndarray into the
                # record dict, add default=str here.
                json.dump(cache, f, ensure_ascii=False,
                          separators=(',', ':'))
        except Exception as e:
            self._bs_log_write(f'ERROR writing cache: {e}', 'err')
            messagebox.showerror('Write Error', str(e))
            return

        # Point Tab 1 (Process CSV) at the new cache — AC-36
        self._cache_path.set(cache_path)

        vf = result['vendor_fallback_count']
        summary = (
            f"SiteRef loaded: {result['n_rows']} rows, "
            f"{len(result['lookup'])} lookup keys "
            f"({result['n_aliases']} aliases)"
            + (f", {vf} vendor_after fallback rows" if vf else "")
        )
        self._bs_log_write(f'\n✓ {summary}', 'ok')
        if vf:
            self._bs_log_write(
                f'  ⚠ {vf} rows: vendor_before blank → used vendor_after', 'warn')
        self._bs_log_write(
            f'  Cache: {cache_path}', 'info')
        self._bs_log_write(
            f'  Tab 1 cache_path updated → ready to run Process CSV.', 'ok')

        messagebox.showinfo(
            'SiteRef Loaded',
            f'{summary}\n\nCache written to:\n{cache_path}\n\n'
            f'Tab 1 Process CSV is now ready.')

    def _refresh_kpi_tab(self):
        for row in self._kpi_tree.get_children():
            self._kpi_tree.delete(row)
        kpis = load_kpi_aliases()
        for alias, cfg in kpis.items():
            direct = ', '.join(cfg.get('preferred_direct',[]))[:60]
            num    = ', '.join(cfg.get('fallback_numerator',[]))[:60]
            self._kpi_tree.insert('', 'end', values=(
                alias,
                cfg.get('technology',''),
                cfg.get('aggregation',''),
                cfg.get('unit',''),
                direct or '—',
                num or '—',
                '?',
            ), tags=('unk',))

    def _check_kpi_vs_index(self):
        try:
            conn   = _get_db_conn()
            sample = conn.execute("SELECT kpi_json FROM rno_index LIMIT 100").fetchall()
            conn.close()
            all_cols = set()
            for (kj,) in sample:
                try:
                    all_cols.update(json.loads(kj).keys())
                except Exception:
                    pass
            kpis = load_kpi_aliases()
            for item in self._kpi_tree.get_children():
                alias = self._kpi_tree.item(item, 'values')[0]
                cfg   = kpis.get(alias, {})
                direct = cfg.get('preferred_direct', [])
                num    = cfg.get('fallback_numerator', [])
                found  = any(c in all_cols for c in direct) or any(c in all_cols for c in num)
                tag    = 'ok' if found else 'na'
                status = 'Yes' if found else 'No'
                vals   = list(self._kpi_tree.item(item, 'values'))
                vals[-1] = status
                self._kpi_tree.item(item, values=vals, tags=(tag,))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _check_failed_files_on_startup(self):
        """Warn user about failed/interrupted imports from previous sessions."""
        try:
            conn = _get_db_conn()
            failed = conn.execute(
                "SELECT COUNT(*) FROM indexed_files WHERE status IN ('FAILED','INDEXING')"
            ).fetchone()[0]
            conn.close()
            if failed:
                _log_append(self._lib_log,
                    f"⚠  {failed} file(s) are in FAILED or interrupted INDEXING state "
                    f"from a previous session.\n"
                    f"   → Click 'Retry Failed' on the Data Library tab to re-import.", 'warn')
                self._scan_result_lbl.config(
                    text=(f"⚠  {failed} file(s) failed or were interrupted last session. "
                          f"Click  'Retry Failed'  to re-import."),
                    fg=C['yel'])
                # Populate lib stats so the user sees what's already indexed
                self._refresh_lib_stats()
        except Exception:
            pass

    # ═══════════════════════════════════════════════════════════════════════
    # CACHE STATUS
    # ═══════════════════════════════════════════════════════════════════════

    def _refresh_cache_status(self):
        cp = self._cache_path.get().strip()
        if cp and os.path.isfile(cp):
            try:
                _, _, _, meta = load_cache(cp)
                ne = meta.get('n_entries','?')
                nc = meta.get('n_clusters','?')
                ba = meta.get('built_at','?')
                sr = meta.get('source','')
                ne_fmt = f"{ne:,}" if isinstance(ne, int) else str(ne)
                self._csi.config(text="✓", fg=C['grn'])
                self._cst.config(text=f"Cache ready  —  {ne_fmt} entries, {nc} clusters", fg=C['grn'])
                self._css.config(text=f"Source: {sr}  •  Built: {ba}", fg=C['fg3'])
            except Exception as e:
                self._csi.config(text="✗", fg=C['red'])
                self._cst.config(text="Cache invalid!", fg=C['red'])
                self._css.config(text=str(e)[:120], fg=C['fg3'])
        else:
            self._csi.config(text="○", fg=C['fg3'])
            self._cst.config(text="Cache not configured", fg=C['fg2'])
            self._css.config(text="Click 'Setup from Excel' to build cache", fg=C['fg3'])
        # Keep TQL tab cache label in sync
        self._tql_refresh_cache_label()

    # ── Pickers ───────────────────────────────────────────────────────────

    def _open_setup(self):
        def on_done(json_path, xlsx_path):
            self._cache_path.set(json_path)
            self._xlsx_path = xlsx_path
            self._autosave()
            self._refresh_cache_status()
        SiterefSetupDialog(self, on_done, self._xlsx_path, self._cache_path.get())

    def _pick_cache_json(self):
        p = filedialog.askopenfilename(
            title="Select siteref_cache.json",
            filetypes=[("JSON Cache", "*.json"), ("All files", "*.*")])
        if p:
            self._cache_path.set(p)
            self._refresh_cache_status()

    def _pick_input(self):
        p = filedialog.askdirectory(title="Select Input Folder")
        if p: self._input_dir.set(p)

    def _pick_output(self):
        p = filedialog.askdirectory(title="Select Output Folder")
        if p: self._output_dir.set(p)

    def _pick_5g_csv(self):
        p = filedialog.askopenfilename(
            title="Select 5G Raw CSV File",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._5g_csv_path.set(p)
            self._detect_source_files()

    def _pick_5g_rinjani(self):
        p = filedialog.askopenfilename(
            title="Select Rinjani Excel File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if p: self._5g_rinjani_path.set(p)

    def _detect_source_files(self):
        input_dir = self._input_dir.get().strip()
        no_folder = not input_dir or not os.path.isdir(input_dir)
        if no_folder:
            self._src_2g_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_xl_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_sf_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_5g_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            return

        csvs = find_csvs(input_dir)  # no log_fn needed for UI scan

        def _period_hint(fpath):
            """Quick period detection for display — peek first 20 rows only."""
            if not fpath:
                return ''
            try:
                s = pd.read_csv(fpath, nrows=20, usecols=['Time'],
                                encoding='utf-8', on_bad_lines='skip')
            except Exception:
                try:
                    s = pd.read_csv(fpath, nrows=20, usecols=['Time'],
                                    encoding='latin-1', on_bad_lines='skip')
                except Exception:
                    return ''
            pt = detect_period_type(s, filename=fpath)
            return f'  [{pt}]'

        # Update 2G label
        if csvs['2g']:
            hint = _period_hint(csvs['2g'])
            self._src_2g_lbl.config(
                text=f"✓  {os.path.basename(csvs['2g'])}{hint}", fg=C['grn'])
        else:
            self._src_2g_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 4G XL label
        if csvs['4g_xl']:
            hint = _period_hint(csvs['4g_xl'])
            self._src_xl_lbl.config(
                text=f"✓  {os.path.basename(csvs['4g_xl'])}{hint}", fg=C['grn'])
        else:
            self._src_xl_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 4G SF label
        if csvs['4g_sf']:
            hint = _period_hint(csvs['4g_sf'])
            self._src_sf_lbl.config(
                text=f"✓  {os.path.basename(csvs['4g_sf'])}{hint}", fg=C['grn'])
        else:
            self._src_sf_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 5G label — auto-detect from the SAME input folder unless the
        # user set an explicit override in ③½.
        csv_5g = self._5g_csv_path.get().strip()
        auto_5g = None
        if not csv_5g:
            auto_5g = find_5g_csv(input_dir)
            if auto_5g:
                self._5g_csv_path.set(auto_5g)   # unify: one folder for 2G/4G/5G
        csv_5g = self._5g_csv_path.get().strip()
        if csv_5g and os.path.isfile(csv_5g):
            tag = '  (auto from folder)' if auto_5g else ''
            self._src_5g_lbl.config(
                text=f"✓  {os.path.basename(csv_5g)}{tag}", fg=C['grn'])
        elif csv_5g:
            self._src_5g_lbl.config(text='✗  File not found', fg=C['red'])
        else:
            self._src_5g_lbl.config(text='—  (no 5G CSV in folder)', fg=C['fg3'])

        # Auto-detect Rinjani workbook (input folder first, then REFERENCE) if
        # 5G data is present and the user hasn't chosen one yet.
        if csv_5g and os.path.isfile(csv_5g) and not self._5g_rinjani_path.get().strip():
            ref_dir  = os.path.join(BASE_DIR, 'REFERENCE')
            og5_dir  = os.path.join(ref_dir, 'object_groups(5G)')
            rj = find_rinjani_xlsx(input_dir, og5_dir, ref_dir)
            if rj:
                self._5g_rinjani_path.set(rj)

    def _open_output(self):
        d = self._output_dir.get().strip()
        if not d or not os.path.isdir(d):
            _log_append(self._proc_log, "⚠ Output folder not selected or doesn't exist.", 'warn')
            return
        self._open_folder(d)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 8 — PRE/POST MOCN LOOKUP
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_mocn_lookup(self, parent):
        """Tab 8: Vectorized Pre/Post MOCN period resolution against v11 siteref."""
        self._mp_msg_queue = queue.Queue()

        # FIX (missing scrollbar mirror bug — found via Site by Request
        # audit): this is the exact layout Site by Request was modeled
        # after (5 stacked SectionCards + log), so it had the identical gap.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "📡  Pre/Post MOCN Lookup",
                      "Resolve vendor/cluster by temporal period against safe_siteref_cell_level.csv")

        # ── Input CSV ────────────────────────────────────────────────────
        card_csv = SectionCard(p); card_csv.pack(fill='x', pady=(0, 8))
        inn_csv  = self._card_inner(card_csv)

        tk.Label(inn_csv, text="Raw CSV  (2G / 4G XL / 4G SF — same format as Tab 1):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_csv = tk.Frame(inn_csv, bg=C['card']); row_csv.pack(fill='x', pady=(0, 8))
        self._mp_csv_path = tk.StringVar()
        Win11Entry(row_csv, textvariable=self._mp_csv_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_csv, text="📂 Browse",
                    command=self._mp_pick_csv).pack(side='right')

        tk.Label(inn_csv, text="SiteRef CSV  (safe_siteref_cell_level.csv from v11 builder):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_sr = tk.Frame(inn_csv, bg=C['card']); row_sr.pack(fill='x', pady=(0, 4))
        self._mp_siteref_path = tk.StringVar()
        Win11Entry(row_sr, textvariable=self._mp_siteref_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_sr, text="📂 Browse",
                    command=self._mp_pick_siteref).pack(side='right')

        # Autofill from Tab 7's last successful build
        tk.Label(inn_csv,
                 text="💡 'Browse' SiteRef defaults to Tab 7 output — or paste path directly.",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(anchor='w', pady=(2, 0))

        # ── Output dir ───────────────────────────────────────────────────
        card_out = SectionCard(p); card_out.pack(fill='x', pady=(0, 8))
        inn_out  = self._card_inner(card_out)
        tk.Label(inn_out, text="Output Dir:",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out = tk.Frame(inn_out, bg=C['card']); row_out.pack(fill='x')
        self._mp_output_dir = tk.StringVar(value=str(EXPORTS_DIR))
        Win11Entry(row_out, textvariable=self._mp_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out, text="📂 Browse",
                    command=self._mp_pick_output).pack(side='right')

        # ── Period legend ────────────────────────────────────────────────
        card_leg = SectionCard(p); card_leg.pack(fill='x', pady=(0, 8))
        leg_inn  = self._card_inner(card_leg)
        self._sec_hdr(leg_inn, "Period Assignment Rules")
        legend = (
            "before            Time < mocn_datetime  →  vendor_before, old_cluster,  qc_flag=–\n"
            "after             Time ≥ mocn_datetime AND status=DONE  →  vendor_after, cluster,  qc_flag=–\n"
            "transition        Time ≥ mocn_datetime AND status≠DONE  →  vendor_after, cluster,  qc_flag=TRANSITION_UNCONFIRMED\n"
            "no_mocn_date      In siteref but mocn_datetime blank  →  vendor_before (fallback),  qc_flag=NO_MOCN_DATE\n"
            "unresolved        MOEntity not in siteref  →  None, None,  qc_flag=NO_SITEREF"
        )
        tk.Label(leg_inn, text=legend, bg=C['card'], fg=C['fg3'],
                 font=FONT_MONO, justify='left', anchor='w').pack(fill='x')

        # ── Run button + progress ─────────────────────────────────────────
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn  = self._card_inner(card_act)
        btn_row  = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x', pady=(0, 6))

        self._mp_run_btn = Win11Button(
            btn_row, accent=True,
            text="▶  Run MOCN Lookup",
            command=self._mp_run)
        self._mp_run_btn.pack(side='left')

        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._mp_output_dir.get() or EXPORTS_DIR)
                    ).pack(side='right')

        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._mp_progress = ttk.Progressbar(
            prog_frame, mode='determinate', maximum=100)
        self._mp_progress.pack(fill='x')
        self._mp_status_lbl = tk.Label(
            prog_frame, text="", bg=C['bg'], fg=C['fg3'],
            font=FONT_UIS, anchor='w')
        self._mp_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──────────────────────────────────────────────────────────
        log_card, self._mp_log = self._log_section(p, "📋  MOCN Lookup Log", height=12)
        log_card.pack(fill='both', expand=True)

    # ── Tab 8 helpers ────────────────────────────────────────────────────

    def _mp_pick_csv(self):
        p = filedialog.askopenfilename(
            title="Select Raw CSV",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._mp_csv_path.set(p)

    def _mp_pick_siteref(self):
        # Default to Tab 7's last output dir if available
        init_dir = (
            self._bs_last_output_dir
            if hasattr(self, '_bs_last_output_dir') and
               os.path.isdir(self._bs_last_output_dir)
            else str(EXPORTS_DIR)
        )
        p = filedialog.askopenfilename(
            title="Select safe_siteref_cell_level.csv",
            initialdir=init_dir,
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._mp_siteref_path.set(p)

    def _mp_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self._mp_output_dir.set(d)

    def _mp_run(self):
        """Validate inputs then launch worker thread."""
        csv_path    = self._mp_csv_path.get().strip()
        siteref_path= self._mp_siteref_path.get().strip()
        output_dir  = self._mp_output_dir.get().strip()

        if not csv_path or not os.path.isfile(csv_path):
            messagebox.showerror('Error', 'Raw CSV not found.'); return
        if not siteref_path or not os.path.isfile(siteref_path):
            messagebox.showerror('Error',
                'safe_siteref_cell_level.csv not found.\n'
                'Run Tab 7 Build SiteRef first, or browse to the file.'); return
        if not output_dir:
            messagebox.showerror('Error', 'Output directory required.'); return

        _log_clear(self._mp_log)
        self._mp_progress['value'] = 0
        self._mp_status_lbl.config(text='Running...', fg=C['acc'])
        self._mp_run_btn.config(state='disabled')

        threading.Thread(
            target=_mp_run_worker,
            args=(csv_path, siteref_path, output_dir, self._mp_msg_queue),
            daemon=True).start()
        self.after(150, self._mp_poll_queue)

    def _mp_poll_queue(self):
        """Drain _mp_msg_queue and update UI. Reschedule until done/error."""
        running = True
        try:
            while True:
                msg = self._mp_msg_queue.get_nowait()
                mtype = msg.get('type', '')
                if mtype == 'mp_log':
                    _log_append(self._mp_log,
                                msg.get('text', ''), msg.get('kind', 'info'))
                elif mtype == 'mp_prog':
                    self._mp_progress['value'] = msg.get('pct', 0)
                    lbl = msg.get('label', '')
                    if lbl:
                        self._mp_status_lbl.config(text=lbl, fg=C['fg2'])
                elif mtype == 'mp_done':
                    self._mp_progress['value'] = 100
                    rows = msg.get('rows', 0)
                    path = msg.get('path', '')
                    self._mp_status_lbl.config(
                        text=f'✓ Done — {rows:,} rows → {os.path.basename(path)}',
                        fg=C['grn'])
                    self._mp_run_btn.config(state='normal')
                    running = False
                elif mtype == 'mp_error':
                    self._mp_progress['value'] = 0
                    self._mp_status_lbl.config(text='✗ Error — see log', fg=C['red'])
                    _log_append(self._mp_log,
                                msg.get('text', 'Unknown error'), 'err')
                    self._mp_run_btn.config(state='normal')
                    running = False
        except Exception:
            pass  # queue empty
        if running:
            self.after(150, self._mp_poll_queue)

    def _build_tab_site_request(self, parent):
        """Tab 9: ad-hoc RNO 'Site by Request' — see run_site_request_processing()
        docstring. NOT part of the daily Tab 1 pipeline: for sites RNO asks
        about that XL Smartfren may not even operate (e.g. site pairing),
        so they're legitimately absent from siteref rather than a data gap
        to fix. Backfills '(4G eNodeB FDD)MSC' for 4G XL only, from a
        manually-identified MOEntity→Site mapping — output schema is
        otherwise identical to Tab 1 (HEADERS_4G / 2G headers unchanged)."""
        self._sbr_msg_queue = queue.Queue()

        # FIX (missing scrollbar): this tab's content (explanation + paste
        # box + label + cache + input/output + run + log) is taller than
        # most window sizes — everything below the fold was previously
        # unreachable. Same ScrollableFrame used by other tall tabs (RNO
        # Request, Build SiteRef, ...).
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "🎯  Site by Request",
                      "Ad-hoc RNO request for sites outside the daily pipeline — "
                      "fills in Site (MSC) manually for 4G XL rows siteref can't resolve")

        # ── Explanation ──
        card_info = SectionCard(p); card_info.pack(fill='x', pady=(0, 8))
        info_inn  = self._card_inner(card_info)
        tk.Label(info_inn, bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 justify='left', anchor='w', wraplength=800, text=(
            "Use this when RNO asks for KPI on a site that Tab 1/2 reports "
            "\"Site not in siteref\" for (often site pairing — not operated by "
            "XL Smartfren, so it's genuinely out of scope for the master "
            "siteref, not a bug to fix there). Pull the raw data by MSC "
            "filter in PMOWS as usual, identify which MOEntity belong to "
            "each requested Site, and paste the mapping below. This only "
            "fills '(4G eNodeB FDD)MSC' for 4G XL rows siteref left blank — "
            "2G and 4G SF already get their Site from elsewhere and are "
            "untouched. Every row is kept regardless of match status; there "
            "is no cluster grouping — output is one combined file per tech."
        )).pack(fill='x')

        # ── Site → MOEntity paste ──
        card_paste = SectionCard(p); card_paste.pack(fill='both', pady=(0, 8))
        paste_inn  = self._card_inner(card_paste)
        tk.Label(paste_inn, bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w',
                 text="Paste Site + MOEntity (one Site code per line, followed by its MOEntity lines):"
                 ).pack(anchor='w', pady=(0, 4))
        tk.Label(paste_inn, bg=C['card'], fg=C['fg3'], font=FONT_TINY, anchor='w', justify='left',
                 text=("Example:\n"
                       "JAW-JB-CBI-0568\nJK4G18_4438379E_4\nJK4G18_4438379E_5\n\n"
                       "JAW-JB-CBI-0130\n...\n"
                       "(no special \"Site:\" label needed — a line matching the "
                       "XX-XX-XXX-#### pattern is auto-detected as a Site header)")
                 ).pack(anchor='w', pady=(0, 6))
        self._sbr_paste_text = tk.Text(paste_inn, height=10, bg=C['bg2'], fg=C['fg'],
                                       insertbackground=C['fg'], font=FONT_MONO,
                                       relief='flat', wrap='none')
        self._sbr_paste_text.pack(fill='both', expand=True, pady=(0, 6))
        self._sbr_parse_lbl = tk.Label(paste_inn, text="Not parsed yet.",
                                       bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._sbr_parse_lbl.pack(anchor='w')
        Win11Button(paste_inn, text="🔎 Parse mapping",
                    command=self._sbr_parse_mapping).pack(anchor='w', pady=(6, 0))

        # ── Request label ──
        card_lbl = SectionCard(p); card_lbl.pack(fill='x', pady=(0, 8))
        lbl_inn  = self._card_inner(card_lbl)
        tk.Label(lbl_inn, text="Request Label  (used in output filename):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        self._sbr_request_label = tk.StringVar(value='SiteRequest')
        Win11Entry(lbl_inn, textvariable=self._sbr_request_label).pack(
            fill='x', ipady=5)

        # ── SiteRef cache ──
        card_cache = SectionCard(p); card_cache.pack(fill='x', pady=(0, 8))
        cache_inn  = self._card_inner(card_cache)
        tk.Label(cache_inn, text="SiteRef Cache  (normal lookup still runs for matched sites):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_cache = tk.Frame(cache_inn, bg=C['card']); row_cache.pack(fill='x')
        self._sbr_cache_path = tk.StringVar(value=self._cache_path.get())
        Win11Entry(row_cache, textvariable=self._sbr_cache_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_cache, text="📂 Browse",
                    command=self._sbr_pick_cache).pack(side='right')

        # ── Input / Output dirs ──
        card_io = SectionCard(p); card_io.pack(fill='x', pady=(0, 8))
        io_inn  = self._card_inner(card_io)
        tk.Label(io_inn, text="Input Folder  (raw 2G / 4G XL / 4G SF CSV for this request):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_in = tk.Frame(io_inn, bg=C['card']); row_in.pack(fill='x', pady=(0, 8))
        self._sbr_input_dir = tk.StringVar()
        Win11Entry(row_in, textvariable=self._sbr_input_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_in, text="📂 Browse",
                    command=self._sbr_pick_input).pack(side='right')

        tk.Label(io_inn, text="Output Folder:",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out = tk.Frame(io_inn, bg=C['card']); row_out.pack(fill='x')
        self._sbr_output_dir = tk.StringVar(value=str(EXPORTS_DIR))
        Win11Entry(row_out, textvariable=self._sbr_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out, text="📂 Browse",
                    command=self._sbr_pick_output).pack(side='right')

        # ── Run ──
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn  = self._card_inner(card_act)
        btn_row  = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x', pady=(0, 6))
        self._sbr_run_btn = Win11Button(
            btn_row, accent=True, text="▶  Process Site Request",
            command=self._sbr_run)
        self._sbr_run_btn.pack(side='left')
        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._sbr_output_dir.get() or EXPORTS_DIR)
                    ).pack(side='right')

        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._sbr_progress = ttk.Progressbar(prog_frame, mode='determinate', maximum=100)
        self._sbr_progress.pack(fill='x')
        self._sbr_status_lbl = tk.Label(prog_frame, text="", bg=C['bg'], fg=C['fg3'],
                                        font=FONT_UIS, anchor='w')
        self._sbr_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──
        log_card, self._sbr_log = self._log_section(p, "📋  Site Request Log", height=10)
        log_card.pack(fill='both', expand=True)

        self._sbr_mapping = {}

    # ── Tab 9 helpers ────────────────────────────────────────────────────

    def _sbr_parse_mapping(self):
        text = self._sbr_paste_text.get('1.0', 'end')
        mapping = parse_site_moentity_paste(text)
        self._sbr_mapping = mapping
        if not mapping:
            self._sbr_parse_lbl.config(
                text="⚠ No MOEntity parsed — check the paste format.", fg=C['yel'])
            return
        n_sites = len(set(mapping.values()))
        self._sbr_parse_lbl.config(
            text=f"✓ Parsed {len(mapping):,} MOEntity across {n_sites} site(s).",
            fg=C['grn'])

    def _sbr_pick_cache(self):
        p = filedialog.askopenfilename(
            title="Select SiteRef Cache (.json)",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")])
        if p:
            self._sbr_cache_path.set(p)

    def _sbr_pick_input(self):
        d = filedialog.askdirectory(title="Select Input Folder")
        if d:
            self._sbr_input_dir.set(d)

    def _sbr_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Folder")
        if d:
            self._sbr_output_dir.set(d)

    def _sbr_run(self):
        # Always re-parse right before running, so an edited paste that was
        # never re-clicked through "Parse mapping" doesn't silently run stale.
        self._sbr_parse_mapping()

        cache_path = self._sbr_cache_path.get().strip()
        input_dir  = self._sbr_input_dir.get().strip()
        output_dir = self._sbr_output_dir.get().strip()
        label      = self._sbr_request_label.get().strip() or 'SiteRequest'

        if not cache_path or not os.path.isfile(cache_path):
            messagebox.showerror('Error', 'SiteRef cache (.json) not found.'); return
        if not input_dir or not os.path.isdir(input_dir):
            messagebox.showerror('Error', 'Input folder not found.'); return
        if not output_dir:
            messagebox.showerror('Error', 'Output folder required.'); return
        if not self._sbr_mapping:
            if not messagebox.askyesno(
                'No manual mapping parsed',
                "No Site/MOEntity mapping was parsed from the paste box.\n\n"
                "Processing will still run normally (siteref lookup only) — "
                "any 4G XL row siteref can't resolve will be left blank, same "
                "as Tab 1. Continue without a manual mapping?"):
                return

        _log_clear(self._sbr_log)
        self._sbr_progress['value'] = 0
        self._sbr_status_lbl.config(text='Running...', fg=C['acc'])
        self._sbr_run_btn.config(state='disabled')

        threading.Thread(
            target=run_site_request_processing,
            args=(cache_path, input_dir, output_dir, self._sbr_msg_queue,
                 label, dict(self._sbr_mapping)),
            daemon=True).start()
        self.after(150, self._sbr_poll_queue)

    def _sbr_poll_queue(self):
        running = True
        try:
            while True:
                msg = self._sbr_msg_queue.get_nowait()
                mtype = msg.get('type', '')
                if mtype == 'log':
                    _log_append(self._sbr_log, msg.get('text', ''), msg.get('kind', 'info'))
                elif mtype == 'progress':
                    self._sbr_progress['value'] = msg.get('pct', 0)
                    lbl = msg.get('label', '')
                    if lbl:
                        self._sbr_status_lbl.config(text=lbl, fg=C['fg2'])
                elif mtype == 'done':
                    self._sbr_progress['value'] = 100
                    summary = msg.get('summary', [])
                    total_rows = sum(s.get('rows', 0) for s in summary)
                    self._sbr_status_lbl.config(
                        text=f"✓ Done — {total_rows:,} rows across {len(summary)} file(s)",
                        fg=C['grn'])
                    self._sbr_run_btn.config(state='normal')
                    running = False
                elif mtype == 'error':
                    self._sbr_progress['value'] = 0
                    self._sbr_status_lbl.config(text='✗ Error — see log', fg=C['red'])
                    _log_append(self._sbr_log, msg.get('text', 'Unknown error'), 'err')
                    self._sbr_run_btn.config(state='normal')
                    running = False
        except Exception:
            pass
        if running:
            self.after(150, self._sbr_poll_queue)

    def _open_logs(self):
        self._open_folder(LOGS_DIR)

    def _open_folder(self, d):
        if sys.platform == 'win32': os.startfile(d)
        elif sys.platform == 'darwin': os.system(f'open "{d}"')
        else: os.system(f'xdg-open "{d}"')

    def _open_file(self, fpath):
        if not os.path.isfile(fpath):
            messagebox.showwarning("File not found", f"{fpath}")
            return
        self._open_folder(os.path.dirname(fpath))

    # ── Validation ────────────────────────────────────────────────────────

    def _validate(self):
        errors = []
        cp = self._cache_path.get().strip()
        ip = self._input_dir.get().strip()
        op = self._output_dir.get().strip()
        if not cp:
            errors.append("• Siteref Cache not configured (Step 1)\n  → Click 'Setup from Excel'")
        elif not os.path.isfile(cp):
            errors.append(f"• Cache file not found:\n  {cp}")
        elif not cp.lower().endswith('.json'):
            errors.append("• Cache file must be .json format")
        if not ip:
            errors.append("• Input Folder not selected (Step 2)")
        elif not os.path.isdir(ip):
            errors.append(f"• Input folder not found:\n  {ip}")
        if not op:
            errors.append("• Output Folder not selected (Step 3)")
        # 5G validation — only if 5G CSV is set
        csv5 = self._5g_csv_path.get().strip()
        if csv5:
            if not os.path.isfile(csv5):
                errors.append(f"• 5G CSV file not found:\n  {csv5}")
            rj5 = self._5g_rinjani_path.get().strip()
            if not rj5:
                errors.append("• Rinjani Excel path is required when 5G CSV is set (Step ③½)")
            elif not os.path.isfile(rj5):
                errors.append(f"• Rinjani Excel not found:\n  {rj5}")
        return errors

    # ── Run ───────────────────────────────────────────────────────────────

    def _start_run(self):
        if self._is_running: return
        errors = self._validate()
        if errors:
            messagebox.showerror("Complete Configuration",
                "Some fields are not filled:\n\n" + "\n".join(errors))
            return
        self._is_running = True
        self._jobs_done  = 0
        self._total_jobs = 0
        self._t_start    = time.time()
        self._btn_run.config(text="⏳  Processing...", state='disabled')
        self._pbar_cur['value'] = 0
        self._pbar_overall['value'] = 0
        self._lbl_task.config(text="Starting...", fg=C['acc'])
        self._lbl_jobs.config(text="0 / 0 jobs")
        _log_clear(self._proc_log)
        _log_append(self._proc_log, "═" * 64, 'head')
        _log_append(self._proc_log,
            f"  Run: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"Output Split Mode: {self._date_mode.get()}", 'head')
        _log_append(self._proc_log, "═" * 64, 'head')

        # ── 2G/4G thread ──
        threading.Thread(
            target=run_processing,
            args=(self._cache_path.get().strip(),
                  self._input_dir.get().strip(),
                  self._output_dir.get().strip(),
                  self._msg_queue,
                  self._date_mode.get()),
            kwargs={'no_split': self.no_split_var.get(),
                    'siteref_mode': self._siteref_mode.get()},
            daemon=True).start()

        # ── 5G thread (only if configured) ──
        csv5  = self._5g_csv_path.get().strip()
        rj5   = self._5g_rinjani_path.get().strip()
        lv5   = self._5g_export_level.get()
        out5  = self._output_dir.get().strip()
        if csv5 and rj5 and os.path.isfile(csv5) and os.path.isfile(rj5):
            threading.Thread(
                target=run_5g_processing,
                args=(csv5, rj5, out5, lv5, self._msg_queue),
                daemon=True).start()

    # ── Queue polling ─────────────────────────────────────────────────────

    def _poll_queue(self):
        try:
            while True:
                msg = self._msg_queue.get_nowait()
                t = msg['type']

                # ── Processor messages ──
                if t == 'log':
                    _log_append(self._proc_log, msg['text'], msg.get('kind','info'))
                elif t == 'progress':
                    self._pbar_cur['value'] = msg['pct']
                    self._lbl_task.config(text=msg.get('label',''))
                    elapsed = time.time() - self._t_start
                    if msg['pct'] > 3:
                        rem = max(0, elapsed/(msg['pct']/100) - elapsed)
                        m, s = divmod(int(rem), 60)
                        self._lbl_eta.config(text=f"ETA {m}m {s:02d}s" if m else f"ETA {s}s")
                elif t == 'total_jobs':
                    self._total_jobs = msg['count']
                    self._pbar_overall.config(maximum=max(1, self._total_jobs))
                    self._lbl_jobs.config(text=f"0 / {self._total_jobs} jobs")
                elif t == 'job_done':
                    self._jobs_done += 1
                    self._pbar_overall['value'] = self._jobs_done
                    self._lbl_jobs.config(text=f"{self._jobs_done} / {self._total_jobs} jobs")
                elif t == 'done':
                    self._on_done(msg)
                elif t == 'error':
                    self._on_error(msg['text'])

                # ── Library messages ──
                elif t == 'lib_log':
                    _log_append(self._lib_log, msg['text'], msg.get('kind','info'))
                elif t == 'lib_prog':
                    self._lib_pbar['value'] = msg['pct']
                    self._lib_lbl.config(text=msg.get('label',''))
                elif t == 'lib_scan_done':
                    result = msg['result']
                    self._scan_result = result
                    nn = len(result.get('new', []))
                    nc = len(result.get('changed', []))
                    nu = len(result.get('unchanged', []))
                    nm = len(result.get('missing', []))
                    scan_txt = (
                        f"✓ Scan complete   "
                        f"New: {nn}   Changed: {nc}   "
                        f"Unchanged: {nu}   Missing/deleted: {nm}\n"
                    )
                    if nn + nc > 0:
                        scan_txt += f"→ Click 'Import New / Changed' to import {nn+nc} file(s)."
                        self._scan_result_lbl.config(text=scan_txt, fg=C['yel'])
                    else:
                        scan_txt += "→ All files are up to date. Nothing to import."
                        self._scan_result_lbl.config(text=scan_txt, fg=C['grn'])
                    self._lib_lbl.config(text=f"Scan done: {nn} new, {nc} changed, {nu} unchanged")
                elif t == 'lib_done':
                    nf = msg['total_files']
                    nr = msg['total_rows']
                    ns = msg.get('skipped', 0)
                    nfail = msg.get('failed', 0)
                    summary = f"✓ Import done: {nf} imported, {ns} skipped"
                    if nfail:
                        summary += f", {nfail} failed"
                    _log_append(self._lib_log, f"\n{summary}  ({nr:,} rows)", 'ok')
                    self._lib_lbl.config(text=f"Done: {nf} files, {nr:,} rows")
                    self._refresh_lib_stats()
                elif t == 'lib_error':
                    _log_append(self._lib_log, f"✗ Error: {msg['text']}", 'err')

                # ── RNO messages ──
                elif t == 'rno_log':
                    _log_append(self._rno_log, msg['text'], msg.get('kind','info'))
                elif t == 'rno_prog':
                    self._rno_pbar['value'] = msg['pct']
                    self._rno_status.config(text=msg.get('label',''))
                elif t == 'rno_done':
                    self._on_rno_done(msg)
                elif t == 'rno_error':
                    _log_append(self._rno_log, f"✗ Error:\n{msg['text']}", 'err')
                    self._rno_status.config(text="Error", fg=C['red'])
                    self._rno_pbar['value'] = 0

                # ── Backup message ──
                elif t == 'backup_done':
                    self._on_backup_done(msg['res'])

                # ── 5G messages ──
                elif t == '5g_done':
                    report = msg.get('report', {})
                    n_files = report.get('n_output_files', 0)
                    n_unmat = report.get('n_unmatched', 0)
                    lv      = report.get('export_level', '')
                    _log_append(self._proc_log,
                        f"\n✓ 5G Processing done: {n_files} file(s) exported  "
                        f"[{lv}]  |  Rinjani misses: {n_unmat:,} rows", 'ok')
                    self._lbl_task.config(text="✓  5G Done!", fg=C['grn'])
                    # Update completeness summary with 5G info
                    rep_data = getattr(self, '_last_rep_data', {}) or {}
                    rep_data['n_5g_files']     = n_files
                    rep_data['n_5g_unmatched'] = n_unmat
                    self._last_rep_data = rep_data
                    self._update_completeness_gui(rep_data)
                elif t == '5g_error':
                    _log_append(self._proc_log,
                        f"\n✗ 5G Processing error:\n{msg['text']}", 'err')

        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    def _on_done(self, msg):
        elapsed  = msg['elapsed']
        summary  = msg['summary']
        out_dir  = msg.get('out_dir', self._output_dir.get())
        rep_data = msg.get('report_data', {})
        m, s     = divmod(int(elapsed), 60)
        ok_count = sum(1 for r in summary if r['status'] == 'OK')
        fail_cnt = len(summary) - ok_count

        self._pbar_cur['value']     = 100
        self._pbar_overall['value'] = self._total_jobs
        self._lbl_task.config(text="✓  Done!", fg=C['grn'])
        self._lbl_eta.config(text=f"{m}m {s:02d}s")

        _log_append(self._proc_log, "\n" + "═" * 64, 'head')
        _log_append(self._proc_log, "  PROCESSING SUMMARY", 'head')
        _log_append(self._proc_log, "═" * 64, 'head')
        _log_append(self._proc_log, f"  {'Cluster':<30} {'Type':<5} {'Rows':>9}  {'Days':>4}  {'Status'}", 'info')
        _log_append(self._proc_log, f"  {'─'*28} {'─'*3} {'─'*9}  {'─'*4}  {'─'*6}", 'info')
        for r in summary:
            tag = 'ok' if r['status']=='OK' else ('warn' if r['status']=='SKIP' else 'err')
            days_str = str(r.get('days', '-')) if r['status'] == 'OK' else '-'
            _log_append(self._proc_log,
                f"  {r['cluster']:<30} {r['type']:<5} {r['rows']:>9,}  {days_str:>4}  {r['status']}", tag)

        _log_append(self._proc_log, f"\n  Output  : {out_dir}", 'info')
        _log_append(self._proc_log, f"  Split Mode : {self._date_mode.get()}", 'info')
        if msg.get('comp_path'):
            _log_append(self._proc_log, f"  Report  : {msg['comp_path']}", 'info')
        if msg.get('unmatch_path'):
            _log_append(self._proc_log, f"  Unmatched: {msg['unmatch_path']}", 'warn')
        _log_append(self._proc_log, f"  Success : {ok_count} / {len(summary)}" +
                     (f"  ← {fail_cnt} failed" if fail_cnt else ""), 'ok')
        _log_append(self._proc_log, f"  Time    : {m}m {s:02d}s", 'info')
        _log_append(self._proc_log, "═" * 64, 'head')

        # Update completeness summary GUI
        self._last_rep_data = rep_data
        self._update_completeness_gui(rep_data)

        self._is_running = False
        self._btn_run.config(text="▶  Run Processing", state='normal')
        if ok_count > 0:
            comp_msg = ""
            if msg.get('comp_path'):
                comp_msg = f"\n\nCompleteness report:\n{msg['comp_path']}"
            messagebox.showinfo("Processing Complete ✓",
                f"Successfully processed {ok_count} clusters!\n\n"
                f"Output: {out_dir}\nTime: {m}m {s:02d}s{comp_msg}")

    def _update_completeness_gui(self, rep_data):
        if not rep_data:
            return
        n2  = rep_data.get('n_2g_ok', 0)
        n4  = rep_data.get('n_4g_ok', 0)
        n5  = rep_data.get('n_5g_files', 0)
        nc  = rep_data.get('n_complete', 0)
        nm  = rep_data.get('n_missing_4g_sf', 0)
        n2m = rep_data.get('n_missing_2g', 0)
        nun = rep_data.get('n_unmatched', 0)
        n5u = rep_data.get('n_5g_unmatched', 0)

        summary_txt = (
            f"2G clusters: {n2}   |   4G clusters: {n4}   |   "
            f"5G output files: {n5}   |   Complete: {nc}   |   "
            f"Missing 4G SF: {nm}   |   Missing 2G: {n2m}   |   "
            f"Unmatched MOEntity: {nun} rows"
        )
        if n5u:
            summary_txt += f"   |   5G Rinjani misses: {n5u} rows"
        self._comp_summary_lbl.config(text=summary_txt, fg=C['fg2'])

        for row in self._comp_tree.get_children():
            self._comp_tree.delete(row)

        for cr in rep_data.get('cluster_rows', []):
            status = cr.get('status', '')
            has2   = '✅' if cr.get('has_2g_output') == 'Yes' else '—'
            has4   = '✅' if cr.get('has_4g_output') == 'Yes' else '—'
            has5   = '✅' if cr.get('has_5g_output') == 'Yes' else '—'
            tag    = 'ok' if status == 'COMPLETE' else ('err' if status in ('NO_VALID_ROWS',) else 'warn')
            self._comp_tree.insert('', 'end',
                values=(cr.get('cluster', ''), has2, has4, has5, status),
                tags=(tag,))

    def _on_error(self, text):
        self._is_running = False
        self._btn_run.config(text="▶  Run Processing", state='normal')
        self._lbl_task.config(text="✗  Error", fg=C['red'])
        _log_append(self._proc_log, "\n✗ ERROR:\n" + text, 'err')
        messagebox.showerror("Processing Error", text[:600])

    def _on_rno_done(self, msg):
        fp    = msg.get('filepath')
        files = msg.get('files') or ([fp] if fp else [])
        cnt   = msg.get('row_count', 0)
        wrn   = msg.get('warning', '')
        self._rno_pbar['value'] = 100
        if fp:
            n = len(files)
            self._rno_status.config(
                text=f"✓ Done — {cnt:,} rows, {n} file(s)", fg=C['grn'])
            # Clear old result widgets
            for w in self._rno_result_frame.winfo_children():
                w.destroy()
            rf = self._rno_result_frame
            if n == 1:
                tk.Label(rf, text=f"✓ {os.path.basename(fp)}",
                         bg=C['bg'], fg=C['grn'], font=FONT_UIB).pack(anchor='w')
                tk.Label(rf, text=f"   {cnt:,} rows  →  {fp}",
                         bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
            else:
                tk.Label(rf, text=f"✓ {n} cluster files ({cnt:,} rows total)",
                         bg=C['bg'], fg=C['grn'], font=FONT_UIB).pack(anchor='w')
                for f in files[:8]:
                    tk.Label(rf, text=f"   • {os.path.basename(f)}",
                             bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
                if n > 8:
                    tk.Label(rf, text=f"   … +{n-8} more",
                             bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
            br = tk.Frame(rf, bg=C['bg']); br.pack(anchor='w', pady=(6,0))
            Win11Button(br, accent=True, text="📂  Open File",
                        command=lambda p=fp: self._open_folder(os.path.dirname(p)) if os.path.isfile(p) else None).pack(side='left')
            Win11Button(br, text="📁  Open Exports Folder",
                        command=lambda: self._open_folder(EXPORTS_DIR)).pack(side='left', padx=(8,0))
            self._refresh_history()
        else:
            self._rno_status.config(text="⚠ No data exported", fg=C['yel'])
            if wrn:
                _log_append(self._rno_log, f"⚠ {wrn}", 'warn')


# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()