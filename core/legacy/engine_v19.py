# [F1] core/legacy/engine_v19.py — mesin app_gui.py v19.2 (cluster_siteref_toolkit),
# dipindah apa adanya tanpa GUI. Dijaga golden master tests/golden_f1.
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

# [F1] impor tkinter dipindah ke ui/legacy/app_gui.py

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
    # [F1] state app_gui dipisah dari kode: RNO_WORKBENCH_STATE atau <repo>/state/app_gui
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    env = os.environ.get('RNO_WORKBENCH_STATE')
    if env:
        return env
    return os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(
        os.path.abspath(__file__)))), 'state', 'app_gui')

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

