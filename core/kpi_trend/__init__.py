"""
core/kpi_trend — mesin hitung tunggal TA / ASM / NI 5G (F10-5).

rno_kpi_trend.py = salinan APA ADANYA dari RNO_KPI_Trend (Natanael) — JANGAN diubah di sini (rumus = RNO_KPI_Trend.exe).
Versi baru: salin berkas utuh, perbarui SUMBER_VERSI di bawah, jalankan gerbang G10.5 (hasil app = hasil exe, selisih 0).
App memanggil `process()` dengan CSV sementara berformat hasil report PRS (core/hygiene_mentah.hitung_trend) dan
`ta_metrics()`; ambang & opsi dari Pengaturan app (kunci kt_*) diteruskan lewat `Cfg` (cfg_dari_pengaturan).
"""
from __future__ import annotations

from core.kpi_trend import rno_kpi_trend as KT  # noqa: F401
from core.kpi_trend.rno_kpi_trend import Cfg, VERSION, process, ta_metrics  # noqa: F401

#: sumber salinan (md5 berkas utuh) — dicek gerbang G10.5
SUMBER_VERSI = {"versi": "1.1.2", "md5": "8210174613bb948445845db60cf54d96",
                "asal": r"D:\KERJA\testing app\awikwok\rno_kpi_trend.py (= RNO_KPI_Trend_v1.1.2_src.zip, exe 15 Okt 13:40)"}

#: kunci Pengaturan app → field Cfg (nilai default = default Cfg RNO_KPI_Trend)
PENGATURAN = {
    "kt_ta_bobot": ("ta_weight", str, "tengah"),          # 'tengah' (titik tengah bin) | 'atas' (batas atas bin)
    "kt_ta_jauh_km": ("ta_far_km", float, "3"),           # kolom % TA > X km
    "kt_ta_p90": ("ta_p90", lambda v: str(v).strip() not in ("0", "", "false", "False"), "1"),
    "kt_asm_ambang": ("asm_thr", float, "6"),             # ASM imbalance > X dB = flag (Hygiene 06 ASM > 6)
    "kt_asm_metode": ("asm_method", str, "max-min"),      # max-min | max-median | max-mean
    "kt_asm_abaikan": ("asm_ignore_below", float, "-130"),  # antena ≤ X dBm dianggap tidak terpakai
    "kt_nr_ni_max": ("nr_ni_max", float, "-105"),
    "kt_rssi_max": ("rssi_max", float, "-105"),
}


def cfg_dari_pengaturan(s: dict | None = None) -> Cfg:
    """Cfg RNO_KPI_Trend dari Pengaturan app (kunci kt_*); kunci kosong/salah → default Cfg."""
    s = s or {}
    kw = {}
    for k, (fld, conv, default) in PENGATURAN.items():
        v = s.get(k, default)
        try:
            kw[fld] = conv(v if str(v).strip() != "" else default)
        except (TypeError, ValueError):
            kw[fld] = conv(default)
    return Cfg(**kw)
