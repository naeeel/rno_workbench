"""
core/ssh/vonis_profil.py — beberapa vonis berdampingan di draf SSH (F10-11).

Profil vonis didaftarkan di data/ssh_vonis_profil.csv (nama, jenis, berkas, profil):
  * jenis 'profil_ssh'      — berkas berformat profil laporan (kolom kpi, ambang; mis. core/ssh/profil_ssh_4g_EXP.csv).
                              "Vonis laporan" = profil_ssh_4g_EXP.csv (seperti sebelumnya).
  * jenis 'workable_ambang' — ambang toleransi reviewer DIBACA dari berkas ambang Workable (data/workable_daily_ambang.csv,
                              kolom profil) — tidak disalin. Band SSH → band Workable: LOWBAND → L850/L900, MIDBAND_18 →
                              L1800, MIDBAND_21 → L2100, HIGHBAND → L2300. KPI tanpa ambang PIC → '-'.
Profil tambahan (mis. SEMB): satu berkas CSV berkolom kpi,ambang di data/ssh_vonis/ (nama profil = nama berkas) — otomatis
ikut tanpa mengubah kode maupun daftar; atau satu baris di data/ssh_vonis_profil.csv bila sumbernya berkas lain.
Tanpa tkinter.
"""
from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from pathlib import Path

from core.ssh import rules

ROOT = Path(__file__).resolve().parents[2]
DAFTAR = ROOT / "data" / "ssh_vonis_profil.csv"
FOLDER = ROOT / "data" / "ssh_vonis"
LAPORAN = "laporan"
#: kelompok band laporan SSH → band satuan Workable
BAND_WORKABLE = {"LOWBAND": ["L850", "L900"], "MIDBAND_18": ["L1800"], "MIDBAND_21": ["L2100"], "HIGHBAND": ["L2300"]}
#: KPI laporan SSH → nama KPI Workable (satuan sama: QPSK/Rank2 dalam %)
KPI_WORKABLE = {"CQI": "CQI", "QPSK": "QPSK", "RANK2": "Rank2", "SE": "SE"}
PERSEN = {"QPSK", "Rank2"}


@dataclass
class Profil:
    nama: str                                   # 'laporan', 'PIC', 'SEMB', …
    ambang: dict[str, rules.Threshold] = field(default_factory=dict)   # nama KPI laporan → ambang; tidak ada = '-'
    sumber: str = ""

    def teks(self, kpi: str) -> str:
        a = self.ambang.get(kpi)
        return "-" if a is None else (a.raw or a.describe())

    def vonis(self, kpi: str, before, after) -> str:
        a = self.ambang.get(kpi)
        return "-" if a is None else rules.verdict(a, before, after, kpi)


def _profil_ssh(nama: str, path: Path) -> Profil:
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(line for line in f if not line.startswith("#")))
    amb = {}
    for r in rows:
        if (r.get("jenis") or "kpi").strip() != "kpi" or not (r.get("kpi") or "").strip():
            continue
        t = rules.parse_threshold(r.get("ambang"))
        if t.kind == "compare":
            amb[r["kpi"].strip()] = t
    return Profil(nama, amb, path.name)


def _workable(nama: str, path: Path, profil: str, kpi_laporan: list[str]) -> Profil:
    from core import workable_daily as WD
    tabel = {(r["kpi"].strip(), r["band"].strip()): (r["op"].strip(), float(r["ambang"]))
             for r in WD.baris_ambang(path, profil or "reviewer") if r["kpi"] != "Avail"}
    amb = {}
    for k in kpi_laporan:
        m = re.fullmatch(r"(CQI|QPSK|RANK2|SE)\s+(LOWBAND|MIDBAND_18|MIDBAND_21|HIGHBAND)", k.strip())
        if not m:
            continue
        kw = KPI_WORKABLE[m.group(1)]
        isi = [tabel[(kw, b)] for b in BAND_WORKABLE[m.group(2)] if (kw, b) in tabel]
        if not isi:
            continue
        op = isi[0][0]
        # LOWBAND = L850 + L900: bila ambang berbeda, ambil yang paling ketat (tidak terjadi pada profil reviewer)
        v = max(x[1] for x in isi) if op in (">", ">=") else min(x[1] for x in isi)
        raw = f"{op}{v:g}{'%' if kw in PERSEN else ''}"
        amb[k] = rules.parse_threshold(raw)
    return Profil(nama, amb, f"{path.name} (profil '{profil or 'reviewer'}')")


def muat(kpi_laporan: list[str], daftar: Path = DAFTAR, folder: Path = FOLDER) -> list[Profil]:
    """Profil vonis berurutan: baris data/ssh_vonis_profil.csv, lalu tiap data/ssh_vonis/*.csv (kpi,ambang). Profil
    pertama = 'laporan' (dasar hitungan PASS/NOT PASS draf)."""
    out = []
    if Path(daftar).exists():
        with open(daftar, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(line for line in f if not line.startswith("#")):
                p = ROOT / r["berkas"].strip()
                if (r.get("jenis") or "").strip() == "workable_ambang":
                    out.append(_workable(r["nama"].strip(), p, (r.get("profil") or "").strip(), kpi_laporan))
                else:
                    out.append(_profil_ssh(r["nama"].strip(), p))
    if Path(folder).is_dir():
        for p in sorted(Path(folder).glob("*.csv")):
            if p.stem not in {x.nama for x in out}:
                out.append(_profil_ssh(p.stem, p))
    return out


def tambahan(kpi_laporan: list[str]) -> list[Profil]:
    """Profil selain 'laporan' (kolom vonis tambahan di draf)."""
    return [p for p in muat(kpi_laporan) if p.nama != LAPORAN]
