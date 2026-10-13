"""tests/_testdata.py — lokasi data uji besar (Master Tracker, Hygiene, Rinjani, RAN 5G, W36) untuk gerbang.

Urutan: tests/test_data_paths.json (didahulukan) → folder RNO_TEST_DATA (glob). Pola nama toleran spasi/garis bawah
("00. Master Tracker MOCN … 9-Oct-26.xlsx" = "*Master_Tracker*"). Di JSON satu jenis boleh berisi satu path atau
daftar (beberapa versi Tracker); berkas yang tidak ada diabaikan.
"""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
JSON = ROOT / "tests" / "test_data_paths.json"
BIG = Path(os.environ.get("RNO_TEST_DATA", "/mnt/user-data/uploads"))

#: jenis → regex nama berkas (tanpa folder), toleran spasi / garis bawah / tanda hubung
POLA = {
    "master_tracker": r"master[ _-]*tracker.*\.xlsx$",
    "hygiene": r"hygiene[ _-]*report.*\.xlsx$",
    "rinjani": r"rinjani.*\.xlsx$",
    "ran5g": r"^ran[ _-]*5g[ _-].*\.xlsx$",
    "w36": r"(mapping.*cell.*sector|w36).*\.xlsb$",
}


def _json() -> dict:
    try:
        return json.loads(JSON.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def semua(jenis: str) -> list[Path]:
    """Semua kandidat yang ADA untuk satu jenis: dari JSON dulu, lalu RNO_TEST_DATA."""
    out: list[Path] = []
    v = _json().get(jenis)
    for p in ([v] if isinstance(v, str) else v or []):
        if p and Path(p).is_file():
            out.append(Path(p))
    if BIG.is_dir():
        rx = re.compile(POLA[jenis], re.I)
        out += sorted(p for p in BIG.iterdir() if p.is_file() and rx.search(p.name) and p not in out)
    return out


def cari(jenis: str, berisi: str | None = None) -> Path | None:
    """Satu berkas: yang namanya memuat `berisi` (mis. '5-Oct') bila diminta, selain itu yang terakhir menurut nama."""
    xs = semua(jenis)
    if berisi:
        rx = re.compile(rf"(?<!\d){re.escape(berisi)}", re.I)
        xs = [p for p in xs if rx.search(p.name)]
    return sorted(xs, key=lambda p: p.name)[-1] if xs else None


def sumber() -> str:
    return f"{JSON.name}" if JSON.exists() else f"RNO_TEST_DATA={BIG}"
