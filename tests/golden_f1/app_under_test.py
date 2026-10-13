# Modul yang diuji golden master sesudah F1: mesin app_gui yang sudah dipindah ke
# core/legacy/engine_v19.py. Baseline direkam dari legacy/app_gui.py (kode lama, beku).
import os
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(_ROOT))
os.environ.setdefault("RNO_WORKBENCH_STATE", str(Path(__file__).resolve().parent / "_state"))

from core.legacy import engine_v19 as _engine  # noqa: E402

globals().update({k: v for k, v in vars(_engine).items() if not k.startswith("__")})
