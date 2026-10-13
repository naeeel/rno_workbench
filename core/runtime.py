"""
core/runtime.py — eksekusi pekerjaan panjang tanpa UI.

Pola diambil dari runner app_ssh._run, dipisah dari Tkinter supaya semua
modul core bisa dipakai dari CLI, tes, dan UI yang sama:

    prog = Progress(total=len(files), label="ingest")
    job = run_job(lambda p, c: ingest_all(files, p, c), prog)
    ...
    job.cancel()          # minta berhenti; fn memeriksa cancel.is_set()
    hasil = job.result()  # tunggu; galat di thread diangkat ulang di sini

UI hanya berlangganan (Progress.subscribe) dan membaca log; tidak ada
pemanggilan Tk dari thread pekerja.
"""
from __future__ import annotations

import logging
import threading
import time
from dataclasses import dataclass, field
from typing import Any, Callable

log = logging.getLogger("rno")


# ── Galat domain ────────────────────────────────────────────────────────────
class WorkbenchError(RuntimeError):
    """Dasar semua galat yang boleh ditampilkan apa adanya ke pengguna."""


class DataTidakAda(WorkbenchError):
    """Berkas/kolom/site yang dibutuhkan tidak ditemukan."""


class KontrakRusak(WorkbenchError):
    """Masukan ada tapi bentuknya melanggar kontrak (header, tipe, skema)."""


class Ambigu(WorkbenchError):
    """Masukan cocok ke lebih dari satu kemungkinan; pengguna harus memilih."""

    def __init__(self, msg: str, pilihan: list[str] | None = None):
        super().__init__(msg)
        self.pilihan = pilihan or []


class Dibatalkan(WorkbenchError):
    """Pekerjaan dihentikan atas permintaan pengguna."""


# ── Progres ─────────────────────────────────────────────────────────────────
@dataclass
class Progress:
    total: int = 0
    label: str = ""
    done: int = 0
    item: str = ""
    started: float = field(default_factory=time.monotonic)
    _subs: list[Callable[["Progress"], None]] = field(default_factory=list, repr=False)
    _lock: threading.Lock = field(default_factory=threading.Lock, repr=False)

    def subscribe(self, fn: Callable[["Progress"], None]) -> None:
        self._subs.append(fn)

    def step(self, i: int | None = None, item: str = "") -> None:
        with self._lock:
            self.done = self.done + 1 if i is None else i
            self.item = item
        for fn in list(self._subs):
            try:
                fn(self)
            except Exception:  # noqa: BLE001 — pelanggan rusak tidak boleh mematikan job
                log.exception("subscriber progress gagal")

    @property
    def fraction(self) -> float:
        return (self.done / self.total) if self.total else 0.0

    @property
    def elapsed(self) -> float:
        return time.monotonic() - self.started

    def eta(self) -> float | None:
        if not self.done or not self.total:
            return None
        return self.elapsed / self.done * (self.total - self.done)


# ── Laporan galat ───────────────────────────────────────────────────────────
def ringkas_galat(e: BaseException) -> str:
    """'Tipe: pesan · di berkas.py:baris fungsi() · traceback lengkap: <path>'. Frame terakhir yang ada
    di folder app (bukan pustaka) ditunjuk, karena itu yang bisa diperbaiki. Traceback lengkap ditulis
    ke state/logs/ supaya log tetap terbaca tapi detail tidak hilang."""
    import os
    import traceback
    from datetime import datetime
    from pathlib import Path
    root = Path(__file__).resolve().parent.parent
    tb = traceback.extract_tb(e.__traceback__)
    ours = [f for f in tb if str(root) in f.filename] or tb
    lok = f" · di {Path(ours[-1].filename).name}:{ours[-1].lineno} {ours[-1].name}()" if ours else ""
    if tb and ours and ours[-1] is not tb[-1]:
        lok += f" → {Path(tb[-1].filename).name}:{tb[-1].lineno}"
    pesan = str(e).strip().splitlines()[0][:300] if str(e).strip() else ""
    out = f"{type(e).__name__}: {pesan}{lok}"
    try:
        d = Path(os.environ.get("RNO_WORKBENCH_STATE", root / "state")) / "logs"
        d.mkdir(parents=True, exist_ok=True)
        f = d / f"galat_{datetime.now():%Y%m%d_%H%M%S}.txt"
        f.write_text("".join(traceback.format_exception(type(e), e, e.__traceback__)), encoding="utf-8")
        out += f" · traceback lengkap: logs/{f.name}"
    except OSError:
        pass
    return out


# ── Runner ──────────────────────────────────────────────────────────────────
class Job:
    def __init__(self, fn: Callable[[Progress, threading.Event], Any], progress: Progress,
                 cancel: threading.Event | None = None, name: str = "job"):
        self.progress = progress
        self.cancel_event = cancel or threading.Event()
        self.name = name
        self._result: Any = None
        self._error: BaseException | None = None
        self._done = threading.Event()
        self._thread = threading.Thread(target=self._run, args=(fn,), name=name, daemon=True)

    def _run(self, fn):
        t0 = time.monotonic()
        log.info("[%s] mulai", self.name)
        try:
            self._result = fn(self.progress, self.cancel_event)
            log.info("[%s] selesai %.1f s", self.name, time.monotonic() - t0)
        except Dibatalkan as e:
            self._error = e
            log.warning("[%s] dibatalkan: %s", self.name, e)
        except WorkbenchError as e:
            self._error = e
            log.error("[%s] %s: %s", self.name, type(e).__name__, e)
        except PermissionError as e:
            # Windows: berkas dikunci Excel/aplikasi lain — penyebab tersering, dan pengguna bisa memperbaikinya
            self._error = e
            log.error("[%s] berkas sedang dipakai aplikasi lain (Excel?) atau folder tidak bisa ditulis — tutup "
                      "berkasnya lalu ulangi: %s", self.name, getattr(e, "filename", "") or e)
        except FileNotFoundError as e:
            self._error = e
            log.error("[%s] berkas/folder tidak ditemukan: %s — cek tab Pengaturan atau pilih ulang berkasnya",
                      self.name, getattr(e, "filename", "") or e)
        except BaseException as e:  # noqa: BLE001 — galat tak terduga: satu baris di log, lengkap di berkas
            self._error = e
            log.error("[%s] galat tak terduga — %s", self.name, ringkas_galat(e))
        finally:
            self._done.set()

    def start(self) -> "Job":
        self._thread.start()
        return self

    def cancel(self) -> None:
        self.cancel_event.set()

    @property
    def finished(self) -> bool:
        return self._done.is_set()

    @property
    def error(self) -> BaseException | None:
        return self._error

    def result(self, timeout: float | None = None) -> Any:
        if not self._done.wait(timeout):
            raise TimeoutError(f"{self.name} belum selesai")
        if self._error is not None:
            raise self._error
        return self._result


def run_job(fn: Callable[[Progress, threading.Event], Any], progress: Progress | None = None,
            cancel: threading.Event | None = None, name: str | None = None) -> Job:
    """Jalankan fn(progress, cancel) di thread; kembalikan Job yang sudah berjalan."""
    progress = progress or Progress()
    return Job(fn, progress, cancel, name or progress.label or getattr(fn, "__name__", "job")).start()


def check_cancel(cancel: threading.Event | None) -> None:
    """Panggil di dalam loop pekerjaan panjang."""
    if cancel is not None and cancel.is_set():
        raise Dibatalkan("dihentikan pengguna")
