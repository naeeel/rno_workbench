#!/usr/bin/env python3
"""
site_template_gui.py

GUI sederhana (Tkinter, stdlib only - tidak perlu install apa-apa) untuk
generate template "Object Tree Export Report Management" per-site dari
source whole-network.

Cara pakai:
    1. Jalankan: python site_template_gui.py
    2. Tempel daftar Site ID (satu per baris) di kotak kiri
    3. Klik "Tambah Source File(s)..." lalu pilih file whole-network
       (LTE Cell, CellSectorEQUIP, atau tipe lain yang formatnya sama)
    4. Pilih folder output
    5. Klik "Generate"

Untuk tiap source file, script akan cari baris yang kolom pertamanya
(eNodeB/gNodeB Name) mengandung pola '#<SITE_ID>#' untuk SEMUA site yang
ditempel. Kalau Object Type-nya "NR Cell" (5G), hasilnya otomatis
dipecah jadi SATU FILE PER BAND (mis. N40, N41) - sesuai kebutuhan
bahwa penarikan NR Cell tiap band pakai template sendiri-sendiri.
Untuk LTE Cell dan CellSectorEQUIP, semua site tetap digabung jadi satu
file per source seperti biasa (tidak dipecah per band walau LTE Cell
punya kolom Frequency Band juga).
Nama output selalu mengikuti nama file source apa adanya (ditambah band
kalau ada, jumlah site, dan timestamp), sehingga source yang berbeda IP
(mis. "..._69.csv" vs "..._197.csv") otomatis tetap terpisah dan tidak
akan saling menimpa.

Daftar site juga bisa diimpor langsung dari file Excel Submission Plan
(kolom "Site ID XL"), tidak perlu copy-paste manual - lihat tombol
"Import dari Excel..." di panel kiri.
"""

import csv
import re
import threading
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

try:
    import openpyxl
except ImportError:
    openpyxl = None

ENODEB_COL_INDEX = 0
BAND_SPLIT_OBJECT_TYPES = {"nr cell"}  # object type yang di-split per band; selain ini digabung seperti biasa
SITE_ID_COLUMN_CANDIDATES = ["site id xl", "site id", "siteid", "site_id"]


# ---------------------------------------------------------------------------
# Core logic (sama seperti generate_site_template.py)
# ---------------------------------------------------------------------------

def slugify_object_type(object_type: str) -> str:
    s = object_type.strip().lower()
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    return s


def load_export(path: Path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))

    if len(rows) < 3:
        raise ValueError(f"{path.name}: format tidak dikenali (kurang dari 3 baris)")

    meta_lines = rows[:2]
    header = rows[2]
    data = rows[3:]

    meta_keys = {m[0].strip().lower() for m in meta_lines if m}
    if "ne type name" not in meta_keys or "object type name" not in meta_keys:
        raise ValueError(
            f"{path.name}: dua baris pertama bukan 'NE Type Name' / "
            f"'Object Type Name' seperti template yang diharapkan"
        )

    return meta_lines, header, data


def get_object_type(meta_lines) -> str:
    for m in meta_lines:
        if m and m[0].strip().lower() == "object type name":
            return m[1].strip()
    return "unknown"


def find_band_column_index(header):
    """Cari kolom 'Frequency Band' di header (case/spasi tidak masalah).
    Return None kalau source ini memang tidak punya kolom band (mis. CellSectorEQUIP)."""
    for i, col in enumerate(header):
        if col.strip().lower() == "frequency band":
            return i
    return None


def sanitize_for_filename(value: str) -> str:
    value = value.strip() or "NOBAND"
    return re.sub(r"[^A-Za-z0-9._-]+", "_", value)


def group_by_band(rows, band_col_index):
    """Kelompokkan baris berdasarkan nilai kolom band. Urutan band mengikuti
    kemunculan pertama di data (bukan diacak/di-sort)."""
    groups = {}
    order = []
    for row in rows:
        band = row[band_col_index].strip() if band_col_index < len(row) else ""
        band = band if band else "NOBAND"
        if band not in groups:
            groups[band] = []
            order.append(band)
        groups[band].append(row)
    return [(band, groups[band]) for band in order]


def _clean_whitespace(s: str) -> str:
    """Buang whitespace tersembunyi yang sering ikut ke-paste dari Excel/Word
    (non-breaking space, zero-width space, BOM nyasar di tengah teks, dll)."""
    for ch in ("\ufeff", "\u200b", "\xa0"):
        s = s.replace(ch, " " if ch == "\xa0" else "")
    return s.strip()


def filter_by_site(data, site_id: str):
    """Cari baris yang eNodeB Name-nya mengandung '#<site_id>#'.
    Case-insensitive dan tahan terhadap whitespace tersembunyi."""
    tag = f"#{site_id}#".upper()
    matched = []
    for row in data:
        if len(row) <= ENODEB_COL_INDEX:
            continue
        cell = _clean_whitespace(row[ENODEB_COL_INDEX]).upper()
        if tag in cell:
            matched.append(row)
    return matched


def find_similar(data, site_id: str, limit: int = 5):
    """Kalau exact match '#site#' gagal, cari baris yang mengandung site_id
    di mana saja (tanpa syarat diapit '#'), untuk bantu diagnosa kenapa
    exact match gagal (suffix beda, delimiter beda, dsb)."""
    needle = _clean_whitespace(site_id).upper()
    found = []
    for row in data:
        if len(row) <= ENODEB_COL_INDEX:
            continue
        cell_raw = row[ENODEB_COL_INDEX]
        cell = _clean_whitespace(cell_raw).upper()
        if needle in cell:
            found.append(cell_raw)
            if len(found) >= limit:
                break
    return found


def write_export(path: Path, meta_lines, header, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, quoting=csv.QUOTE_ALL, lineterminator="\n")
        for m in meta_lines:
            writer.writerow(m)
        writer.writerow(header)
        writer.writerows(rows)


def parse_sites(raw_text: str):
    sites = []
    seen = set()
    for line in raw_text.splitlines():
        s = _clean_whitespace(line).strip(",").strip()
        if not s:
            continue
        if s not in seen:
            seen.add(s)
            sites.append(s)
    return sites


def load_sites_from_excel(path: Path):
    """Cari kolom Site ID (mis. 'Site ID XL') di semua sheet workbook,
    ambil semua nilai di bawah header itu sampai baris kosong.
    Return (sites, sheet_name, column_header) atau raise ValueError."""
    if openpyxl is None:
        raise RuntimeError(
            "Modul 'openpyxl' belum terinstal. Install dulu dengan: pip install openpyxl"
        )

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            header_row_idx = None
            col_idx = None
            matched_header = None

            # Cari header di antara beberapa baris pertama (kadang ada baris judul di atas)
            for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
                for c_idx, cell in enumerate(row):
                    if cell is None:
                        continue
                    cell_norm = str(cell).strip().lower()
                    if cell_norm in SITE_ID_COLUMN_CANDIDATES:
                        header_row_idx, col_idx, matched_header = r_idx, c_idx, str(cell).strip()
                        break
                if header_row_idx is not None:
                    break

            if header_row_idx is None:
                continue  # coba sheet berikutnya

            sites = []
            seen = set()
            for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
                if col_idx >= len(row):
                    continue
                val = row[col_idx]
                if val is None or str(val).strip() == "":
                    continue
                s = _clean_whitespace(str(val))
                if s and s not in seen:
                    seen.add(s)
                    sites.append(s)

            if sites:
                return sites, sheet_name, matched_header

        raise ValueError(
            "Tidak menemukan kolom Site ID (dicoba: " + ", ".join(SITE_ID_COLUMN_CANDIDATES) + ") di file ini."
        )
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class SiteTemplateApp:
    def __init__(self, root):
        self.root = root
        root.title("Generate Site Template - Object Tree Export")
        root.geometry("880x620")
        root.minsize(760, 540)

        self.source_files = []
        self.outdir = tk.StringVar(value=str(Path.cwd() / "output"))
        self.split_by_band = tk.BooleanVar(value=True)

        self._build_layout()

    def _build_layout(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.columnconfigure(1, weight=2)
        main.rowconfigure(1, weight=1)

        # --- Kiri: daftar site ---
        left = ttk.LabelFrame(main, text="1. Tempel daftar Site ID (satu per baris)", padding=8)
        left.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=(0, 8))
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)

        self.site_text = scrolledtext.ScrolledText(left, width=32, wrap="word", font=("Consolas", 10))
        self.site_text.grid(row=0, column=0, sticky="nsew")

        self.site_count_lbl = ttk.Label(left, text="0 site", font=("Segoe UI", 10, "bold"))
        self.site_count_lbl.grid(row=1, column=0, sticky="w", pady=(6, 0))

        site_btns = ttk.Frame(left)
        site_btns.grid(row=2, column=0, sticky="ew", pady=(4, 0))
        ttk.Button(site_btns, text="Rapikan", command=self._tidy_sites).pack(side="left")
        ttk.Button(site_btns, text="Bersihkan", command=self._clear_sites).pack(side="left", padx=(6, 0))
        self.site_text.bind("<KeyRelease>", lambda e: self._update_site_count())
        self.site_text.bind("<<Paste>>", lambda e: self.root.after(10, self._update_site_count))

        ttk.Button(left, text="Import dari Excel Submission Plan...", command=self._import_from_excel).grid(
            row=3, column=0, sticky="ew", pady=(6, 0)
        )

        # --- Kanan atas: source files ---
        src_frame = ttk.LabelFrame(main, text="2. Source whole-network (bisa lebih dari satu)", padding=8)
        src_frame.grid(row=0, column=1, sticky="nsew", pady=(0, 8))
        src_frame.columnconfigure(0, weight=1)

        self.src_listbox = tk.Listbox(src_frame, height=6)
        self.src_listbox.grid(row=0, column=0, sticky="nsew")
        src_frame.rowconfigure(0, weight=1)

        src_btns = ttk.Frame(src_frame)
        src_btns.grid(row=0, column=1, sticky="ns", padx=(6, 0))
        ttk.Button(src_btns, text="Tambah Source File(s)...", command=self._add_sources).pack(fill="x", pady=(0, 4))
        ttk.Button(src_btns, text="Hapus Terpilih", command=self._remove_selected_source).pack(fill="x", pady=(0, 4))
        ttk.Button(src_btns, text="Bersihkan Semua", command=self._clear_sources).pack(fill="x")

        # --- Kanan tengah: output dir ---
        out_frame = ttk.LabelFrame(main, text="3. Folder output", padding=8)
        out_frame.grid(row=1, column=1, sticky="new")
        out_frame.columnconfigure(0, weight=1)

        ttk.Entry(out_frame, textvariable=self.outdir).grid(row=0, column=0, sticky="ew")
        ttk.Button(out_frame, text="Pilih Folder...", command=self._choose_outdir).grid(row=0, column=1, padx=(6, 0))
        ttk.Checkbutton(
            out_frame, text="Pisahkan NR Cell (5G) jadi file terpisah per band (LTE Cell & CellSectorEQUIP tetap digabung)",
            variable=self.split_by_band,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

        # --- Bawah: run + log ---
        run_frame = ttk.Frame(main)
        run_frame.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(10, 4))
        self.run_btn = ttk.Button(run_frame, text="Generate", command=self._run)
        self.run_btn.pack(side="left")
        self.progress = ttk.Progressbar(run_frame, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(10, 0))

        log_frame = ttk.LabelFrame(main, text="Log", padding=6)
        log_frame.grid(row=3, column=0, columnspan=2, sticky="nsew")
        main.rowconfigure(3, weight=2)
        log_frame.rowconfigure(0, weight=1)
        log_frame.columnconfigure(0, weight=1)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=10, state="disabled", font=("Consolas", 9))
        self.log_text.grid(row=0, column=0, sticky="nsew")

    # -- helpers --

    def _update_site_count(self):
        raw_text = self.site_text.get("1.0", "end")
        raw_lines = [l for l in raw_text.splitlines() if l.strip()]
        sites = parse_sites(raw_text)
        dupes_or_blank = len(raw_lines) - len(sites)

        if dupes_or_blank > 0:
            text = f"{len(sites)} site unik  ({len(raw_lines)} baris, {dupes_or_blank} duplikat/kosong dibuang)"
        else:
            text = f"{len(sites)} site"
        self.site_count_lbl.config(text=text)
        return sites

    def _tidy_sites(self):
        """Rapikan kotak input: buang baris kosong, duplikat, dan whitespace
        tersembunyi, tapi tetap pertahankan urutan kemunculan pertama."""
        sites = parse_sites(self.site_text.get("1.0", "end"))
        self.site_text.delete("1.0", "end")
        self.site_text.insert("1.0", "\n".join(sites))
        self._update_site_count()

    def _clear_sites(self):
        self.site_text.delete("1.0", "end")
        self._update_site_count()

    def _import_from_excel(self):
        path = filedialog.askopenfilename(
            title="Pilih file Excel Submission Plan",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("Semua file", "*.*")],
        )
        if not path:
            return
        try:
            sites, sheet_name, col_header = load_sites_from_excel(Path(path))
        except Exception as e:
            messagebox.showerror("Gagal import", str(e))
            return

        current = self.site_text.get("1.0", "end").strip()
        if current:
            if not messagebox.askyesno(
                "Kotak site tidak kosong",
                f"Ditemukan {len(sites)} site di sheet '{sheet_name}' (kolom '{col_header}').\n\n"
                f"Timpa isi kotak site yang sekarang? (Tidak = batal)",
            ):
                return

        self.site_text.delete("1.0", "end")
        self.site_text.insert("1.0", "\n".join(sites))
        self._update_site_count()
        messagebox.showinfo(
            "Import selesai",
            f"{len(sites)} site berhasil diimpor dari sheet '{sheet_name}' (kolom '{col_header}').",
        )

    def _add_sources(self):
        paths = filedialog.askopenfilenames(
            title="Pilih file source whole-network (.csv)",
            filetypes=[("CSV files", "*.csv"), ("Semua file", "*.*")],
        )
        for p in paths:
            if p not in self.source_files:
                self.source_files.append(p)
                self.src_listbox.insert("end", Path(p).name)

    def _remove_selected_source(self):
        for i in reversed(self.src_listbox.curselection()):
            self.src_listbox.delete(i)
            del self.source_files[i]

    def _clear_sources(self):
        self.src_listbox.delete(0, "end")
        self.source_files.clear()

    def _choose_outdir(self):
        d = filedialog.askdirectory(title="Pilih folder output")
        if d:
            self.outdir.set(d)

    def _log(self, msg):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    # -- run --

    def _run(self):
        sites = parse_sites(self.site_text.get("1.0", "end"))
        if not sites:
            messagebox.showwarning("Site kosong", "Tempel dulu minimal satu Site ID.")
            return
        if not self.source_files:
            messagebox.showwarning("Source kosong", "Tambahkan minimal satu file source whole-network.")
            return

        outdir = Path(self.outdir.get())
        try:
            outdir.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Gagal buat folder output", str(e))
            return

        self.run_btn.config(state="disabled")
        self.progress.start(10)
        self._clear_log()

        thread = threading.Thread(
            target=self._process, args=(sites, list(self.source_files), outdir), daemon=True
        )
        thread.start()

    def _process(self, sites, source_paths, outdir):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        total_files_written = 0

        self.root.after(0, self._log, f"Site diproses: {len(sites)} | Source: {len(source_paths)}")

        for src in source_paths:
            src_path = Path(src)
            try:
                meta_lines, header, data = load_export(src_path)
            except Exception as e:
                self.root.after(0, self._log, f"[!] {e}")
                continue

            object_type = get_object_type(meta_lines)
            self.root.after(
                0, self._log,
                f"\n[source] {src_path.name} (Object Type: {object_type}, {len(data)} baris)"
            )

            combined_rows = []
            zero_sites = []
            for site_id in sites:
                matched = filter_by_site(data, site_id)
                if not matched:
                    zero_sites.append(site_id)
                    candidates = find_similar(data, site_id)
                    if candidates:
                        self.root.after(
                            0, self._log,
                            f"  [!] {site_id}: 0 baris exact match. Ditemukan string mirip "
                            f"(cek delimiter/suffix-nya beda), contoh:"
                        )
                        for c in candidates:
                            self.root.after(0, self._log, f"        -> {c}")
                    continue
                combined_rows.extend(matched)
                self.root.after(0, self._log, f"  [ok] {site_id}: {len(matched)} baris")

            if zero_sites:
                self.root.after(
                    0, self._log,
                    f"  [!] {len(zero_sites)} site tidak ditemukan di source ini: " + ", ".join(zero_sites)
                )

            if not combined_rows:
                self.root.after(0, self._log, "  Tidak ada baris cocok, file tidak dibuat.")
                continue

            band_col_idx = None
            if self.split_by_band.get() and object_type.strip().lower() in BAND_SPLIT_OBJECT_TYPES:
                band_col_idx = find_band_column_index(header)

            if band_col_idx is not None:
                bands = group_by_band(combined_rows, band_col_idx)
                self.root.after(
                    0, self._log,
                    f"  Kolom band terdeteksi -> dipisah jadi {len(bands)} file per band: "
                    + ", ".join(b for b, _ in bands)
                )
                for band, band_rows in bands:
                    band_tag = sanitize_for_filename(band)
                    out_name = f"{src_path.stem}_{band_tag}_{len(sites)}sites_{timestamp}.csv"
                    out_path = outdir / out_name
                    try:
                        write_export(out_path, meta_lines, header, band_rows)
                        self.root.after(
                            0, self._log,
                            f"  -> [{band}] {len(band_rows)} baris -> {out_name}"
                        )
                        total_files_written += 1
                    except Exception as e:
                        self.root.after(0, self._log, f"  [!] Gagal tulis file band {band} ({e})")
                continue

            # Nama output mengikuti nama file source apa adanya (jadi source
            # "..._69.csv" -> output "..._69_..." dan "..._197.csv" tetap
            # terpisah "..._197_...", tidak pernah tercampur/ketimpa)
            out_name = f"{src_path.stem}_{len(sites)}sites_{timestamp}.csv"
            out_path = outdir / out_name
            try:
                write_export(out_path, meta_lines, header, combined_rows)
                self.root.after(
                    0, self._log,
                    f"  -> Digabung jadi 1 file: {out_name} ({len(combined_rows)} baris total)"
                )
                total_files_written += 1
            except Exception as e:
                self.root.after(0, self._log, f"  [!] Gagal tulis file gabungan ({e})")

        self.root.after(0, self._log, f"\nSelesai. Total file dihasilkan: {total_files_written}")
        self.root.after(0, self._finish)

    def _finish(self):
        self.progress.stop()
        self.run_btn.config(state="normal")
        messagebox.showinfo("Selesai", "Proses generate template selesai. Cek panel Log untuk detail.")


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")
    except Exception:
        pass
    SiteTemplateApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
