# RNO Workbench

Satu app pengganti `cluster_siteref_toolkit`, `arsip_kpi_pmows`, `ssh_app`, dan template PRS.
**Status, keputusan, temuan, dan riwayat: [HANDOFF.md](HANDOFF.md)** (satu-satunya catatan serah terima).

## Mulai cepat
```
python -m pip install -r requirements.txt      # Python 3.11+ dengan tkinter (installer python.org)
python run_workbench.py                         # atau klik dua kali run_workbench.bat di Windows
```
Urutan kerja harian:
1. **Pengaturan** — cek lokasi; isi Rinjani, RAN 5G, W36 (siteref cache hanya cadangan).
2. **Tracker** — muat Master Tracker terbaru → kartu ringkasan ZMG + diff.
3. **Siteref** — Bangun siteref → QC. (Sesudahnya ingest, TQL, dan Harian memakai siteref ini.)
4. **Tarik** — daftar site/cluster → **Buat TQL** (PMOWS, per 64 kriteria) atau **Buat XML PRS** (preset default
   *4G Workable Daily*; nama report unik per pembuatan, langsung bisa diimpor ke PRS). **Dari Submission Plan** mengisi
   daftar dari plan (urutan plan). Default satu berkas; centang **pecah per cluster** → TQL `<cluster>.txt`, XML
   `<cluster>_IP69_…xml` (cluster dari plan, cadangan siteref).
5. **Data** — **Inbox harian**: taruh hasil scheduled report PRS (zip/CSV) + tarikan PMOWS di folder inbox
   (`Folder inbox…`) → **Proses inbox** → arsip KPI Parquet (`state/kpi`), berkas asli pindah ke `state/raw/<tanggal>`
   (30 hari). Template terjadwal: `data/prs_templates/terjadwal/` — UTAMA **ZMG_Harian_IP69/197** (pagi, 5 sub-report)
   + **4G_Workable_Daily** (sore); semua by NE (saat menjadwalkan pilih SEMUA NE; custom view OSS hanya sebagian
   site). Tombol "Template terjadwal" menyalin & memeriksa; "+ terpisah (lama)" juga membangkitkan template lama (buat ulang:
   `python -c "from core.prs import scheduled; scheduled.tulis_semua()"`).
   Data hygiene mentah: 4G_TA_Daily (opsional — counter sama sudah di 4G_KPI_Daily), **4G_ASM_Hourly**, 5G_TA_Daily,
   5G_RSSI_Hourly; 4G RSSI dari 4G_KPI_Hourly_Core. **4G_ASM_Hourly: objek CellSectorEQUIP tidak ada di custom view —
   pilih objeknya (sector equipment seluruh area kerja) saat membuat jadwal di PRS**; jadwalkan bersama 4G_KPI_Hourly_Core
   (BH ASM mengikuti jam user terbanyak cell 4G-nya).
   Berkas lain: Pilih berkas… (PMOWS hourly/daily/BH, PRS export, PRS Query Result, whole-network, SSH Tracker,
   referensi) → Proses semua. Jenis berkas dikenali dari isinya. Salah berkas → Batalkan batch.
6. **Workable** — Sumber KPI *PMOWS (arsip)* atau *PRS (hasil report)*, faktor TDD (default 0,66), tanggal H-1;
   centang *remaining SSH* untuk prioritas P1–P4/HOLD. Hasil xlsx: Priority · Legend · Source · Per band · Threshold.
   KPI Status H-1/H-2/H-3, PASS streak, Stabil (PASS ≥3 hari berturut; hari tanpa data = NO DATA). **Submission Plan…**
   (atau taruh di inbox) → tambahan sheet *Untuk Submission Plan* (urutan plan, siap tempel) dan *Beda plan vs app*.
   **Hygiene mentah** → satu workbook dengan kolom Cluster (opsi *pecah per cluster*) (4G_TA · 4G_ASM · 4G_RSSI · 5G_TA · 5G_RSSI, data
   mentah sesuai grain tarikan — 5G_RSSI per jam, lainnya harian — Tower ID + Cluster + Priority Class / KPI Status /
   Hygiene Class Workable terakhir di depan) untuk tanggal di kolom Tanggal. TA (Avg, % > 3 km, P90), ASM imbalance dan NI 5G
   dihitung **mesin tunggal RNO_KPI_Trend** (`core/kpi_trend`, = RNO_KPI_Trend.exe); ambang di Pengaturan (`kt_*`); sheet
   tambahan Harian_4G_Cell / Harian_5G_Cell / 5G_NI_Harian. Daftar site (pilihan di sebelah tombol): **remaining SSH =
   Workable terakhir (urut Priority)** (default) · daftar tab Tarik · Submission Plan · daftar manual; site tanpa data + sebab
   di log dan sheet *Site tanpa data*.
   Opsi "Closed_ = Admin/Doc" (default ON, menunggu konfirmasi): SSH Tracker `Closed_<kode>` dianggap issue selesai.
   Cell down (Integrity terisi, semua counter 0, PRB.DL.Avail 0) di H-1, H-2 atau H-3 → HOLD (Avail) + kolom Cell down H-1..H-3 (band k/n @H-x)/hari,
   KPI Status band aktif, sheet *Cell down*; band yang sengaja dimatikan: `data/workable_band_pengecualian.csv`.
7. **SSH** — Worklist → klik dua kali satu site → Buat draf → periksa tabel → Catat tinjauan.
8. **Request** — tempel site/cluster, pilih preset KPI (Workable / Trend Macro / TA / ASM-RSSI / kustom), rentang, grain
   (daily/hourly), level (cell/site/cluster), opsional neighbor (km; isi `koordinat_site` di Pengaturan) → **Buat Excel**
   (Data · Ringkasan · Num_Den · Source & formula · Cakupan, dari arsip lokal tanpa VPN). **Kalender cakupan** menunjukkan
   tanggal yang PASS / partial / kosong dan apa yang masih bisa diunduh ulang dari server. Riwayat → Ulangi.
9. **KPI / Harian** — monitor 5G, KPI PRS, Excel RNO harian (Process CSV).

Arsip KPI (`kpi_archive`, default `state/kpi`): PRS dan PMOWS (source=PRS|PMOWS, format lebar, satu katalog); hourly
penuh 30 hari, busy hour per cell s/d 90 hari, daily permanen; kompaksi otomatis saat start. Lokasi & retensi diatur di
Pengaturan; pemakaian disk, proyeksi, dan "cukup untuk ±N hari" tampil di tab Data (WARNING bila sisa < kebutuhan 60
hari atau < 10 GB). Sejak 0.14 tarikan PMOWS hanya ke arsip KPI; arsip PMOWS lama (`archive`) read-only, dipindah
sekali lewat tab Data → "Migrasi PMOWS lama…" (dry-run dulu). Workable dinilai per band satuan (profil reviewer;
pembanding spesifikasi 8 Okt) + Avail stable ≥99% H-1..H-3 (template 4G_Workable_Daily memuat L.Cell.Unavail.Dur.Sys —
impor ulang ke PRS).
Workable: opsi "L700 = LB (menunggu PIC)" default OFF — tiap Hitung mencatat site yang berubah bila opsi dibalik.
Neighbor di Request: `koordinat_site` boleh beberapa berkas dipisah `;` (mis. JaboSeq.xlsx;Rinjani cache CSV).

App lama tetap bisa dibuka paralel: `python run_legacy.py toolkit|ssh|arsip|prs`.
Semua state (arsip parquet, siteref, draf, tinjauan, hasil PRS) ada di `state/`; galat lengkap di `state/logs/galat_*.txt`.

## Struktur
```
rno_workbench/
  core/                    tanpa tkinter (dicek gerbang G0.3 / G1.6 / G2.8)
    runtime.py             run_job, Progress, galat DataTidakAda/KontrakRusak/Ambigu/Dibatalkan
    inbox.py               jenis berkas dari isi → rute (arsip PMOWS/PRS, Workable PRS, referensi)
    siteref_model.py       siteref tunggal (W36 → cache → RAN 5G → Hygiene REF), QC, MocnEvent
    workable_daily.py      Workable Daily / remaining SSH (penilaian, urutan, label engineering, xlsx)
    workable_prs.py        KPI Workable dari CSV Query Result PRS (CQI, SE, Rank2, QPSK per site × band)
    arsip_kpi.py           arsip KPI PRS: CSV/zip → Parquet (DuckDB), katalog batch, kompaksi/busy hour, kalender cakupan
    request.py             Request RNO: lingkup site/cluster/neighbor, KPI dari kpi_map → ΣNum/ΣDen → Excel
    submission_plan.py     Submission Plan harian: baca (kolom dari nama kepala), beda plan vs app, kelompok cluster
    hygiene_mentah.py      data hygiene mentah dari arsip KPI (TA, ASM, RSSI, 5G) + hasil mesin kpi_trend
    kpi_trend/             salinan apa adanya RNO_KPI_Trend (mesin hitung TA/ASM/NI) — jangan diubah, ganti utuh per versi
    per_cluster.py         TQL / XML PRS satu berkas per cluster
    prs/scheduled.py       template PRS terjadwal (Yesterday + custom view, system counter)
    prs/                   presets (XML PRS dari template), xml_builder, counter_catalog, template_diff
    archive/ ssh/ reports/ legacy/engine_v19.py (mesin app_gui, golden master — jangan diubah)
  ui/workbench.py          jendela tunggal (APP_VERSION), ui/legacy = GUI app lama
  data/                    katalog indikator & counter, template PRS, ambang Workable, tingkat hygiene
  tests/                   run_gates*.py, fixtures/, golden_f1/ (golden master), test_data_paths.json
  tools/                   skrip pendukung
```

## Menjalankan gerbang
```
python tests\run_gates.py          # F0
python tests\run_gates_f1.py       # golden master (offline), paritas, impor tanpa tkinter, jendela app lama
python tests\run_gates_f2.py       # termasuk G2.9/G2.10 (jendela & latensi; di Windows jalan otomatis)
python tests\run_gates_f3.py
python tests\run_gates_f4.py
python tests\run_gates_f5.py       # arsip KPI: template terjadwal, ingest Parquet, retensi, benchmark (tambah --md → GATE_F*.md)
python tests\run_gates_f6.py       # hygiene SSH Tracker, Workable multi-hari, Submission Plan, migrasi store, hygiene mentah, per cluster
python tests\run_gates_f7.py       # Workable per band + Avail, template Workable, disk, proyeksi 5G, keluaran, migrasi selesai (--detail)
python tests\run_gates_f8.py       # template by NE, ZMG_Harian, ekspor PRS zip/xlsx, Average TA, proyeksi tugas nyata
python tests\run_gates_f9.py       # Workable cell down H-1..H-3, Avail dari CSV, banding Avail vs cell down (data nyata 13–15 Okt)
python tests\run_gates_f10.py      # inbox ZMG_Harian, 5G_TA, label ASM, alarm SSH, mesin kpi_trend = exe, daftar site hygiene
```
- **Data uji besar** (Master Tracker, Hygiene, Rinjani, RAN 5G, W36): `tests/test_data_paths.json` (path atau daftar path),
  didahulukan sebelum folder `RNO_TEST_DATA`. Nama berkas toleran spasi ("Master Tracker"/"Master_Tracker").
  Gerbang yang memakai angka dari versi berkas tertentu mencetak modenya: `[patokan …]` atau `[invarian …]`.
- **Golden master** sendiri: `cd tests\golden_f1` lalu `python golden_master.py verify --all`. Default offline (ZMG Tracker
  tidak diambil); `--online` atau `RNO_OFFLINE=0` untuk menyalakan. Baseline jangan direkam ulang tanpa alasan tertulis.
