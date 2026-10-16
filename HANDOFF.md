# HANDOFF — RNO Workbench

Satu-satunya catatan serah terima (status, keputusan, temuan, riwayat). Cara pakai ada di README.md.

> **Asal berkas ini (9 Okt 2026 malam).** HANDOFF.md versi sesi cloud tidak ditemukan di laptop (dicari di folder proyek,
> D:\KERJA, Downloads, Desktop, Documents, OneDrive). Berkas ini disusun dari README 0.9.9 (riwayat dipindah utuh) +
> keputusan yang disampaikan di chat. Bagian "Temuan 9 Okt malam" direkonstruksi dari instruksi chat — **bila versi
> cloud tersedia, gabungkan ke sini** (jangan dua berkas).

## Status singkat
- Versi app: **0.17-F10** (`ui/workbench.py: APP_VERSION`), 16 Okt 2026 — F10: inbox ZMG_Harian = ingest arsip saja, 5G_TA
  DAY dikenali, label ASM, alarm SSH tracker di banding Avail, mesin hitung tunggal RNO_KPI_Trend (core/kpi_trend) untuk
  hygiene mentah, daftar site hygiene = remaining SSH (Workable). Lihat "F10".
- 0.16-F9, 16 Okt 2026 — F9: cell down (semua counter 0 & PRB.DL.Avail 0)
  di H-1..H-3 = HOLD (Avail) (bukan NO DATA), Avail dari CSV 4G_Workable_Daily + ke arsip, banding Avail (Unavail.Dur.Sys) vs
  cell down, sheet Source rentang CSV. Lihat "F9".
- 0.15-F8, 14 Okt 2026 — F8: template PRS by NE (bukan custom view OSS), template harian utama ZMG_Harian (pagi) + 4G_Workable_Daily (sore), ekspor PRS zip-CSV/xlsx per sub-report, Average TA 4G/5G, hygiene mentah sesuai grain (BH tidak aktif), proyeksi disk dari tugas nyata. Lihat "F8".
- 0.14-F7: Workable per band satuan (PIC 13 Okt) + Avail stable, availability dari template Workable, tarikan nyata ASM/RSSI 4G/5G, peringatan disk 60 hari, proyeksi 5G dari whole-network, keluaran satu workbook, **migrasi arsip PMOWS lama selesai** (store bersama satu-satunya tujuan tulis; arsip lama read-only). Lihat bagian "F7".
- 0.13-F6: bug hygiene SSH Tracker (Open_/Closed_),
  Workable multi-hari, Submission Plan, migrasi bertahap ke store bersama (Workable + draf SSH), data hygiene mentah per
  cluster, TQL/XML per cluster. Lihat bagian "F6" di bawah.
- 0.12-F5: PMOWS di store bersama (format lebar, tulis ganda ke arsip lama selama transisi), Request ambil PMOWS, opsi
  L700 = LB, koordinat neighbor.
- Jalan harian: `python run_workbench.py`. Folder kerja laptop: `D:\KERJA\testing app\rno_workbench`.
- Golden master (`core/legacy/engine_v19.py`) **tidak boleh diubah**; isi `state\` tidak disentuh tanpa permintaan.
- Backup sebelum perubahan besar: `_backup\<yyyymmdd-hhmm>\` (hanya berkas yang diubah).
- **Version control (mulai 13 Okt 2026):** git lokal di folder project, tanpa remote (`C:\Program Files\Git\cmd\git.exe`,
  Git for Windows via winget). Commit awal = 0.13-F6. **Satu commit per langkah, pesan "F7-x: …"; semua gerbang dijalankan
  sebelum commit** (FAIL → perbaiki dulu, jangan commit). `.gitignore`: `state\`, `_state\` (state runtime gerbang),
  `_backup\`, `__pycache__\`, `*.parquet` kecuali parquet acuan kecil (`data/indicator_catalog.parquet`, salinan legacy &
  golden, `tests/fixtures/**`) yang dibutuhkan app/gerbang. Backup `_backup\` tetap dibuat sebelum perubahan besar.

## Gerbang (laptop Windows, 16 Okt 2026)
| Suite | PASS | PENDING | FAIL |
|---|---|---|---|
| `tests/run_gates.py` (F0) | 8 | – | 0 |
| `tests/run_gates_f1.py` | 6 | G1.5 | 0 |
| `tests/run_gates_f2.py` | 9 | G2.5 | 0 |
| `tests/run_gates_f3.py` | 7 | G3.1, G3.3, G3.5, G3.10 | 0 |
| `tests/run_gates_f4.py` | 19 | G4.5, G4.21 | 0 |
| `tests/run_gates_f5.py` | 8 | G5.6 | 0 |
| `tests/run_gates_f6.py` | 7 | – | 0 |
| `tests/run_gates_f7.py` | 11 | – | 0 |
| `tests/run_gates_f8.py` | 6 | – | 0 |
| `tests/run_gates_f9.py` | 5 | – | 0 |
| `tests/run_gates_f10.py` | 10 | – | 0 |

Sebab PENDING: G1.5 butuh `Workable_Status_V2.xlsx` · G2.5 & G3.1 (→ G3.3/G3.5/G3.10) butuh **Hygiene Report** (belum ada
di laptop) · G4.5 tinjauan RNO atas draf KWG-1082 · G4.21 kesetaraan PMOWS vs PRS (menunggu tarikan PMOWS 8 Okt) ·
G5.6 kesetaraan per KPI (menunggu tarikan 1 hari, 3–5 site, PMOWS + PRS 4G_KPI_Daily).
Catatan: G2.10 sensitif terhadap beban laptop (game/OBS berjalan → "jendela tampil" 4–6 s); ulangi saat laptop longgar.

Mode gerbang data besar (dicetak di keluaran gerbang): G2.2, G3.4, G4.14 memakai **angka patokan** bila Tracker 2 Okt /
5 Okt ditemukan, selain itu **invarian** lintas versi (saat ini: invarian, Tracker 7 & 9 Okt).

## Yang menunggu
1. **C — kesetaraan PMOWS vs PRS** (`core/prs/kesetaraan.py`, G4.21): tarikan PMOWS Day 8 Okt site yang sama dengan PRS
   (≥1 site L2300 TDD, 1 L900, 1 dengan cell SF). Tujuan: memastikan faktor TDD (0,66 perkiraan) dan definisi SE V2.
   Toleransi disepakati 0,5 % dari ΣNum/ΣDen harian.
2. Hygiene Report → isi `tests/test_data_paths.json` kunci `hygiene` (membuka G2.5, G3.1, G3.3, G3.5, G3.10).
3. Tracker 2 Okt / 5 Okt bila masih ada → `master_tracker` di `tests/test_data_paths.json` (gerbang kembali ke mode patokan).
4. G4.5 tinjauan RNO (tab SSH → "Catat tinjauan RNO").
5. Kode band nama cell `07` = **L700 / LTE Band 28 (APT)**: whole-network export Frequency band 28, DL EARFCN 9285
   (tengah 765,5 MHz), 15 MHz (N75) — 8.913 cell (IP69 4.287 + IP197 4.626); W36 juga L700. Keputusan PIC: masuk LB?
   Sampai ada keputusan: dilaporkan, tidak dinilai. Usul: band dari siteref F3 (W36) sebagai sumber utama, kode nama cadangan.
6. F5 — lihat bagian "F5 — arsip KPI harian" di bawah (yang menunggu dari user).
7. Pensiun app lama (satu hari kerja penuh tanpa app lama).
8. **Konfirmasi PIC lock manual** → salin baris yang disetujui dari sheet Source ("Lock manual → pengecualian?") ke
   `data/workable_band_pengecualian.csv` (app tidak menulis otomatis). Template 4G_Workable_Daily baru sudah dipakai (16 Okt).
10. **Siteref W40** (Mapping Cell name to Sector) → diff W36→W40, W36 cadangan, regresi Workable 15 Okt + draf CKG-0081 (berkas belum ada di laptop).
9. **RNO_KPI_Trend v1.1.3** → salin utuh ke `core/kpi_trend/rno_kpi_trend.py` (sekarang v1.1.2), perbarui `SUMBER_VERSI`, jalankan G10.5.

## F10 — uji ZMG_Harian 15 Okt: inbox, 5G_TA, label ASM, alarm SSH, mesin hitung tunggal, daftar site hygiene (16 Okt 2026)
Commit: F10-1 a061e51 · F10-2 9bc5dd2 · F10-3 df6ab63 · F10-4 e58b6ef · F10-5 3e2c09e · F10-6 + F10-7 (catatan ini, versi
0.17-F10). Gerbang `tests/run_gates_f10.py` (G10.1–G10.6); fixture `tests/fixtures/f10` = CSV asli ZMG_Harian IP69/IP197 15 Okt
disaring ke 10 site uji (preamble & kepala asli); CSV utuh lewat `test_data_paths.json` `zmg_harian_1015`, exe lewat `kpi_trend_exe`.
- **F10-1 inbox**: sub-report ZMG_Harian (4G_TA/ASM/RSSI, 5G_TA/RSSI) = ingest arsip saja. 6 ERROR palsu 18:00 berasal dari
  hitung % ter-resolve yang memakai pembaca Workable (`read_prs_csv`) — kini dibaca longgar (`inbox.entitas_cell`; ASM = objek
  bukan cell) dan galatnya tidak menggagalkan berkas → "masuk: x selesai, y gagal" = status ingest arsip.
- **F10-2 5G_TA DAY** kepala 'Date,gNodeB Name,Cell Name,NR Cell ID,…' dikenali (dulu hanya 'Time') → arsip 5G 1d: IP69
  37.192, IP197 26.904 baris (G10.2, CSV asli).
- **F10-3 label ASM**: jumlah cell = (eNodeB, LocalCell) unik — IP69 171.449 baris → 171.402 cell (dulu "171449 cell" dari kunci
  LC-SE-eNodeB; selisihnya kecil karena hampir semua local cell punya 1 sector equipment). Proyeksi disk ASM kini dari baris/hari.
- **F10-4** sheet "Avail vs cell down": 'lock manual' → **'Unavail.Sys = 0 (lock / cell tidak ter-setup)'** + kolom **Alarm
  SSH tracker** (teks SA Alarm dari Detail Hygiene): CKR-1658 BBU CPRI Optical Module…Not Ready, KWG-2080 Board Not In Position
  = hardware, bukan lock. Alarm juga ditempel di alasan kandidat pengecualian (tetap TIDAK ditulis otomatis).
- **F10-5 mesin hitung tunggal** `core/kpi_trend/rno_kpi_trend.py` = salinan utuh RNO_KPI_Trend **v1.1.2** (md5 8210174613bb…,
  sumber `awikwok\rno_kpi_trend.py` = exe 15 Okt 13:40) — **v1.1.3 yang disebut "dilampirkan" tidak ditemukan di laptop**; ganti
  berkas utuh + `SUMBER_VERSI` lalu jalankan G10.5. Hygiene mentah: frame arsip → CSV format PRS → `process()` (TA 4G/5G, ASM,
  NI 5G); rumus TA lama (`rata_ta`/bobot) dihapus. Kolom: Sampel TA, Avg TA (m), % TA > 3 km, TA P90 (m) di 4G_TA/5G_TA; Cell Name
  (dari 4G_TA/4G_RSSI tarikan yang sama), # antena aktif, ASM max, ASM imbalance di 4G_ASM; sheet Harian_4G_Cell, Harian_5G_Cell,
  5G_NI_Harian. Ambang di Pengaturan: kt_ta_bobot, kt_ta_jauh_km, kt_ta_p90, kt_asm_ambang, kt_asm_metode, kt_asm_abaikan,
  kt_nr_ni_max, kt_rssi_max. G10.5: ASM > 6 CKR-1403 LC5/6/8/9 · CKR-1599 LC5/8 · KWG-2022 LC16 · TNG-1627 LC5/8 = catatan SSH;
  CKG-0081 531/532 Avg TA 215/216 m, P90 380/381 m; hasil = RNO_KPI_Trend.exe (mode baris perintah) selisih 0.
- **F10-6 daftar site hygiene mentah**: default **remaining SSH = Workable terakhir** (urut Priority; tanpa Workable → remaining
  SSH tracker aktif); pilihan daftar tab Tarik / Submission Plan / daftar manual (combobox di sebelah tombol). Kolom Priority Class,
  KPI Status, Hygiene Class dari Workable terakhir. Log: sumber + jumlah site, baris per sheet, site tanpa data + sebab.
- **Langkah 7 — hygiene mentah 15 Okt dijalankan ulang** (jalur core app, 16 Okt): 5G_TA IP69/IP197 masuk arsip (lainnya sudah
  dari 18:00, dilewati sha256). 152 site (remaining SSH = Workable 15 Okt) / 73 cluster: 4G_TA 1.794 baris/151 site · 4G_ASM
  1.769/150 · 4G_RSSI 1.794/151 · 5G_TA 385/98 · 5G_RSSI 9.168/98 (per jam). Tanpa data: 53 site tanpa 5G (tanpa cell NR),
  MGW-0067 tanpa ASM, KWG-0065 tidak ada di tarikan (= NO DATA Workable). ASM > 6 dB: 32 baris di 18 site. Berkas
  `state\output\hygiene_mentah\2026-10-15\ulang_F10\` + `Rincian_per_site_2026-10-15.csv` (berkas 17:53 di folder induk sedang
  terbuka di Excel → tidak ditimpa).

### F10 lanjutan (review 0.17-F10 diterima, 16 Okt malam)
- **Langkah 1 (v1.1.3) TERTUNDA**: berkas rno_kpi_trend.py v1.1.3 (md5 759586a9a13275d49f2a38652a8a2282) tidak ada di laptop
  (dicari di D:\KERJA, Downloads, Desktop, Documents — hanya v1.1.2). Taruh berkasnya mis. di `awikwok\rno_kpi_trend.py`, lalu:
  salin utuh ke `core/kpi_trend/`, `SUMBER_VERSI` = 1.1.3 + md5 baru, rebuild exe (build_exe.bat), G10.5 (exe vs hygiene = 0).
- **F10-8** sebab tanpa data dipisah: 'tidak punya 5G (tidak ada di whole-network NR)' tidak dihitung data kurang; hanya
  'punya 5G/4G tapi tidak ada di tarikan (sheet…)'. Whole-network laptop bertanggal 9 Okt (lebih tua dari tarikan) → site
  yang punya data teknologi itu di tarikan hari ini tetap dianggap punya (BKS-1220 tidak ada di whole-network 9 Okt). 15 Okt
  (151 site): data kurang 3 — MGW-0067 (4G_ASM), KWG-0065 (semua 4G; tidak punya 5G), KWG-1013 (punya 5G tapi 5G_TA/5G_RSSI
  tidak ada); 54 site 'tidak punya 5G' = bukan data kurang (dulu 53–55 dihitung "tanpa data").
- **F10-9** sheet 'ASM vs tracker': Issue Subcategory 06.x vs ASM > ambang hari itu. 15 Okt (tracker 'remaining SSH 16-oct
  update'): masih > 6 dB 3 (CKG-0379 LC131 11,4 · CKR-1403 LC5/8/6/9 · CKR-1599 LC8/5); kode bukan 06.x tapi ASM di Detail
  Hygiene 5 (KWG-1992, KWG-2022, TNG-1627, KWG-1982, SOR-0059); temuan baru 10 (mis. KWG-2071 LC4 19,4 / LC7 16,5, CKG-8232
  LC5 12,8, MGW-0727 LC9 10,8); kandidat tutup 0. Berkas `state\output\hygiene_mentah\2026-10-15\ulang_F10b\`.
- **MGW-0067 tanpa ASM**: small cell (eNodeB `XCH_561SC223N23_5G_XLC_SUNSET_ROAD_SC`, LocalCell 51/91) ada di 4G_TA/4G_RSSI
  tetapi eNodeB-nya TIDAK ADA SAMA SEKALI di ekspor 4G_ASM (objek CellSectorEQUIP) IP69 maupun IP197 → bukan masalah app.
  Dugaan: small cell tanpa objek sector equipment (antena terintegrasi) atau NE tidak terpilih di sub-report 4G_ASM — cek di
  PRS (objek 4G_ASM) / MML `LST SECTOREQM` di eNodeB tsb.
- **Review 0.16-F9** (KPI Status H-1 tanpa syarat Avail, kolom Pola site-wide, daftar kandidat pengecualian band) sudah
  dikerjakan: commit f8753b1 (F9-7).

### F10 lanjutan 2 (review c72b035/9031a69/1faf474 diterima, 16 Okt malam)
- **kpi_trend v1.1.3 MASIH TERTUNDA**: `D:\KERJA\testing app\awikwok\rno_kpi_trend.py` tetap v1.1.2 (md5 8210174613bb…,
  `VERSION = "1.1.2"`, diubah 15 Okt 13:34); pencarian seluruh D:\ dan C:\Users\Nhael untuk `VERSION = "1.1.3"` / md5
  759586a9… nihil. Build exe tidak dijalankan (exe dari v1.1.2 tetap).
- **Siteref W40 TERTUNDA**: berkas "Mapping Cell name to Sector_XLSmart_Huawei" W40 tidak ada di laptop (hanya W36_20260907 di
  D:\KERJA\reference). Diff W36→W40 + regresi Workable 15 Okt / draf CKG-0081 menunggu berkasnya.
- **F10-11 draf SSH dua vonis**: `core/ssh/vonis_profil.py` + `data/ssh_vonis_profil.csv`. Kolom 'Vonis S1..' = laporan
  (profil_ssh_4g_EXP.csv, seperti sebelumnya, dasar hitungan PASS/NOT PASS); 'Ambang PIC' + 'Vonis PIC S1..' = ambang toleransi
  reviewer DIBACA dari data/workable_daily_ambang.csv (LOWBAND→L850/L900, MIDBAND_18→L1800, MIDBAND_21→L2100, HIGHBAND→L2300;
  CQI >7, Rank2 >20%, QPSK <50%, SE >1,1/1,5/1,5/1,9); KPI tanpa ambang PIC '-'. Baris 4 sheet: jumlah KPI×sektor PASS di PIC tapi
  NOT PASS di laporan. Profil ketiga (mis. SEMB): satu berkas `data/ssh_vonis/SEMB.csv` (kpi,ambang) → otomatis ikut. Tabel UI:
  kolom 'Vonis PIC'. G10.9 memakai `CONTOH_Draf_SSH_4G_KPI_JAW-JK-CKG-0081.xlsx` (angka rekaan): SE MIDBAND_18 1,36–1,40 →
  laporan NOT PASS (>1,5) & PIC NOT PASS (>1,5); SE MIDBAND_21 1,42–1,47 → laporan NOT PASS (>1,7) & PIC NOT PASS (>1,5);
  ringkasan 0 (tidak ada KPI×sektor yang PASS PIC tapi NOT PASS laporan di contoh itu).
- **F10-12** CSV `ASM_temuan_baru_<tgl>.csv` (Site, Cell Name, Local cell ID, ASM imbalance (dB), Tanggal) di samping hygiene
  mentah, dari sheet ASM vs tracker status 'temuan baru'. 15 Okt: 14 cell di 10 site (`state\output\hygiene_mentah\2026-10-15\
  ulang_F10c\`) — mis. KWG-2071 LC4 19,4 / LC7 16,5, CKG-8232 LC5 12,8, MGW-0727 LC9 10,8.

## F9 — Workable: cell down, Avail dari CSV, Source (15–16 Okt 2026)
Commit: F9-1 2921038 · F9-2 60466d3 · F9-3 24b8980 (review user 16 Okt: diterima) · F9-4 c9d2fe9 · F9-5 afaa4f5 · F9-6 (versi 0.16-F9).
Selisih aturan sesudah F9-4: kolom "Cell down H-1" (F9-1 di bawah) kini "Cell down H-1..H-3", syarat cell down H-1 → H-1..H-3.

### F9-1 cell down = HOLD (Avail), bukan NO DATA (temuan user 14 Okt)
- Cell dengan Integrity terisi, `L.ChMeas.PRB.DL.Avail` = 0 dan SEMUA counter = 0 = cell down (tidak melayani sepanjang hari),
  dideteksi per cell per hari (`workable_prs.cell_down`). ≥1 cell down di H-1 → KPI Status HOLD (Avail), Priority "HOLD · Avail
  <99%", Avail "N · cell down H-1 (PRB.Avail=0)". Dulu: band mati penuh → NO DATA; band mati sebagian → tersembunyi (rasio hanya
  dari cell hidup → bisa PASS; mis. KWG-1082 L850 2/3, TGR-8667 L2300 1/3, CKR-1313 L850 2/3, CKR-1646 L1800/L2100 1/3).
- Kolom baru: "Cell down H-1" (band k/n), "Cell down hari" (hari dengan ≥1 cell mati di jendela H-1..H-n, n = hari Avail),
  "KPI Status band aktif" (penilaian KPI band hidup saja; "— (site down)" bila semua band mati); sheet "Cell down" (site, band,
  cell, tanggal, jumlah hari, eNodeB). PASS streak & pembanding @TDD memakai status KPI sebelum override (= acuan user);
  kolom "Status (profil pembanding)" tidak di-override. Missing KPI band yang mati penuh dibersihkan.
- NO DATA hanya bila site tidak ada di hasil PRS — kolom **Catatan** "tidak ada di CSV PRS — cek objek NE" (mis. KWG-0065).
- `data/workable_band_pengecualian.csv` (site, band, alasan; default kosong): band yang sengaja dimatikan tidak dihitung cell down
  dan tidak dinilai.
- Ikut diperbaiki: attrs hasil (teks pembanding, status asli) hilang di `run_remaining` (merge) → sheet Source "Pembanding: -".
- Gate G9.1 (CSV nyata 11–13 Okt IP69+IP197, remaining SSH 14 Okt, Tracker 14 Okt): 14 HOLD (Avail), 1 NO DATA, per site =
  `Workable_Remaining_SSH_2026-10-13_PRS_fixCellDown.xlsx` (KPI Status, Priority, Avail, Cell down, band aktif, TDD-sensitive,
  PASS streak, sheet Cell down 77 cell). Selisih yang diketahui: Failed KPI KWG-2080 "below 22.4%" (app, dari SE 1,1634) vs
  22.5% (acuan, dari SE dibulatkan 1,163).
- Priority 13 Okt sebelum → sesudah: P1 10 → 10 · P2 31 → 27 · P3 83 → 80 · HOLD QPSK 20 → 20 · HOLD Avail 0 → 14 · P4 8 → 1.

### F9-2 Avail dari CSV 4G_Workable_Daily + ke arsip
- CSV Workable yang memuat L.Cell.Unavail.Dur.Sys: Avail per band per hari dihitung langsung dari CSV (1 − ΣUnavail/(n_cell ×
  86400); `workable_prs.avail_long`, sejak F7-3) dan kini juga DISIMPAN ke arsip KPI (source=PRS, 4G 1d): saat Hitung (CSV di
  prs_result, sha256 sama → lewat) dan saat "Proses semua" tab Data (dulu hanya disalin ke prs_result). Arsip = cadangan bila
  kolom tidak ada. Ambang ≥99% H-1..H-3 tetap.
- Deteksi cell down (F9-1) tetap jalan walau kolom Unavail ada: counter Sys tidak menangkap lock manual (Unavail = 0 tetapi
  semua counter 0). Dengan Unavail nyata, cell yang mati karena sistem di H-2/H-3 juga menjadi HOLD (Avail) lewat aturan Avail.
- CSV 11–13 Okt yang ada belum memuat kolom itu (template lama) → G9.2 memakai salinan sintetis + kolom Unavail: Avail
  "Y (3/3 hari)" 132/137 site lengkap tanpa cell down; arsip = CSV untuk 1.539 site×band×hari.

### F9-3 sheet Source: rentang CSV & tanggal dinilai
- Baris "Source" kini "PRS 4G_Workable_Daily (Day) · rentang CSV 2026-10-11 s/d 2026-10-13 · dinilai H-1 = 2026-10-13 · …" dan
  baris baru "Data CSV" = rentang tanggal per berkas yang dipakai (dulu hanya "tanggal 2026-10-13 (Day)") (G9.3).

### F9-4 cell down H-1..H-3 → HOLD (Avail) (16 Okt, konsisten dengan aturan Avail PIC ≥99% H-1..H-3)
- ≥1 cell down di H-1, H-2 **atau** H-3 (jendela = hari Avail, `AVAIL_HARI`) → HOLD (Avail). Dulu hanya H-1 → site yang cell-nya
  mati di H-2/H-3 lolos padahal aturan Avail menahannya.
- Kolom "Cell down H-1" → **"Cell down H-1..H-3"**: band k/n per hari, mis. "L2300 1/3 @H-2, L2300 1/3 @H-3" (n = cell band itu
  pada hari itu; H-1 dulu, band urut frekuensi). Avail "N · cell down H-2, H-3 (PRB.Avail=0)" (hari yang ada cell down).
  "KPI Status band aktif" tetap dari data H-1 (band mati penuh di H-1 dikeluarkan).
- PASS streak, pembanding @TDD, kolom profil tetap dari status sebelum override (`attrs["status_asli"]`); "KPI Status H-1" =
  status tampil hari dinilai (HOLD), sama seperti acuan.
- Gate G9.1 (CSV 11–13 Okt): **17 HOLD (Avail)** (dulu 14), tambahan JAW-JB-CKR-8573 (L2300 1/3 @H-2/H-3; sebelumnya PASS/P2),
  JAW-JB-KWG-1940 (L1800+L2100 1/3 @H-2/H-3; FAIL/P3), JAW-JB-CKR-1384 (L1800+L2100 1/4 @H-2/H-3; FAIL/P3). Site lain = acuan.
  Priority 13 Okt: P1 10 · P2 26 · P3 78 · HOLD QPSK 20 · HOLD Avail 17 · P4 1.

### F9-5 banding Avail (Unavail.Dur.Sys) vs cell down
- `workable_prs.banding_avail(jendela, tanggal, ambang, pengecualian)`: per site, Avail dari L.Cell.Unavail.Dur.Sys (ada
  hari×band < ambang di H-1..H-n) vs deteksi cell down; site yang beda + sebab:
  **lock manual** (cell down, Unavail.Dur.Sys ≈ 0 s — counter Sys tidak menghitung lock) · **sistem (gangguan sebagian hari)**
  (Avail < 99% tanpa cell down; counter tidak nol) · **+ integrity < 100%** (ada baris site dengan Integrity < 100%).
- UI (Hitung, sumber PRS): log "Avail (Unavail.Dur.Sys) vs cell down: x/y site sama, z beda — …", sheet **"Avail vs cell down"**,
  baris Source. CSV tanpa kolom (template lama) → log "banding dilewati; impor ulang template 4G_Workable_Daily baru".
- **Data nyata belum ada**: CSV terbaru di prs_result (15 Okt 23:29, IP69/IP197, 12–14 Okt) masih template lama (35 kolom, tanpa
  L.Cell.Unavail.Dur.Sys). G9.4 memakai salinan sintetis (lock manual / sistem / integrity 95%) — banding nyata menunggu
  impor ulang template baru di PRS + tarikan.

### F9-7 review data nyata 13–15 Okt (template Unavail baru; review 0.16-F9 diterima 16 Okt)
- **KPI Status H-1/H-2/H-3 = penilaian KPI hari itu saja** (tanpa syarat Avail / override cell down). HOLD (Avail) hanya di
  KPI Status utama + Priority. PASS streak menghitung kolom harian ini (H-1 dulu: status sebelum override cell down — sama
  untuk acuan 13 Okt). Contoh nyata: JAW-JK-CKG-0173 cell down hanya @H-3 → KPI Status HOLD (Avail), H-1 PASS.
- Sheet "Avail vs cell down" + kolom **Pola**: 'site-wide (power/TX) @H-x' bila pada hari itu semua band site turun dengan %
  sama (selisih ≤ `TOL_POLA` 0,5 poin) atau semua cell semua band mati; selain itu 'per band/cell'. Data nyata: 16/23 site
  beda status = site-wide (mis. TGR-8593 76,9% semua band @H-1); per band/cell mis. CBN-3786, lock L2300 KWG-2080.
- Source "Lock manual → pengecualian?": band dengan cell down + Unavail.Dur.Sys = 0 (semua site di keluaran), satu baris
  `site,band,alasan` per band siap salin ke `data/workable_band_pengecualian.csv` — **tidak ditulis otomatis** (menunggu PIC).
  Urutan: persisten semua hari dulu; "sementara … site-wide - bukan lock band?" = seluruh site mati hari itu (BKS-1220 @H-2,
  CBI-0269 @H-3), kemungkinan bukan lock band. Data nyata 15 Okt: 18 band, 7 persisten (TGR-0090 L2300, TGR-8667 L2300,
  CBI-0269 L2300, CKR-1658 L2300, KWG-1013 L850 + L2300, KWG-2080 L2300).
- Fixture nyata `tests/fixtures/f9/real_1315/` (CSV IP69+IP197 13–15 Okt) → G9.5.

### Catatan gerbang G2.9 (15 Okt)
- G2.9 (jendela: Masuk → arsip → draf SSH) dua kali gagal diam-diam saat suite penuh (stdout & stderr kosong, ±8 s), tidak bisa
  direproduksi sendirian (13× lolos, termasuk di bawah beban F3). Diduga proses uji jatuh saat `destroy()` sehingga baris hasil
  yang masih di buffer hilang. Gerbang kini mem-flush hasil sebelum menutup, menilai dari baris itu, dan mencatat
  "PERHATIAN: proses keluar rc=…" bila keluar tidak bersih; FAIL kini memuat rc. Bila muncul lagi, rc itu petunjuk berikutnya.

## F8 — template harian PRS by NE, ZMG_Harian, ekspor PRS zip/xlsx (14 Okt 2026)
### F8-1 KOREKSI objek template: by NE, bukan custom view OSS
- **Custom view OSS (Taishan01/02, Rule sView_OSS) ≠ seluruh jaringan** — view itu hanya berisi sebagian site. Semua
  template terjadwal/harian kini by NE: `objectViewType BYLEVEL`, `objectInstance` PLMN kosong → objek dipilih saat
  run/jadwal: **pilih semua NE** (seperti 4G_ASM_RSSI / ZMG_Harian yang lolos impor).
- `core/prs/scheduled.py`: `build()` selalu mode `empty`; `to_scheduled()` mengganti objek tetap/custom view dengan blok by
  NE (template lama 4G_TA dan 5G_RSSI_ZMG ternyata memakai objek tetap/view → diganti); `periksa()` menolak BYVIEW/sView_OSS
  dan objek tetap. `data/prs_view_groups.json` + `view_groups()` dihapus. `xml_builder.run_view` tetap ada (bukan default).
- `data/prs_templates/terjadwal/` dibangkitkan ulang: 18 XML (9 per IP), semua BYLEVEL, lolos periksa + validate_xml.

### F8-2 template harian utama: ZMG_Harian (pagi) + 4G_Workable_Daily (sore)
- `data/prs_templates/terjadwal/ZMG_Harian_IP69.xml` / `_IP197.xml` (dari user, TIDAK dibangkitkan): satu report per IP,
  5 sub-report by NE + Yesterday — 4G_TA DAY (L.RA.TA.UE.Index0–11) · 4G_ASM DAY (CellSEqm, RSSI Ant0–7) · 4G_RSSI DAY
  (L.UL.Interference.Avg/Max/Min) · 5G_TA DAY (N.RA.TA.UE.Index0–15) · 5G_RSSI HOUR (N.UL.NI.Avg). User counter sengaja dibuang
  (ID beda per IP). Workable TIDAK ikut (tugas sore = 4G_Workable_Daily dengan L.Cell.Unavail.Dur.Sys).
- `scheduled.periksa_harian()`: syarat terjadwal + validate_xml + struktur tiap sub-report = sheet template asli yang lolos
  impor (4G_TA "Subreport 1"/"5G", 4G_ASM_RSSI "ASM"/"RSSI", 5G_RSSI_ZMG "5G"; NE, objek, kolom tampil, grain, system counter
  + ID). Kedua XML bersih (G8.2).
- Tombol "Template terjadwal" (tab Tarik) = `tulis_harian()` → ZMG_Harian + 4G_Workable_Daily per IP; "+ terpisah (lama)" =
  `tulis_semua()` (template terpisah lama tetap ada sebagai opsi).

### F8-3 ekspor PRS: zip-CSV dan xlsx per sub-report
- Inbox & tab Data menerima KEDUA bentuk ekspor PRS: zip berisi satu CSV per sub-report
  (`ZMG_Harian_IP69_Query_Result_<stamp>(4G_ASM).csv`) dan .xlsx satu sheet per sub-report (nama sheet = judul). Tiap bagian
  dikenali dari judulnya & kepala kolom lalu dirute: 4G_TA, 4G_RSSI → arsip 4G · 4G_ASM → 4G_SEQ (kunci local cell + sector
  equipment + eNodeB ID) · 5G_TA, 5G_RSSI → 5G. IP dari nama report (ZMG_Harian_IP69/197) → log "menggantikan batch" antar-IP
  hilang. xlsx: tanggal → teks ekspor CSV (DAY = tanggal saja), Integrity numerik → "NN%".
- **Bug diperbaiki:** kunci baris terbaru (report, ip, ne, local_cell, waktu) tanpa sub-report → 4G_TA & 4G_RSSI dari report
  yang sama saling menimpa per cell. Kolom `report` di Parquet kini `<report>(<sub-report>)`.
- **Bug diperbaiki:** deteksi grain berkas kecil (< 5 baris data) ikut membaca penutup "Total N Records" → harian terbaca 1h.
- Template lama (4G_ASM_RSSI, 4G_TA(_Dhika), 5G_TA_Dhika/ZMG, 5G_RSSI_ZMG, RSSI_5G) tetap dikenali (dari isi, bukan nama).
- Fixture `tests/fixtures/f8/ZMG_Harian_IP69_Query_Result_*.zip|.xlsx` sintetis dari potongan berkas nyata 14 Okt (ASM, RSSI,
  5G RSSI nyata; 4G_TA/5G_TA bin buatan pada cell yang sama) — **ganti dengan tarikan ZMG_Harian asli begitu ada** (G8.3).

### F8-4 Average TA (hygiene mentah & Request)
- 4G: Σ(bobot×L.RA.TA.UE.Index_i)/ΣIndex_i, i = 0–11, bobot titik tengah bin LTE (m): 78; 195; 390; 780; 1482; 2730; 5070;
  10530; 22230; 41730; 65130; 76830. Request "Average TA (benar)" (kpi_map) diganti ke bobot ini (dulu 156…76830 tanpa
  Index11); "Average TA (meniru server)" tetap sebagai pembanding.
- 5G: bobot NR dari user counter "NR_Average TA" (5G_TA_Dhika) untuk Index0–12: 19,5; 78; 195; 390; 741; 1365; 2535; 5265;
  11115; 22815; 44265; 79365; 100815 m. Index13–15 tidak ada di definisi mana pun → kolom mentah tampil, tidak ikut
  dirata-rata (dicatat di Source). "Average_TA (m)" di 5G_TA_ZMG memakai bobot LTE untuk counter NR → salah, tidak ditiru.
- Hygiene mentah: kolom "Average TA (m)" di sheet 4G_TA & 5G_TA; Source memuat definisi bobot (G8.4). Request 5G belum ada
  (Request membaca arsip 4G).

### F8-5 BH tidak aktif; hygiene mentah sesuai grain tarikan
- RNO menerima data mentah sesuai grain tarikan (ZMG_Harian: 4G_TA/4G_ASM/4G_RSSI/5G_TA harian, 5G_RSSI per jam) → sheet
  hygiene mentah 4G_TA · 4G_ASM · 4G_RSSI · 5G_TA · 5G_RSSI tanpa label/kolom BH. Logika BH tetap ada (`SHEETS_BH`, aktif bila
  `hygiene_mentah.BH_AKTIF = True`; diuji G6.4), default mati (G8.5).
- **Dihapus dari daftar tunggu: tarikan hourly untuk BH** (tidak diperlukan).

### F8-6 proyeksi disk dari tugas nyata
- `scheduled.tugas_terjadwal()`: counter per (tech, grain) dibaca dari XML tugas yang benar-benar dijadwalkan — ZMG_Harian
  (pagi) + 4G_Workable_Daily (sore) + setting `template_terjadwal_lain` (nama template lain yang memang dijadwalkan, dipisah
  koma; default kosong). Template yang tidak dijadwalkan (4G_KPI_Daily, Hourly_Core, ASM per jam, …) TIDAK dihitung.
- Objek: 4G dari whole-network LTE (`arsip_kpi.hitung_lte`, ±5 s, dihitung di latar & di-cache hanya bila berkas LTE/NR ada — G2.9 sekali gagal diam-diam di bawah beban suite penuh sebelum syarat ini), 5G dari NR, ASM dari tarikan
  diarsip. Tugas dihitung walau belum pernah diarsip (byte/counter perkiraan).
- Laptop 14 Okt: 4G harian 44 counter (ZMG 4G_TA 12 + 4G_RSSI 3 + Workable 29) × 344.221 cell = 1,63 GB/bulan · 4G_SEQ harian
  8 × 326.067 = 0,14 GB/bulan · 5G harian 16 × 66.543 = 0,07 GB/bulan (perkiraan) · 5G per jam 1 × 66.543 = tetap 0,07 GB →
  **±1,8 GB/bulan + 0,07 GB tetap; sisa D: 53,3 GB, kebutuhan 60 hari 3,8 GB, cukup ±866 hari** (G8.6).

### Menunggu dari user (F8)
1. Impor ZMG_Harian_IP69/197 + 4G_Workable_Daily_IP69/197 ke PRS dan jadwalkan (pilih semua NE); kirim tarikan ZMG_Harian
   asli (zip atau xlsx) untuk mengganti fixture sintetis G8.3.
2. Bila ada template lain yang dijadwalkan, isi setting `template_terjadwal_lain`.
3. Konfirmasi Closed_ = Admin/Doc; keputusan PIC L700; G5.6. (Grup view per IP dan tarikan hourly untuk BH: dihapus.)

## F7 — aturan Workable 13 Okt (14 Okt 2026)
### F7-1 version control — lihat "Status singkat".
### F7-2 Workable per BAND SATUAN (sumber: konfirmasi PIC 13 Okt; alasan reject Submission Plan 13 Okt menyebut band satuan)
- Dinilai per L850/L900/L1800/L2100/L2300 (L700 hanya bila opsi "L700 = LB"), bukan LB/MB/HB. Kolom `SE L2100` dst.;
  sheet Per band ikut band satuan.
- `data/workable_daily_ambang.csv` kolom `profil,sumber`: **reviewer** (default, PIC 13 Okt "ambang toleransi reviewer"):
  SE L850/L900 >1,1 · L1800/L2100 >1,5 · L2300 >1,9; Rank2 >20 semua band (**ASUMSI**: PIC tidak menyebut band); CQI >7;
  QPSK <50 blokir (PIC 8 Okt, tidak dicabut). **spesifikasi 8 Okt** (pembanding): SE 1,0/1,5/1,7; Rank2 20/35/35; CQI >7;
  QPSK <50. Profil dipilih di tab Workable (setting `workable_profil`); tiap run menghitung profil lain → kolom
  `Status (<profil>)` + jumlah site berubah (log & Source).
- **Avail stable** (PIC 13 Okt, ≥99%, blokir, semua profil): availability per band H-1..H-n (setting `avail_hari`, default 3)
  dari PRS `L.Cell.Unavail.Dur.Sys` (4G_KPI_Daily), PMOWS `4G_NAV_Exclude_Project_KPI` (= Sys saja, setara PRS; ASUMSI
  varian), arsip lama. Gagal → status **HOLD (Avail)** / kelas "HOLD · Avail <99%"; alasan di Failed KPI
  ("Avail L2100 97.2% H-2 (thr >=99%)"). **Revisi F7-3 (user 14 Okt):** data availability < n hari → status KPI TIDAK
  diturunkan, kolom **Avail** = "belum dinilai (k/3 hari)"; HOLD (Avail) hanya bila ada hari < 99%; "Y (3/3 hari)" bila
  lengkap & lolos; NO DATA hanya bila KPI-nya sendiri kosong. Riwayat KPI Status H-2/H-3 = KPI saja (tanpa Avail).
- Mode lama (`WD.VERSI_LAMA`: kelompok + spesifikasi 8 Okt + tanpa Avail) dipakai gerbang regresi G4.16–G4.20, G6.2, G6.3.
- Temuan PRS 8 Okt: KWG-1015/1017/1114 gagal SE L2100 (KWG-1015 dulu PASS lewat MB 1,64). **Koreksi:** CBI-8363 L2100
  lolos (SE 1,504, CQI 9,9, Rank2 43, QPSK 11,8); site tetap tidak PASS karena L850 (SE 0,805, CQI 6,73, QPSK 59 → HOLD).
- Sebaran KPI Status (G7.2, `python tests\run_gates_f7.py --detail`): 11 Okt lama PASS 70/FAIL 38/MARG 19/HOLD 20/ND 10 →
  per band reviewer 51/50/25/21/10 → spesifikasi 52/50/24/21/10. 12 Okt lama 77/35/23/16/8 → reviewer 56/49/29/19/6 →
  spesifikasi 59/46/28/19/7. Dengan Avail (arsip kosong): NO DATA 61 (11 Okt) / 62 (12 Okt).

### F7-3 availability dari template Workable (14 Okt)
- `data/prs_templates/4G_Workable_Daily_IP69/IP197.xml` + `L.Cell.Unavail.Dur.Sys` (id 1526727209 di kedua IP), tetap 1
  sheet DAY, nama report tetap → **perlu IMPOR ULANG ke PRS** (XML preset dari tab Tarik ikut memuatnya, G7.3).
- `workable_prs.avail_long()`: CSV Workable (semua tanggal di `prs_result`) → availability per site×band×hari; digabung
  dengan arsip (PRS 4G 1d / PMOWS NAV / arsip lama). Sebaran 11/12 Okt dengan Avail ON (data belum ada) = sama dengan
  per band reviewer tanpa Avail (PASS 51 / 56), kolom Avail "belum dinilai (0/3 hari)".

### F7-4 tarikan nyata 14 Okt (4G_ASM_RSSI + RSSI 5G) & Master Tracker 14 Okt
- **(ASM).csv** (2 berkas, IP tidak tercantum di nama): hasil report PRS berpembuka, kepala `Date,eNodeB Name,Local cell
  ID,Sector equipment ID,eNodeB ID Configured with Sector Equipment,Integrity,L.CellSectorEQUIP.UL.RSSI.Avg.Ant0..7(dBm)`,
  NIL = port kosong; **DAY** 13 Okt; 154.845 + 171.222 baris. Ditolak dulu karena deteksi inbox mewajibkan `Cell Name`
  (CellSEqm tidak punya) → kini PRS_RESULT tech 4G_SEQ. Kunci baris = local cell + sector equipment + **eNodeB ID**
  (SUM-LA-LIW-0020 pindah eNodeB ID di tengah hari: 690288 Integrity 87% / 850490 12%, 6 sector equipment ganda → dulu
  terbaca 1h). Grain: teks waktu tanggal saja = 1d.
- **(RSSI).csv**: `Date,…,Cell Name,LocalCell Id,…,L.UL.Interference.Avg/Max/Min(dBm)`, **DAY**, 155.727 + 173.226 baris →
  arsip 4G 1d (tab Data "Proses semua": PRS_RESULT non-Workable kini diarsip, dulu "referensi saja").
- **RSSI_20261014_081953_5G.csv**: ekspor tanpa pembuka, `Time,gNodeB Name,Tower ID,Cell ID,Cell Name,NR Cell ID,gNodeB
  Function Name,gNodeB ID,Integrity,N.UL.NI.Avg(dBm)`, **per jam** 13 Okt 00–23, 1.523.935 baris, 63.770 cell, tanpa counter
  user → PRS_QUERY, kini masuk arsip 5G 1h (inbox & tab Data); nama report cap waktu dibuang → `RSSI_5G`.
- Hygiene mentah: cadangan bila BH per jam belum ada — ASM / 4G RSSI harian (`bh_driver` = "harian (report DAY, bukan
  BH)"), 5G RSSI rata-rata 24 jam per cell ("tanpa penentu BH"). Plan 13 Okt: ASM 20/21 site, 4G RSSI 21/21, 5G 17/21.
  G6.4 memakai potongan berkas nyata (`tests/fixtures/f7`); bagian BH per jam tetap sintetis (BH tidak aktif sejak F8-5; tidak menunggu tarikan hourly).
- Master Tracker 14 Okt dimuat (36.876 baris, 4.310 site ZMG / 141 cluster; diff vs 13 Okt: MOCN Status 8, Actual MOCN Date
  9, Cell Status 4G 482 / 5G 203). **Folder pantau (`tracker_watch`) kosong** → isi lewat tab Tracker "Folder pantau…"
  (mis. D:\KERJA\DOWNLOAD) supaya Tracker baru dikenali otomatis.

### F7-5 peringatan disk (14 Okt)
- Aturan lama "terpakai ≥ 80%" diganti: **WARNING bila sisa < kebutuhan 60 hari ke depan atau < 10 GB**
  (`arsip_kpi.ketahanan_disk / peringatan_disk`, `DISK_HARI=60`, `DISK_MIN_GB=10`). Kebutuhan = daily (gb_hari × hari) +
  hourly sampai keadaan tetap (retensi) dikurangi ukuran sekarang; hanya tech/grain yang sudah diarsip (bukan "perkiraan").
- Panel arsip (tab Data): "disk: kebutuhan 60 hari ke depan X GB · cukup untuk ±N hari". Laptop 14 Okt: sisa D: 54,4 GB,
  kebutuhan 60 hari 6,6 GB, cukup ±498 hari (dari 4G 1d + 5G 1h yang sudah diarsip).

### F7-6 proyeksi 5G dari whole-network (14 Okt)
- `arsip_kpi.lingkup()`: cell 5G dihitung dari NR_Cell_WholeNetwork_*.csv yang dimuat (`state/wholenet`, cache per mtime,
  dipanaskan di thread latar saat start): **66.543 cell** (IP69 39.932 + IP197 26.611), 13.351 gNodeB (8.276 + 5.075 — user
  menyebut 8.241 + 5.038; selisih kecil dari nama NE). Objek ASM harian = tarikan yang diarsip (326.067 sector equipment,
  13 Okt). Angka tetap LINGKUP hanya cadangan (ditandai dugaan).
- Proyeksi laptop 14 Okt (byte/counter terukur bila sudah diarsip, selain itu rata-rata terukur): daily 4G 3,27 GB/bulan ·
  ASM harian 0,14 GB/bulan · 5G TA harian 0,07 GB/bulan (perkiraan) → ±3,5 GB/bulan; hourly keadaan tetap 4G Core 8,9 GB ·
  ASM per jam 2,3 GB · 5G RSSI per jam 0,15 GB → ±11,4 GB. Sisa D: 54,4 GB dari 295 GB; kebutuhan 60 hari (yang sudah
  diarsip) 7,0 GB, cukup ±477 hari. Bila semua template terjadwal berjalan: ±11,4 GB tetap + 3,5 GB/bulan → sisa D: habis
  ±12 bulan.

### F7-7 mode keluaran per cluster (14 Okt)
- DEFAULT satu berkas: hygiene mentah = `Hygiene_Mentah_<tgl>.xlsx` (kolom Cluster di tiap sheet, sheet "Site tanpa data"),
  TQL/XML = satu berkas seperti biasa. Opsi **pecah per cluster** (checkbox di tab Tarik & samping tombol Hygiene mentah,
  setting `keluaran_per_cluster`, default OFF) → satu berkas per cluster seperti F6.

### F7-8 koordinat_site & Closed_ (14 Okt)
- `koordinat_site` = `D:/KERJA/reference/JaboSeq.xlsx;D:/KERJA/reference/Rinjani_Internal_Clean_List.rinjani_cache.csv`
  (disetujui user; juga default di kode): 47.267 tower (JaboSeq 36.542 + Rinjani 10.725), site plan 13 Okt 20/21.
- Closed_ = Admin/Doc tetap default ON sampai konfirmasi user.

### F7-9 migrasi 3: diagnosa Workable → store bersama
- `workable_daily.diagnosa_store()` (cell tanpa tower; hari hourly < 24 jam bernilai, aturan day_complete arsip lama) dipakai
  `run()` jalur store (dulu jalur store tanpa diagnosa); pesan & jumlah identik dengan arsip lama (G7.9, termasuk 29 Sep
  dipotong jam ≥ 12). Pesan "tanggal yang sudah ada" menggabungkan arsip lama + store.

### F7-10 migrasi 4: cek site tanpa KPI (TQL remaining SSH) → store bersama
- `workable_daily.site_ber_kpi()` (store bila punya tanggal itu, arsip lama cadangan); site×hari identik (G7.10).

### F7-11 migrasi 5: grain otomatis draf SSH → store bersama
- `ssh/draft.pilih_grain()/grain_tersedia()`: store (1h → "1H") dulu, arsip lama cadangan; BH masih hanya di arsip lama
  (terlihat, tidak dipilih otomatis) sampai grain BH dimigrasi (G7.11).

### F7-12 migrasi 6: cadangan Request / kalender cakupan
- Request: `request.hitung(pmows_archive=…)` ternyata tidak membaca arsip lama sejak F5 (PMOWS dari store) — dicatat.
- Kalender: kolom arsip lama kini "PMOWS-lama <tech> <grain> (belum di store)" hanya untuk tanggal yang tidak ada di store
  (dulu dobel dengan kolom store) (G7.12).

### F7-13 migrasi 7: grain BH → store bersama; KPI BH draf SSH dari store
- Ingest store: tarikan PMOWS 1 baris per cell-hari dengan jam tersebar = grain **bh** (`source=PMOWS/tech/grain=bh/date=`,
  tanpa retensi/kompaksi, seperti BH arsip lama); `migrasi_pmows` ikut memindahkan BH.
- Celah migrasi ditemukan: store belum menerapkan `COLUMN_ALIASES` arsip lama (`4G_Cell_Downlink User Throughput_*` →
  `4G_Downlink User Throughput_*`) — kini sama (EUT (Busy Hour) & DL User Throughput draf BH sempat beda).
- Draf SSH: BH dari store bila kedua jendela lengkap di sana, selain itu arsip lama. Paritas: tarikan BH SSV CL43 (856
  baris) langsung = migrasi; draf 15 site identik termasuk 105 baris KPI BH (versi penuh & SSV) (G7.13).

### F7-14 migrasi selesai: penulisan ganda dihentikan, arsip lama read-only
- Semua pembaca arsip PMOWS lama sudah pindah ke store bersama (Workable A1, draf SSH A2, diagnosa F7-9, cek site tanpa KPI
  F7-10, grain otomatis F7-11, kalender F7-12, BH F7-13; Request sudah sejak F5). Tarikan PMOWS kini HANYA ke store
  (`kpi_archive`). Saklar rollback darurat: setting `tulis_arsip_lama` = "1" (default "0").
- Arsip lama (`archive`) dikunci saat start: atribut read-only per berkas + `_READONLY.txt`; **tidak dihapus**; tetap dibaca
  sebagai cadangan untuk tanggal yang belum ada di store (jalankan "Migrasi PMOWS lama…" bila masih ada isinya). Ingest
  lama menolak menulis (PermissionError).
- Riwayat ingest & "Batalkan batch" memakai katalog store (`arsip_kpi.batal_batch`: hapus berkas batch + tulis ulang berkas
  kompak tanpa baris batch, katalog → 'batal'). Arsip PRS lama (`archive_prs`, HO Rank4 draf SSH) di luar lingkup ini.
- Tanpa siteref F3, peta cell → tower store diambil dari tabel siteref ingest (cache JSON) — sama dengan cara arsip lama
  mengisi site_id (`_peta_store`). Laptop 14 Okt: `state\archive` tidak ada → tidak ada yang perlu dikunci/dimigrasi.

## F6 — hygiene SSH Tracker, Workable multi-hari, Submission Plan, hygiene mentah (13 Okt 2026, app 0.13-F6)
Urutan dikerjakan: B → C → A1 → D → A2 → E → F. Gerbang: `tests/run_gates_f6.py` (G6.1–G6.5, G6.A1, G6.A2).
Fixture: `tests/fixtures/f6/` (remaining SSH 12 & 13 Okt, Submission Plan 13 Okt, 6 CSV PRS Workable, subset Master
Tracker 12 Okt 141 baris — gerbang tidak bergantung pada `state\`).

### B — Hygiene Class 159/159 "Remote (OSS)" (diperbaiki)
- Sebab: SSH Tracker 13 Okt memakai format baru `Open_<kode>_<detail>` / `Closed_<kode>_<detail>` di Issue Subcategory;
  pencocokan tingkat hanya kenal `05.1. …` → semua jatuh ke default Sedang (Remote). Koreksi: tracker **12 Okt masih format
  lama** (status Open/Closed ada di kolom Hygiene); format baru ada di tracker 13 Okt (yang dipakai app untuk Workable 12 Okt).
- `ssh_tracker.urai_hygiene / kolom_hygiene / tier_of`: awalan diurai, detail → kolom **Hygiene Detail**, status → **Hygiene
  Status**; log mencatat kolom tracker yang dipakai + format + jumlah Open/Closed. Opsi **Closed_ = Admin/Doc** (default ON,
  `closed_admin`, MENUNGGU KONFIRMASI) — semua Closed_ di tracker 13 Okt berkode 00, jadi opsi ini belum mengubah angka.
- Priority Class sebelum → sesudah: 11 Okt (tracker 12 Okt) tidak berubah P1 13 / P2 39 / P3 75 / HOLD 20 / P4 10.
  12 Okt (tracker 13 Okt): P2 100 / P3 35 / HOLD 16 / P4 8 (Remote 159) → **P1 16 / P2 40 / P3 79 / HOLD 16 / P4 8**
  (Site visit 70 / Remote 52 / Admin 37).

### C — Workable multi-hari
KPI Status H-1/H-2/H-3 (arsip Parquet; cadangan CSV PRS / arsip PMOWS), PASS streak (s/d 7 hari), Stabil = PASS ≥ 3 hari
berturut; hari tanpa data = NO DATA (10 Okt kosong di fixture). Uji: 36 site berubah status 11→12 Okt; 9 Okt 62 site Stabil.

### D — Submission Plan (`core/submission_plan.py`)
- Kunci Site ID XL; Customer Site ID = Site ID Old Master Tracker; semua kolom dicari dari NAMA kepala; `Prio ddmmyy`
  terbaru → "Prio terbaru"; nama ganda (Hygiene ×2) → "Hygiene (2)". Inbox mengenali (`SUBMISSION_PLAN`) → setting
  `submission_plan`. Tombol Workable **Submission Plan…**; tab Tarik **Dari Submission Plan**.
- Excel Workable + sheet **Untuk Submission Plan** (urutan plan: Site ID XL, KPI Status H-1..3, PASS streak, Stabil, Failed
  KPI, Priority Class, Catatan) dan **Beda plan vs app** (ada di remaining SSH?, ada di Master Tracker?, milestone plan vs
  SSH Tracker + arah, Workable by KPI plan vs app).
- Fakta 13 Okt terkonfirmasi (G6.3): 21/21 di remaining SSH 12 Okt; 20/21 di Master Tracker (GRT-0023 New Site — wajar);
  Workable by KPI = app 11 Okt 21/21; CBI-8385 milestone plan ('13. Waiting 3 days KPI SSV Dash') lebih maju dari SSH
  Tracker 13 Okt ('12. Need Optimization') — terhadap tracker 12 Okt tidak beda.
- Catatan: plan 13 Okt berisi **17 cluster untuk 21 site** → keluaran per cluster kebanyakan 1–2 site per berkas.

### A — migrasi bertahap ke store bersama (penulisan ganda arsip PMOWS lama tetap jalan)
- A1 Workable jalur PMOWS (`workable_daily.fetch_store`): store dipakai bila tanggal ada di sana; paritas 168 baris
  site×band×indikator + status 3 hari identik (G6.A1).
- A2 draf SSH (`ssh/draft.fetch_store`, `build(kpi_root=, peta=)`): Before/After dari store bila kedua jendela lengkap di
  sana; site = siteref (cell → tower) seperti site_id arsip lama, jam bernilai kosong ikut n_jam. Paritas: fetch 4.522 baris
  cell×indikator (termasuk potongan SSV), draf XL & SF identik (G6.A2). Cadangan arsip lama: jendela belum lengkap di store,
  atau store tidak punya baris untuk site (siteref belum dimuat — temuan G2.9). BH draf tetap dari arsip lama (grain BH
  PMOWS tidak dimigrasi).
- ~~Masih membaca arsip lama~~ → selesai di F7-9 … F7-14 (lihat F7). Dulu: cek site tanpa KPI di "TQL
  remaining SSH" (`_workable_tql` → `WD.fetch`), auto tech/grain draf SSH (`_ssh_auto`), BH draf SSH, `WD.diagnosa`,
  cadangan Request + kolom "PMOWS-lama" kalender cakupan, `core/ssh/batch.py`/`workable_status.py` (CLI lama).

### E — data hygiene mentah per cluster (`core/hygiene_mentah.py`) — BUKAN Hygiene Report format RNO
- Template terjadwal (`scheduled.HYGIENE`, per IP): 4G_TA_Daily (DAY, L.RA.TA.UE.Index0–11; **opsional — counter sama sudah
  di 4G_KPI_Daily**), 4G_ASM_Hourly (HOUR, CellSectorEQUIP RSSI Ant0–7, objek dipilih saat menjadwalkan — README),
  5G_TA_Daily (N.RA.TA.UE.Index0–15), 5G_RSSI_Hourly (N.UL.NI.Avg + N.User.RRCConn.Avg); 4G RSSI dari 4G_KPI_Hourly_Core.
- Arsip: ASM per sector equipment — kunci baris `local_cell = '<lc>-<seqm>'` (dulu dua sector equipment satu local cell
  akan saling menimpa), `lc_id` = join ke cell 4G, kolom cell kosong (kompaksi butuh). Kompaksi > 30 hari: ASM diringkas
  ke BH cell 4G yang sama (`bh_driver = 'L.Traffic.User.Avg (cell 4G)'`), 5G RSSI dengan N.User.RRCConn.Avg.
- Ekspor: tombol Workable **Hygiene mentah per cluster** (tanggal = kolom Tanggal) → `<harian_out>/hygiene_mentah/<tgl>/
  Hygiene_Mentah_<cluster>_<tgl>.xlsx`, sheet (F8-5: 4G_TA · 4G_ASM · 4G_RSSI · 5G_TA · 5G_RSSI, tanpa BH; dulu …_BH) (Tower ID + Cluster di
  depan, kolom seperti hasil PRS, bh_driver) · Site tanpa data · Source. Hanya site plan/daftar.
- Proyeksi disk: LINGKUP + ASM (163.591 objek × 24 × 8), 5G TA/RSSI (**40.000 cell 5G = DUGAAN**); sebelum ada tarikan,
  byte/counter = rata-rata yang sudah terukur (label "perkiraan"). Uji sintetis: ASM tetap ±4,4 GB (30 hari penuh + BH).
- Belum diuji dengan hasil PRS nyata (G6.4 memakai CSV sintetis berformat PRS) — kepala kolom ASM/5G nyata perlu dicek
  saat tarikan pertama masuk.

### F — TQL / XML per cluster (`core/per_cluster.py`)
Tab Tarik → centang **per cluster** → TQL `<cluster>.txt` per cluster; XML tetap per IP: `<cluster>_IP69_<n>s_<waktu>.xml`
(nama report = nama berkas). Cluster dari Submission Plan, cadangan siteref, lalu "Tanpa cluster".

### Catatan proses
- Backup: `_backup\20261013-2033_F6D`, `_backup\20261013-2049_F6E`. `core/ssh/draft.py` dan `core/inbox.py` sempat diubah
  sebelum dibackup — versi asli direkonstruksi (perubahan saya dibalik) ke `_backup\20261013-2033_F6D`.

### Menunggu dari user (F6)
1. Konfirmasi **Closed_ = Admin/Doc** (default ON).
2. ~~Grup view per IP~~ (dibatalkan F8-1: by NE) · jadwalkan template hygiene; tarikan pertama ASM/5G untuk cek kepala
   kolom nyata dan jumlah cell 5G (proyeksi).
3. Keputusan PIC L700; G5.6 kesetaraan; uji retensi PMOWS; setting `koordinat_site`.

## F5 — arsip KPI harian (PRS + PMOWS) + tab Request (mulai 10 Okt 2026)
Tujuan: request RNO ("payload site A tanggal X–Y", hourly/daily, TA/ASM/RSSI/trend) dilayani dari arsip lokal tanpa VPN.
VPN hanya sekali tiap pagi untuk mengunduh hasil scheduled report PRS + tarikan PMOWS → satu folder inbox → "Proses inbox".

### Fakta & keputusan (diskusi sesi cloud 10 Okt)
| # | Keputusan |
|---|---|
| 1 | PMOWS: retensi diduga hourly ±7 hari, daily ±1 bulan (suffix tabel `_1w_`/`_1m_`, belum dikonfirmasi) → arsip lokal = satu-satunya histori. PMOWS tanpa jadwal → tarik manual |
| 2 | PRS Scheduled Report (Periodic, Day, maks 30 file di server). Email hanya ke alamat Huawei → hasil diunduh manual dari server. Syarat: tanggal relatif **Yesterday** (WEB_YESTERDAY) + objek **custom view** seluruh jaringan (`xml_builder.run_view` / `core/prs/scheduled.py`). Jangan pakai XML PRS cepat (SPECIFIED + daftar site). Start 05:00–06:00, CSV + compress |
| 3 | PRS tanpa 2G dan tanpa cell Ericsson → PMOWS tetap untuk 2G, sisa cell Ericsson 4G, dan KPI berstatus `tidak`/`belum`. PRS memakai SYSTEM counter (ID sama IP69=IP197); user counter SQM/HTI hanya IP197 → pembanding |
| 4 | DAILY: all network, semua KPI (71 kolom), permanen. HOURLY: area kerja (IP197/Jabo ±163 rb cell), counter inti, rolling 90 hari (`hourly_hari`); hourly lain on-demand (PRS cepat/PMOWS) tetap masuk arsip |
| 5 | Parquet (zstd) + DuckDB, tanpa server; partisi hive `source/tech/grain/date`; data PRS format LEBAR, urut cell+waktu; konversi CSV→Parquet lewat DuckDB streaming; mentah disimpan 30 hari (`raw_hari`); katalog batch; tarikan lebih baru menggantikan; simpan level cell + Num/Den, agregasi site/cluster ΣNum/ΣDen saat query (cell→site lewat siteref) |
| 6 | Pemetaan PMOWS → counter PRS: `data/kpi_map_pmows_prs.csv` (status ok/kira/tidak/belum); app memilih sumber per KPI dari status |

### Yang dibangun (10 Okt)
- **Template terjadwal** `core/prs/scheduled.py` → `data/prs_templates/terjadwal/` (IP69 & IP197, nama report TETAP):
  `4G_KPI_Daily` 88 system counter DAY · `4G_KPI_Hourly_Core` 46 counter HOUR · `4G_TA`, `4G_ASM_RSSI`, `5G_RSSI_ZMG`
  (template lama → view + Yesterday, isi lain identik). ~~Grup view per IP~~ → F8-1: by NE, custom view OSS ≠ seluruh jaringan.
  Sheet ASM (CellSectorEQUIP) tidak punya objek view → objek dipilih saat membuat jadwal di PRS. G5.1.
- **Pipeline arsip** `core/arsip_kpi.py` + tab Data "Inbox harian → arsip KPI" (Proses inbox, cek otomatis saat start,
  progres, Batal). Skema & aturan ada di docstring modul. Ekspor PRS ber-pembuka (nama report/Save Time/User Name) dan
  penutup `Total N Records` terbaca; jumlah baris dicocokkan dengan penutup (berkas terpotong ditolak). Counter bernilai bulat
  → BIGINT + zstd level 9 (±17 % lebih kecil, nilai identik). Batch = waktu tarikan PRS (dari nama `Query_Result_<ts>` /
  Save Time) → berkas lama yang dimasukkan belakangan tidak menimpa tarikan baru. G5.2, G5.4, G5.5.

### Temuan 10 Okt
- **Bobot TA indeks → meter** ditemukan di definisi user counter `Average TA (m)` (template 4G_TA): 156, 234, 546, 1014,
  1950, 3510, 6630, 14430, 30030, 53430, 76830 (Index0–10). Definisi server: Index11 tidak dipakai dan Den menjumlah Index10
  dua kali — ditiru apa adanya di kpi_map (Average TA: `belum` → `kira`).
- Ukuran nyata Parquet: ±3,0 B per counter per baris (daily 4G, berkas besar), 3,6 B (berkas kecil). Kolom identitas hampir
  gratis (5G RSSI hourly 887 rb baris × 1 counter = 1,2 MB). Proyeksi: daily 4G all network (344 rb cell × 88) ±0,09–0,11
  GB/hari = **33–40 GB/tahun**; hourly IP197 (163,6 rb × 24 × 46) ±0,54–0,65 GB/hari = **49–58 GB / 90 hari**.
  **Sisa D: 42–46 GB → rencana hourly 90 hari + daily setahun tidak muat** (lihat pilihan di bawah).
- Ekspor PRS: nama berkas tanpa `_IP69/_IP197` (mis. `5G_RSSI_ZMG_Query_Result_…`) → IP tidak diketahui; nama report di PRS
  sebaiknya berakhiran `_IP69/_IP197` (template terjadwal sudah).

### Keputusan 11 Okt (jawaban atas langkah 1–2)
| # | Keputusan |
|---|---|
| 1 | `4G_KPI_Hourly_Core` = **30 counter**: histogram CQI dibuang (CQI tetap di Daily). Daftar: bits DL/UL, User.Avg, bits.DL.LastTTI, Time.DL.RmvLastTTI, bits.UE.UL.LastTTI, Time.UE.UL.RmvLastTTI, PRB.DL.Used.Avg, PRB.DL.Avail, RI.Rank1–4, DL.SCH.QPSK/16QAM/64QAM/256QAM.TB, E-RAB.AbnormRel, E-RAB.NormRel, E-RAB.SuccEst.QCI.1, E-RAB.AttEst.QCI.1, 8 × L.HHO.(IntraeNB/IntereNB).(IntraFreq/InterFreq).ExecSuccOut/ExecAttOut, UL.Interference.Avg |
| 2 | Retensi hourly: penuh 30 hari (`hourly_penuh`); hari 31–90 hanya **busy hour per cell** (jam L.Traffic.User.Avg tertinggi, kolom `bh_driver`); > 90 hari hapus (`hourly_hari`). Daily permanen |
| 3 | Lokasi arsip `kpi_archive` diatur di Pengaturan (default `state\kpi` di D:, BUKAN C:); ganti lokasi tidak memindah data (WARNING di log) |
| 4 | Indikator disk di tab Data + WARNING di log saat terpakai ≥ 80 % atau sisa < 10 GB; proyeksi GB/bulan dari ukuran nyata di panel arsip |
| 5 | ~~Grup view per IP~~ — DIGANTI F8-1 (14 Okt): semua template terjadwal by NE (BYLEVEL), objek dipilih saat jadwal = semua NE; custom view OSS hanya sebagian site |
| 6 | Skema Parquet + kpi_map **disetujui**. Kompaksi: daily digabung per bulan, hourly per hari, saat start/idle, aman bila terputus |
| 7 | Average TA dua versi di kpi_map: "meniru server" (Index10 ganda, Index11 tidak dipakai; terpetakan ke kolom PMOWS) dan "benar"; selisih ditulis di Ringkasan Request |

### Yang dibangun 11 Okt
- `core/arsip_kpi.py`: `kompaksi()` (tmp → rename → hapus sumber; baris kembar disatukan saat query), busy hour, `disk()`,
  `peringatan_disk()`, `proyeksi()` (byte/counter/baris nyata × lingkup penuh), `cakupan()` (kalender + tarik ulang dalam
  retensi server: PRS 30 hari, PMOWS hourly 7 / daily 30). Katalog batch mendapat kolom `counter`.
- `core/request.py` + **tab Request** (10 tab): site/cluster tempel bebas, neighbor (radius km; koordinat dari
  `koordinat_site`, mis. Complete_Site_Ref_All_Cluster.xlsx — siteref tidak punya lat/long), preset Workable/Trend Macro/TA/
  ASM-RSSI/kustom, rentang, grain, level → satu Excel (Data · Ringkasan · Num_Den · Source & formula · Cakupan); riwayat
  `state/request/riwayat.jsonl` + Ulangi. KPI ok/kira dari arsip PRS; tidak/belum → catatan "tarik PMOWS kolom …"
  (penggabungan arsip PMOWS ke Request belum dibuat — arsip PMOWS laptop masih kosong).
- Perbaikan start: `tracker_snapshot` dan `workable_daily` tidak lagi diimpor di thread UI saat jendela dibangun (pandas
  ±2 s); pemanasan impor & cek inbox mulai 4 s / 6 s sesudah start. Folder pantau Tracker kini mengenali nama "Master Tracker"
  (dengan spasi) — dulu tidak pernah cocok.
- Proyeksi terbaru (byte nyata 3,6 B/counter/baris): daily all network ±3,3 GB/bulan; hourly IP197 tetap ±14 GB.

### Review 0.11 → 0.12 (13 Okt)
| # | Keputusan / hasil |
|---|---|
| 1 | Hourly_Core + `L.Cell.Unavail.Dur.Sys` (outage per jam) → **31 counter**; template terjadwal diregenerasi (G5.1) |
| 2 | Daftar tarik ulang: retensi PMOWS 7/30 hari ditandai **(dugaan)** sampai hasil uji retensi dikirim (`RETENSI_DUGAAN`) |
| 3 | **PMOWS di store bersama** `state/kpi/source=PMOWS/tech=2G\|4G_XL\|4G_SF\|5G/grain=…/date=…`: format lebar (cell = MOEntity, ne = cell, local_cell = ''; kolom indikator = nama ternormalisasi seperti arsip lama), katalog batch, tarikan lebih baru menang (waktu berkas diunduh). Grain dari isi data. **Transisi: ingest PMOWS menulis ganda** (store bersama + arsip lama `state/archive`) karena ±10 modul (workable_daily, ssh/draft, archive/query, reconcile, ssv_*, flash/monthly_report, workable_status, app lama) masih membaca format panjang — pengalihannya langkah terpisah (menunggu keputusan). Migrasi arsip lama: `migrasi_pmows()` / tombol "Migrasi PMOWS lama…" (dry-run → konfirmasi; arsip lama tidak dihapus). **Laptop: `state\archive` tidak ada → 0 untuk dimigrasi.** G5.9 |
| 3b | Request: KPI `tidak`/`belum` dari PMOWS; KPI `ok`/`kira` yang belum ada di PRS → cadangan PMOWS (dicatat); 2G → sheet "Data 2G (PMOWS)"; kolom KPI berlabel sumber `[PRS]`/`[PMOWS]`; KPI `ok` di dua sumber → PRS dipakai, kolom PRS/PMOWS/selisih % di sheet Source. Tarikan 4G SF belum dipetakan ke kpi_map (nama kolom SF berbeda) |
| 4 | Koordinat: **Complete_Site_Ref_All_Cluster.xlsx TIDAK layak** (lat/long hanya 260/66.924 baris; Latest Update 18 Okt 2025–15 Feb 2026). **JaboSeq.xlsx** (3 Agu 2026, Site ID XL): 99,0 % site Tracker, 99,0 % ZMG, 143/164 remaining SSH. Rinjani cache (6 Okt): 70 %. EP JABO 4G: 27,8 %. Gabungan: 99,4 % / 145 dari 164. 19 remaining tanpa koordinat di semua sumber (banyak ID XL lama, mis. JAW-JB-CBI-0184, GRT-0023, KWG-0034). `koordinat_site` menerima beberapa berkas dipisah `;` — usul: `D:/KERJA/reference/JaboSeq.xlsx;D:/KERJA/reference/Rinjani_Internal_Clean_List.rinjani_cache.csv` (47.267 tower) |
| 5 | L700 (Band 28): tetap tidak dinilai; opsi **"L700 = LB (menunggu PIC)"** di tab Workable (default OFF, setting `l700_lb`). Tiap Hitung juga menghitung dengan opsi dibalik dan mencatat site yang berubah (log + sheet Source). Data 8 Okt: ON → **4 site berubah**: BAL-BA-MGW-0877, JAW-JB-CBI-8397, JAW-JB-NPH-0032 HOLD → P3 (QPSK LB turun < 50 % karena L700 ikut), JAW-BT-TGR-0090 P3 → P4 (KPI×band kosong) (G4.20) |

### Menunggu dari user (F5)
1. ~~Nama grup custom view per server~~ — tidak diperlukan lagi (F8-1: by NE).
2. Ukuran zip 1 hari hourly IP197 nyata (proyeksi hourly), hasil uji retensi PMOWS (hapus tanda "dugaan").
3. Tarikan kesetaraan PMOWS + PRS (G5.6, juga faktor TDD & SE V2); daftar KPI 4G SF / 5G; jumlah cell Ericsson di area kerja.
4. Keputusan PIC L700 (LB atau tidak dinilai).
5. Keputusan: alihkan konsumen arsip PMOWS lama ke store bersama (lalu hentikan tulis ganda & pensiunkan `state/archive`).
6. Isi `koordinat_site` di Pengaturan (usul di atas).

## Keputusan (berlaku sampai diubah pemakai)
| Tanggal | Keputusan |
|---|---|
| 9 Okt | Workable tetap **H-1 untuk semua site**; rekomendasi tanggal per site tidak diperlukan |
| 9 Okt | Preset XML PRS default = **4G Workable Daily (CQI · SE · Rank2 · QPSK)** (`4G_Workable_Daily_IP69/197.xml`, DAY, 28 system counter, lolos impor + run PRS 9 Okt). Template lama berlabel "4G CQI · SE · THP · Rank2 · QPSK + RSSI" |
| 9 Okt | Nama report PRS `<preset>_IP<ip>_<n>s_<mmddHHMMSS>` = nama berkas; `run_view` tetap bernama tetap (sengaja di-replace) |
| 9 Okt | SE dari PRS = L.Thrp.bits.DL / (PRB.DL.Used.Avg × 180e3 × 86400); CELL_TDD × faktor (setting, default 0,66) di Den. Periode DAY = 86400 s |
| 9 Okt | Band dari nama cell XX4G<kode>: 09=L900, 85=L850, 18=L1800, 21=L2100, 23=L2300; kode lain dilaporkan, tidak dinilai |
| 9 Okt | Label engineering di app & xlsx: P1–P4/HOLD · PASS/MARGINAL/FAIL/HOLD (QPSK)/NO DATA · Admin/Doc/Remote (OSS)/Site visit · sheet Legend. Label internal (Workable/Hampir/…) tetap untuk logika & gerbang |
| 9 Okt | Kolom **Cell** Workable = TOTAL cell dinilai per site (Σ band), PMOWS & PRS. Report cloud 9 Okt memakai maks per band mentah (beda hanya di kolom ini) |
| 9 Okt | G1.1: baseline golden master **tidak direkam ulang**; harness yang diperbaiki (CRLF, docProps, offline, path berspasi). Keluaran TQL app tetap CRLF di Windows |
| 9 Okt | Data uji besar lewat `tests/test_data_paths.json` (didahulukan sebelum RNO_TEST_DATA), pola nama toleran spasi |
| 8 Okt | Ambang Workable (PIC): LB=L850/L900, MB=L1800/L2100, HB=L2300; SE > 1,0/1,5/1,7 · CQI > 7 · Rank2 > 20/35/35 · QPSK < 50 (blokir) |
| 4 Okt | KPI BH draf SSH dari tarikan BH PMOWS (pilihan 2); G4.5 ditutup oleh tinjauan RNO |

## Temuan 9 Okt malam (direkonstruksi dari chat — gabungkan dengan versi cloud)
- **Workable dari PRS = report cloud.** `core/workable_prs.py` + `workable_daily.run(per_band=…)` menghasilkan
  `Workable_remaining_SSH_2026-10-08_PRS.xlsx` cloud **sel demi sel** (164 site × 35 kolom; Cell berbeda karena keputusan
  total cell). Remaining SSH 8 Okt (SSH Tracker 9 Okt 02:02): P1 13 · P2 44 · P3 87 · P4 4 · HOLD 16; KPI PASS 79 ·
  MARGINAL 21 · FAIL 44 · HOLD 16 · NO DATA 4. Fixture & acuan: `tests/fixtures/workable_prs/` (G4.20).
- **Faktor TDD sensitif:** 9 site berubah status bila faktor 0,60/0,75 (kolom `SE HB TDD-sensitive`).
- **Bug E:** `nilai_site` membuang kolom `QPSK blokir` (saringan `startswith("QPSK ")`) — kolom tidak pernah tampil.
- **CSV Query Result PRS**: satu CSV per sheet, kepala `Date,eNodeB Name,Cell FDD TDD Indication,Cell Name,…`, tanpa
  preamble/footer; unit di nama kolom (`L.Thrp.bits.DL(bit)`). Inbox: `PRS_RESULT`. CSV status impor (`Report Name,Status,…`)
  ditolak dengan pesan jelas.
- **G1.1 bukan regresi:** kode lama beku dan mesin sekarang byte-identik di laptop; selisih dari lingkungan
  (CRLF Windows, metadata xlsx, ZMG Tracker bisa diambil, `<ABSPATH>` berhenti di spasi). Setelah harness diperbaiki: PASS.
- **UI membeku saat TQL pertama** (550–610 ms, G2.10 baru jalan di Windows): `engine_v19` diimpor di thread UI.
  Diperbaiki: impor di thread kerja + pemanasan impor di latar saat start → ~150–210 ms.
- **Data berubah antar versi Tracker:** KWG-8525 NY Locked (2 Okt) → Locked, MOCN 2 Okt 10:56 (9 Okt); G2.2 ZMG 4.310 site
  tetap, status Done 3.174 → 3.187.

---

# Riwayat (dipindah utuh dari README, terbaru di bawah)

## Status F0 (2 Okt 2026)

| ID | Gerbang | Status |
|---|---|---|
| G0.1 | verify_registry lolos (21 field) | PASS |
| G0.2 | katalog indikator 4 tech (2G 172, 4G_XL 556, 4G_SF 348, 5G 20) | PASS |
| G0.3 | core tidak mengimpor tkinter | PASS |
| G0.4 | runtime: progress, galat, pembatalan | PASS |
| G0.5 | 7 template PRS nyata (15 sheet) dibangun ulang identik | PASS |
| G0.6 | whole-network asli: kolom terbaca, site → IP (CKG-0734→197, KWG-2089→69) | PASS |
| G0.7 | Rank2/QPSK identik dengan kolom PRS (4.536 baris) | PASS |
| G0.8 | batas 300 KPI per report | PASS |

## Catatan katalog 5G
Mapping resmi 5G hanya berisi MO **5G DUCell Operator** (lapisan PLMN, 20 indikator: 9 KPI + 11 MPI,
tabel hourly `t_mpp_10066182/86` KPI dan `10066184/88` MPI). Indikator 5G level sel (`5G_*`, 86–94 kolom
di tarikan 5G Domain) TIDAK ada di katalog resmi, jadi `detect_tech` belum bisa mengenali tarikan 5G
level sel. Itu harus dilengkapi dari header tarikan nyata (F4 "katalog 5G cell-level").

## Aturan IP PRS
Server ditentukan oleh **whole-network export**: site yang ditemukan di `*_197.csv` milik IP197
(wilayah Jabo inti, mis. Jakarta Timur, Tangerang), di `*_69.csv` milik IP69 (mis. Karawang, Cikarang).
Tidak memakai zona Rinjani: `5_Jabo` di Rinjani juga memuat Bogor/Bekasi/Karawang/Serang.

## Golden master F1 (baseline sudah direkam)
`tests/golden_f1/` — harness `golden_master.py` + app lama (`legacy/app_gui.py`, beku) + data nyata kecil:
JAW-JB-KWG-1082 (XL, MOCN Done 28 Sep 17:25) + JAW-JB-KWG-8525 (SF pair), 27–29 Sep 2026, 4G XL+SF hourly
(25 + 9 cell, 2.448 baris, semuanya ter-lookup di siteref cache).

| Case | Isi | Baseline |
|---|---|---|
| 1_process_csv_harian | Process CSV, No Split | 1 xlsx (CL14 Karawang, 2.448 baris, 0 dibuang), 34 pesan |
| 2_site_by_request | Site by Request | 1 xlsx, 16 pesan |
| 3_tql | TQL dua site | tql_output.txt + hasil dict |

```
cd tests/golden_f1
python golden_master.py verify --all        # kode lama: SEMUA PASS (diuji 2x berturut-turut)
```
Perbaikan harness: kunci `elapsed` di pesan `done` dulu hanya dibulatkan, jadi verify pada kode yang
tidak diubah pun selalu FAIL. Sekarang dimasker rekursif. Sensitivitas diuji: mengganti satu header
`HEADERS_4G` membuat case 1 dan 2 FAIL.

Catatan lingkungan: Process CSV mengambil ZMG Tracker lewat jaringan. Di sini gagal (HTTP 403) dan itu
ikut terekam sebagai pesan. Verify harus dijalankan di lingkungan yang sama dengan capture, atau di F1
pengambilan Tracker dibuat bisa dimatikan untuk uji.

Belum tercakup: 2G (tarikan 2G KWG-1082 belum ada) dan proc5g.

## F1 — core dari kode yang sudah teruji (2 Okt 2026)

Kode tiga app lama dipindah ke paket Workbench oleh `tools/f1_migrate.py` (dapat diulang).
Aturan F1: isi fungsi tidak diubah; yang diubah hanya baris import, impor tkinter dikeluarkan
dari core, dan lokasi folder state app_gui (`state/app_gui` atau `RNO_WORKBENCH_STATE`).
Daftar lengkap per berkas: `tests/F1_MIGRATION.txt`.

```
core/legacy/engine_v19.py   mesin app_gui v19.2 (baris 1–5766, tanpa GUI)
core/archive/               ingest, query, reconcile, ssv_reader, ssv_prep
core/ssh/                   rules, profile, draft, batch, band_map, workable_*, tql_tool, siteref_tool, ...
core/reports/               excel_report, flash_report, monthly_report  (+ harian/site_request/harian_5g)
core/identity|query_gen|plan|tracker|siteref.py   fasad: satu nama modul untuk fungsi yang tersebar
core/theme.py               warna/font/excel_styles tanpa tkinter
ui/legacy/                  GUI tiga app lama (app_gui, app_ssh, app_kpi_archive, ...) + theme Tk
tools/                      skrip pendukung (daily_run, mcp_server, build_*_spec, rekonsiliasi_ssh, ...)
run_legacy.py               jalankan app lama dari struktur baru: toolkit | ssh | arsip | prs
```

Salinan ganda dilebur ke versi ssh_app (superset): `pmows_ingest`, `ssh_draft`, `kpi_mapping_4g.csv`,
`profil_ssh_4g_EXP.csv`; yang identik (`ssh_rules`, `ssh_profile`, `date_picker`, `theme`,
`indicator_catalog.parquet`) disimpan satu salinan.

### Gerbang F1 (`tests/run_gates_f1.py`)

| ID | Gerbang | Status |
|---|---|---|
| G1.1 | golden master identik: Process CSV, Site by Request, TQL dari mesin yang dipindah | PASS (3/3) |
| G1.2 | paritas ingest arsip vs versi tunggal: 3 partisi, 127.800 baris long | PASS |
| G1.3 | paritas draf SSH arsip vs versi tunggal (build() + isi xlsx): 3 sektor, 15 KPI terisi | PASS |
| G1.4 | rekonsiliasi KPI (SUM/SUM vs AVG) arsip vs versi tunggal: 28 baris | PASS |
| G1.5 | rekonsiliasi SSH workable_v2 vs Workable_Status_V2.xlsx | **PENDING** — butuh berkasnya |
| G1.6 | 43 modul core terimpor tanpa tkinter | PASS |
| G1.7 | tiga jendela app lama terbuka dari ui/legacy | PASS |

Perbaikan harness golden master: jam beku kini juga dipasang di modul mesin (adaptor
`tests/golden_f1/app_under_test.py` meneruskan nama dari `core.legacy.engine_v19`, sedangkan
fungsi mesin membaca `datetime` dari global modulnya sendiri). Baseline lama tetap PASS.

### Temuan F1 (perilaku lama, TIDAK diubah di F1 — antre untuk diperbaiki sesudah gerbang)
1. **Ingest salah teknologi untuk nama berkas `*_4G_Hourly_SF.csv`.** Pola `4G[_ -]?SF` menuntut SF
   tepat sesudah 4G, jadi berkas SF masuk partisi `tech=4G_XL`. Terjadi di versi arsip dan ssh_app.
   Usul: deteksi dari header (`(4G Cell FDD_SF)…`) lewat `core.catalog.detect_tech`.
2. **Kolom MSC tarikan 4G XL kosong**, jadi tanpa siteref semua baris arsip tanpa `site_id` dan draf
   SSH per site kosong. Siteref wajib diberikan saat ingest (uji paritas memakai turunan siteref cache).
3. **Dua fungsi sektor beda format**: `rules.sector_of` → `1`, `engine.derive_sector` → `Sector 1`.
   Disatukan di Resolver F3.
4. State app_gui pindah ke `state/app_gui`. Salin `app_settings.json`, `config/`, `storage/` dari
   folder app lama bila ingin meneruskan pengaturan dan Data Library.

## F2 — satu jendela (2 Okt 2026)

```
python -m ui.workbench          # app baru, 8 tab
python run_legacy.py toolkit    # app lama tetap bisa dibuka selama masa transisi
```

| Tab | Isi yang sudah jalan |
|---|---|
| Tracker | muat Master Tracker (3–4 s), ringkasan ZMG, tabel per cluster + cari, snapshot harian + diff (status, MOCN date, Keep/Drop, status RAN, site baru/hilang), folder pantau dimuat ulang di latar tiap 10 menit |
| Siteref | cek relasi Tracker ↔ Rinjani ↔ siteref cache ↔ RAN 5G (`core/relations.py`) |
| Tarik | template XML PRS (builder sesi 30 Sep–2 Okt) |
| Data | **Masuk**: jenis dari isi berkas (`core/inbox.py`), rute ke arsip PMOWS / arsip PRS / pustaka / whole-network / referensi; IP PRS dari whole-network |
| Harian | Process CSV (mesin app_gui, sama dengan golden master) |
| KPI | **Monitor**: SSH 5G vs Fix Target SSV 5G, cek hygiene (ringkasan vs detail), cek TA (ISD kosong = data tidak lengkap), insight berversi + perbandingan |
| SSH | draf 4G KPI dari arsip |
| Pengaturan | semua path, simpan, jalankan gerbang F0+F1+F2 |

Modul core baru: `inbox`, `tracker_snapshot`, `monitor`, `relations`, `archive/prs_ingest`.

### Gerbang F2 (`tests/run_gates_f2.py`) — 9/9 PASS
Masuk 12 berkas nyata · Tracker ZMG 4.310/3.174/968/97 + diff · Monitor 9 KPI SSH 5G identik SSV 5G v12 ·
TA ISD 0 = data tidak lengkap (12/12) · hygiene CBI-0545 bertentangan tertangkap · insight v1/v2 + usang ·
arsip PRS idempoten · 48 modul core tanpa tkinter · jendela 8 tab end-to-end (Masuk → arsip → draf SSH, Monitor).
Gerbang resmi blueprint ("satu hari kerja penuh tanpa app lama") diverifikasi pemakai.

### Perbaikan F2 pada kode lama (ketiganya ditemukan saat memakai data nyata)
1. **Ingest: teknologi dari header** (temuan F1 #1). `20261002_4G_Hourly_SF.csv` dulu terbaca 4G_XL lalu
   **ditolak** (43/62 kolom asing) — data SF tidak pernah masuk arsip. Paritas: XL identik, SF kini `tech=4G_SF`.
2. **siteref_tool menolak cache asli toolkit**: kunci `lookup` tidak ada di 4 KB pertama karena `_meta`
   (mocn_summary 91 cluster) panjang.
3. **siteref_tool membuang tower**: cache memakai `tower`/`txrx`, alat mengharapkan `tower_id`/`txrxmode` →
   arsip tanpa `site_id`, draf SSH kosong. Plus kolom campuran angka/teks membuat parquet gagal ditulis.

Arsip PRS diletakkan di akar terpisah (`archive_prs/`) karena pembaca lama membaca `archive/**/*.parquet`
dan menuntut kolom `grain`; dimensi `source=PRS` tetap ada di data.

## Desain (2 Okt 2026)
UI mengikuti canvas "Preview F2": latar `#EEF0F3`, panel putih berbingkai 1 px, bilah tab datar dengan garis
bawah biru `#1D5FD1`, kartu angka, status berwarna (LULUS hijau, GAGAL merah, DATA_TIDAK_LENGKAP amber),
log gelap selalu tampil. Token di `ui/style.py`; IBM Plex dipakai bila terpasang, selain itu Segoe UI /
Cascadia Mono / Consolas.

## F3 — satu siteref dan lapis Domain (2 Okt 2026)

| Modul | Isi |
|---|---|
| `core/siteref_model.py` | lapis cell berprioritas (W36 → cache → RAN 5G → Hygiene REF), `cells.parquet` + `sites.parquet` dengan kolom asal; cluster per tower Rinjani → Tracker → cache; operator cell dari nama, cadangan dari site; `MocnEvent` (Actual MOCN Date + Hour); `qc()` = invarian siteref_check + cek terhadap Tracker |
| `core/resolver.py` | satu Resolver: indeks siteref lalu pola nama (tech, band, sektor, operator — tidak pernah menebak tower/cluster); `rate()` untuk % ter-resolve per batch |
| tab Siteref | bangun siteref, kartu angka, QC per area, relasi sumber |
| tab Data | kolom **ter-resolve** per berkas (PMOWS & PRS) |

### Gerbang F3 (`tests/run_gates_f3.py`) — 6 PASS, 1 PENDING
| ID | Gerbang | Status |
|---|---|---|
| G3.1 | siteref tunggal: 121.666 cell (59.675 4G · 50.940 5G · 9.712 2G), 11.961 tower | PASS |
| G3.2 | sektor: `rules.sector_of` = `derive_sector` = Resolver pada 70.459/70.459 cell (temuan F1 #3 hanya beda format) | PASS |
| G3.3 | **QC lolos di Karawang**: 8 LULUS, 0 GAGAL (268/268 site KEEP+Done punya cell, cluster = Tracker 0/374 beda) | PASS |
| G3.4 | MocnEvent: KWG-1082 28 Sep 17:25, KWG-1162 24 Agu 18:45 | PASS |
| G3.5 | % ter-resolve per batch: PMOWS XL/SF, PRS KWG-1162, 5G = 100% | PASS |
| G3.6 | W36 sebagai lapis utama | **PENDING** — berkas .xlsb belum diunggah; `read_w36` siap |
| G3.7 | UI: Siteref bangun + QC, Data menampilkan % ter-resolve | PASS |

Aturan QC yang dipertegas dari data nyata Karawang (bukan pelonggaran):
site KEEP yang belum on-air (Take Out / Pending) tidak dituntut punya cell — dicatat INFO;
'Indoor Non Cluster' di Tracker adalah kategori, bukan cluster — dicatat INFO.
QC seluruh ZMG masih GAGAL di beberapa cek karena cache hanya mencakup 91 cluster; itu yang ditutup W36.

## F4 — perluasan (2 Okt 2026)

| Bagian | Isi |
|---|---|
| Pemetaan SSH untuk SF | `core/ssh/kpi_mapping_4g_sf.csv`: 28/47 baris berpadanan (kolom tarikan XL/SF sejajar); sisanya dicatat sebabnya (SF tidak punya HOSR intra/inter terpisah, Packet Latency dan DL PRB Util hanya KPI jadi, dst.). Tab SSH memilih pemetaan menurut tech. |
| Katalog 5G level sel | `catalog.add_observed()`: 62 indikator `5G_*` dari tarikan 5G Domain nyata (SSV 5G v12 Raw WD/BH/OPH) sebagai `model_type=OBSERVED`; 18 pasangan Num/Den; katalog resmi tidak berubah. Perbaikan `split_role`: akhiran `_Numerator`/`_Denominator` (SgNB Drop) kini dikenali. |
| PRS terpadu | `core/kpi_prs.py`: arsip PRS → KPI definisi RNO per band/cell/site; tombol "KPI PRS dari arsip" di tab KPI. |
| TQL per 64 | `query_gen.split_tql()/write_split()` di atas `engine.generate_tql` (isi kriteria tidak diubah); kartu TQL di tab Tarik. |

### Gerbang F4 (`tests/run_gates_f4.py`) — 13 PASS, 1 PENDING (G4.5 tinjauan RNO)
G4.1 draf SSH SF KWG-8525: 3 sektor, 20 KPI, nilai dalam rentang wajar · G4.2 katalog 5G sel, detect_tech → 5G ·
G4.3 Rank2/QPSK dari arsip PRS = kolom RNO (39,1532 / 29,0586) · G4.4 TQL Karawang: 2G 7 query, XL 5, SF 131 ·
**G4.5 PENDING (kriteria baru, 4 Okt 2026)**: laporan SSH final tidak ada — RNO menyusun SSH dengan menyalin dari
berkas OSS (SSV dll.). Gerbang ditutup oleh **tinjauan RNO** atas draf KWG-1082 (Before 27 Sep / After 29 Sep),
dicatat lewat tab SSH → "Catat tinjauan RNO" (`tests/review/*.json`, status DITERIMA/REVISI).

Temuan: blok TQL **4G SF** mesin lama berisi nama cell lengkap, termasuk cell XL (`JK4G…`) untuk site MOCN —
Karawang 8.346 kriteria = 131 query. Tarikan SF punya kolom `(MSC_SF)MO Entity Name` berisi Tower ID; bila
PMOWS bisa memfilter dengan itu, SF cukup 7 query seperti 2G. Perlu dicoba di PMOWS sebelum diubah.

### Perbaikan hasil cek silang F3/F4 (2 Okt 2026)
| Temuan | Perbaikan | Bukti |
|---|---|---|
| Draf SSH menjumlahkan KPI tanpa Den lintas jam (RRC Connected User SITE 9.248) — bug app lama, XL & SF | KPI non-volume = rata-rata per jam dari jumlah cell; volume tetap dijumlah | G4.6 (385,4); paritas G1.3: 36 baris identik, 3 berubah disengaja |
| UL Interference L900 = Non-L900 (tanpa filter band) — bug app lama | difilter band 900 / non-900; site tanpa L900 → baris L900 kosong | G4.6 |
| Kolom `Server` RAN 5G dibuang | disimpan per cell (atribut, bukan IP PRS) + `snapshot` | G3.8 |
| Umur RAN 5G tidak tampil | kepala app: "RAN 5G 2026-09-14 (n hari)" | uji UI |
| QC tanpa cek W36 vs RAN 5G | `selisih_lapis()` di QC: W36 menang, selisih dihitung | G3.9 (W36 sintetis) |
| QC tanpa cek MOCN date lama vs Tracker | cek INFO, Tracker dipakai | G3.10 |
| Pesan `[lewati]` kpi_derive ke stderr | lewat logger `rno` → panel log | G4.7 |
| Tombol KPI PRS hanya site pertama | semua site yang diketik | uji UI |
| MocnEvent belum dipakai | tab SSH: "Isi tanggal dari MOCN (Tracker)" → Before H-1, After H+1 | uji UI (KWG-1082 → 27/29 Sep) |

### B1 — KPI Busy Hour di draf SSH (4 Okt 2026, keputusan: pilihan 2)
- KPI yang di SSV PassFail bersumber **BH** (RRC User, DL/UL User Throughput, DL/UL Cell Throughput, EUT BH, RB Util BH)
  diambil dari **tarikan BH PMOWS** (template `RAN_4G_Connected_User`, grain `BH` di arsip) — kolom `sumber` di pemetaan.
- Nilai utama = **jendela penuh**. Di catatan tiap baris tercantum **versi SSV** sebagai pembanding.
- **Temuan di SSV**: `SUMIFS(Date,"<="&Stop)` dengan Stop = tanggal 00:00, sedangkan baris BH bertanggal jam sibuk →
  baris BH hari terakhir jendela tidak ikut terhitung (Before 19–20 Agu = 19 Agu saja untuk KPI BH). Perlu dilaporkan
  ke pemilik template SSV.
- Tanpa arsip BH: baris tertulis "butuh tarikan BH", **tidak** dihitung dari semua jam.
- SSV mengatribusikan cell site pasangan ke Final TowerID site KEEP (CL43: SF `CBI-8639` → `CBI-0362`); tab SSH
  ikut menghitung site pasangan dari Tracker. Tech/grain kini otomatis (Tracker + isi arsip).
- G4.8: versi SSV = PassFail SSV 4G v28 CL43 — DL/UL User Throughput 30/30, RRC User 29/30 (CBI-0362 Before 1008
  tidak dapat direproduksi dari sheet BH workbook itu sendiri: Σ = 582 di semua kombinasi filter).

### KPI SSH yang dulu "belum dipetakan" (4 Okt 2026)
| KPI | Hasil | Bukti |
|---|---|---|
| VoLTE Call Setup Success Rate (XL) | aturan SSV: N1/D1 × N2/D2 × (N3+N4)/(D3+D4) × 100, agregasi Σ per tahap (kolom `rumus` di pemetaan) | G4.9: identik dengan kolom `Volte CSSR` SSV |
| Outgoing HO Success Rate | PRS, Huawei *Intra-RAT HO Out SR*: Σ ExecSuccOut / Σ ExecAttOut (IntraeNB+IntereNB × IntraFreq+InterFreq+InterFddTdd), counter level cell di cell asal | G4.10 (sintetis) — **cakupan perlu dikonfirmasi RNO** |
| Incoming Success Rate | PRS, Huawei *Handover In SR*: (IntraeNB+IntereNB).ExecSuccIn / ExecAttIn, level cell di cell tujuan | G4.10 (sintetis) — perlu konfirmasi RNO |
| Rank4 | PRS: RI.Rank4 / Σ RI.Rank1–4 × 100 (pola SQM_Rank2_hyl) | G4.10: KWG-1162 dari counter RI nyata — definisi perlu konfirmasi |
| VoLTE MOS | belum ada sumber (bukan PMOWS, tidak ada counter MOS di katalog PRS) | — |

Bukan data neighbor: keduanya KPI level cell. Counter per pasangan neighbor (`L.HHO.NCell.*`, unit
"LTE Cell-to-LTE Cell Outgoing/Incoming Handover Measurement") hanya untuk analisis penyebab.
Template PRS baru: `data/prs_templates/4G_SSH_HO_Rank4_IP69.xml` / `_IP197.xml` (20 counter, objek dipilih saat run).
Kolom yang perlu ditambahkan ke template tarikan PMOWS XL/SF: `data/kolom_tambahan_template_pmows.csv`
(XL 30 indikator, SF 32); pemetaan SF kini 39/47 baris.

### Penutupan audit UX/backend SSH & Data (6 Okt 2026, app 0.5-F4)
| Butir | Perubahan | Gerbang |
|---|---|---|
| B2 | ingest arsip memakai siteref F3 (`cells.parquet` → `state/siteref_for_ingest.parquet`, dibangun ulang bila siteref lebih baru); cache JSON hanya cadangan | G4.12 |
| B3 | tab Data: kartu **Riwayat ingest** (PMOWS dari ledger, PRS per fingerprint) + **Batalkan batch** dengan konfirmasi. Batch yang di-undo tidak lagi memblokir ingest ulang berkas yang sama | G4.11 |
| U3 | tab SSH: tabel KPI × sektor di app (Before/After, vonis usulan = vonis xlsx, kategori, NOT PASS merah) | G4.13, G2.9 |
| U4 | draf berversi `Draf_4G_KPI_<site>_<YYYYmmdd_HHMMSS>.xlsx` — draf yang sudah ditinjau tidak tertimpa; tinjauan RNO diikat ke nama + sha256 draf terakhir | G4.13 |
| U5 | tab SSH: **Worklist** site MOCN dalam N hari (Tracker, filter partner), klik dua kali → Site/Before H-1/After H+1 | G4.14 |
| U6 | jendela Before/After divalidasi sebelum membaca arsip (format, urutan, After tidak di masa depan) | G4.13 |
| U7 | tinjauan RNO disimpan di `state/review/`; G4.5 membaca `state/review` + `tests/review` | G4.5 |
| U8 | galat validasi tampil sebagai WARNING satu baris di log, bukan traceback | — |

Perbaikan uji (bukan perilaku app): paritas F1 memakai toleransi float 1e-9 (DuckDB menjumlah paralel, digit terakhir
bisa bergeser antar-run); golden master menormalkan teks galat jaringan (proxy berbeda per lingkungan).

### Audit UX Tkinter (8 Okt 2026, app 0.6-F4) — diukur di app yang berjalan (`tests/ui_latency.py`, G2.10)
| Cek | Sebelum | Sesudah |
|---|---|---|
| Aksi membekukan jendela > 1 s? | TQL 4,2 s (cache JSON ~1 juta cell dibangun di bawah GIL); start menunggu siteref; ketik filter Tracker 270 ms; draf SSH & worklist di thread UI | semua aksi < 300 ms pada siteref ~1 juta cell; Master Tracker dibaca di proses terpisah (calamine menahan GIL 1–4 s) → blokir ~0,1 s |
| Progres spesifik saat job panjang? | hanya "berjalan: nama" | bilah progres + `masuk 2/5 · berkas.csv`, `siteref · baca W36`; baris antrean "proses…" |
| Bisa dibatalkan? | tidak | tombol **Batal** (Masuk berhenti setelah berkas yang sedang jalan; sisanya tetap 'antri') |
| Galat sebagai traceback? | traceback penuh di log | satu baris `Tipe: pesan · di berkas.py:baris fungsi() · traceback lengkap: logs/galat_*.txt`; berkas dikunci Excel / tidak ditemukan → pesan yang bisa ditindaklanjuti |
| Masukan salah dicegah sebelum job? | path yang dipindah baru gagal saat job | saat start, Pengaturan yang menunjuk berkas hilang dilaporkan; antrean kosong & jendela SSH divalidasi dulu |
| Aksi destruktif dikonfirmasi? | undo batch | tetap — tidak menambah dialog di aksi lain |
| Mengingat isian? | hanya path Pengaturan | + ukuran jendela, tab terakhir, isian SSH/TQL/QC/worklist/KPI/peninjau/IP PRS; Tracker & siteref terakhir dimuat otomatis di latar saat start |
| "0 hasil" vs "rusak"? | TQL 0 query tanpa sebab | TQL/worklist/antrean menyebut 0 beserta alasannya |
| Urutan tab | Tracker → Siteref → Tarik → Data → Harian → KPI → SSH → Pengaturan | tetap — sudah urutan kerja harian |

### Tab Tarik & Harian (8 Okt 2026, app 0.7-F4)
- **Satu daftar site** (kotak teks, satu per baris; nama cluster H_… diurai lewat siteref F3) dipakai untuk TQL dan XML PRS.
- **XML PRS preset** (`core/prs/presets.py`): pilih preset → objek = cell site tersebut per IP (whole-network di `state/wholenet`),
  tanggal diganti, isi template lain identik (G4.15). Preset: CQI/SE/THP/Rank2/QPSK + RSSI, SSH HO + Rank4, 5G Nhael ZMG (+4G),
  **4G/5G PRB & User** (system counter, ID sama di IP69/IP197 menurut katalog), ASM + RSSI (sheet ASM: objek dipilih di PRS).
  Pembangun lama (pustaka/KPI per butir, mode view/empty) pindah ke jendela **Lanjutan**.
- Site yang tidak ketemu (TQL maupun PRS) diberi keterangan dari Tracker: operator, Keep/Drop, MOCN, pasangan.
- **Harian** memakai siteref yang dibangun di tab Siteref (cache bentuk app lama ditulis saat Bangun siteref, di proses terpisah);
  "Siteref cache" hanya cadangan. Band `L1800` → `1800` supaya kolom BAND sama dengan keluaran app lama.

### Tab Workable (8 Okt 2026, app 0.8-F4) — Workable Daily
Urutan prioritas site yang paling mudah dikejar (`core/workable_daily.py`, ambang `data/workable_daily_ambang.csv`).
Dikonfirmasi PIC: LB = L850/L900, MB = L1800/L2100, HB = L2300; Rank2 HB ikut MB; per site per band; daily H-1;
SE > 1,0/1,5/1,7 · CQI > 7 · Rank2 > 20/35/35 · QPSK < 50.
Asumsi (bisa disetel di tab): QPSK gagal → "Jangan submit"; "Hampir" = ≤ 2 KPI×band gagal dan tiap selisih ≤ 10%; XL dan SF
dinilai terpisah. Urutan: Workable → Hampir → Sulit → Jangan submit → Data kurang; di dalam kelompok jumlah gagal lalu total
selisih. Nilai per site×band identik dengan mesin draf SSH (G4.16). Klik dua kali → site dibuka di tab SSH.
Kolom (konfirmasi PIC 8 Okt): SE XL = `4G_Spectral_Efficiency_DL_*_V2`, CQI = `4G_Cell_CQI_*`. KPI×band kosong → "Data kurang"
(tidak pernah Workable). Peringatan di log: cell tanpa site_id dan hari hourly tidak lengkap.

### Workable dari remaining SSH (8 Okt 2026, app 0.9-F4)
- Berkas remaining SSH (pivot) dikenali di tab Data sebagai **SSH_TRACKER**; data mentah "SSH Tracker V2" (4.506 site × 33
  kolom) dibaca dari pivot cache (`core/ssh_tracker.py`). Remaining = MOCN Done & milestone belum lulus/batal (166; pivot
  contoh menyembunyikan milestone 9/10 → 164).
- Saat dimuat, app mencocokkan isinya dengan snapshot Master Tracker tersimpan (status & tanggal MOCN) dan menulis yang paling sesuai.
- Tab Workable, mode **remaining SSH**: Tingkat = yang terberat dari KPI (Workable/Hampir/Sulit) dan hygiene
  (`data/workable_hygiene_tier.csv`: Mudah dokumen · Sedang alarm/konfig · Sulit perlu ke site); QPSK ≥ 50 → Jangan submit;
  tanpa KPI H-1 → "KPI belum ada" (tombol: salin ke tab Tarik untuk TQL). Pemecah seri: hygiene, jumlah gagal, selisih, tahap milestone.

### 0.9.9-F4 (9 Okt 2026) — Workable dari PRS, nama report unik, label engineering
| Butir | Perubahan | Gerbang |
|---|---|---|
| Nama report PRS | `<preset>_IP<ip>_<n>s_<mmddHHMMSS>` = nama berkas (PRS menolak impor bila nama sudah ada: "The report already exists"). `run_view` tetap bernama tetap (template seluruh jaringan, sengaja di-replace) | G4.15, G4.20 |
| Preset default | **4G Workable Daily (CQI · SE · Rank2 · QPSK)** → `data/prs_templates/4G_Workable_Daily_IP69/197.xml` (DAY, 1 sheet, 28 system counter; lolos impor + run PRS 9 Okt). Template lama kembali ke label "4G CQI · SE · THP · Rank2 · QPSK + RSSI"; nama preset lama di settings dipetakan (`presets.ALIAS`). Pilihan disimpan saat diganti; baris info = isi sheet · grain · counter | G4.20 |
| Workable sumber PRS | `core/workable_prs.py`: CSV Query Result per sheet (kepala `Date,eNodeB Name,…`) → per site × LB/MB/HB → alur `workable_daily` yang sama (`per_band=`). CQI Σ(i·CQI.i)/ΣCQI.i · Rank2 RI2/ΣRI · QPSK QPSK.TB/ΣTB · SE bits.DL/(PRB.DL.Used.Avg×180e3×86400×f), f = faktor TDD (default 0,66, tab Workable) untuk CELL_TDD. Band dari nama cell XX4G<kode> (09/85/18/21/23); kode lain (07) dilaporkan, tidak dinilai | G4.20: 164 site × 36 kolom **identik** dengan report cloud 9 Okt (P1 13 · P2 44 · P3 87 · P4 4 · HOLD 16) |
| Inbox | `PRS_RESULT` (Query Result, IP dari nama, rentang tanggal) → `state/prs_result`; CSV status impor PRS ditolak dengan pesan jelas | G4.20, G2.1 |
| Bug E | `nilai_site` membuang kolom **QPSK blokir** (saringan kolom nilai `startswith("QPSK ")`) — kolom tidak pernah tampil di app/xlsx | G4.20 |
| Label F | app & xlsx: Priority Class P1–P4/HOLD, KPI Status PASS/MARGINAL/FAIL/HOLD (QPSK)/NO DATA, Hygiene Class Admin/Doc · Remote (OSS) · Site visit; teks "thr/below/above"; sheet Priority · Legend · Source · Per band · Threshold; kolom `KPI Status @TDD 0.60/0.75` + `SE HB TDD-sensitive` (sumber PRS). Label internal tidak berubah (`workable_daily.engineering()`) | G4.16–G4.20 |
| UI tidak membeku | TQL pertama 550–610 ms → ~150–210 ms: `engine_v19` diimpor di thread kerja + pemanasan impor di latar saat start (juga Harian, draf SSH) | G2.10 (kini jalan di Windows) |
| Gerbang UI di Windows | cek layar `DISPLAY` → `or sys.platform == "win32"` (G1.7, G2.9, G2.10, G3.7) | — |
| Kolom Cell | TOTAL cell dinilai per site (Σ band), PMOWS (`nilai_per_band`: maks antar-indikator per band mentah, lalu Σ) & PRS. Dulu maks per band mentah (MB L1800+L2100 = 3, bukan 6) | G4.20 (Σ Cell = 1.955 cell dinilai) |
| G1.1 harness | Bukan regresi kode: kode lama beku (`legacy/app_gui.py`) = mesin sekarang byte-identik di laptop. Harness `golden_master.py`: md5 teks setelah CRLF→LF (TQL ditulis CRLF di Windows), xlsx hanya docProps berbeda → lolos (isi sel dibandingkan), pengambilan ZMG Tracker dimatikan saat uji (`RNO_OFFLINE=0` / `--online` untuk menyalakan), `<ABSPATH>` mengenali path berspasi. Baseline **tidak** direkam ulang | G1.1 PASS 3/3 |
| Data uji besar | `tests/test_data_paths.json` (didahulukan) → `RNO_TEST_DATA`; `tests/_testdata.py` dengan pola toleran spasi. G2.2/G3.4/G4.14: mode patokan (Tracker 2/5 Okt) atau invarian lintas versi, dicetak di keluaran gerbang. G3.4/G3.9 tidak lagi menunggu Hygiene | G2.2, G2.10, G3.4, G3.6–G3.9, G4.14 kini jalan |

Yang menunggu & status gerbang terkini: lihat bagian atas berkas ini.

## F5 berikutnya — pensiun app lama (dipakai paralel tanpa selisih angka)
8 tab di atas core, runner tunggal (`core.runtime`), log tampil, Tracker diperbarui di latar.
Gerbang: satu hari kerja penuh tanpa membuka app lama.
