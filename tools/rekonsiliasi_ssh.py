# [F1] dipindah dari ssh_app/rekonsiliasi.py; hanya baris import yang diubah
"""Characterization test: aturan workable_v2.py vs angka Workable_Status_V2.xlsx.

V2 membawa sheet mentahnya sendiri (4GD/4GBH/5GD/5GBH), jadi aturan saya bisa
dijalankan di atas data yang SAMA persis dengan yang melahirkan angka V2.
Selisih apa pun berarti aturannya berbeda, bukan datanya.
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, "/home/claude/ssh_app")

F = "/mnt/user-data/uploads/1789646562972_Workable_Status_V2.xlsx"
OUT = Path("/home/claude/testsandbox2/rekonsiliasi.csv")

sit = pd.read_excel(F, sheet_name="Site List")
sit.columns = [*sit.columns[:9], "Status", *sit.columns[10:]]
g4d = pd.read_excel(F, sheet_name="4GD")
g4b = pd.read_excel(F, sheet_name="4GBH")
g5d = pd.read_excel(F, sheet_name="5GD")
g5b = pd.read_excel(F, sheet_name="5GBH")

NAV_V2, NAV_SAYA = "Actual NAV", "4G_NAV_KPI(%)"
PAY4, PAY5 = "4G_Total Payload GB_KPI", "5G_Payload_KPI"


def num(frame, kolom):
    return pd.to_numeric(frame[kolom], errors="coerce")


def hari_akhir(frame, kolom_waktu="Time"):
    """Aturan SAYA: hanya tanggal terakhir yang ada datanya."""
    t = pd.to_datetime(frame[kolom_waktu], errors="coerce").dt.normalize()
    return frame[t == t.max()]


baris = []
for _, r in sit.iterrows():
    tower, tech, siteid = r["TowerID"], r["Tech"], r["SiteID"]
    if siteid == "N/A (NY MOCN)":
        continue
    if tech == "4G":
        d, b = g4d[g4d["TowerID"] == tower], g4b[g4b["TowerID"] == tower]
        pay, tn, td = PAY4, "4G_Downlink User Throughput_Num", "4G_Downlink User Throughput_Den"
    else:
        d, b = g5d[g5d["TowerID"] == tower], g5b[g5b["TowerID"] == tower]
        pay = PAY5
        tn = "5G_User Downlink Average Throughput_Num"
        td = "5G_User Downlink Average Throughput_Denom"
    if d.empty:
        continue

    # --- aturan V2 (dari rumus Excel): seluruh sheet, tanpa saring tanggal
    if tech == "4G":
        v2_nav = num(d, NAV_V2).mean()
    else:
        v2_nav = num(d, "5G_NAV_KPI(%)").mean()
    v2_pay = num(d, pay).sum()
    v2_thp = (num(b, tn).sum() / num(b, td).sum()) if not b.empty and num(b, td).sum() else np.nan

    # --- aturan SAYA: hanya hari terakhir; NAV dari kolom KPI mentah
    dh = hari_akhir(d)
    bh = hari_akhir(b, "Time") if not b.empty else b
    if tech == "4G":
        sy_nav = num(dh, NAV_SAYA).mean()
    else:
        sy_nav = num(dh, "5G_NAV_KPI(%)").mean()
    sy_pay = num(dh, pay).sum()
    sy_thp = (num(bh, tn).sum() / num(bh, td).sum()) if not bh.empty and num(bh, td).sum() else np.nan

    baris.append(dict(TowerID=tower, Tech=tech,
                      V2_NAV=r["NAV (Day)"], hitung_V2_NAV=v2_nav, aturan_saya_NAV=sy_nav,
                      V2_Pay=r["Payload (Day)"], hitung_V2_Pay=v2_pay, aturan_saya_Pay=sy_pay,
                      V2_Thp=r["DL Thp (BH)"], hitung_V2_Thp=v2_thp, aturan_saya_Thp=sy_thp,
                      V2_Status=r["Status"]))

hasil = pd.DataFrame(baris)
for k in ("NAV", "Pay", "Thp"):
    hasil[f"V2_{k}"] = pd.to_numeric(hasil[f"V2_{k}"], errors="coerce")

print(f"baris dibandingkan: {len(hasil)}\n")


def lapor(nama, a, b, toleransi=0.01):
    ok = np.isclose(hasil[a], hasil[b], rtol=1e-4, atol=toleransi, equal_nan=True)
    print(f"{nama:38s} cocok {ok.sum():2d}/{len(hasil)}")
    return ok


print("== apakah saya paham rumus V2? (hitung ulang vs angka tersimpan V2) ==")
lapor("NAV   : rumus V2 direproduksi", "V2_NAV", "hitung_V2_NAV")
lapor("Payload: rumus V2 direproduksi", "V2_Pay", "hitung_V2_Pay")
lapor("DL Thp: rumus V2 direproduksi", "V2_Thp", "hitung_V2_Thp")

print("\n== apakah aturan SAYA sama dengan V2? ==")
o1 = lapor("NAV   : aturan saya vs V2", "V2_NAV", "aturan_saya_NAV")
o2 = lapor("Payload: aturan saya vs V2", "V2_Pay", "aturan_saya_Pay")
o3 = lapor("DL Thp: aturan saya vs V2", "V2_Thp", "aturan_saya_Thp")

beda = hasil[~(o1 & o2 & o3)]
if not beda.empty:
    print(f"\ncontoh selisih ({len(beda)} baris):")
    print(beda[["TowerID", "Tech", "V2_NAV", "aturan_saya_NAV",
                "V2_Pay", "aturan_saya_Pay"]].head(6).to_string(index=False))

hasil.to_csv(OUT, index=False)
print(f"\n-> {OUT}")
