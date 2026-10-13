# [F1] dipindah dari ssh_app/tql_tool.py; hanya baris import yang diubah
#!/usr/bin/env python3
"""
tql_tool.py — TQL 4G dari daftar Site ID
==========================================

Mengikuti prompt_ekstraksi_tql_4g.md dan aturan yang dikonfirmasi pengguna
(2026-09-16):

  XL: base entity ID = nama cell dipecah per "_", ambil SEGMEN KEDUA.
      Contoh: "JK4G07_4453057E7_21" -> "4453057E7"
      TQL: "[4G Cell FDD]MO Entity ID" contains '<base_id>'

  SF: nama cell dipakai APA ADANYA (tidak diringkas), dedup.
      Pola nama (bukan sumber kebenaran, hanya pencocok tambahan):
      diawali Z/N/H, 2-6 huruf, lalu angka/underscore — mis. "ZJKT2DM5001-11".
      Kolom Operator di siteref lebih otoritatif; regex hanya dipakai untuk
      menandai anomali kalau Operator dan pola nama tidak sejalan (sudah
      pernah terjadi: prefix Z/N/H tapi Operator-nya bukan SF).
      TQL: "[4G Cell FDD_SF]MO Entity Name" contains '<nama_cell_lengkap>'

Operator siteref digabung longgar: apa pun yang mengandung "XL" masuk
kelompok XL (termasuk varian "XLSmart"), apa pun yang mengandung "SF" atau
"SMARTFREN" masuk kelompok SF. Di luar itu -> anomali, tidak dipaksa masuk
kelompok manapun.
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from core.ssh import identitas_sel as identitas_sel

from core.ssh import siteref_tool as siteref_tool

SF_NAME_PATTERN = re.compile(r"^[ZNH][A-Z]{2,6}[\d_]", re.IGNORECASE)


def _operator_group(operator: str) -> str | None:
    text = (operator or "").strip().upper()
    if "XL" in text:
        return "XL"
    if "SF" in text or "SMARTFREN" in text:
        return "SF"
    return None


def generate_tql(site_ids: list[str], siteref_path: Path, tech_column: str | None = None
                 ) -> dict:
    """
    Bangun dua blok TQL (XL, SF) untuk `site_ids`, dari siteref di
    `siteref_path`.

    Kembalikan dict:
        xl_lines, sf_lines   — baris TQL siap gabung
        xl_count, sf_count   — jumlah base_id / nama cell unik
        tidak_ditemukan      — Site ID yang nol barisnya di siteref
        anomali              — baris dengan Operator tak dikenal, atau
                               Operator vs pola nama SF tidak sejalan
    """
    frame = siteref_tool.read_siteref(siteref_path)
    if "site_id" not in frame.columns:
        raise SystemExit(
            "Siteref tidak punya kolom Site ID/TowerID — tidak bisa "
            "mencocokkan daftar site ke cell-nya.")
    if "operator" not in frame.columns:
        raise SystemExit(
            "Siteref tidak punya kolom Operator — tidak bisa memisahkan "
            "XL dari SF. Cocokkan KOLOM di siteref_tool.py kalau nama "
            "kolomnya berbeda.")

    if tech_column and tech_column in frame.columns:
        sebelum = len(frame)
        frame = frame[frame[tech_column].astype(str).str.upper() == "4G"]
        print(f"Filter Tech=4G: {sebelum:,} -> {len(frame):,} baris.")
    else:
        print("[catatan] Tidak ada kolom Tech di siteref ini — diasumsikan "
              "siteref sudah cakupan 4G saja. Kalau siteref Anda memuat "
              "2G/5G juga, sebutkan nama kolom Tech-nya.")

    wanted = {str(s).strip() for s in site_ids if str(s).strip()}
    subset = frame[frame["site_id"].isin(wanted)]

    ditemukan = set(subset["site_id"].unique())
    tidak_ditemukan = sorted(wanted - ditemukan)

    xl_ids: list[str] = []
    sf_names: list[str] = []
    anomali: list[dict] = []
    seen_xl, seen_sf = set(), set()

    for _, row in subset.iterrows():
        entity = str(row["entity"]).strip()
        grup = _operator_group(row.get("operator"))
        pola_sf = bool(SF_NAME_PATTERN.match(entity))

        if grup == "XL":
            if pola_sf:
                anomali.append({"entity": entity, "site_id": row["site_id"],
                                "operator": row.get("operator"),
                                "alasan": "Operator XL tapi nama cell mengikuti pola SF"})
            parts = entity.split("_")
            if len(parts) < 2:
                anomali.append({"entity": entity, "site_id": row["site_id"],
                                "operator": row.get("operator"),
                                "alasan": "nama cell tidak punya segmen kedua "
                                          "(format tidak seperti biasa)"})
                continue
            # Kode band di ekor HARUS dibuang. '4514313E21' dan '4514313E'
            # site yang sama; menyertakan keduanya membuat TQL berisi baris
            # mubazir yang memakan jatah 64 kriteria PMOWS.
            base_id = identitas_sel.base_entity(entity)
            if not base_id:
                anomali.append({"entity": entity, "site_id": row["site_id"],
                                "operator": row.get("operator"),
                                "alasan": "segmen kedua nama cell kosong"})
                continue
            if base_id not in seen_xl:
                seen_xl.add(base_id)
                xl_ids.append(base_id)

        elif grup == "SF":
            if not pola_sf:
                anomali.append({"entity": entity, "site_id": row["site_id"],
                                "operator": row.get("operator"),
                                "alasan": "Operator SF tapi nama cell tidak mengikuti "
                                          "pola SF yang biasa (Z/N/H...)"})
            if entity not in seen_sf:
                seen_sf.add(entity)
                sf_names.append(entity)

        else:
            anomali.append({"entity": entity, "site_id": row["site_id"],
                            "operator": row.get("operator"),
                            "alasan": "Operator tidak dikenal (bukan XL maupun SF)"})

    xl_lines = [f'"[4G Cell FDD]MO Entity ID" contains \'{b}\'' for b in xl_ids]
    sf_lines = [f'"[4G Cell FDD_SF]MO Entity Name" contains \'{n}\'' for n in sf_names]

    return {
        "xl_lines": xl_lines, "sf_lines": sf_lines,
        "xl_count": len(xl_ids), "sf_count": len(sf_names),
        "tidak_ditemukan": tidak_ditemukan, "anomali": anomali,
    }


def format_tql_block(lines: list[str]) -> str:
    """Gabung baris TQL dengan ' or' di akhir tiap baris kecuali yang terakhir."""
    if not lines:
        return ""
    return "\n or ".join(lines)


def write_tql(result: dict, out: Path) -> Path:
    """Tulis hasil generate_tql() ke satu berkas .txt siap tempel/dibaca."""
    parts = []
    parts.append(f"=== TQL 4G XL ({result['xl_count']} base entity ID) ===")
    parts.append(format_tql_block(result["xl_lines"]) or "(kosong)")
    parts.append("")
    parts.append(f"=== TQL 4G SF ({result['sf_count']} nama cell) ===")
    parts.append(format_tql_block(result["sf_lines"]) or "(kosong)")

    if result["tidak_ditemukan"]:
        parts.append("")
        parts.append(f"=== TIDAK DITEMUKAN di siteref ({len(result['tidak_ditemukan'])}) ===")
        parts.extend(result["tidak_ditemukan"])

    if result["anomali"]:
        parts.append("")
        parts.append(f"=== ANOMALI ({len(result['anomali'])}) ===")
        for item in result["anomali"]:
            parts.append(f"  {item['entity']:<28} site={item['site_id']:<20} "
                         f"operator={item['operator']!r:<12} — {item['alasan']}")

    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(parts), encoding="utf-8")
    return out
