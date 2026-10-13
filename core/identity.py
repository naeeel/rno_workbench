"""core/identity.py — identitas cell/site (fasad F1).

F1 hanya MENGUMPULKAN fungsi yang tersebar di tiga app ke satu nama modul;
isinya masih fungsi asli. Peleburan jadi satu Resolver (blueprint: base_id,
sector, tower_from_ne_name, Resolver.resolve) dikerjakan F3, dijaga golden master.
"""
from core.legacy.engine_v19 import (  # noqa: F401  — toolkit/app_gui
    extract_base_entity, derive_sector, make_resolver, prs_extract_site_code,
    _5g_extract_tower_id as tower_from_gnb_name,
)
from core.ssh.identitas_sel import base_entity, ringkas  # noqa: F401  — ssh_app
from core.ssh.rules import sector_of  # noqa: F401  — ssh_app/arsip
from core.prs.xml_builder import site_pattern, TOWER_RE  # noqa: F401  — aturan nama NE rusak (v2)
