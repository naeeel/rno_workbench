"""core/reports — laporan (fasad F1).

Mesin Process CSV / Site by Request / 5G masih di core.legacy.engine_v19 dan
diekspor di sini dengan nama yang dipakai blueprint.
"""
from core.legacy.engine_v19 import (  # noqa: F401
    run_processing as harian, run_site_request_processing as site_request,
    run_5g_processing as harian_5g,
)
