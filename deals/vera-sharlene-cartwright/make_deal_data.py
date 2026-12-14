"""Vera Sharlene - Bison Cartwright 5-61 24-1-5 to 24-1-10 (6 wells in pay, first production Jul-26, ~15,300-16,050 ft N-S
laterals). Only 3 months of history at the 2026-09 last reported month, too short for a PDP decline fit, so the wells are run
on the Non-Op template (Minerals) as type-curve wells with first sales Jul-26: month 0 (Jan-27, the effective date) is
producing month 7. The type curve is checked against the wells' own Jul-Sep 2026 production (ACTUALS below)."""
import os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "osage-2979-co-minerals"))
from make_nonop import build
from common import load_prod
S = {"0512353238": ("CARTWRIGHT 5-61 24-1-5", "Niobrara B", 40.39287, -104.153259, 40.4373741, -104.1642779),
     "0512353239": ("CARTWRIGHT 5-61 24-1-6", "Niobrara C", 40.392924, -104.15326, 40.4373954, -104.1607166),
     "0512353240": ("CARTWRIGHT 5-61 24-1-7", "Niobrara B", 40.392979, -104.153261, 40.4374068, -104.1575444),
     "0512353241": ("CARTWRIGHT 5-61 24-1-8", "Niobrara C", 40.393034, -104.153261, 40.437715, -104.15446),
     "0512353242": ("CARTWRIGHT 5-61 24-1-9", "Niobrara B", 40.393089, -104.153262, 40.4374336, -104.1509079),
     "0512353243": ("CARTWRIGHT 5-61 24-1-10", "Niobrara C", 40.393144, -104.153263, 40.4374485, -104.1477583)}
P = load_prod()
ACT = {a: [P[a][m][:3] for m in ("2026-07", "2026-08", "2026-09")] for a in S}
build(H, "cartwright", S, extra_py="# Subject wells' own production (oil, gas, producing days), Jul-Sep 2026 (Enverus)\nACTUALS = " + repr(ACT))
