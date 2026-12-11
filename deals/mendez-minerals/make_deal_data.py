"""Builds deal_data.py (type curves) for the Mendez Minerals new wells in Sec 18-T1S-R66W: Chevron Prairie 04N (Niobrara B)
and Prairie 05C (Codell), both spud 2026-11-30 from the Prairie pad in Sec 20, ~10,000 ft N-S laterals across Secs 19/18.
Raw Enverus pulls in raw/ (2026-12-10): offsets_hdr.json (offset_wells 5 mi of the DSU centroid 39.958, -104.814, first
prod 2000+), selection.json, prod*.json (production dataset: liquids, gas, ProducingDays).
Screen (same as the DJ Tetris standard): first production 2020-01 to 2025-09 (12+ months by 2026-09), lateral >= 5,000 ft,
modern completions (proppant >= 1,100 lb/ft; Chevron's own current design is ~1,200 lb/ft, e.g. Brant Federal 2023)."""
import json, os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H)
from load import load_prod

LAST_MONTH = "2026-09"
CENTROID = (39.958, -104.814)
hdr = json.load(open(os.path.join(H, "raw", "offsets_hdr.json")))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))["sel"]
prod = load_prod()
log = []


def series(a):
    m = sorted(k for k in prod[a] if k <= LAST_MONTH)
    while m and prod[a][m[0]][0] + prod[a][m[0]][1] <= 0:
        m.pop(0)
    o = [prod[a][k][0] for k in m]; g = [prod[a][k][1] for k in m]; d = [prod[a][k][2] or 0 for k in m]
    keep = [True] * len(o)
    for i in range(1, len(o) - 1):        # interior shut-in months (both streams < 35% of the last kept month) removed
        j = i - 1
        while j > 0 and not keep[j]:
            j -= 1
        if o[i] <= 0.35 * max(o[j], 1) and g[i] <= 0.35 * max(g[j], 1):
            keep[i] = False
            log.append(f"{a} {m[i]}: shut-in month removed (oil {o[i]:.0f}, gas {g[i]:.0f}, {d[i]} days)")
    k = [i for i in range(len(o)) if keep[i]]
    return m[0], [round(o[i]) for i in k], [round(g[i]) for i in k], [d[i] for i in k]


WELLS, DAYS, excluded = {}, {}, []
zones = {"Codell": [], "Niobrara B": []}
for key, zn in (("tc_codell", "Codell"), ("tc_niob", "Niobrara B")):
    for a in sel[key]:
        r = hdr[a]; fp = r["FirstProdDate"][:7]
        if fp > "2025-09":
            excluded.append((a, r["WellName"], zn, f"first prod {fp} (under 12 months)")); continue
        first, o, g, d = series(a)
        WELLS[a] = (r["WellName"], float(r["LateralLength_FT"]), first, o, g, r["ENVInterval"], float(r["DistanceMi"]),
                    r["ENVOperator"], round(float(r["ProppantIntensity_LBSPerFT"] or 0)))
        DAYS[a] = d
        zones[zn].append(a)
# screened-out wells inside 5 mi (for the map / readout)
for a, r in hdr.items():
    iv = r["ENVInterval"]
    if iv not in ("CODELL", "NIOBRARA B") or a in WELLS or float(r["DistanceMi"]) > 5:
        continue
    if any(e[0] == a for e in excluded):
        continue
    L = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    why = (f"lateral {L:,.0f} ft" if L < 5000 else f"first prod {fp} (pre-2020 design)" if fp < "2020-01"
           else f"proppant {pp:,.0f} lb/ft (legacy design)" if pp < 1100 else f"first prod {fp} (under 12 months)")
    excluded.append((a, r["WellName"], iv.title(), why))

for zn, z in zones.items():
    print(zn, len(z), "wells;", sum(1 for a in z if len(WELLS[a][3]) >= 24), "with 24+ months")
L = ['"""Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-10 via the Enverus connector (production dataset).',
     "Mendez Minerals new wells, Sec 18-T1S-R66W (Chevron Prairie 04N Niobrara B, Prairie 05C Codell; DSU Secs 19/18).",
     f"DSU centroid {CENTROID} (midpoint of the two new laterals). Offsets: horizontal Codell / Niobrara B, lateral midpoint within",
     "5 mi, first production 2020-01 to 2025-09, lateral >= 5,000 ft, proppant >= 1,100 lb/ft. Built by make_deal_data.py.",
     '"""',
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator, proppant_lb_ft)", "WELLS = {"]
for a, w in WELLS.items():
    L.append(f'"{a}": {w!r},')
L += ["}", f'LAST_MONTH = "{LAST_MONTH}"', "ENV_EUR = {}",
      "ZONES = {" + ", ".join(f'"{zn}": dict(radius="5 mi", note="", fit={z!r}, fit_10mi=[])' for zn, z in zones.items()) + "}",
      "FIT_SET = ZONES['Codell']['fit']",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
_c = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
deal = {"0500110569": ("PRAIRIE 05C", "Codell", 39.94464, -104.80493, 39.971848, -104.813655),
        "0500110075": ("PRAIRIE 04N", "Niobrara B", 39.94464, -104.805037, 39.971841, -104.815177)}
MAP = dict(centroid=CENTROID, radius_mi=5, subject=deal,
           offsets={a: (*_c(hdr[a]), hdr[a]["ENVOperator"]) for a in WELLS},
           excluded={e[0]: (e[1], e[2], e[3], *_c(hdr[e[0]])) for e in excluded})
L += ["# Offset Map tab: deal wells, fit wells, screened-out wells (Enverus headers)", "MAP = " + repr(MAP)]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
open(os.path.join(H, "make_deal_data.log"), "w").write("\n".join(log) + "\n")
print(len(WELLS), "wells;", len(excluded), "excluded;", len(log), "shut-in months removed")
