"""Builds deal_data.py (type curves) for the Mendez Minerals new wells: Chevron Prairie 01C / 05C (Codell), 02N / 04N (Niobrara B),
03N (Niobrara C), 06N (Niobrara A), spud 2026-11-29 to 12-02 from the Prairie pad in Sec 20, ~2-mile N-S laterals in the 960-ac
Codell / Niobrara unit (Order 407-3529: Secs 18 and 19, E2 and E2W2). Niobrara A has 14 wells inside 5 mi, so its 10-mile set
(raw/prod8.json; headers added to offsets_hdr.json) is the comparison curve.
Raw Enverus pulls in raw/ (2026-12-10): offsets_hdr.json (offset_wells 5 mi of the DSU centroid 39.958, -104.814, first
prod 2000+), selection.json, prod*.json (production dataset: liquids, gas, ProducingDays).
Screen (same as the DJ Tetris standard): first production 2020-01 to 2025-09 (12+ months by 2026-09), lateral >= 5,000 ft,
modern completions (proppant >= 1,100 lb/ft; Chevron's own current design is ~1,200 lb/ft, e.g. Brant Federal 2023)."""
import json, os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H)
from load import load_prod

LAST_MONTH = "2026-09"
CENTROID = (39.958, -104.814)   # midpoint of the six Prairie laterals (Secs 19/18 E2 + E2W2 unit)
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
ZN = {"CODELL": "Codell", "NIOBRARA B": "Niobrara B", "NIOBRARA C": "Niobrara C", "NIOBRARA A": "Niobrara A"}
zones = {z: [] for z in ZN.values()}; ten = {z: [] for z in ZN.values()}


def ok(r):
    return ("2020-01" <= r["FirstProdDate"][:7] and float(r["LateralLength_FT"] or 0) >= 5000
            and float(r["ProppantIntensity_LBSPerFT"] or 0) >= 1100)


for a, r in sorted(hdr.items(), key=lambda kv: float(kv[1]["DistanceMi"])):
    zn = ZN.get(r["ENVInterval"]); d = float(r["DistanceMi"])
    if not zn or not ok(r) or d > (10 if zn == "Niobrara A" else 5):
        continue
    fp = r["FirstProdDate"][:7]
    if fp > "2025-09":
        if d <= 5: excluded.append((a, r["WellName"], zn, f"first prod {fp} (under 12 months)"))
        continue
    first, o, g, dd = series(a)
    WELLS[a] = (r["WellName"], float(r["LateralLength_FT"]), first, o, g, r["ENVInterval"], d, r["ENVOperator"],
                round(float(r["ProppantIntensity_LBSPerFT"] or 0)))
    DAYS[a] = dd
    if d <= 5: zones[zn].append(a)
    ten[zn].append(a)
# screened-out wells inside 5 mi (for the map / readout)
for a, r in hdr.items():
    iv = r["ENVInterval"]
    if iv not in ZN or a in WELLS or float(r["DistanceMi"]) > 5:
        continue
    if any(e[0] == a for e in excluded):
        continue
    L = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    why = (f"lateral {L:,.0f} ft" if L < 5000 else f"first prod {fp} (pre-2020 design)" if fp < "2020-01"
           else f"proppant {pp:,.0f} lb/ft (legacy design)" if pp < 1100 else f"first prod {fp} (under 12 months)")
    excluded.append((a, r["WellName"], iv.title(), why))

for zn, z in zones.items():
    print(zn, len(z), "wells (5 mi);", len(ten[zn]), "(10 mi);", sum(1 for a in z if len(WELLS[a][3]) >= 24), "with 24+ months")
L = ['"""Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-10 via the Enverus connector (production dataset).',
     "Mendez Minerals new wells, Sec 18-T1S-R66W (Chevron Prairie 04N Niobrara B, Prairie 05C Codell; DSU Secs 19/18).",
     f"DSU centroid {CENTROID} (midpoint of the two new laterals). Offsets: horizontal Codell / Niobrara B, lateral midpoint within",
     "5 mi, first production 2020-01 to 2025-09, lateral >= 5,000 ft, proppant >= 1,100 lb/ft. Built by make_deal_data.py.",
     '"""',
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator, proppant_lb_ft)", "WELLS = {"]
for a, w in WELLS.items():
    L.append(f'"{a}": {w!r},')
L += ["}", f'LAST_MONTH = "{LAST_MONTH}"', "ENV_EUR = {}",
      "ZONES = {" + ", ".join(f'"{zn}": dict(radius="5 mi", note="", fit={z!r}, fit_10mi={(ten[zn] if len(z) < 15 else [])!r})' for zn, z in zones.items()) + "}",
      "FIT_SET = ZONES['Codell']['fit']",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
_c = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
deal = {"0500110067": ("PRAIRIE 01C", "Codell", 39.94450512, -104.8051226, 39.971814, -104.821526),
        "0500110079": ("PRAIRIE 02N", "Niobrara B", 39.94464, -104.805144, 39.97182, -104.819935),
        "0500110081": ("PRAIRIE 03N", "Niobrara C", 39.94464, -104.80509, 39.971833, -104.816814),
        "0500110075": ("PRAIRIE 04N", "Niobrara B", 39.94464, -104.805037, 39.971841, -104.815177),
        "0500110569": ("PRAIRIE 05C", "Codell", 39.94464, -104.80493, 39.971848, -104.813655),
        "0500110570": ("PRAIRIE 06N", "Niobrara A", 39.94464, -104.804876, 39.971856, -104.812044)}
MAP = dict(centroid=CENTROID, radius_mi=5, subject=deal,
           offsets={a: (*_c(hdr[a]), hdr[a]["ENVOperator"]) for a in WELLS},
           excluded={e[0]: (e[1], e[2], e[3], *_c(hdr[e[0]])) for e in excluded})
L += ["# Offset Map tab: deal wells, fit wells, screened-out wells (Enverus headers)", "MAP = " + repr(MAP)]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
open(os.path.join(H, "make_deal_data.log"), "w").write("\n".join(log) + "\n")
print(len(WELLS), "wells;", len(excluded), "excluded;", len(log), "shut-in months removed")
