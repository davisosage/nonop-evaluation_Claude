"""Builds deal_data.py for the Norgaard 6-30-1H / 2H / 3H Middle Bakken wells (White Rock Oil & Gas, Elm Coulee field,
Secs 6 T23N-R58E and 31 & 30 T24N-R58E, Richland Co MT; 3-mile laterals). Raw Enverus pulls in raw/ (2026-12-18 via the
Enverus connector): offsets_10mi.csv (offset_wells, 10 mi of the lateral-midpoint centroid, Richland / Roosevelt / McCone
MT, first production >= 2015-01, all intervals), prod_b1.csv / prod_b2.csv (production dataset: liquids, gas, water,
ProducingDays), wr_richland.csv (White Rock wells in Richland Co: Norgaard 1H / 2H permits), parents_prod_2026.csv.

Radius: no Middle Bakken well inside 5 mi has 12 months (only Kraken's Abby #14H and Myla #1H, first production Jul-26,
4.1 mi), so the fit set is the 10-mile screen (radius rule: widen to 10 mi until there are 6+ wells)."""
import csv, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
FT_LAT, FT_LON = 364000.0, 364000.0 * math.cos(math.radians(47.8))

# Deal wells: SHL / BHL (Enverus permits for 1H and 2H; 3H from White Rock's plat, NAD 83, not yet in Enverus)
SUBJ = {
    "2508323616": ("NORGAARD 6-30-1H", "Middle Bakken", 47.77717151, -104.3265602, 47.81893, -104.335427),
    "2508323623": ("NORGAARD 6-30-2H", "Middle Bakken", 47.77717451, -104.3264182, 47.818894, -104.325244),
    "NORGAARD-3H": ("NORGAARD 6-30-3H", "Middle Bakken", 47.777170, -104.326264, 47.818856, -104.315769),
}
mids = [((v[2] + v[4]) / 2, (v[3] + v[5]) / 2) for v in SUBJ.values()]
C = (sum(m[0] for m in mids) / 3, sum(m[1] for m in mids) / 3)

rows = [r for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "offsets_10mi.csv")) if "," in l)]
hdr = {r["API_UWI"].replace("-", ""): r for r in rows}
prod = {}
for f in ("prod_b1.csv", "prod_b2.csv"):
    for r in csv.DictReader(l for l in open(os.path.join(H, "raw", f)) if "," in l):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))

fit, excl = [], []
for a, r in sorted(hdr.items(), key=lambda kv: float(kv[1]["DistanceMi"])):
    lat, fp = float(r["LateralLength_FT"] or 0), r["FirstProdDate"][:7]
    lbft = float(r["ProppantIntensity_LBSPerFT"] or 0)
    nmo = len([m for m in prod.get(a, {}) if prod[a][m][0] > 0])
    why = None
    if r["ENVInterval"] != "MIDDLE BAKKEN": why = r["ENVInterval"].title()
    elif lat < 5000: why = f"lateral {lat:,.0f} ft"
    elif fp < "2019-01": why = f"older design ({fp[:4]}, {lbft:.0f} lb/ft)"
    elif fp > "2025-11" or nmo < 12: why = f"first production {fp} (<12 months)"
    (excl.append((a, r["WellName"], why)) if why else fit.append(a))


def series(a):
    p = prod[a]; last = max(p)
    first = min(m for m in p if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0))
        o.append(round(v[0])); g.append(round(v[1])); d.append(v[2])
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d


L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-18 via the Enverus connector.",
     "# Norgaard 6-30-1H / 2H / 3H (White Rock Oil & Gas; Middle Bakken, Elm Coulee, Secs 6 T23N-R58E, 31 & 30 T24N-R58E,",
     f"# Richland Co MT). DSU centroid (lateral midpoints of the 3 Norgaard wells): {C[0]:.5f}, {C[1]:.5f}. Offsets: horizontal",
     "# Middle Bakken, lateral midpoint within 10 mi (no well inside 5 mi has 12 months), first production 2019 on, 12+ months,",
     "# lateral >= 5,000 ft (all ~1,000 lb/ft or more).",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in excl) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {fit}   # {len(fit)} wells, lateral midpoint within 10 mi of the DSU centroid (none with 12 months inside 5 mi)", "",
      "# Fit basis (3-mile deal wells): 3-mile offsets (within 2,500 ft of 15,000 ft) are direct comparisons scaled per foot;",
      "# 2-mile and 4.5-mile offsets are moved to 15,000 ft on the lateral rule; the curve is then moved to 10,000 ft for the workbook.",
      "MODEL_LATERAL = 15000", "DIRECT_BAND = 2500", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      "FIT_SET_10MI = []   # the base fit set is already the 10-mile screen", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")

cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"] or r["Latitude"]), float(r["Longitude_BH"] or r["Longitude"]))
MAP = dict(centroid=tuple(C), radius_mi=10, subject=SUBJ,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in fit},
           excluded={a: (n, hdr[a]["ENVInterval"].title() or "n/a", w, *cc(hdr[a])) for a, n, w in excl})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers; Norgaard 3H from White Rock's plat): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
print("centroid", [round(x, 5) for x in C])
print(len(fit), "fit wells, LAST_MONTH", min(last))
for a in fit:
    r = hdr[a]; print(f"  {r['WellName']:28s} {r['ENVOperator'][:18]:18s} {float(r['DistanceMi']):5.2f} mi {float(r['LateralLength_FT']):7,.0f} ft FP {r['FirstProdDate'][:7]}")
print("excluded:"); [print("  ", e) for e in excl]
