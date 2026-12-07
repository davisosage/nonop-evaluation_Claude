"""Builds deal_data.py for the Valiant 2-13 DUCs (Double Eagle, Reagan Co TX; Wolfcamp A / B Upper / B Lower).
Raw Enverus pulls in raw/ (2026-11-29 via the Enverus connector): offsets_10mi_raw.json (offset_wells, 10 mi of the
lateral-midpoint centroid, truncated by the connector at 326 rows = 5.76 mi, so the full 5-mile set is present),
selection.json / offsets_5mi.json (screen.py), prod_*.json (production dataset: liquids, gas, ProducingDays)."""
import csv, glob, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = json.load(open(os.path.join(H, "raw", "offsets_5mi.json")))
prod = {}
for f in glob.glob(os.path.join(H, "raw", "prod_*.json")):
    t = json.load(open(f))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))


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


L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-11-29 via the Enverus connector.",
     "# Valiant 2-13 DUCs (Double Eagle, Reagan Co TX; W/2 Secs 2 & 9 Blk G, Sec 14 Blk L, Sec 13 Blk 2). DSU centroid (lateral",
     "# midpoints of the 7 Valiant wells): 31.40682, -101.58911. Offsets: horizontal, same Enverus interval, lateral midpoint",
     "# within 5 mi, first production 2018-01 to 2025-10 (12+ months), lateral >= 5,000 ft, proppant >= 1,400 lb/ft.",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in sel["excluded"]) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for z, apis in sel["zones"].items():
    for a in apis:
        r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
        L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
                 f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{max(last)}"', "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      "# Zones (multi-zone deal): one type curve per producing zone, each fitted on its own same-interval offsets.",
      "# All three zones have 58-63 screened wells inside 5 mi (no widening, no 10-mile comparison curve needed).",
      "# Zone 1 = Wolfcamp A (main target, 3 of the 7 wells) = TypeCurve tab.",
      "ZONES = {"]
# Gas (Davis, 2026-11-30: bring the gas curve down): gas b set to 1.0 in every zone (fitted b sat at the 2.0 cap in Wolfcamp A
# and B Upper, 1.87 in B Lower), and the Wolfcamp A gas curve scaled 0.82 so its 24-month cumulative matches the offsets' P50
# (the mean ran 1.32x the median: a few very gassy wells). B Upper / B Lower already sit within 3% of their P50 at b 1.0.
GAS_MULT = {"Wolfcamp A": 0.82}
for z in ("Wolfcamp A", "Wolfcamp B Upper", "Wolfcamp B Lower"):
    gm = f", gas_mult={GAS_MULT[z]}" if z in GAS_MULT else ""
    L.append(f'  "{z}": dict(radius="5 mi", note="", fit={sel["zones"][z]}, fit_10mi=[]{gm}),')
L += ["}", "", "PRICE_FLAT = (70.0, 3.25)   # Davis 2026-12-06: $70 WTI / $3.25 HH flat in place of the strip", "", "GAS_B = 1.0   # Davis 2026-11-30: gas b 1.0 in every zone (qi / De fitted); Wolfcamp A gas also x0.82 to the offsets' P50", "", "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print({z: len(v) for z, v in sel["zones"].items()}, "LAST_MONTH", max(last))

# Offset Map tab (offset_map.py): coordinates from the Enverus headers (deal wells: find_wells 2026-11-29, amended laterals for
# the A 4201H and B 4302H; offsets and screened-out wells: raw/offsets_10mi_raw.json)
raw = {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(
    json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1])) if r.get("DistanceMi")}
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
SUBJ_XY = {
    "4238342271": ("VALIANT A 2-13 4201H", "Wolfcamp A", 31.4328575, -101.5970806, 31.3804822, -101.5838128),
    "4238342270": ("VALIANT A 2-13 4401H", "Wolfcamp B Lower", 31.4328705, -101.5970186, 31.3804719, -101.5840834),
    "4238342272": ("VALIANT B 2-13 4302H", "Wolfcamp B Upper", 31.4328835, -101.5969556, 31.3805538, -101.5827499),
    "4238342273": ("VALIANT D 2-13 4204H", "Wolfcamp A", 31.4328975, -101.5968936, 31.3806221, -101.5809561),
    "4238342274": ("VALIANT E 2-13 4405H", "Wolfcamp B Lower", 31.4329105, -101.5968316, 31.3816045, -101.5808874),
    "4238342275": ("VALIANT F 2-13 4306H", "Wolfcamp B Upper", 31.4329235, -101.5967696, 31.3807232, -101.5791095),
    "4238342276": ("VALIANT G 2-13 4207H", "Wolfcamp A", 31.4329365, -101.5967066, 31.3808079, -101.5776922),
}
MAP = dict(centroid=(31.40682, -101.58911), radius_mi=5, subject=SUBJ_XY,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for z in sel["zones"].values() for a in z},
           excluded={a: (n, raw[a]["ENVInterval"].title(), w, *cc(raw[a])) for a, n, w in sel["excluded"]})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
