"""Builds deal_data.py for the Delaney 4-9 Middle Bakken wells (True Oil, Richland Co MT; Secs 4,5,8,9 T25N R58E).
Raw Enverus pulls in raw/ (2026-12-01 via the Enverus connector): offsets_10mi_raw.json (offset_wells, 10 mi of the
lateral-midpoint centroid), selection.json / offsets_5mi.json (screen.py), prod_*.json (production dataset:
liquids, gas, ProducingDays; prod_b1 is a full-field pull truncated at 200 rows, the rest is re-pulled in b2/b3)."""
import csv, glob, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = json.load(open(os.path.join(H, "raw", "offsets_5mi.json")))
prod = {}
for f in sorted(glob.glob(os.path.join(H, "raw", "prod_*.json"))):
    t = json.load(open(f))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        if not r.get("ProducingMonth"): continue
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


L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-01 via the Enverus connector.",
     "# Delaney 4-9 (True Oil; B1H section-line well in Secs 4,5,8,9 and B3H / B4H in Secs 4 & 9, T25N R58E, Richland Co MT).",
     "# DSU centroid (lateral midpoints of the 3 Delaney wells): 47.94003, -104.23809. Offsets: horizontal Middle Bakken,",
     "# lateral midpoint within 5 mi, first production 2017-01 to 2025-09 (12+ months), lateral >= 5,000 ft.",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in sel["excluded"]) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in sel["fit"]:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {sel['fit']}   # {len(sel['fit'])} wells, lateral midpoint within 5 mi of the DSU centroid", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      "FIT_SET_10MI = []   # 35 wells inside 5 mi: no 10-mile comparison curve needed", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print(len(sel["fit"]), "wells, LAST_MONTH", min(last))

raw = {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(
    json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1])) if r.get("DistanceMi")}
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
SUBJ_XY = {  # Enverus permits (find_wells 2026-12-01)
    "2508323620": ("DELANEY 11-4 4-9 SL B1H", "Middle Bakken", 47.9538646, -104.2399669, 47.926202, -104.246422),
    "2508323622": ("DELANEY FEDERAL 31-4 4-9 B3H", "Middle Bakken", 47.95385353, -104.2393492, 47.926216, -104.234575),
    "2508323621": ("DELANEY FEDERAL 41-4 4-9 B4H", "Middle Bakken", 47.95385353, -104.2392192, 47.926222, -104.229028),
}
MAP = dict(centroid=(47.94003, -104.23809), radius_mi=5, subject=SUBJ_XY,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in sel["fit"]},
           excluded={a: (n, raw[a]["ENVInterval"].title(), w, *cc(raw[a])) for a, n, w in sel["excluded"]})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
