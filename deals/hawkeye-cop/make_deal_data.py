"""Builds deal_data.py for the Hawkeye 1B, 1C, 2A, 2B, 2C, 3A, 3B Middle Bakken wells (ConocoPhillips / Burlington, Secs 11, 14 & 23 T145N-R96W,
Dunn Co ND). Raw Enverus pulls in raw/ (2026-12-04 via the Enverus connector): offsets_hdr_10mi.csv
(offset_wells at 10 mi, Middle Bakken, Dunn/McKenzie/Billings/Stark ND, first production >= 2019-01), selection.json
(screen.py: 5 mi of the lateral-midpoint centroid), prod_b1.json / prod_b2.json (production dataset: liquids, gas, ProducingDays)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = sel["hdr"]
prod = {}
CUT = "2026-09"   # Oct-26 is partial in Enverus (oil reported, gas 0 for the COP wells): every well cut at Sep-26
for fn in ("prod_b1.json", "prod_b2.json"):
  t = json.load(open(os.path.join(H, "raw", fn)))[0]["text"].split("\n", 1)[1]
  for r in csv.DictReader(io.StringIO(t)):
    if not r.get("ProducingMonth") or r["ProducingMonth"][:7] > CUT: continue
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
        float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))

DROP = {"3302504519": "abandoned; stopped reporting after 2025-07",
        "3302504268": "Oct-23 to Jun-24 volumes look allocated (flat ~2,900 bbl oil / ~400 Mcf gas a month)"}
fit = [a for a in sel["fit"] if a not in DROP]
excluded = sel["excluded"] + [(a, hdr[a]["WellName"], w) for a, w in DROP.items()]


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


C = sel["centroid"]
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-04 via the Enverus connector.",
     "# Hawkeye 1B / 1C / 2A / 2B / 2C / 3A / 3B (ConocoPhillips (Burlington Resources); Middle Bakken, Secs 11, 14 & 23",
     f"# T145N-R96W, Dunn Co ND). DSU centroid (lateral midpoints of the 7 Hawkeye wells): {C[0]:.5f}, {C[1]:.5f}. Offsets: horizontal",
     "# Middle Bakken (ND), lateral midpoint within 5 mi, first production 2019-01 to 2025-09 (12+ months), lateral >= 5,000 ft,",
     "# proppant >= 500 lb/ft where reported (ConocoPhillips' own 2023-24 3-mile wells run ~650-850 lb/ft); production cut at Sep-26.",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in excluded) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {fit}   # {len(fit)} wells, lateral midpoint within 5 mi of the DSU centroid", "",
      "# Fit basis (Davis, Dec 3 2026 rule for 3-mile wells): the Hawkeye wells are 3-mile laterals (Secs 11-14-23), so 3-mile offsets are direct",
      "# comparisons: offsets within 2,500 ft of 15,000 ft scale linearly (per-foot), 2- and 4-mile offsets are",
      "# moved to it on the lateral rule; the fitted curve is then moved to the 10,000 ft basis for the workbook.",
      "MODEL_LATERAL = 15000   # 3-mile basis (Davis, Dec 3 2026: 3-mile deal wells and their curve at 15,000 ft)",
      "DIRECT_BAND = 2500", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      f"FIT_SET_10MI = []   # {len(fit)} wells inside 5 mi: no 10-mile comparison curve needed", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print(len(fit), "wells, LAST_MONTH", min(last))

cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
MAP = dict(centroid=tuple(C), radius_mi=5, subject={a: tuple(v) for a, v in sel["subject"].items()},
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in fit},
           excluded={a: (n, hdr[a]["ENVInterval"].title(), w, *cc(hdr[a])) for a, n, w in excluded})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers; Hawkeye BHLs from COP's proposal footages): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
