"""Builds deal_data.py for the SOGC Martens 4-5-6 3H / 5H / 7H / 9H Middle Bakken wells (Secs 4, 5 & 6 T154N-R92W,
Mountrail Co ND). Raw Enverus pulls in raw/ (2026-12-04 via the Enverus connector): offsets_hdr_10mi.csv (offset_wells
at 10 mi, ND Mountrail / Williams / McKenzie / Dunn / Ward, first production >= 2019-01), selection.json (screen.py:
5 mi of the lateral-midpoint centroid), prod_fit.json (production dataset: liquids, gas, ProducingDays)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = sel["hdr"]
CUT = "2026-09"     # Oct-26 is incomplete in Enverus (several wells report gas but 0 oil), so every series stops at Sep-26
prod = {}
t = json.load(open(os.path.join(H, "raw", "prod_fit.json")))[0]["text"].split("\n", 1)[1]
for r in csv.DictReader(io.StringIO(t)):
    if not r.get("ProducingMonth") or r["ProducingMonth"][:7] > CUT: continue
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
        float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))

DROP = {"3306104316": "abandoned; one month (Feb-22, no volumes) in Enverus"}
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
     "# Martens 4-5-6 3H / 5H / 7H / 9H (SOGC LLC; Middle Bakken, Secs 4, 5 & 6 T154N-R92W, Mountrail Co ND).",
     f"# DSU centroid (true lateral midpoints of the 4 Martens wells): {C[0]:.5f}, {C[1]:.5f}. Offsets: horizontal Middle",
     "# Bakken, lateral midpoint within 5 mi, first production 2019-01 to 2025-10 (12+ months), lateral >= 5,000 ft,",
     "# proppant >= 900 lb/ft where reported. Series end Sep-26 (Oct-26 incomplete).",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in excluded) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {fit}   # {len(fit)} wells, lateral midpoint within 5 mi of the DSU centroid", "",
      "# Fit basis (Davis, Dec 2026 rule for 3-mile deals): the Martens wells are 3-mile laterals (15,396 ft permit), so the",
      "# curve is fitted at 15,000 ft: offsets within 2,500 ft of it scale per foot (only EN-L Cvancara-LS 2826H, 15,519 ft),",
      "# the 2-mile offsets are moved to 15,000 ft on the lateral rule; the fitted curve is then moved to 10,000 ft for the workbook.",
      "MODEL_LATERAL = 15000",
      "DIRECT_BAND = 2500", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      f"FIT_SET_10MI = []   # {len(fit)} wells inside 5 mi: no 10-mile comparison curve needed", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print(len(fit), "wells, LAST_MONTH", min(last))

cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"] or r["Latitude"]), float(r["Longitude_BH"] or r["Longitude"]))
MAP = dict(centroid=tuple(C), radius_mi=5, subject={a: tuple(v) for a, v in sel["subject"].items()},
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in fit},
           excluded={a: (n, hdr[a]["ENVInterval"].title(), w, *cc(hdr[a])) for a, n, w in excluded})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers; Martens SHL / BHL from the WHS&A plats): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
