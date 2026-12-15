"""Builds deal_data.py for the Buford 3-10-15F 2H-5H Middle Bakken wells (Devon, Secs 3, 10 & 15 T152N-R104W,
Williams & McKenzie Cos ND). Raw Enverus pulls in raw/ (2026-12-03 via the Enverus connector): offsets_hdr.csv
(offset_wells at 10 mi, ND Williams/McKenzie + MT Roosevelt/Richland, first production >= 2019-01), selection.json
(screen.py: 5 mi of the lateral-midpoint centroid), prod_b1.json (production dataset: liquids, gas, ProducingDays)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = sel["hdr"]
prod = {}
t = json.load(open(os.path.join(H, "raw", "prod_b1.json")))[0]["text"].split("\n", 1)[1]
for r in csv.DictReader(io.StringIO(t)):
    if not r.get("ProducingMonth"): continue
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
        float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))

# stopped reporting: Grand National 34-36F 2H has 7 months (2025-06..2025-12) and nothing after
DROP = {"3310506285": "stopped reporting after 2025-12 (7 months)"}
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
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-03 via the Enverus connector.",
     "# Buford 3-10-15F 2H / 3H / 4H / 5H (Devon Energy Williston; Middle Bakken, Secs 3, 10 & 15 T152N-R104W, Williams &",
     f"# McKenzie Cos ND). DSU centroid (lateral midpoints of the 4 Buford wells): {C[0]:.5f}, {C[1]:.5f}. Offsets: horizontal",
     "# Middle Bakken (ND and MT), lateral midpoint within 5 mi, first production 2019-01 to 2025-09 (12+ months), lateral >= 5,000 ft,",
     "# proppant >= 900 lb/ft where reported.",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, w in excluded) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {fit}   # {len(fit)} wells, lateral midpoint within 5 mi of the DSU centroid", "",
      "# Fit basis (Davis, Dec 3 2026): the Buford wells are 3-mile laterals (16,594-17,135 ft), so 3-mile offsets are direct",
      "# comparisons: offsets within 2,500 ft of 15,000 ft scale linearly (per-foot), 2- and 4-mile offsets are",
      "# moved to it on the lateral rule; the fitted curve is then moved to the 10,000 ft basis for the workbook.",
      "MODEL_LATERAL = 15000   # 3-mile basis (Davis, Dec 3 2026: everything in the Buford model at 15,000 ft)",
      "DIRECT_BAND = 2500", "",
      "# Davis, Dec 15 2026: a little more weight on the post-2020 Kraken offsets next to the DSU (Foster 4-9-16, Heen S, Heen)",
      "WEIGHTS = " + repr({a: 2.0 for a in fit if hdr[a]["ENVOperator"] == "KRAKEN RESOURCES" and hdr[a]["FirstProdDate"][:4] >= "2021"
                          and any(n in hdr[a]["WellName"] for n in ("FOSTER", "HEEN"))}) + "   # 2x in the monthly mean", "",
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
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers; Buford BHLs from Devon's proposal letters): deal wells, fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
