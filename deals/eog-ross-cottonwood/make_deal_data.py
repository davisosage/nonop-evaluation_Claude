"""Builds deal_data.py for the EOG Ross 114-0616H / Ross 56-0616H / Cottonwood 101-3321H / 14-3321H / 16-3321H wells
(Alger-Bakken (Ross) Unit, T156-157N R92W, Mountrail Co ND). Raw Enverus pulls (2026-12-04, Enverus connector) in raw/:
offsets10_hdr.csv (offset_wells 10 mi, first prod >= 2019-01, no interval filter), screen.json (screen.py),
prod_mb.json / prod_tf.json / prod_aadnes.csv (production dataset: liquids, gas, water, ProducingDays), parents_hdr.json / parents.json (parents.py).
Zones follow EOG's letter, AFE headers and well numbering (1xx = Three Forks): Middle Bakken = Ross 56, Cottonwood 14 & 16;
Three Forks = Ross 114, Cottonwood 101 (the July 2026 Enverus permits carry the intervals swapped on Ross 56 / Ross 114 / Cottonwood 101)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "screen.json")))
hdr = sel["hdr"]
prod = {}
for f in ("prod_mb.json", "prod_tf.json"):
    t = json.load(open(os.path.join(H, "raw", f)))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        if not r.get("ProducingMonth"): continue
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))
for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "prod_aadnes.csv")) if not l.startswith("#")):
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"]] = (float(r["LiquidsProd_BBL"]), float(r["GasProd_MCF"]), int(r["ProducingDays"]))
# 2026-10 is only partly reported (gas with zero liquids on the Chevron / Devon / Chord wells): keep it only where oil is reported
for a, p in prod.items():
    if "2026-10" in p and p["2026-10"][0] <= 0: del p["2026-10"]

DROP = {"3306104630": "tiny volumes (under 500 bbl/month) and stopped reporting after 2024-12",
        "3306104271": "stopped reporting after 2023-12",
        "3306104358": "near-zero production / shut in 2020-09 to 2023-09"}
ZN = {"Middle Bakken": "Middle Bakken", "Three Forks": "Three Forks"}
mb5 = [a for a, d in sel["keep"]["Middle Bakken"] if d <= 5 and a not in DROP]
tf10 = [a for a, d in sel["keep"]["Three Forks"] if a not in DROP]
excluded = [tuple(e[:4]) for e in sel["excluded"] if e[4] <= 10 and (e[2] == "Three Forks" or e[4] <= 5)] + \
           [(a, hdr[a]["WellName"], "Middle Bakken" if hdr[a]["ENVInterval"] == "MIDDLE BAKKEN" else "Three Forks", w) for a, w in DROP.items()]
mb10 = [a for a, d in sel["keep"]["Middle Bakken"] if a not in DROP]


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


C = (48.37598, -102.55611)
fit = mb5 + tf10
for a in fit: assert a in prod, a
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-04 via the Enverus connector.",
     "# EOG Ross 114-0616H, Ross 56-0616H, Cottonwood 101-3321H, 14-3321H, 16-3321H (Alger-Bakken (Ross) Unit, Stanley prospect,",
     f"# T156-157N R92W, Mountrail Co ND). DSU centroid (mean of the 5 lateral midpoints): {C[0]:.5f}, {C[1]:.5f}.",
     "# Offsets: horizontal Middle Bakken (5 mi) and 1st Three Forks (10 mi: one screened TF well inside 5 mi), lateral midpoint to",
     "# the centroid, first production 2019-01 to 2025-11 (12+ months), lateral >= 5,000 ft, proppant >= 900 lb/ft where reported.",
     "# Excluded: " + "; ".join(f"{n} ({w})" for a, n, z, w in excluded) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    z = "Middle Bakken" if r["ENVInterval"] == "MIDDLE BAKKEN" else "Three Forks"
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {z!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "2026-09"   # last month every fit well reports in full (EOG wells also report 2026-10)', "",
      f"FIT_SET = {mb5}   # zone 1 (Middle Bakken), {len(mb5)} wells within 5 mi", "",
      "ZONES = {",
      f'  "Middle Bakken": dict(radius="5 mi", note="", fit={mb5}, fit_10mi=[]),',
      f'  "Three Forks": dict(radius="10 mi", note="1 screened Three Forks well with 12+ months inside 5 mi (EOG Ross 103-1606H); widened to 10 mi", fit={tf10}, fit_10mi=[]),',
      "}", "",
      "# Fit basis (Davis, Dec 2026): 3-mile (and longer) deal wells -> curve fitted at 15,000 ft. Offsets within 2,500 ft of",
      "# 15,000 ft scale per foot only; 2-mile and 3.5-mile offsets are moved to 15,000 ft on the lateral rule; the fitted curve",
      "# is then moved to the 10,000 ft basis for the workbook.",
      "MODEL_LATERAL = 15000", "DIRECT_BAND = 2500", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      f"FIT_SET_10MI = []   # {len(mb5)} Middle Bakken wells inside 5 mi: no 10-mile comparison curve needed", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print("MB", len(mb5), "TF", len(tf10), "min last", min(last))

cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
SUBJ = {"3306105715": ("Ross 114-0616H", "Three Forks", 48.3713816, -102.5613027, 48.3276732, -102.5098292),
        "3306105714": ("Ross 56-0616H", "Middle Bakken", 48.3714423, -102.5614872, 48.3276762, -102.5142475),
        "3306105712": ("Cottonwood 101-3321H", "Three Forks", 48.3715636, -102.5618560, 48.4156378, -102.5762046),
        "3306105739": ("Cottonwood 14-3321H", "Middle Bakken", 48.3716243, -102.5620405, 48.4156408, -102.5794159),
        "3306105713": ("Cottonwood 16-3321H", "Middle Bakken", 48.3715030, -102.5616716, 48.4156348, -102.5730344)}
MAP = dict(centroid=C, radius_mi=5, subject=SUBJ,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in fit},
           excluded={a: (n, z, w, *cc(hdr[a])) for a, n, z, w in excluded if hdr[a]["Latitude_BH"]})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab (Enverus headers; deal-well SHL/BHL from EOG's plats and the Enverus permits)\n")
    fh.write("MAP = " + repr(MAP) + "\n")
for a in fit:
    r = hdr[a]; print(a, r["WellName"][:30], r["ENVOperator"][:10], r["ENVInterval"][:5], r["FirstProdDate"][:7], r["LateralLength_FT"], round(float(r["ProppantIntensity_LBSPerFT"] or 0)), r["DistanceMi"], len(DAYS[a]))
