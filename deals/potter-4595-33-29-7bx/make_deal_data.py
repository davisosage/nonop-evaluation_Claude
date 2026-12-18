"""Builds deal_data.py for the Potter 4595 33-29 7BX (Chord Energy / Oasis Petroleum North America; Middle Bakken,
DSU Secs 16, 17, 20, 21, 28 & 29 T145N-R95W, Dunn Co ND). Raw Enverus pulls in raw/ (2026-12-17 via the Enverus connector):
offsets_hdr_10mi.csv (offset_wells at 10 mi, Dunn + McKenzie, first production >= 2019-01, Middle Bakken),
prod_b1.csv / prod_b2.csv (production dataset: liquids, gas, ProducingDays for the 5-mile set), parents_hdr_2mi.csv and
parents_prod.csv (parent check: 2.2 mi, first production >= 2000, no interval filter).
Subject: Enverus permit 33-025-05262 (SHL 1,667' FSL 1,020' FEL Sec 29, lateral 15,979 ft, MD 27,004, TVD 10,775). BHL from
Chord's plat: 175' FNL 0' FEL Sec 17; lateral runs north along the Sec 29/28, 20/21 and 17/16 line."""
import csv, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
FT_LAT, FT_LON = 364000.0, 364000.0 * math.cos(math.radians(47.365))
SHL = (47.3477628, -102.8052532)
LINE_LON = SHL[1] + 1020 / FT_LON                        # Sec 29 east line (SHL 1,020' FEL)
BHL = (SHL[0] - 1667 / FT_LAT + 3 * 5280 / FT_LAT - 175 / FT_LAT, LINE_LON)   # 175' FNL Sec 17 (3 sections north of Sec 29 S line)
HEEL = (BHL[0] - 15979 / FT_LAT, LINE_LON)
C = ((HEEL[0] + BHL[0]) / 2, LINE_LON)                   # single well: DSU centroid = lateral midpoint
dist = lambda la, lo: math.hypot((la - C[0]) * FT_LAT, (lo - C[1]) * FT_LON) / 5280

hdr, fit, excl = {}, [], []
for r in csv.DictReader(open(os.path.join(H, "raw", "offsets_hdr_10mi.csv"))):
    a = r["API_UWI"].replace("-", "")
    la, lo = (float(r["Latitude"]) + float(r["Latitude_BH"])) / 2, (float(r["Longitude"]) + float(r["Longitude_BH"])) / 2
    d = dist(la, lo); r["DistanceMi"] = round(d, 3); hdr[a] = r
    if d > 5: continue
    lat, fp = float(r["LateralLength_FT"]), r["FirstProdDate"][:7]
    why = None
    if lat < 5000: why = f"lateral {lat:,.0f} ft"
    elif fp > "2025-10": why = f"first production {fp} (<12 months)"
    (excl.append((a, r["WellName"], why)) if why else fit.append(a))

prod = {}
for f in ("prod_b1.csv", "prod_b2.csv"):
    for r in csv.DictReader(open(os.path.join(H, "raw", f))):
        if not r.get("ProducingMonth"): continue
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))
DROP = {a: "no production in Enverus" for a in fit if a not in prod}
fit = [a for a in fit if a not in DROP]; excl += [(a, hdr[a]["WellName"], w) for a, w in DROP.items()]
fit.sort(key=lambda a: hdr[a]["DistanceMi"])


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


n3 = sum(1 for a in fit if abs(float(hdr[a]["LateralLength_FT"]) - 15000) <= 2500)
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-17 via the Enverus connector.",
     "# Potter 4595 33-29 7BX (Chord Energy / Oasis Petroleum North America; Middle Bakken, DSU Secs 16, 17, 20, 21, 28 & 29",
     f"# T145N-R95W, Dunn Co ND). DSU centroid (lateral midpoint): {C[0]:.5f}, {C[1]:.5f}. Offsets: horizontal Middle Bakken (ND),",
     "# lateral midpoint within 5 mi, first production 2019-01 to 2025-10 (12+ months), lateral >= 5,000 ft. No proppant screen:",
     "# every well in the ring is a 2020-2024 completion (ConocoPhillips 650-980 lb/ft, Continental 980-1,195 lb/ft; Potter AFE ~926 lb/ft).",
     "# Excluded: " + ("; ".join(f"{n} ({w})" for a, n, w in excl) or "none") + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
DAYS = {}; last = []
for a in fit:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', "",
      f"FIT_SET = {fit}   # {len(fit)} wells, lateral midpoint within 5 mi of the DSU centroid", "",
      f"# Fit basis (Davis's 3-mile rule, Dec 2026): the Potter 7BX is a 3-mile lateral (15,979 ft permit), so the {n3} 3-mile offsets",
      "# are direct comparisons (within 2,500 ft of 15,000 ft, per-foot only); 2-mile offsets are moved to 15,000 ft on the lateral rule.",
      "MODEL_LATERAL = 15000", "DIRECT_BAND = 2500", "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      f"FIT_SET_10MI = []   # {len(fit)} wells inside 5 mi: no 10-mile comparison curve needed", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
MAP = dict(centroid=C, radius_mi=5, subject={"3302505262": ("POTTER 4595 33-29 7BX", "Middle Bakken", SHL[0], SHL[1], BHL[0], BHL[1])},
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in fit},
           excluded={a: (n, hdr[a]["ENVInterval"].title(), w, *cc(hdr[a])) for a, n, w in excl})
L += ["", "# Coordinates for the Offset Map tab (Enverus headers; Potter BHL from Chord's plat)", "MAP = " + repr(MAP)]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print("centroid", [round(x, 5) for x in C], "heel", [round(x, 5) for x in HEEL], "bhl", [round(x, 5) for x in BHL])
print(len(fit), "fit wells,", n3, "3-mile; LAST_MONTH", min(last)); print("excluded", excl)
for a in fit:
    p = prod[a]; ms = sorted(p); print(f"  {hdr[a]['WellName'][:26]:26s} {ms[0]} {ms[-1]} n={len(ms)}") if ms[-1] < "2026-09" else None
