"""Builds deal_data.py for Groves Fed 5892 31-33 2B / 3B / 4B / 5B / 6BX (Chord Energy as Oasis Petroleum North America,
Middle Bakken, 4-mile laterals, T158N-R92W Secs 33-36 (+ T157N-R92W Secs 1-4 for the 6BX), Mountrail Co ND).
Raw Enverus pulls in raw/ (2026-11-30, Enverus connector): offsets_15mi_raw.json (offset_wells, 15 mi of an approximate
centroid, MB/UB/LB, first prod 2018+, truncated by the connector at 320 rows = 14.3 mi), selection.json / offsets_hdr.json
(screen.py), prod_b1.json / prod_b2.json (production dataset: liquids, gas, ProducingDays; last month 2026-09),
prod_checks.csv (the 2026 wells inside 5 mi, checks only).
Distances here are recomputed from each offset's lateral midpoint to the DSU centroid below (mean of the five Grove lateral
midpoints), so they differ slightly from the connector's DistanceMi (measured to the approximate centroid)."""
import csv, io, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = json.load(open(os.path.join(H, "raw", "offsets_hdr.json")))
prod = {}
for f in ("prod_b1.json", "prod_b2.json"):
    t = json.load(open(os.path.join(H, "raw", f)))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))
for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "prod_checks.csv")) if not l.startswith("#")):
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
        float(r["LiquidsProd_BBL"]), float(r["GasProd_MCF"]), int(r["ProducingDays"]))

# Deal wells: SHL from Enverus (find_wells 2026-11-30); BHL from Chord's plats: 2B 550' FNL & 175' FEL Sec 36, 6BX 0' FSL &
# 175' FEL Sec 36 (T158N-R92W); 3B / 4B / 5B BHLs interpolated evenly between them (their plats are not in the package).
FT_LAT = 364000.0
SHL = {"3306105638": ("GROVE FEDERAL 5892 31-33 2B", 48.4654013, -102.5788439, 21369, 550),
       "3306105639": ("GROVE FEDERAL 5892 31-33 3B", 48.4653984, -102.5787078, 21028, 1732),
       "3306105640": ("GROVE 5892 31-33 4B", 48.4653983, -102.5785717, 20889, 2915),
       "3306105641": ("GROVE 5892 31-33 5B", 48.4653982, -102.5784356, 20965, 4097),
       "3306105642": ("GROVE 5892 31-33 6BX", 48.4653981, -102.5782995, 21229, 5280)}
N_LINE = 48.4654013 + (5280 - 2134) / FT_LAT           # north line of Secs 33-36 (2B SHL is 2,134' FSL Sec 33)
FT_LON = FT_LAT * math.cos(math.radians(48.466))
BHL_LON = -102.5788439 + (4 * 5280 - 677 - 175) / FT_LON  # 2B SHL 677' FWL Sec 33 -> 175' FEL Sec 36
SUBJ = {a: (n, "Middle Bakken", la, lo, N_LINE - fnl / FT_LAT, BHL_LON) for a, (n, la, lo, lat, fnl) in SHL.items()}
mids = [((s[2] + s[4]) / 2, (s[3] + s[5]) / 2) for s in SUBJ.values()]
CENTROID = (round(sum(m[0] for m in mids) / 5, 5), round(sum(m[1] for m in mids) / 5, 5))


def miles(lat1, lon1, lat2, lon2):
    p = math.radians
    a = math.sin(p(lat2 - lat1) / 2) ** 2 + math.cos(p(lat1)) * math.cos(p(lat2)) * math.sin(p(lon2 - lon1) / 2) ** 2
    return 3958.8 * 2 * math.asin(math.sqrt(a))


def dist(r):
    la = (float(r["Latitude"]) + float(r["Latitude_BH"])) / 2; lo = (float(r["Longitude"]) + float(r["Longitude_BH"])) / 2
    return round(miles(la, lo, *CENTROID), 2)


def series(a, log):
    p = prod[a]; last = max(p)
    first = min(m for m in p if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0))
        o.append(v[0]); g.append(v[1]); d.append(v[2])
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    # interior shut-in months (both streams under 35% of the last kept month: offset-frac downtime) are removed with
    # their producing days (same cleaning as AJ 30-31-6-7 / PK 29-32)
    keep = [True] * len(o)
    for i in range(1, len(o) - 1):
        j = i - 1
        while j > 0 and not keep[j]:
            j -= 1
        if o[i] <= 0.35 * max(o[j], 1) and g[i] <= 0.35 * max(g[j], 1):
            keep[i] = False
            log.append(f"{a} {hdr[a]['WellName']} month {i + 1}: shut-in month removed (oil {o[i]:.0f}, gas {g[i]:.0f}, {d[i]} days)")
    o = [round(v) for v, k in zip(o, keep) if k]; g = [round(v) for v, k in zip(g, keep) if k]
    d = [v for v, k in zip(d, keep) if k]
    return first, o, g, d


# Craig 5892 31-28 3B / 4B / 5B / 6B (Chord, 4-mile, same pad as Rystedt 31-28 4B, first production Jul / Aug 2026, 2-3 months):
# in the fit set per Davis (2026-11-30) even with few months. Enverus laterals / BHLs are partial-survey closure distances
# (547-2,306 ft), so lateral = permitted MD - 9,619 ft (Rystedt 4B's vertical + curve on the same pad: MD 31,105 - lateral
# 21,486), Craig 5B keeps its Enverus 20,880 ft; BHLs placed 4 miles west at the Enverus BH latitude (like the Rystedts).
CRAIG = {"3306105612": 31013 - 9619, "3306105613": 30691 - 9619, "3306105614": 20880, "3306105615": 30617 - 9619}
for a, lat in CRAIG.items():
    r = hdr[a]; r["LateralLength_FT"] = str(lat)
    r["Longitude_BH"] = str(float(r["Longitude"]) - (lat + 500) / (FT_LAT * math.cos(math.radians(48.48))))
D = {a: dist(hdr[a]) for a in hdr}
fit10 = sorted(sel["fit10"] + list(CRAIG), key=lambda a: D[a])
FIT = [a for a in fit10 if D[a] <= 5.0]
FIT10 = [a for a in fit10 if D[a] <= 10.0]
CHECK = sorted([a for a in sel["check"] if a not in CRAIG and D[a] <= 5.0 and float(hdr[a]["LateralLength_FT"] or 0) >= 9000], key=lambda a: D[a])
log = []
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-11-30 via the Enverus connector (production dataset).",
     "# Groves Fed 5892 31-33 2B / 3B / 4B / 5B / 6BX (Chord Energy as Oasis Petroleum North America; Middle Bakken; 4-mile laterals",
     "# 20,889-21,369 ft; DSU T158N-R92W Secs 33-36, the 6BX on the line with T157N-R92W Secs 1-4; Mountrail Co ND).",
     f"# DSU centroid = mean of the five lateral midpoints (Enverus SHLs, BHLs from Chord's plats): {CENTROID}.",
     "# Screen (Williston standard): Middle Bakken (ENVInterval), first production 2023-01..2025-09 (12+ months by 2026-09), lateral",
     "# >= 9,000 ft, proppant >= 900 lb/ft, TF-named wells out, old DUCs (spud before 2022) out.",
     f"# 5 mi: {len(FIT)} wells (Chord Craig 5892 31-28 3B-6B; Phoenix Pladson 33-28-21 #1H/#3H and 4-9 #2H/#3H, Chord Rystedt 5892 31-28 2B, Silver Hill NM",
     "# 158-92-18-19 2MBH/10MBH) -> LOW CONFIDENCE; 10-mile comparison set " + f"{len(FIT10)} wells.",
     "# Davis 2026-11-30: Chord's Craig 5892 31-28 3B/4B/5B/6B (4-mile, 2-3 months) added to the fit set; laterals = permitted MD",
     "# - 9,619 ft (Rystedt 4B's vertical + curve; Enverus laterals are partial-survey). Oil b set to 0.8 (OIL_B below).",
     "# Excluded inside 5 mi: " + "; ".join(f"{n} ({w})" for a, n, w in sel["excluded"] if a not in CHECK and a not in CRAIG) + ".",
     "# Checks only (2026 first production, inside 5 mi): " + ", ".join(hdr[a]["WellName"] for a in CHECK) + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[])", "WELLS = {"]
DAYS = {}
for a in FIT10 + CHECK:
    r = hdr[a]; first, o, g, d = series(a, log); DAYS[a] = d
    L.append(f'"{a}": ({r["WellName"]!r}, {round(float(r["LateralLength_FT"]))}, "{first}", {o}, {g}),')
L += ["}", 'LAST_MONTH = "2026-09"', "",
      f"FIT_SET = {FIT!r}   # 5 mi, 12+ months (LOW CONFIDENCE: {len(FIT)} wells)",
      f"FIT_SET_10MI = {FIT10!r}   # 10-mile comparison curve", f"CHECK = {CHECK!r}   # 2026 wells inside 5 mi: shown against the curve only",
      "DIST_MI = {" + ", ".join(f'"{a}": {D[a]}' for a in FIT10 + CHECK) + "}",
      "OPERATOR = {" + ", ".join(f'"{a}": {hdr[a]["ENVOperator"]!r}' for a in FIT10 + CHECK) + "}",
      "PROPPANT = {" + ", ".join(f'"{a}": {round(float(hdr[a]["ProppantIntensity_LBSPerFT"] or 0))}' for a in FIT10 + CHECK) + "}",
      "OIL_B = 0.8   # Davis 2026-11-30: oil b higher; 0.8 = b fitted on the 5-mile set's own 24+ month wells (0.73-0.81 over",
      "              # 18-28 month windows) instead of the 0.34 borrowed from the 10-mile set. qi / De still fitted. Gas b fitted as before",
      "OIL_PEAK_MULT = 0.95   # Davis 2026-11-30: oil peak (month 4) brought slightly down (20.4k -> 19.4k bbl / 10k ft; mean 19.6k)",
      "OIL_DE = 0.78          # ... and the decline moved down a bit (first-year effective decline from the peak 0.82 -> 0.78)",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      "# ProducingDays (Enverus production dataset): partial first months are scaled to a full month by build_tc.py",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}", "",
      "# Cleaning: interior shut-in months removed (offset-frac downtime; Rystedt 2B shut in Jan-Sep 2026 for the Rystedt 4B /",
      "# Craig pad, Pladson 4-9 #2H/#3H and 33-28-21 #1H/#3H for the Pladson #4H/#5H pad, etc.)",
      "CLEANING_LOG = ["] + [f"  {x!r}," for x in log] + ["]"]
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
MAP = dict(centroid=CENTROID, radius_mi=5, subject=SUBJ,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in FIT10},
           excluded={a: (n, "Middle Bakken", w, *cc(hdr[a])) for a, n, w in sel["excluded"] if a in hdr and a not in CRAIG})
L += ["", "# Coordinates for the Offset Map tab (Enverus headers; deal-well BHLs from Chord's plats, 3B-5B interpolated)",
      "MAP = " + repr(MAP)]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
print("centroid", CENTROID, "BHL lon", round(BHL_LON, 5), "| fit5", len(FIT), "fit10", len(FIT10), "check", len(CHECK))
for a in FIT: print("  ", hdr[a]["WellName"], D[a], hdr[a]["LateralLength_FT"], hdr[a]["FirstProdDate"][:7])
print("\n".join(log))
