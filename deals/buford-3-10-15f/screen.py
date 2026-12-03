"""Screens the Enverus offset headers (raw/offsets_hdr.csv) for the Buford 3-10-15F DSU and writes raw/selection.json.
DSU centroid = mean of the four Buford lateral midpoints (Enverus SHL; BHL from Devon's well proposal letters, Sec 15
T152N-R104W, ~150' FSL; longitudes from the Sec 16 east line implied by Kraken's Foster 4-9-16 BHLs)."""
import csv, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
FT_LAT, FT_LON = 364000.0, 364000.0 * math.cos(math.radians(48.0))
SEC16_E = -103.9926232 + 550 / FT_LON                  # Foster 4H BHL ~550' FEL of Sec 16 (assumed) -> Sec 15 west line
BH_LAT = 47.9790                                        # Sec 15 south line + ~150' (Foster BHLs end on the same line)
SUBJ = {  # api: name, lateral (Enverus permit), SHL lat, SHL lon, BHL ft from Sec 15 west line
    "3310506882": ("BUFORD 3-10-15F 2H", 17135, 48.0236278, -103.9762672, 557),
    "3310506834": ("BUFORD 3-10-15F 3H", 16806, 48.0236249, -103.9761445, 1943),
    "3310506883": ("BUFORD 3-10-15F 4H", 16594, 48.0236247, -103.9760218, 5280 - 1943),
    "3310506884": ("BUFORD 3-10-15F 5H", 16658, 48.0236218, -103.9758991, 5280 - 544),
}
SUBJ_XY = {a: (n, "Middle Bakken", la, lo, BH_LAT, SEC16_E + fx / FT_LON) for a, (n, L, la, lo, fx) in SUBJ.items()}
mids = [((v[2] + v[4]) / 2, (v[3] + v[5]) / 2) for v in SUBJ_XY.values()]
C = (sum(m[0] for m in mids) / 4, sum(m[1] for m in mids) / 4)
dist = lambda la, lo: math.hypot((la - C[0]) * FT_LAT, (lo - C[1]) * FT_LON) / 5280

rows = [r for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "offsets_hdr.csv")) if not l.startswith("#"))]
fit, excl, hdr = [], [], {}
for r in rows:
    a = r["API_UWI"].replace("-", "")
    la, lo = (float(r["Latitude"]) + float(r["Latitude_BH"])) / 2, (float(r["Longitude"]) + float(r["Longitude_BH"])) / 2
    d = dist(la, lo); r["DistanceMi"] = round(d, 3); hdr[a] = r
    if d > 5: continue
    lat, fp = float(r["LateralLength_FT"]), r["FirstProdDate"][:7]
    why = None
    if lat < 5000: why = f"lateral {lat:,.0f} ft"
    elif fp > "2025-09": why = f"first production {fp} (<12 months)"
    elif r["ProppantIntensity_LBSPerFT"] and float(r["ProppantIntensity_LBSPerFT"]) < 900: why = f"older design ({float(r['ProppantIntensity_LBSPerFT']):.0f} lb/ft)"
    (excl.append((a, r["WellName"], why)) if why else fit.append(a))
fit.sort(key=lambda a: hdr[a]["DistanceMi"])
json.dump(dict(centroid=C, subject=SUBJ_XY, fit=fit, excluded=excl, hdr={a: hdr[a] for a in fit + [e[0] for e in excl]}),
          open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
print("centroid", [round(x, 5) for x in C])
for a, (n, *_rest) in SUBJ_XY.items(): print(" ", n, [round(x, 5) for x in _rest[1:]])
print(len(fit), "fit wells")
for a in fit: r = hdr[a]; print(f"  {a} {r['WellName']:34s} {r['ENVOperator']:18s} {r['DistanceMi']:5.2f} mi {float(r['LateralLength_FT']):7,.0f} ft FP {r['FirstProdDate'][:7]} {r['ProppantIntensity_LBSPerFT'][:6]} lb/ft")
print("excluded:"); [print("  ", e) for e in excl]
