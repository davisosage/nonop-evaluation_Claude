"""Valiant 2-13 offset screen (5 mi of lateral-midpoint centroid 31.40682, -101.58911; Enverus offset_wells pulled 2026-11-29)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1]
R = [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
SUBJ = {"4238342271", "4238342270", "4238342272", "4238342273", "4238342274", "4238342275", "4238342276"}
ZONE = {"WOLFCAMP A": "Wolfcamp A", "WOLFCAMP B UPPER": "Wolfcamp B Upper", "WOLFCAMP B LOWER": "Wolfcamp B Lower"}
sel = {z: [] for z in ZONE.values()}; exc = []; hdr = {}
for r in R:
    a = r["API_UWI"].replace("-", ""); d = float(r["DistanceMi"])
    if d > 5 or a in SUBJ or r["ENVInterval"] not in ZONE: continue
    lat = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    why = None
    if lat < 5000: why = f"lateral {lat:.0f} ft"
    elif pp < 1400: why = f"proppant {pp:.0f} lb/ft" if pp else "no completion data"
    elif fp > "2025-10": why = f"first prod {fp} (<12 months)"
    if why: exc.append((a, r["WellName"], why)); continue
    sel[ZONE[r["ENVInterval"]]].append(a); hdr[a] = r
json.dump(dict(zones=sel, excluded=exc), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump(hdr, open(os.path.join(H, "raw", "offsets_5mi.json"), "w"))
for z, v in sel.items(): print(z, len(v))
print("excluded", len(exc)); [print(" ", e) for e in exc]
# batches for production pulls: ~1,800 rows each
months = lambda a: (2026 - int(hdr[a]["FirstProdDate"][:4])) * 12 + 10 - int(hdr[a]["FirstProdDate"][5:7])
allw = sorted(hdr, key=months); B = []; cur = []; n = 0
for a in allw:
    if n + months(a) > 1800: B.append(cur); cur = []; n = 0
    cur.append(a); n += months(a)
B.append(cur); json.dump(B, open(os.path.join(H, "raw", "batches.json"), "w"))
print(len(allw), "wells,", len(B), "batches", [len(b) for b in B])
