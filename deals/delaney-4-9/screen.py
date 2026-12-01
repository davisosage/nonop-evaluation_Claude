"""Delaney 4-9 offset screen (True Oil, Richland Co MT; Middle Bakken). 5 mi of the lateral-midpoint centroid
47.94003, -104.23809 (Enverus offset_wells, 10-mile pull 2026-12-01). Modern completions only: first production
2017-01 or later (the 2012-15 wells here were completed at 150-550 lb/ft), lateral >= 5,000 ft, 12+ months."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1]
R = [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
SUBJ = {"2508323620", "2508323621", "2508323622"}
sel = []; exc = []; hdr = {}
for r in R:
    a = r["API_UWI"].replace("-", ""); d = float(r["DistanceMi"])
    if d > 5 or a in SUBJ: continue
    lat = float(r["LateralLength_FT"] or 0); fp = r["FirstProdDate"][:7]
    why = None
    if r["ENVInterval"] != "MIDDLE BAKKEN": why = r["ENVInterval"].title()
    elif fp < "2017-01": why = f"old completion ({fp[:4]}, {float(r['ProppantIntensity_LBSPerFT'] or 0):.0f} lb/ft)"
    elif lat < 5000: why = f"lateral {lat:.0f} ft"
    elif fp > "2025-09": why = f"first prod {fp} (<12 months)"
    if why: exc.append((a, r["WellName"], why)); continue
    sel.append(a); hdr[a] = r
json.dump(dict(fit=sel, excluded=exc), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump(hdr, open(os.path.join(H, "raw", "offsets_5mi.json"), "w"))
print(len(sel), "fit wells; excluded", len(exc))
for e in exc: print(" ", e)
months = lambda a: (2026 - int(hdr[a]["FirstProdDate"][:4])) * 12 + 10 - int(hdr[a]["FirstProdDate"][5:7])
allw = sorted(hdr, key=months); B = []; cur = []; n = 0
for a in allw:
    if n + months(a) > 1700: B.append(cur); cur = []; n = 0
    cur.append(a); n += months(a)
B.append(cur); json.dump(B, open(os.path.join(H, "raw", "batches.json"), "w"))
print(len(B), "batches"); [print(",".join(b)) for b in B]
