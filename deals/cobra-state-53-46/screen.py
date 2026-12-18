"""Cobra State 53-46 offset screen (lateral midpoints within 5 mi of the DSU centroid 31.77444, -103.53973; Enverus
offset_wells pulled 2026-12-18; 1st Bone Spring widened to 10 mi: 4 screened wells inside 5 mi).
Screen: same zone family, first production 2019-01 to 2025-11 (12+ months), lateral >= 4,000 ft (deal wells are 1-mile),
proppant >= 1,400 lb/ft (modern completions; deal wells ~2,100 lb/ft)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
def rows(f):
    t = open(os.path.join(H, "raw", f)).read().split("\n", 1)[1]
    return [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
R = rows("offsets_10mi_raw.txt"); R1 = rows("offsets_bs1_10mi_raw.txt")
ZONE = {"1ST BONE SPRING": "1st Bone Spring", "2ND BONE SPRING": "2nd Bone Spring", "2ND BONE SPRING SAND": "2nd Bone Spring",
        "3RD BONE SPRING": "3rd Bone Spring", "3RD BONE SPRING SAND": "3rd Bone Spring", "WOLFCAMP XY": "Wolfcamp XY",
        "WOLFCAMP A UPPER": "Wolfcamp A", "WOLFCAMP A LOWER": "Wolfcamp A", "WOLFCAMP B UPPER": "Wolfcamp B", "WOLFCAMP B LOWER": "Wolfcamp B"}
RAD = {z: 5.0 for z in set(ZONE.values())}; RAD["1st Bone Spring"] = 10.0
sel = {z: [] for z in ["Wolfcamp A", "Wolfcamp XY", "2nd Bone Spring", "Wolfcamp B", "3rd Bone Spring", "1st Bone Spring"]}
exc = []; hdr = {}; seen = set()
for r in R + R1:
    a = r["API_UWI"].replace("-", ""); d = float(r["DistanceMi"])
    z = ZONE.get(r["ENVInterval"])
    if not z or a in seen or d > RAD[z] or "COBRA STATE 53-46" in r["WellName"]: continue
    seen.add(a)
    lat = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    why = None
    if fp < "2019-01": why = f"first prod {fp} (pre-2019)"
    elif fp > "2025-11": why = f"first prod {fp} (<12 months)"
    elif lat < 4000: why = f"lateral {lat:.0f} ft"
    elif pp < 1400: why = f"proppant {pp:.0f} lb/ft" if pp else "no completion data"
    if why: exc.append((a, r["WellName"], why)); continue
    sel[z].append(a); hdr[a] = r
json.dump(dict(zones=sel, excluded=exc), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump(hdr, open(os.path.join(H, "raw", "offsets_sel.json"), "w"))
for z, v in sel.items(): print(z, len(v), sorted({hdr[a]["ENVOperator"] for a in v}))
print("excluded", len(exc))
months = lambda a: (2026 - int(hdr[a]["FirstProdDate"][:4])) * 12 + 11 - int(hdr[a]["FirstProdDate"][5:7])
allw = sorted(hdr, key=months); B = []; cur = []; n = 0
for a in allw:
    if n + months(a) > 1700 or len(cur) >= 25: B.append(cur); cur = []; n = 0
    cur.append(a); n += months(a)
B.append(cur); json.dump(B, open(os.path.join(H, "raw", "batches.json"), "w"))
print(len(allw), "wells,", len(B), "batches", [len(b) for b in B])
