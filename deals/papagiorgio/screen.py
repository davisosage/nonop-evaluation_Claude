"""Papagiorgio offset screen: Wolfcamp A, lateral midpoint within 5 mi of the subject centroid (32.26652, -101.44711),
Enverus offset_wells pulled 2026-11-29. Offsets must be older than the subject wells (first production by 2025-09, 14+ months),
lateral >= 5,000 ft, proppant >= 1,400 lb/ft."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1]
R = [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
SUBJ = ["4222742718", "4222742729", "4222742742", "4222742743"]
off, exc, hdr = [], [], {}
for r in R:
    a = r["API_UWI"].replace("-", ""); d = float(r["DistanceMi"])
    if a in SUBJ: hdr[a] = r; continue
    if d > 5: continue
    lat = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    cd = (r["CompletionDate"] or "")[:7]
    why = None
    if lat < 5000: why = f"lateral {lat:.0f} ft"
    elif pp < 1400: why = f"proppant {pp:.0f} lb/ft" if pp else "no completion data"
    elif fp > "2025-09": why = f"first prod {fp} (younger than needed)"
    elif cd and cd > fp[:7] and (int(cd[:4]) - int(fp[:4])) * 12 + int(cd[5:]) - int(fp[5:]) > 6: why = f"completion {cd} after first prod {fp} (record mismatch)"
    if why: exc.append((a, r["WellName"], why)); continue
    off.append(a); hdr[a] = r
json.dump(dict(subject=SUBJ, offsets=off, excluded=exc), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump(list(hdr.values()), open(os.path.join(H, "raw", "offsets_5mi.json"), "w"))
print(len(off), "offsets; excluded", len(exc)); [print(" ", e) for e in exc]
m = lambda a: (2026 - int(hdr[a]["FirstProdDate"][:4])) * 12 + 10 - int(hdr[a]["FirstProdDate"][5:7])
w = sorted(SUBJ + off, key=m); B = []; c = []; n = 0
for a in w:
    if c and (n + m(a) > 1750 or len(c) >= 25): B.append(c); c = []; n = 0
    c.append(a); n += m(a)
B.append(c); json.dump(B, open(os.path.join(H, "raw", "batches.json"), "w"))
for i, b in enumerate(B): print(i, len(b), ",".join(b))
