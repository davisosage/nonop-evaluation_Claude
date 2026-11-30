"""Tetris DSU offset screen (Prairie Operating, T8N R65W / R66W, Weld Co CO). Centroid = mean of the 42 planned laterals'
midpoints from the Lat40 development drawing on the PLSS grid (Mega Man 28 x 2-mi N-S across Secs 13/24 R66W + 18/19 R65W;
Pac-Man 7 north 2-mi in Secs 17/8, 7 south 3-mi in Secs 20/29/32): 40.6533, -104.7075.
Enverus offset_wells pulled 2026-11-30 (10 mi, first prod 2018+; connector truncated at 338 of 398 rows = 9.1 mi)."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1]
R = [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
ZONE = {"NIOBRARA A": "Niobrara", "NIOBRARA B": "Niobrara", "NIOBRARA C": "Niobrara", "CODELL": "Codell"}
LAST_OK = "2025-10"            # 12+ months by the last reported month (set after the production pull)
# Davis 2026-11-30: include Prairie's Simpson 36 pad (first production Dec-25, 10 months by 2026-09) despite the 12-month rule;
# Simpson 36-1H (2019, 4,046 ft) stays out.
INCLUDE_YOUNG = {"0512348071", "0512348069", "0512348074", "0512348066", "0512348073", "0512348067"}
sel = {z: [] for z in ("Niobrara", "Codell")}; ten = {z: [] for z in sel}; exc = []; hdr = {}
for r in R:
    a = r["API_UWI"].replace("-", ""); d = float(r["DistanceMi"])
    if r["ENVInterval"] not in ZONE: continue
    lat = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
    why = None
    if lat < 5000: why = f"lateral {lat:.0f} ft"
    elif fp < "2020-01": why = f"first prod {fp} (pre-2020 design)"
    elif not pp: why = "no completion data"
    elif pp < 1100: why = f"proppant {pp:.0f} lb/ft (legacy design)"
    elif fp > LAST_OK and a not in INCLUDE_YOUNG: why = f"first prod {fp} (<12 months)"
    z = ZONE[r["ENVInterval"]]
    if why:
        if d <= 5: exc.append((a, r["WellName"], z, why))
        continue
    (sel if d <= 5 else ten)[z].append(a); hdr[a] = r
for z in sel: ten[z] = sel[z] + ten[z]
json.dump(dict(zones=sel, ten=ten, excluded=exc), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump(hdr, open(os.path.join(H, "raw", "offsets_hdr.json"), "w"))
for z in sel: print(z, "5mi", len(sel[z]), "10mi", len(ten[z]))
print("excluded inside 5 mi", len(exc)); [print(" ", e) for e in exc]
need = sorted(set(ten["Codell"]) | set(sel["Niobrara"]))
mo = lambda a: (2026 - int(hdr[a]["FirstProdDate"][:4])) * 12 + 11 - int(hdr[a]["FirstProdDate"][5:7])
B, cur, n = [], [], 0
for a in sorted(need, key=mo):
    if cur and (n + mo(a) > 1700 or len(cur) >= 25): B.append(cur); cur, n = [], 0
    cur.append(a); n += mo(a)
B.append(cur); json.dump(B, open(os.path.join(H, "raw", "batches.json"), "w"))
print(len(need), "wells to pull,", len(B), "batches", [len(b) for b in B])
