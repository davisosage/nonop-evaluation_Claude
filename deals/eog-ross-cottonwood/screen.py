"""Screen the Enverus 10-mile offset pull (raw/offsets10_hdr.csv) for the EOG Ross / Cottonwood deal.
Zones: Middle Bakken (Ross 56, Cottonwood 14 & 16) and Three Forks (Ross 114, Cottonwood 101; EOG's letter / AFE headers).
Screen: horizontal, lateral >= 5,000 ft, proppant >= 900 lb/ft where reported (modern design), first production <= 2025-11."""
import csv, json, os
H = os.path.dirname(os.path.abspath(__file__))
rows = [r for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "offsets10_hdr.csv")) if not l.startswith("#"))]
ZONE = {"MIDDLE BAKKEN": "Middle Bakken", "1ST THREE FORKS": "Three Forks"}
hdr, keep, excl = {}, {}, []
for r in rows:
    a = r["API_UWI"].replace("-", ""); hdr[a] = r; z = ZONE[r["ENVInterval"]]
    lat = float(r["LateralLength_FT"] or 0); pp = r["ProppantIntensity_LBSPerFT"]; fp = r["FirstProdDate"][:7]
    why = None
    if lat < 5000: why = f"lateral {lat:.0f} ft"
    elif pp and float(pp) < 900: why = f"older design, {float(pp):.0f} lb/ft"
    elif fp > "2025-11": why = f"first production {fp} (under 12 months)"
    if why: excl.append((a, r["WellName"], z, why, float(r["DistanceMi"])))
    else: keep.setdefault(z, []).append((a, float(r["DistanceMi"])))
for z, v in keep.items():
    print(z, "5mi:", sum(d <= 5 for a, d in v), "10mi:", len(v))
json.dump(dict(hdr=hdr, keep=keep, excluded=excl), open(os.path.join(H, "raw", "screen.json"), "w"))
print(len(excl), "excluded;", sum(1 for e in excl if e[4] <= 5), "inside 5 mi")
for e in excl:
    if e[4] <= 5: print("  ", e)
