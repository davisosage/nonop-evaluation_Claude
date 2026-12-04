"""Screens the Enverus Middle Bakken offset headers (raw/offsets_hdr_10mi.csv) for the Hawkeye DSU (Secs 11, 14 & 23
T145N-R96W, Dunn Co ND) and writes raw/selection.json. Deal-well SHLs from Enverus (1B from COP's footages); BHLs from
COP's footages in the proposal ("Additional Well Details"), placed on the Sec 11 west line implied by the 1C SHL."""
import csv, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
FT_LAT = 364000.0; FT_LON = 364000.0 * math.cos(math.radians(47.38))
W11 = -102.8793644 - 1718 / FT_LON            # Sec 11 west line (1C SHL 1,718' FWL)
SHL_LAT = 47.3999716                            # 392' FNL Sec 11
BH_LAT = SHL_LAT - (3 * 5280 - 392 - 185) / FT_LAT   # ~185' FSL Sec 23
SUBJ = {  # api: name, SHL lat, SHL lon, BHL ft from Sec 23 west line
    "HAWKEYE1B": ("HAWKEYE 1B", SHL_LAT + (392 - 435) / FT_LAT, W11 - 5280 / FT_LON + 2393 / FT_LON, 515, 175),
    "3302505220": ("HAWKEYE 1C", 47.3999716, -102.8793644, 1168, 185),
    "3302505221": ("HAWKEYE 2A", 47.3999717, -102.8792351, 1930, 185),
    "3302505222": ("HAWKEYE 2B", 47.3999692, -102.8791058, 5280 - 2596, 185),
    "3302505223": ("HAWKEYE 2C", 47.3999693, -102.8789764, 5280 - 1814, 185),
    "3302505216": ("HAWKEYE 3A", 47.3999695, -102.8788471, 5280 - 1072, 186),
    "3302505188": ("HAWKEYE 3B", 47.3991581, -102.8526852, 5280 - 345, 190),
}
SUBJ_XY = {a: (n, "Middle Bakken", la, lo, SHL_LAT - (3 * 5280 - 392 - fsl) / FT_LAT, W11 + fx / FT_LON)
           for a, (n, la, lo, fx, fsl) in SUBJ.items()}
# lateral midpoint: from the Sec 11 north line (+~200' heel) to the BHL, along each well's line through the DSU
mids = [((SHL_LAT + v[4]) / 2, v[5]) for v in SUBJ_XY.values()]
C = (sum(m[0] for m in mids) / len(mids), sum(m[1] for m in mids) / len(mids))
dist = lambda la, lo: math.hypot((la - C[0]) * FT_LAT, (lo - C[1]) * FT_LON) / 5280
if __name__ == "__main__":
    rows = [r for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "offsets_hdr_10mi.csv")) if not l.startswith("#"))]
    fit, excl, hdr = [], [], {}
    fit10 = []
    for r in rows:
        a = r["API_UWI"].replace("-", "")
        la, lo = (float(r["Latitude"]) + float(r["Latitude_BH"])) / 2, (float(r["Longitude"]) + float(r["Longitude_BH"])) / 2
        d = dist(la, lo); r["DistanceMi"] = round(d, 3); hdr[a] = r
        lat, fp = float(r["LateralLength_FT"] or 0), r["FirstProdDate"][:7]
        ppf = float(r["ProppantIntensity_LBSPerFT"]) if r["ProppantIntensity_LBSPerFT"] else None
        why = None
        if lat < 5000: why = f"lateral {lat:,.0f} ft"
        elif not fp: why = "no first production"
        elif fp > "2025-09": why = f"first production {fp} (<12 months)"
        elif ppf is not None and ppf < 500: why = f"older design ({ppf:.0f} lb/ft)"
        if d <= 5:
            (excl.append((a, r["WellName"], why)) if why else fit.append(a))
        elif d <= 10 and not why:
            fit10.append(a)
    fit.sort(key=lambda a: hdr[a]["DistanceMi"])
    json.dump(dict(centroid=C, subject=SUBJ_XY, fit=fit, fit10=fit10, excluded=excl,
                   hdr={a: hdr[a] for a in fit + fit10 + [e[0] for e in excl]}),
              open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
    print("centroid", [round(x, 5) for x in C])
    for a, (n, *_r) in SUBJ_XY.items(): print(" ", n, [round(x, 5) for x in _r[1:]])
    print(len(fit), "fit wells;", len(fit10), "more in 5-10 mi")
    for a in fit:
        r = hdr[a]; print(f"  {a} {r['WellName'][:28]:28s} {r['ENVOperator'][:14]:14s} {r['DistanceMi']:5.2f} {float(r['LateralLength_FT']):7,.0f} FP {r['FirstProdDate'][:7]} {r['ProppantIntensity_LBSPerFT'][:6]}")
    print("excluded:"); [print("  ", e) for e in excl]
