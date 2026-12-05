"""Screens the Enverus offset headers (raw/offsets_hdr_10mi.csv) for the SOGC Martens 4-5-6 DSU and writes raw/selection.json.
DSU centroid = mean of the four Martens lateral midpoints. Laterals run due east (azimuth 90) from the 7" casing point
~484' west of the SHL (200' FWL Sec 6) to the BHL (160' FEL Sec 4); SHL / BHL lat-long (NAD83) from the WHS&A plats
(Jul 31, 2026), casing point from the NDIC permits."""
import csv, json, math, os
H = os.path.dirname(os.path.abspath(__file__))
FT_LAT, FT_LON = 364000.0, 364000.0 * math.cos(math.radians(48.19))
SUBJ = {  # api: name, SHL lat, SHL lon, BHL lat, BHL lon, casing point ft west of SHL
    "3306105717": ("MARTENS 4-5-6-3H", 48.1888652, -102.5664445, 48.1937792, -102.5053016, 484),
    "3306105718": ("MARTENS 4-5-6-5H", 48.1887748, -102.5664441, 48.1911335, -102.5052971, 484),
    "3306105716": ("MARTENS 4-5-6-7H", 48.1886843, -102.5664436, 48.1884958, -102.5052926, 485),
    "3306105719": ("MARTENS 4-5-6-9H", 48.1885938, -102.5664432, 48.1858526, -102.5052880, 485),
}
SUBJ_XY = {a: (n, "Middle Bakken", bla, lo - cw / FT_LON, bla, blo) for a, (n, la, lo, bla, blo, cw) in SUBJ.items()}   # heel (7" casing point) to BHL, so the map shows the laterals
mids = [(bla, ((lo - cw / FT_LON) + blo) / 2) for (n, la, lo, bla, blo, cw) in SUBJ.values()]   # true lateral midpoints (E-W lateral at the BHL latitude)
C = (sum(m[0] for m in mids) / 4, sum(m[1] for m in mids) / 4)
dist = lambda la, lo: math.hypot((la - C[0]) * FT_LAT, (lo - C[1]) * FT_LON) / 5280

if __name__ == "__main__":
    rows = [r for r in csv.DictReader(l for l in open(os.path.join(H, "raw", "offsets_hdr_10mi.csv")) if not l.startswith("#"))]
    fit, excl, hdr, fit10 = [], [], {}, []
    for r in rows:
        if r["ENVInterval"] != "MIDDLE BAKKEN": continue
        a = r["API_UWI"].replace("-", "")
        if r["Latitude_BH"]:
            la, lo = (float(r["Latitude"]) + float(r["Latitude_BH"])) / 2, (float(r["Longitude"]) + float(r["Longitude_BH"])) / 2
            d = dist(la, lo)
        else:
            d = float(r["DistanceMi"])
        r["DistanceMi"] = round(d, 3); hdr[a] = r
        lat, fp = float(r["LateralLength_FT"] or 0), r["FirstProdDate"][:7]
        ppf = float(r["ProppantIntensity_LBSPerFT"]) if r["ProppantIntensity_LBSPerFT"] else None
        why = None
        if lat < 5000: why = f"lateral {lat:,.0f} ft"
        elif not fp or fp > "2025-10": why = f"first production {fp or 'none'} (<12 months)"
        elif ppf is not None and ppf < 900: why = f"older / lighter design ({ppf:.0f} lb/ft)"
        if d <= 5:
            (excl.append((a, r["WellName"], why)) if why else fit.append(a))
        elif not why:
            fit10.append(a)
    fit.sort(key=lambda a: hdr[a]["DistanceMi"]); fit10.sort(key=lambda a: hdr[a]["DistanceMi"])
    keep = fit + fit10 + [e[0] for e in excl]
    json.dump(dict(centroid=C, subject=SUBJ_XY, fit=fit, fit10=fit10, excluded=excl, hdr={a: hdr[a] for a in keep}),
              open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
    print("centroid", [round(x, 5) for x in C])
    print(len(fit), "fit wells (5 mi);", len(fit10), "more 5-10 mi;", len(excl), "excluded inside 5 mi")
    for a in fit:
        r = hdr[a]; print(f"  {a} {r['WellName'][:30]:30s} {r['ENVOperator'][:14]:14s} {r['DistanceMi']:5.2f} mi {float(r['LateralLength_FT']):7,.0f} ft FP {r['FirstProdDate'][:7]} {r['ProppantIntensity_LBSPerFT'][:6]} lb/ft")
    print(",".join(fit))
