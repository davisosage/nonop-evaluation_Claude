"""Build deal_data.py for Cosgriff Brothers 4174-28-33 1NH / 2NH / 3NH (WRC Energy; Niobrara C / B / C, Converse Co WY).
Raw Enverus pulls (2026-12-05 via the Enverus connector): raw/offsets_20mi.csv (offset_wells, 20 mi, NIOBRARA A/B/C,
first prod 2017+), raw/prod1-4.json (production dataset, LiquidsProd_BBL / GasProd_MCF / ProducingDays)."""
import csv, json, os, glob
HERE = os.path.dirname(os.path.abspath(__file__))
CENTROID = (43.48748, -105.753865)
LAST_MONTH = "2026-09"

hdr = {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(open(os.path.join(HERE, "raw", "offsets_20mi.csv")))}
prod = {}
for f in sorted(glob.glob(os.path.join(HERE, "raw", "prod*.json"))):
    t = json.load(open(f))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(t.splitlines()):
        a = r["API_UWI_Unformatted"]
        prod.setdefault(a, {})[r["ProducingMonth"][:7]] = (float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0),
                                                           int(float(r["ProducingDays"] or 0)))
log, excluded = [], {}


def series(a):
    m = sorted(prod[a])
    # start at the first month with production (Enverus FirstProdDate); leading zero months dropped
    while m and prod[a][m[0]][0] + prod[a][m[0]][1] <= 0:
        m.pop(0)
    m = [k for k in m if k <= LAST_MONTH]
    o = [prod[a][k][0] for k in m]; g = [prod[a][k][1] for k in m]; d = [prod[a][k][2] for k in m]
    keep = [True] * len(o)
    for i in range(1, len(o) - 1):        # interior shut-in months (both streams < 35% of the last kept month) removed
        j = i - 1
        while j > 0 and not keep[j]:
            j -= 1
        if o[i] <= 0.35 * max(o[j], 1) and g[i] <= 0.35 * max(g[j], 1):
            keep[i] = False
            log.append(f"{a} {m[i]}: shut-in month removed (oil {o[i]:.0f}, gas {g[i]:.0f}, {d[i]} days)")
    k = [i for i in range(len(o)) if keep[i]]
    return m[0], [round(o[i]) for i in k], [round(g[i]) for i in k], [d[i] for i in k]


WELLS, DAYS, ZB5, ZB10, ZC = {}, {}, [], [], []
for a, h in hdr.items():
    iv, dist, fp = h["ENVInterval"], float(h["DistanceMi"]), h["FirstProdDate"][:7]
    if not ((iv == "NIOBRARA B" and dist <= 10) or (iv == "NIOBRARA C" and dist <= 20)):
        continue
    lat = float(h["LateralLength_FT"] or 0); ppf = float(h["ProppantIntensity_LBSPerFT"] or 0)
    coords = tuple(float(h[c]) for c in ("Latitude", "Longitude", "Latitude_BH", "Longitude_BH"))
    why = None
    if not fp or fp > "2025-09":
        why = "under 12 months by Sep-26"
    elif lat < 5000:
        why = f"lateral {lat:,.0f} ft"
    elif ppf and ppf < 1600:
        why = f"legacy completion ({ppf:,.0f} lb/ft)"
    elif not ppf and fp < "2020-01":
        why = "pre-2020, no completion data"
    elif a not in prod:
        why = "no production rows"
    if why:
        excluded[a] = (h["WellName"], iv.title(), why) + coords
        continue
    first, o, g, d = series(a)
    WELLS[a] = (h["WellName"], round(lat), first, o, g, iv, dist, h["ENVOperator"])
    DAYS[a] = d
    if iv == "NIOBRARA B":
        ZB10.append(a)
        if dist <= 5:
            ZB5.append(a)
    else:
        ZC.append(a)

SUBJ = {"4900950777": ("COSGRIFF BROTHERS 4174-28-33-1NH", "Niobrara C", 43.50075, -105.75159, 43.47421, -105.74928),
        "4900950776": ("COSGRIFF BROTHERS 4174-28-33-2NH", "Niobrara B", 43.50077, -105.75169, 43.47419, -105.7561),
        "4900950775": ("COSGRIFF BROTHERS 4174-28-33-3NH", "Niobrara C", 43.5008, -105.7518, 43.47416, -105.76273)}
MAP = dict(centroid=CENTROID, radius_mi=5, subject=SUBJ,
           offsets={a: tuple(float(hdr[a][c]) for c in ("Latitude", "Longitude", "Latitude_BH", "Longitude_BH")) +
                    (hdr[a]["ENVOperator"],) for a in WELLS},
           excluded=excluded)
ZONES = {
    "Niobrara B": dict(radius="5 mi", note=f"{len(ZB5)} Niobrara B wells with 12+ months inside 5 mi (EOG Loveland, Rollins; WRC Cayenne W)",
                       fit=ZB5, fit_10mi=ZB10),
    "Niobrara C": dict(radius="20 mi", note="No Niobrara C well with 12+ months inside 15 mi (EOG Coyote 32H/33H at 6.6 mi first "
                       "produced Jul-26); widened to 20 mi: EOG, Anschutz and Peak wells 15-20 mi NE / E",
                       fit=ZC, fit_10mi=[]),
}
with open(os.path.join(HERE, "deal_data.py"), "w") as f:
    f.write("# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-05 via the Enverus connector (make_deal_data.py).\n")
    f.write("# Cosgriff Brothers 4174-28-33 1NH/2NH/3NH (WRC Energy; T41N-R74W Secs 28-33, Converse Co WY). DSU centroid (lateral\n")
    f.write(f"# midpoints of the 3 wells): {CENTROID[0]}, {CENTROID[1]}. Screen: lateral >= 5,000 ft, 12+ months by {LAST_MONTH},\n")
    f.write("# proppant >= 1,600 lb/ft. Interior shut-in months removed (log in make_deal_data.log).\n")
    f.write("# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], enverus_interval, distance_mi, operator)\nWELLS = {\n")
    for a, w in WELLS.items():
        f.write(f"{a!r}: {w!r},\n")
    f.write("}\n\n")
    f.write(f"LAST_MONTH = {LAST_MONTH!r}\nENV_EUR = {{}}   # Enverus EUR fields return blank on this subscription; guardrail off\n\n")
    f.write(f"ZONES = {ZONES!r}\n\n")
    f.write(f"DAYS = {DAYS!r}\n\nMAP = {MAP!r}\n")
open(os.path.join(HERE, "make_deal_data.log"), "w").write("\n".join(log) + "\n")
print(len(WELLS), "wells; B5", len(ZB5), "B10", len(ZB10), "C", len(ZC), "excluded", len(excluded))
for a in ZB5 + ZC:
    w = WELLS[a]; print(a, w[0], w[7][:12], w[2], len(w[3]), w[1], w[6])
for a, e in excluded.items():
    if "12 months" not in e[2]: print("EXCL", a, e[:3])
