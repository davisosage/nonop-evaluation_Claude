"""Build deal_data.py for EOG Denali 0223-01H / 0124-02H..05H (Niobrara B / A) and Arches 0421-17H / -18H (Frontier-Turner),
T41N-R74W Sec 35 + T40N-R74W Secs 1-4, 9-16, 21-24 (10,840-acre DSU), Converse Co WY. MEG Fund I LLC participation.
Raw Enverus pulls (2026-12-14 via the Enverus connector): raw/offsets_20mi.csv (offset_wells, 20 mi, all intervals, first prod
2016+; the connector returned the nearest 345 rows = everything inside ~11.7 mi), raw/offsets_frontier_15mi.csv (FRONTIER +
TURNER, 15 mi), raw/prod1-6.json (production dataset: LiquidsProd_BBL / GasProd_MCF / ProducingDays)."""
import csv, json, os, glob
HERE = os.path.dirname(os.path.abspath(__file__))
CENTROID = (43.44630, -105.70846)          # mean of the 7 deal wells' lateral midpoints
LAST_MONTH = "2026-09"


def load(f):
    return {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(open(os.path.join(HERE, "raw", f))) if r.get("DistanceMi")}


hdr = load("offsets_20mi.csv"); hdr.update(load("offsets_frontier_15mi.csv"))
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


ZMAP = {"NIOBRARA B": "Niobrara B", "NIOBRARA A": "Niobrara A", "FRONTIER": "Frontier", "TURNER": "Frontier"}
WELLS, DAYS, FIT = {}, {}, {"Niobrara B": [], "Niobrara A": [], "Frontier": []}
for a, h in hdr.items():
    iv, dist, fp = h["ENVInterval"], float(h["DistanceMi"]), h["FirstProdDate"][:7]
    z = ZMAP.get(iv)
    if z is None or dist > 10:
        continue
    lat = float(h["LateralLength_FT"] or 0); ppf = float(h["ProppantIntensity_LBSPerFT"] or 0)
    coords = tuple(float(h[c]) for c in ("Latitude", "Longitude", "Latitude_BH", "Longitude_BH"))
    why = None
    if not fp or fp > "2025-10":
        why = "under 12 months by Sep-26"
    elif lat < 5000:
        why = f"lateral {lat:,.0f} ft"
    elif z == "Frontier" and fp < "2018-01":
        why = "pre-2018 Turner / Frontier completion"
    elif z == "Frontier" and ppf and ppf < 1000:
        why = f"light completion ({ppf:,.0f} lb/ft)"
    elif z != "Frontier" and ppf and ppf < 1600:
        why = f"legacy completion ({ppf:,.0f} lb/ft)"
    elif z != "Frontier" and not ppf and fp < "2020-01":
        why = "pre-2020, no completion data"
    elif a not in prod:
        why = "no production rows"
    if why:
        excluded[a] = (h["WellName"], iv.title(), why) + coords
        continue
    first, o, g, d = series(a)
    if len(o) < 12:
        excluded[a] = (h["WellName"], iv.title(), f"{len(o)} good months") + coords
        continue
    WELLS[a] = (h["WellName"], round(lat), first, o, g, iv, dist, h["ENVOperator"])
    DAYS[a] = d
    FIT[z].append(a)

SUBJ = {"4900950620": ("DENALI 0223-01H", "Niobrara B", 43.47609, -105.69202, 43.41746, -105.70196),
        "4900950619": ("DENALI 0124-02H", "Niobrara B", 43.47606, -105.69194, 43.41748, -105.69722),
        "4900950618": ("DENALI 0124-03H", "Niobrara B", 43.47602, -105.69186, 43.41748, -105.69248),
        "4900950617": ("DENALI 0124-04H", "Niobrara A", 43.47598, -105.69178, 43.41748, -105.68748),
        "4900950616": ("DENALI 0124-05H", "Niobrara A", 43.47595, -105.6917, 43.41748, -105.68274),
        "4900950423": ("ARCHES 0421-17H", "Frontier", 43.47325, -105.74691, 43.41711, -105.75578),
        "4900950424": ("ARCHES 0421-18H", "Frontier", 43.47325, -105.74682, 43.41716, -105.74776)}
MAP = dict(centroid=CENTROID, radius_mi=10, subject=SUBJ,
           offsets={a: tuple(float(hdr[a][c]) for c in ("Latitude", "Longitude", "Latitude_BH", "Longitude_BH")) +
                    (hdr[a]["ENVOperator"],) for a in WELLS},
           excluded=excluded)
n5 = {z: sum(1 for a in FIT[z] if WELLS[a][6] <= 5) for z in FIT}
ZONES = {
    "Niobrara B": dict(radius="10 mi", note=f"Only {n5['Niobrara B']} screened Niobrara B well inside 5 mi (EOG Katara 1018-1918H); "
                       f"widened to 10 mi: {len(FIT['Niobrara B'])} wells (EOG Loveland, Katara, Geneva, Telluride, Morris, Rollins; "
                       "Sage Butte Spruce / Aspen; WRC; Titan; Continental)", fit=FIT["Niobrara B"]),
    "Niobrara A": dict(radius="10 mi", note=f"{n5['Niobrara A']} screened Niobrara A wells inside 5 mi (WRC WI Moore, Lake Solitude, "
                       f"Antelope Butte; EOG Katara 602); widened to 10 mi: {len(FIT['Niobrara A'])} wells", fit=FIT["Niobrara A"]),
    "Frontier": dict(radius="10 mi", note=f"Only {n5['Frontier']} screened Frontier / Turner well inside 5 mi (WRC Bald Mountain 1FH); "
                     f"widened to 10 mi: {len(FIT['Frontier'])} wells (EOG Turner: Catapult, Marys Draw, Arbalest, Tiburon, Oak, Morris; "
                     "WRC / Continental / Sage Butte Frontier). Enverus ENVInterval FRONTIER and TURNER grouped (EOG permits the "
                     "Arches as FRONTIER-TURNER; its Turner analogs carry the same formation name)", fit=FIT["Frontier"]),
}
with open(os.path.join(HERE, "deal_data.py"), "w") as f:
    f.write("# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-14 via the Enverus connector (make_deal_data.py).\n")
    f.write("# EOG Denali 0223-01H / 0124-02H..05H (Niobrara B x3, A x2) and Arches 0421-17H / 18H (Frontier-Turner); T41N-R74W\n")
    f.write(f"# Sec 35 + T40N-R74W, Converse Co WY. Centroid (lateral midpoints of the 7 wells): {CENTROID}. Screen: lateral >= 5,000 ft,\n")
    f.write(f"# 12+ months by {LAST_MONTH}; Niobrara >= 1,600 lb/ft; Frontier / Turner 2018+ and >= 1,000 lb/ft. Shut-in months removed.\n")
    f.write("# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], enverus_interval, distance_mi, operator)\nWELLS = {\n")
    for a, w in WELLS.items():
        f.write(f"{a!r}: {w!r},\n")
    f.write("}\n\n")
    f.write(f"LAST_MONTH = {LAST_MONTH!r}\nENV_EUR = {{}}   # Enverus EUR fields return blank on this subscription; guardrail off\n\n")
    f.write("MODEL_LATERAL = 20000   # 4-mile deal wells (20,214-21,300 ft permits): curves fitted at 20,000 ft (Davis's 3-mile+ rule)\n")
    f.write("DIRECT_BAND = 2500\n\n")
    f.write("# Conservative curves (Davis, Dec 14 2026): b pinned at 1.0 for oil and gas in every zone (fitted b ran 1.2-2.0, three of six\n"
            "# streams at the 2.0 cap, tails above the offsets' P50 and steeper early declines on EOG's Glacier Nio A wells); qi / De refitted\n")
    f.write("OIL_B = 1.0\nGAS_B = 1.0\n\n")
    f.write(f"ZONES = {ZONES!r}\n\n")
    f.write(f"DAYS = {DAYS!r}\n\nMAP = {MAP!r}\n")
open(os.path.join(HERE, "make_deal_data.log"), "w").write("\n".join(log) + "\n")
print(len(WELLS), "wells", {z: (len(v), n5[z]) for z, v in FIT.items()}, "excluded", len(excluded))
for a, e in excluded.items():
    if "12 months" not in e[2]: print("EXCL", a, e[:3])
