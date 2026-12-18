"""Builds deal_data.py for EOG's Bear Den 29-3130H / 33-3130H / 34-3130H (Middle Bakken x2, Three Forks x1; DSU Sec 30 E/2 &
Sec 31 E/2 T150N-R94W, McKenzie Co ND; Lime Rock Resources IV-A's 4.799602% WI offered). Raw Enverus pulls in raw/ (2026-12-18
via the Enverus connector): subject_wells.txt (find_wells: permits 33-053-10761/62/63), offsets_5mi.txt (offset_wells, 5 mi of
the lateral-midpoint centroid, ND McKenzie/Dunn/Mountrail, first prod 2017+), parents_1p5mi.txt (parent check: 1.5 mi, first
prod 2000+, no interval filter), prod_b1..b7.csv (production dataset for every MB / TF 2019+ candidate: liquids, gas, water,
ProducingDays) and prod_parents.csv."""
import csv, glob, io, json, os
H = os.path.dirname(os.path.abspath(__file__)); R = os.path.join(H, "raw")
def rd(f):
    return list(csv.DictReader(io.StringIO(open(f).read().split("\n", 1)[1])))
hdr = {}
for f in ("subject_wells.txt", "offsets_5mi.txt", "parents_1p5mi.txt", "offsets_10mi_tf.txt"):
    for r in rd(os.path.join(R, f)):
        hdr.setdefault(r["API_UWI"].replace("-", ""), r)
prod = {}
for f in sorted(glob.glob(os.path.join(R, "prod_*.csv"))):
    for r in rd(f):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))
SUBJ = ["3305310761", "3305310762", "3305310763"]
f6 = float
mid = lambda r: ((f6(r["Latitude"]) + f6(r["Latitude_BH"])) / 2, (f6(r["Longitude"]) + f6(r["Longitude_BH"])) / 2)
cen = tuple(round(sum(mid(hdr[a])[i] for a in SUBJ) / 3, 5) for i in (0, 1))

def series(a):
    p = prod[a]; last = max(p)
    first = min(m for m in p if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0))
        o.append(round(v[0])); g.append(round(v[1])); d.append(v[2]); mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d

# Davis, Dec 18 2026: Bear Den 60-2019H out of the fit set (operational issues: 8 of its first 13 months under 20 producing
# days, shut-ins; not representative)
DROP = {"3305310456": "Bear Den 60-2019H: operational issues (8 of 13 months under 20 producing days); excluded by Davis 12/18/26"}
# Davis, Dec 18 2026: disregard the very low performers. Rule: a well whose oil months 2-13 per 10,000 ft (linear per foot,
# producing-days adjusted) is under 60% of its set's median (2021+ wells; the 5-mile and 10-mile sets each against their own) is out.
import calendar, statistics
LOW_CUT = 0.60
def m2_13(a, lat):
    p = prod[a]; ms = sorted(m for m in p if p[m][0] > 0); y, mo = int(ms[0][:4]), int(ms[0][5:]); tot = 0.0
    for i in range(1, 13):
        k = f"{y + (mo - 1 + i) // 12:04d}-{(mo - 1 + i) % 12 + 1:02d}"; o, g, d = p.get(k, (0, 0, 0))
        tot += o * (calendar.monthrange(int(k[:4]), int(k[5:]))[1] / d if d >= 10 else 1)
    return tot * 10000 / lat
ZMAP = {"MIDDLE BAKKEN": "Middle Bakken", "1ST THREE FORKS": "Three Forks"}
fit = {"Middle Bakken": [], "Three Forks": []}; excluded = []; young = []
for r in rd(os.path.join(R, "offsets_5mi.txt")):
    a = r["API_UWI"].replace("-", ""); n = r["WellName"]; iv = r["ENVInterval"]; fp = r["FirstProdDate"][:7]
    lat = float(r["LateralLength_FT"] or 0)
    if iv not in ZMAP:
        why = f"other bench ({iv.title()})" if iv else "no interval"
        if iv == "2ND THREE FORKS":
            why = "2nd Three Forks (one 2019+ well, FB James 8T2; not the target bench)"
    elif fp < "2021-01":
        why = "first production before 2021 (Davis 12/18/26: 2021+ completions only)"
    elif lat < 5000:
        why = f"lateral under 5,000 ft ({lat:,.0f} ft)"
    elif fp > "2025-10":
        why = "under 12 months of production (2026 completions; in the Bear Den / EOG check)"; young.append(a)
    elif a not in prod:
        why = "no production"
    elif a in DROP:
        why = DROP[a]
    else:
        fit[ZMAP[iv]].append(a); continue
    excluded.append((a, n, why))
# Three Forks: under 15 wells inside 5 mi with the 2021 cutoff, so the 10-mile set (1st Three Forks, same screen) is the comparison curve
fit10 = []
for r in rd(os.path.join(R, "offsets_10mi_tf.txt")):
    a = r["API_UWI"].replace("-", ""); fp = r["FirstProdDate"][:7]
    if "2021-01" <= fp <= "2025-10" and float(r["LateralLength_FT"] or 0) >= 5000 and a in prod and a not in DROP:
        fit10.append(a)
def cut(apis, label):
    v = {a: m2_13(a, float(hdr[a]["LateralLength_FT"])) for a in apis}; med = statistics.median(v.values()); keep = []
    for a in apis:
        if v[a] < LOW_CUT * med:
            excluded.append((a, hdr[a]["WellName"], f"low performer: months 2-13 oil {v[a]/1e3:.0f} MBO per 10,000 ft = {v[a]/med:.0%} of the {label} median ({med/1e3:.0f} MBO; Davis 12/18/26, cut at 60%)"))
            LOWS.append((a, hdr[a]["WellName"], label, v[a] / med))
        else:
            keep.append(a)
    return keep
LOWS = []
for z in fit:
    fit[z] = cut(fit[z], f"5-mile {z}")
fit10 = cut(fit10, "10-mile Three Forks")
WELLS, DAYS, last = {}, {}, []
for z, apis in fit.items():
    for a in apis + ([x for x in young if hdr[x]["ENVInterval"] in ZMAP and ZMAP[hdr[x]["ENVInterval"]] == z] if False else []):
        pass
allw = list(dict.fromkeys(sum(fit.values(), []) + fit10 + young + list(DROP)))
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-18 via the Enverus connector (make_deal_data.py).",
     "# Bear Den 29-3130H (Middle Bakken), 33-3130H (Three Forks), 34-3130H (Middle Bakken): EOG Resources, DSU Sec 30 E/2 & Sec 31 E/2",
     f"# T150N-R94W, McKenzie Co ND (permits 33-053-10761 / 10762 / 10763). DSU centroid (lateral midpoints of the 3 wells): {cen[0]}, {cen[1]}.",
     "# Offsets: horizontal Middle Bakken / 1st Three Forks, lateral midpoint within 5 mi, first production 2021-01 to 2025-10 (12+ months",
     "# by Oct 2026), lateral >= 5,000 ft. The 2025 EOG Bear Den 60-2019H / 61-2008H / 62-2016H (first prod Oct 2025, ~1,650-1,710 lb/ft,",
     "# 1.1-2.4 mi north): 61 and 62 are in the Middle Bakken fit set, 60 is out (operational issues, Davis 12/18/26); the 2026 EOG Mandaree 0706 wells (7 months) are in the EOG check only.",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
for a in allw:
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d
    if a not in young and a not in DROP: last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {ZMAP[r["ENVInterval"]]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
L += ["}", f'LAST_MONTH = "{min(last)}"', ""]
L.append("ZONES = {")
L.append(f'    "Middle Bakken": dict(radius="5 mi", note="", fit={fit["Middle Bakken"]}, fit_10mi=[]),')
L.append(f'    "Three Forks": dict(radius="5 mi", note="1st Three Forks offsets (the 33-3130H permit reads 2nd Three Forks in Enverus but '
         f'Three Forks First Bench as its formation; EOG letter: Three Forks); {len(fit["Three Forks"])} wells inside 5 mi with the 2021 cutoff (low confidence), 10-mile comparison set {len(fit10)} wells", fit={fit["Three Forks"]}, fit_10mi={fit10}),')
L.append("}")
L.append(f"FIT_SET = ZONES['Middle Bakken']['fit']   # {len(fit['Middle Bakken'])} MB wells; TF {len(fit['Three Forks'])} wells")
L.append(f"FIT_SET_10MI = []   # Middle Bakken has {len(fit['Middle Bakken'])} wells inside 5 mi; the Three Forks 10-mile set is in ZONES")
L.append("YOUNG_EOG = " + repr(young) + "   # 2026 EOG Mandaree 0706 wells, under 12 months: EOG-design check only")
L.append("ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off")
L.append("DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}")
cc = lambda r: (f6(r["Latitude"]), f6(r["Longitude"]), f6(r["Latitude_BH"]), f6(r["Longitude_BH"]))
ex = {a: (n, hdr[a]["ENVInterval"].title(), w, *cc(hdr[a])) for a, n, w in excluded if hdr[a]["Latitude_BH"]}
MAP = dict(centroid=cen, radius_mi=5,
           subject={a: (hdr[a]["WellName"], ZMAP.get(hdr[a]["ENVInterval"], "Three Forks"), *cc(hdr[a])) for a in SUBJ},
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in sum(fit.values(), [])}, excluded=ex)
L.append("MAP = " + repr(MAP))
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")
json.dump(dict(fit=fit, excluded=excluded, young=young, centroid=cen), open(os.path.join(R, "selection.json"), "w"), indent=1)
print("low performers out:", [(n, l, round(x, 2)) for a, n, l, x in LOWS])
print("centroid", cen, {z: len(v) for z, v in fit.items()}, "young", len(young), "excluded", len(excluded), "LAST", min(last))
