"""Builds deal_data.py for the two Cobra State 53-46 WIP models (Petro-Hunt, Loving Co TX; Bunker Hill Oil non-op sale via
TenOaks, Dec 2026). The template holds 10 wells, so the 19 WIPs are split: Bone Spring (9 wells, ../cobra-state-53-46-bs) and
Wolfcamp (10 wells, ../cobra-state-53-46-wc). Raw Enverus pulls in raw/ (2026-12-18): offsets_10mi_raw.txt (offset_wells, all
intervals, truncated by the connector at 5.21 mi so the 5-mile set is complete), offsets_bs1_10mi_raw.txt (1st Bone Spring, 10 mi),
prod_*.txt (production dataset), selection.json (screen.py)."""
import csv, io, json, os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H)
from load_prod import load, series
P = load(); sel = json.load(open(os.path.join(H, "raw", "selection.json"))); hdr = json.load(open(os.path.join(H, "raw", "offsets_sel.json")))
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
def rows(f):
    t = open(os.path.join(H, "raw", f)).read().split("\n", 1)[1]
    return {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")}
RAW = {**rows("offsets_10mi_raw.txt"), **rows("offsets_bs1_10mi_raw.txt")}
# deal wells (find_wells 2026-12-18; seller bench from the TenOaks teaser p.4): name -> (api, zone, shl_lat, shl_lon, bhl_lat, bhl_lon)
SUBJ = {
 "B101HS": ("4230136858", "1st Bone Spring", 31.7680032, -103.5431988, 31.7808224, -103.5469799),
 "B102HC": ("4230136860", "1st Bone Spring", 31.7679972, -103.5428798, 31.7808463, -103.5375817),
 "B102HS": ("4230136862", "1st Bone Spring", 31.7679622, -103.5412718, 31.7808522, -103.5395),
 "B101HC": ("4230137259", "1st Bone Spring", 31.7679962, -103.5429608, 31.7807001, -103.5432961),
 "B201HS": ("4230136859", "2nd Bone Spring", 31.7679582, -103.5413598, 31.7808296, -103.5420229),
 "B202HS": ("4230136863", "2nd Bone Spring", 31.7679632, -103.5411167, 31.7808161, -103.5370563),
 "B200HS": ("4230136864", "2nd Bone Spring", 31.7679962, -103.5431208, 31.7807995, -103.5469701),
 "B301HC": ("4230137258", "3rd Bone Spring", 31.7681242, -103.5434988, 31.7806961, -103.5459212),
 "B301HS": ("4230136861", "3rd Bone Spring", 31.7679612, -103.5411907, 31.780676, -103.5375249),
 "W102HS": ("4230136871", "Wolfcamp XY", 31.7679762, -103.5380946, 31.7808265, -103.5396064),
 "W103HS": ("4230136875", "Wolfcamp XY", 31.7679752, -103.5377736, 31.7808056, -103.5344018),
 "W101HS": ("4230136868", "Wolfcamp XY", 31.7672862, -103.5412407, 31.780706, -103.5446301),
 "W103HA": ("4230136873", "Wolfcamp A", 31.7679752, -103.5379336, 31.7808254, -103.5369092),
 "W101HA": ("4230137253", "Wolfcamp A", 31.7680032, -103.5449729, 31.7807, -103.545),
 "W102HA": ("4230136870", "Wolfcamp A", 31.7672872, -103.5415307, 31.780697, -103.542115),
 "W302HB": ("4230136874", "Wolfcamp B", 31.7679752, -103.5378536, 31.7808381, -103.5356492),
 "W402HB": ("4230136872", "Wolfcamp B", 31.7679762, -103.5380146, 31.7808267, -103.5394938),
 "W301HB": ("4230136869", "Wolfcamp B", 31.7672882, -103.5418208, 31.7807, -103.5433062),
 "W401HB": ("4230136867", "Wolfcamp B", 31.7672892, -103.5421098, 31.780711, -103.5458793),
}
SPLIT = {"cobra-state-53-46-bs": ["1st Bone Spring", "2nd Bone Spring", "3rd Bone Spring"],
         "cobra-state-53-46-wc": ["Wolfcamp A", "Wolfcamp XY", "Wolfcamp B"]}
NOTE = {"1st Bone Spring": "4 screened 1st Bone Spring wells inside 5 mi; widened to 10 mi"}
for folder, zones in SPLIT.items():
    apis = [a for z in zones for a in sel["zones"][z]]
    L = ["# Enverus monthly production (gross 8/8; LiquidsProd as oil) and ProducingDays, pulled 2026-12-18 via the Enverus connector.",
         "# Cobra State 53-46 unit (Petro-Hunt, Loving Co TX, Blk 53 T-2 Secs 46 area; 1-mile laterals). DSU centroid (lateral",
         "# midpoints of the 23 Cobra State wells): 31.77444, -103.53973. Offsets: horizontal, same zone family, lateral midpoint within",
         "# 5 mi (1st Bone Spring 10 mi), first production 2019-01 to 2025-11 (12+ months), lateral >= 4,000 ft, proppant >= 1,400 lb/ft.",
         "# Screen and exclusions: ../cobra-state-53-46/screen.py and raw/selection.json there.",
         "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)", "WELLS = {"]
    DAYS = {}; last = []
    for a in apis:
        r = hdr[a]; first, s = series(P[a]); DAYS[a] = [x[3] for x in s]; last.append(max(P[a]))
        L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {[round(x[0]) for x in s]}, '
                 f'{[round(x[1]) for x in s]}, {r["ENVInterval"]!r}, {float(r["DistanceMi"])}, {r["ENVOperator"]!r}),')
    lm = sorted(last)[len(last) // 2]
    L += ["}", f'LAST_MONTH = "{lm}"', "", "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
          "# Deal wells are 1-mile (4,990-5,360 ft drilled / permitted): fit at the deal lateral, 1-mile offsets direct comparisons,",
          "# 2-mile offsets moved to 5,200 ft on the lateral rule (Davis's fit-at-the-deal-lateral method).",
          "MODEL_LATERAL = 5200", "DIRECT_BAND = 1500", "",
          "# Zones: one type curve per bench, each fitted on its own same-interval offsets (Enverus intervals: 1st BS; 2nd BS + 2nd BS",
          "# Sand; 3rd BS + 3rd BS Sand; Wolfcamp XY = seller's Wolfcamp 'HS'; Wolfcamp A Upper + Lower; Wolfcamp B Upper + Lower).",
          "ZONES = {"]
    for z in zones:
        rad = "10 mi" if z in NOTE else "5 mi"
        L.append(f'  "{z}": dict(radius="{rad}", note="{NOTE.get(z, "")}", fit={sel["zones"][z]}, fit_10mi=[]),')
    L += ["}", "", "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
          "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
    subj = {v[0]: (k if k.startswith("COBRA") else f"COBRA STATE 53-46 {k}", v[1], *v[2:]) for k, v in SUBJ.items() if v[1] in zones}
    MAP = dict(centroid=(31.77444, -103.53973), radius_mi=5, subject=subj,
               offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in apis},
               excluded={a: (n, RAW[a]["ENVInterval"].title(), w, *cc(RAW[a])) for a, n, w in sel["excluded"]
                         if RAW.get(a) and RAW[a]["ENVInterval"] and any(RAW[a]["ENVInterval"].title().startswith(t) for t in
                         (["1St", "2Nd", "3Rd"] if folder.endswith("bs") else ["Wolfcamp"])) and RAW[a]["Latitude_BH"]})
    L += ["", "# Coordinates for the Offset Map tab (Enverus headers): deal wells, fit wells, screened-out wells", "MAP = " + repr(MAP)]
    open(os.path.join(H, "..", folder, "deal_data.py"), "w").write("\n".join(L) + "\n")
    print(folder, {z: len(sel["zones"][z]) for z in zones}, "LAST_MONTH", lm)
