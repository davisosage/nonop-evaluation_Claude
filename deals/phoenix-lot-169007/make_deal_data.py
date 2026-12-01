"""Build deal_data.py for EfficientMarkets Lot 169007 (ABJ Oil Company): AJ 30-31-6-7 2H-5H, PK 29-32 4H-LL, PK 29-32 2HS,
PK 30-31-6-7 1H-LL (Phoenix, Middle Bakken, Divide Co ND). Offsets / raw pulls reused from deals/aj-30-31-6-7 (batch 6 =
Kleist 3-35H, pulled 2026-12-01); distances re-measured by Enverus offset_wells to the 7-well lot centroid on 2026-12-01.
Raw Enverus rows: raw/prod_batch*.txt (api|first|oil|gas|days, chronological); batches 1-3 copied from the PK 29-32 4H-LL
pull (2026-11-23), batches 4-5 pulled 2026-11-29. Last reported month 2026-09 (re-checked 2026-11-29)."""
import glob
import os

HERE = os.path.dirname(os.path.abspath(__file__))
CENTROID = (48.6353, -103.2411)   # mean of the 7 lateral midpoints (2HS: horseshoe turn)

# api10: (name, operator, lateral ft, distance mi lateral midpoint -> AJ DSU centroid (Enverus offset_wells))
META = {
    # 5-mile fit set (12+ months by Sep-26)
    "3310506523": ("STOLTENBERG 2-4HSL", "Continental", 15448, 1.69),
    "3310506524": ("STOLTENBERG 3-4H", "Continental", 15550, 1.74),
    "3310506596": ("GOODNIGHT 22-15 5H", "Phoenix", 10303, 4.73),
    "3310506595": ("GOODNIGHT 22-15 4H", "Phoenix", 10278, 4.81),
    "3310506542": ("GOODNIGHT 22-15 3H", "Phoenix", 10221, 4.89),
    "3310506594": ("GOODNIGHT 22-15 2H", "Phoenix", 10249, 4.97),
    # 5-10 mi
    "3310506593": ("GOODNIGHT 22-15 1H-LL", "Phoenix", 10277, 5.06),
    "3310506546": ("NYSTUEN 20-17-8-5 5H", "Phoenix", 20762, 5.73),
    "3310506545": ("NYSTUEN 20-17-8-5 4H", "Phoenix", 20812, 5.83),
    "3310506505": ("NYSTUEN 20-17-8-5 3H", "Phoenix", 20807, 5.92),
    "3310506544": ("NYSTUEN 20-17-8-5 2H", "Phoenix", 20789, 6.02),
    "3310506543": ("NYSTUEN 20-17-8-5 1H", "Phoenix", 20926, 6.11),
    "3302301558": ("JACOBSON 19-30-31 6H-LL", "Phoenix", 15548, 6.61),
    "3302301551": ("JACOBSON 19-30-31 5H", "Phoenix", 15539, 6.71),
    "3302301552": ("JACOBSON 19-30-31 4H", "Phoenix", 15476, 6.81),
    "3310506585": ("WILLER 28-33 6H-LL", "Phoenix", 10349, 6.81),
    "3310506584": ("WILLER 28-33 5H", "Phoenix", 10155, 6.88),
    "3302301545": ("JACOBSON 19-30-31 3H", "Phoenix", 15384, 6.90),
    "3310506583": ("WILLER 28-33 4H", "Phoenix", 10264, 6.95),
    "3310506040": ("APOLLO 18-7-6 #3H", "Kraken", 15492, 6.96),
    "3302301550": ("JACOBSON 19-30-31 2H", "Phoenix", 15510, 7.00),
    "3310506536": ("WILLER 28-33 3H", "Phoenix", 10399, 7.02),
    "3310506039": ("APOLLO 18-7-6 #2H", "Kraken", 15492, 7.05),
    "3302301563": ("JACOBSON 19-30-31 1H-LLR", "Phoenix", 15278, 7.08),
    "3310506582": ("WILLER 28-33 2H", "Phoenix", 10250, 7.10),
    "3310506038": ("APOLLO 18-7-6 #1H", "Kraken", 15520, 7.14),
    "3310506581": ("WILLER 28-33 1H-LL", "Phoenix", 10231, 7.17),
    "3302301475": ("GOODSON 2-21H", "Continental", 14923, 7.28),
    "3302301544": ("AXEL FERRARI 25-36-1 5H", "Phoenix", 15413, 7.63),
    "3302301543": ("AXEL FERRARI 25-36-1 4H", "Phoenix", 15456, 7.72),
    "3302301540": ("AXEL FERRARI 25-36-1 3H", "Phoenix", 15629, 7.83),
    "3310505925": ("ORBIT 24-13-12 #5H", "Kraken", 15415, 7.85),
    "3302301617": ("SCHILKE 3-19H", "Continental", 15553, 7.90),
    "3302301542": ("AXEL FERRARI 25-36-1 2H", "Phoenix", 15576, 7.94),
    "3310505924": ("ORBIT 24-13-12 #4H", "Kraken", 15533, 7.94),
    "3302301541": ("AXEL FERRARI 25-36-1 1H-LL", "Phoenix", 15507, 8.04),
    "3310505922": ("ORBIT 24-13-12 #2H", "Kraken", 15501, 8.14),
    "3310506037": ("TURBODIESEL 19-30-31 #3H", "Kraken", 15463, 8.16),
    "3310506036": ("TURBODIESEL 19-30-31 #2H", "Kraken", 15399, 8.23),
    "3310505921": ("ORBIT 24-13-12 #1H", "Kraken", 15676, 8.23),
    "3310506035": ("TURBODIESEL 19-30-31 #1H", "Kraken", 15377, 8.30),
    "3302301474": ("DALIN 2-16H", "Continental", 15632, 8.31),
    "3302301529": ("DANIELE 26-35-2 5H", "Phoenix", 15542, 8.51),
    "3302301528": ("DANIELE 26-35-2 4H", "Phoenix", 15513, 8.62),
    "3302301522": ("DANIELE 26-35-2 3H", "Phoenix", 15498, 8.71),
    "3302301527": ("DANIELE 26-35-2 2H", "Phoenix", 15480, 8.81),
    "3302301526": ("DANIELE 26-35-2 1H-LL", "Phoenix", 15530, 8.92),
    "3310506392": ("GN-STUNDAL-LE- 158-97-1819H-1", "Chevron", 10016, 8.93),
    "3310506391": ("GN-STUNDAL- 158-97-1819H-4", "Chevron", 10176, 8.93),
    "3310506390": ("GN-STUNDAL- 158-97-1819H-3", "Chevron", 10204, 8.93),
    "3310506347": ("GN-STUNDAL- 158-97-1819H-2", "Chevron", 10251, 8.94),
    "3310505860": ("SUMNER 1-36-25 #3H", "Kraken", 15662, 9.28),
    "3310505859": ("SUMNER 1-36-25 #2H", "Kraken", 15559, 9.35),
    "3310505858": ("SUMNER 1-36-25 #1H", "Kraken", 15419, 9.42),
    "3302301520": ("NATE 27-34-3 5H", "Phoenix", 15496, 9.59),
    "3302301596": ("KLEIST 3-35H", "Continental", 15499, 9.90),
    # checks only (under 12 months by Sep-26), inside 5 mi: Phoenix's newest wells
    "3302301644": ("WOODS 35-26-23 4H", "Phoenix", 15489, 3.03),
    "3302301643": ("WOODS 35-26-23 3H", "Phoenix", 15507, 3.12),
    "3302301641": ("WILLOW GRAY 2-11-14-23 6H-LL", "Phoenix", 20767, 3.14),
    "3302301624": ("WOODS 35-26-23 2H", "Phoenix", 15517, 3.20),
    "3302301640": ("WILLOW GRAY 2-11-14-23 5H", "Phoenix", 20785, 3.22),
    "3302301642": ("WOODS 35-26-23 1H", "Phoenix", 15304, 3.29),
    "3302301639": ("WILLOW GRAY 2-11-14-23 4H", "Phoenix", 20798, 3.30),
    "3302301638": ("WILLOW GRAY 2-11-14-23 3H", "Phoenix", 20802, 3.38),
    "3302301637": ("WILLOW GRAY 2-11-14-23 2H", "Phoenix", 20781, 3.46),
    "3302301636": ("WILLOW GRAY 2-11-14-23 1H-LL", "Phoenix", 20669, 3.56),
    "3310506617": ("TERRY NELSON 34-27-22 5H-LL", "Phoenix", 15491, 3.70),
    "3310506695": ("TERRY NELSON 34-27-22 4HR", "Phoenix", 15457, 3.79),
    "3310506615": ("TERRY NELSON 34-27-22 3H", "Phoenix", 15446, 3.89),
    "3310506614": ("TERRY NELSON 34-27-22 2H", "Phoenix", 15480, 3.98),
    "3310506613": ("TERRY NELSON 34-27-22 1H", "Phoenix", 15518, 4.08),
}

# Enverus offset_wells DistanceMi to the lot centroid (lateral midpoint), 2026-12-01
NEWDIST = {"3310506523": 1.703, "3310506524": 1.729, "3302301644": 3.314, "3302301643": 3.407, "3302301624": 3.498,
 "3302301641": 3.556, "3302301642": 3.59, "3302301640": 3.641, "3302301639": 3.729, "3302301638": 3.807, "3302301637": 3.89,
 "3302301636": 3.985, "3310506617": 4.019, "3310506695": 4.119, "3310506615": 4.215, "3310506614": 4.311, "3310506613": 4.412,
 "3310506596": 5.15, "3310506595": 5.229, "3310506542": 5.31, "3310506594": 5.392, "3310506593": 5.479, "3310506546": 6.165,
 "3310506545": 6.261, "3310506505": 6.352, "3310506544": 6.453, "3310506543": 6.545, "3302301475": 6.853, "3302301558": 6.973,
 "3302301551": 7.071, "3302301552": 7.17, "3310506585": 7.202, "3302301545": 7.265, "3310506584": 7.277, "3310506583": 7.348,
 "3302301550": 7.369, "3310506040": 7.391, "3310506536": 7.422, "3302301563": 7.443, "3310506039": 7.481, "3310506582": 7.497,
 "3310506581": 7.57, "3310506038": 7.572, "3302301617": 7.633, "3302301474": 7.88, "3302301544": 8.024, "3302301543": 8.113,
 "3302301540": 8.222, "3310505925": 8.29, "3302301542": 8.333, "3310505924": 8.379, "3302301541": 8.435, "3310505922": 8.573,
 "3310506037": 8.583, "3310506036": 8.654, "3310505921": 8.667, "3310506035": 8.728, "3302301529": 8.906, "3302301528": 9.015,
 "3302301522": 9.107, "3310506392": 9.115, "3310506391": 9.122, "3310506390": 9.128, "3310506347": 9.138, "3302301527": 9.212,
 "3302301526": 9.322, "3310505860": 9.698, "3310505859": 9.768, "3310505858": 9.842, "3302301596": 9.902, "3302301520": 9.992}
assert set(NEWDIST) == set(META), set(META) ^ set(NEWDIST)
META = {a: (*m[:3], NEWDIST[a]) for a, m in sorted(META.items(), key=lambda kv: NEWDIST[kv[0]])}
FIT_RADIUS = 5.5   # only the 2 Stoltenberg wells have 12+ months inside 5 mi of the lot centroid; widened to the next 6+ set
CHECK = ["3302301644", "3302301643", "3302301641", "3302301624", "3302301640", "3302301642", "3302301639", "3302301638",
         "3302301637", "3302301636", "3310506617", "3310506695", "3310506615", "3310506614", "3310506613"]
FIT = [a for a in META if a not in CHECK and META[a][3] <= FIT_RADIUS]
FIT_10 = [a for a in META if a not in CHECK]
WILLOW = [a for a in CHECK if "WILLOW" in META[a][0]]


def load():
    rows = {}
    for f in sorted(glob.glob(os.path.join(HERE, "raw", "prod_batch*.txt"))):
        for line in open(f):
            if line.startswith("#") or not line.strip():
                continue
            a, first, o, g, d = line.strip().split("|")
            rows[a] = (first, [float(x) for x in o.split(",")], [float(x) for x in g.split(",")],
                       [int(x) for x in d.split(",")])
    return rows


def series(api, first, o, g, d, log):
    assert len(o) == len(g) == len(d), api
    # interior shut-in months (both streams under 35% of the last kept month: offset-frac downtime) are removed,
    # with their producing days (same cleaning as PK 29-32)
    keep = [True] * len(o)
    for i in range(1, len(o) - 1):
        j = i - 1
        while j > 0 and not keep[j]:
            j -= 1
        if o[i] <= 0.35 * max(o[j], 1) and g[i] <= 0.35 * max(g[j], 1):
            keep[i] = False
            log.append(f"{api} month {i + 1}: shut-in month removed (oil {o[i]:.0f}, gas {g[i]:.0f}, {d[i]} days)")
    o = [v for v, k in zip(o, keep) if k]; g = [v for v, k in zip(g, keep) if k]; d = [v for v, k in zip(d, keep) if k]
    return first, [round(v) for v in o], [round(v) for v in g], d


def main():
    raw = load()
    missing = [a for a in META if a not in raw]
    assert not missing, missing
    log = []
    L = ["# Enverus monthly production (gross 8/8) and ProducingDays via the Enverus connector (pulled 2026-11-23 for the",
         "# PK 29-32 deal and 2026-11-29); last month 2026-09.",
         "# Lot 169007: AJ 30-31-6-7 2H-5H (4-mile), PK 30-31-6-7 1H-LL (4-mile), PK 29-32 4H-LL (2-mile), PK 29-32 2HS (2-mile",
         "# horseshoe, ~4 miles of lateral); Phoenix Energy One, Middle Bakken, Divide Co ND.",
         f"# Centroid {CENTROID} = mean of the 7 lateral midpoints (Enverus permits for 1H-LL / 4H-LL; AJ and 2HS from Phoenix's letters);",
         "# lateral midpoints measured to it.",
         "# Screen: Middle Bakken (ENVInterval), first production 2023+, 12+ months by Sep-26, lateral 10,000 ft+ (2-, 3- and",
         "# 4-mile), modern completions (900+ lb/ft), TF-named wells out.",
         f"# 5.5 mi: {len(FIT)} wells (Stoltenberg 2-4HSL / 3-4H, Continental, 1.7 mi; Goodnight 22-15 1H-LL-5H, Phoenix, 5.15-5.48 mi;",
         "# only the 2 Stoltenberg wells have 12+ months inside 5 mi) -> low confidence;",
         f"# 10-mile comparison set: {len(FIT_10)} wells. Willow Gray (4-mile), Woods and Terry Nelson (Phoenix, 3.0-4.1 mi) have",
         "# 9-11 months: checks only (3.3-4.4 mi).",
         "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[])",
         "WELLS = {"]
    days = {}
    for a, (name, op, lat, dist) in META.items():
        first, o, g, d = series(a, *raw[a], log)
        days[a] = d
        L.append(f'"{a}": ("{name}", {lat}, "{first}",\n [{",".join(map(str, o))}],\n [{",".join(map(str, g))}]),')
    L.append("}")
    L.append('LAST_MONTH = "2026-09"\n')
    L.append(f"FIT_SET = {FIT!r}   # 5.5 mi, 12+ months (low confidence; 2 wells inside 5 mi)")
    L.append(f"CHECK = {CHECK!r}   # Woods / Willow Gray / Terry Nelson: Phoenix, 3.0-4.1 mi, 9-11 months; shown against the curve only")
    L.append(f"WILLOW = {WILLOW!r}   # 4-mile Phoenix wells 3.1-3.6 mi away: check on the 4-mile lateral rule")
    L.append("DIST_MI = {" + ", ".join(f'"{a}": {m[3]}' for a, m in META.items()) + "}")
    L.append("OPERATOR = {" + ", ".join(f'"{a}": "{m[1]}"' for a, m in META.items()) + "}")
    L.append("ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off\n")
    L.append("# ProducingDays (Enverus production dataset): partial first months are scaled to a full month by build_tc.py")
    L.append("DAYS = {")
    L += [f'"{a}": [{",".join(map(str, d))}],' for a, d in days.items()]
    L.append("}\n")
    L.append("# 10-mile comparison set (fewer than 15 fit wells)")
    L.append(f"FIT_SET_10MI = {FIT_10!r}\n")
    L.append("# Cleaning (make_deal_data.py): interior shut-in months (both streams under 35% of the month before; offset-frac")
    L.append("# downtime) removed. Excluded: Bronson 31X-14A (Chord, 2019 DUC), Orbit 24-13-12 #3TFH (TF-named), wells first")
    L.append("# producing 2026 (Gail Arnold, Big Stone, Wildcat Hollow, Charlene")
    L.append("# Ferrari, Apollo 7H/8H, Turbodiesel 9H/10H: under 12 months), pre-2023 wells.")
    L.append("CLEANING_LOG = [")
    L += [f"  {x!r}," for x in log]
    L.append("]\n")
    # Offset Map tab: Enverus SHL / BHL (raw/headers.csv). AJ wells are not in Enverus yet: SHL = the PK pad (SW4SW4
    # 19-160N-97W, Enverus SHL of PK 30-31-6-7 1H-LL / PK 29-32 4H-LL), BHL latitude = PK 30-31-6-7 1H-LL's; BHL longitudes
    # are ASSUMPTIONS placed at the quarter-quarter calls (SW4SW4 .. SE4SE4 Sec 7-159N) east of 1H-LL's BHL.
    hdr = {}
    for line in open(os.path.join(HERE, "raw", "headers.csv")):
        if line.startswith("#") or not line.strip():
            continue
        a, sla, slo, bla, blo, op = line.strip().split(",", 5)
        hdr[a] = (float(sla), float(slo), float(bla), float(blo), op)
    subj = {"AJ-2H": ("AJ 30-31-6-7 2H", "Middle Bakken", 48.66125, -103.24270, 48.60488, -103.2538),
            "AJ-3H": ("AJ 30-31-6-7 3H", "Middle Bakken", 48.66125, -103.24255, 48.60488, -103.2483),
            "AJ-4H": ("AJ 30-31-6-7 4H", "Middle Bakken", 48.66125, -103.24240, 48.60488, -103.2428),
            "AJ-5H": ("AJ 30-31-6-7 5H", "Middle Bakken", 48.66125, -103.24225, 48.60488, -103.2374),
            "PK-1H": ("PK 30-31-6-7 1H-LL", "Middle Bakken", 48.6612462, -103.242941, 48.60488, -103.255334),
            "PK-4H": ("PK 29-32 4H-LL", "Middle Bakken", 48.6612469, -103.2425685, 48.633838, -103.233423),
            # 2HS horseshoe: drawn pad -> turn (S line of Sec 32, ASSUMPTION); its BHL is back in NW4NW4 Sec 29
            "PK-2HS": ("PK 29-32 2HS (horseshoe)", "Middle Bakken", 48.6612475, -103.2423, 48.6345, -103.2237)}
    reasons = {"3310505092": ("BRONSON 31X-14A", "2019 DUC (Chord)"),
               "3310505923": ("ORBIT 24-13-12 #3TFH", "TF-named")}
    young = {"3302301635": "GAIL ARNOLD 33-28-21 5H-LL", "3302301634": "GAIL ARNOLD 33-28-21 4H",
             "3302301633": "GAIL ARNOLD 33-28-21 3H", "3302301632": "GAIL ARNOLD 33-28-21 2H",
             "3302301631": "GAIL ARNOLD 33-28-21 1H", "3310506629": "BIG STONE 32-29-20 5H-LL",
             "3310506628": "BIG STONE 32-29-20 4H", "3310506626": "BIG STONE 2H", "3310506627": "BIG STONE 32-29-20 3H",
             "3310506625": "BIG STONE 32-29-20 1H", "3310506654": "APOLLO 18-7-6 #8H", "3310506653": "APOLLO 18-7-6 #7H",
             "3310506655": "TURBODIESEL 19-30-31 #9H", "3310506656": "TURBODIESEL LE 19-30-31 #10H",
             "3302301619": "WILDCAT HOLLOW S516HF", "3302301622": "WILDCAT HOLLOW S512HF",
             "3310506688": "CHARLENE FERRARI 9-4 1H-LL", "3310506605": "CHARLENE FERRARI 9-4 2H",
             "3310506606": "CHARLENE FERRARI 9-4 3H", "3310506607": "CHARLENE FERRARI 9-4 4H"}
    for a, nm in young.items():
        reasons[a] = (nm, "under 12 months by Sep-26")
    for a in CHECK:
        reasons[a] = (META[a][0], "check only: 9-11 months by Sep-26")
    MAP = dict(centroid=CENTROID, radius_mi=FIT_RADIUS, subject=subj,
               offsets={a: hdr[a] for a in FIT_10},
               excluded={a: (n, "Middle Bakken", w, *hdr[a][:4]) for a, (n, w) in reasons.items()})
    L.append("# Offset Map tab (offset_map.py). AJ SHL = PK pad; AJ BHL longitudes and the 2HS turn are assumptions (no permits in Enverus yet).")
    L.append("MAP = " + repr(MAP))
    open(os.path.join(HERE, "deal_data.py"), "w").write("\n".join(L) + "\n")
    print(len(META), "wells,", len(FIT), "fit 5.5 mi,", len(FIT_10), "fit 10 mi;", len(log), "shut-in months removed")
    print("\n".join(log))


if __name__ == "__main__":
    main()
