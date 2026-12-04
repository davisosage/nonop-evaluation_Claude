"""Deal-specific workbook edits for the Hawkeye 1B / 1C / 2A / 2B / 2C / 3A / 3B wells (Burlington Resources Oil & Gas, a
ConocoPhillips subsidiary; Middle Bakken, 1,920-acre DSU Secs 11, 14 & 23 T145N-R96W, Dunn Co ND, NDIC Order 33456; KellyHawk
pad). Interest: 0.039066% WI / 0.032343% NRI (Davis; the WI matches COP's election ballot to Lime Rock Resources III-A).
Run on a copy of the template before strip.py and write_model.py:
    python3 fill_model.py <template copy.xlsx>          (NO_HAIRCUT=1 for the no-haircut case)
Recalculate afterwards."""
import datetime as dt
import importlib.util
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
_s = importlib.util.spec_from_file_location("dd", os.path.join(HERE, "deal_data.py"))
dd = importlib.util.module_from_spec(_s); _s.loader.exec_module(dd)

D = dt.datetime
NAME, OP, ZONE = "Hawkeye 1B / 1C / 2A / 2B / 2C / 3A / 3B", "ConocoPhillips (Burlington Resources)", "Middle Bakken"
TITLE = f"{NAME} ({OP}; {ZONE}, Dunn Co ND)"
WI = 0.00039066                               # Davis 0.039066% (percent form) = COP election ballot
NRI = 0.00032343                              # Davis 0.032343%
LNRI = NRI / WI                               # 82.79% lease NRI
LAT15 = 15000                                 # 3-mile wells (Secs 11-14-23) modeled at 15,000 ft (Davis's 3-mile rule)
FAC = 1007729.95                              # facilities column, identical on all seven AFEs (shared KellyHawk facilities)
COMP = {"1B": 4742200.00, "3B": 4617500.00}   # completions column; 4,742,200 on the other five
WELLS = [  # name, API, AFE no., drilling, COP est. spud, SHL / BHL (COP footages), first-sales month index
    ("HAWKEYE 1B", "", "BKK.02382", 3912032.97, "2/17/2027", "SHL 435' FNL 2,393' FWL Sec 10 (separate pad); BHL 175' FSL 515' FWL Sec 23"),
    ("HAWKEYE 1C", "33-025-05220", "BKK.02399", 3866558.21, "12/24/2026", "SHL 392' FNL 1,718' FWL Sec 11; BHL 185' FSL 1,168' FWL Sec 23"),
    ("HAWKEYE 2A", "33-025-05221", "BKK.02398", 3866558.21, "12/22/2026", "SHL 392' FNL 1,750' FWL Sec 11; BHL 185' FSL 1,930' FWL Sec 23"),
    ("HAWKEYE 2B", "33-025-05222", "BKK.02397", 3866558.21, "12/25/2026", "SHL 393' FNL 1,782' FWL Sec 11; BHL 185' FSL 2,596' FEL Sec 23"),
    ("HAWKEYE 2C", "33-025-05223", "BKK.02396", 3866558.21, "12/20/2026", "SHL 393' FNL 1,814' FWL Sec 11; BHL 185' FSL 1,814' FEL Sec 23"),
    ("HAWKEYE 3A", "33-025-05216", "BKK.02395", 3866558.21, "12/26/2026", "SHL 393' FNL 1,846' FWL Sec 11; BHL 186' FSL 1,072' FEL Sec 23"),
    ("HAWKEYE 3B", "33-025-05188", "BKK.02364", 3892266.90, "11/2/2026", "SHL 689' FNL 2,205' FEL Sec 12 (separate pad); BHL 190' FSL 345' FEL Sec 23"),
]
# Timing (ASSUMPTION; COP gives spud dates only): month 0 = Dec-26. 3B (Enverus: spud Nov 7 2026, DUC) drilling Dec-26,
# frac Mar-27, sales Apr-27; KellyHawk pad 1C-3A (spud Dec 20-26) drilling Jan-27, frac May-27, sales Jun-27; 1B (spud Feb 17
# 2027, own pad) drilling Feb-27, frac Jun-27, sales Jul-27.
TIMES = {"3B": (D(2026, 12, 1), D(2027, 3, 1), D(2027, 4, 1)), "1B": (D(2027, 2, 1), D(2027, 6, 1), D(2027, 7, 1))}
PAD = (D(2027, 1, 1), D(2027, 5, 1), D(2027, 6, 1))
STATUS = {"3B": "DUC (Enverus spud 11/7/26)", "1B": "Not yet permitted in Enverus"}

# Parent-child haircuts (DSU parent check, Enverus 2026-12-04: offset_wells 2 mi from the DSU centroid, first production from
# 2000, no interval filter). Middle Bakken parents, all ConocoPhillips 2008-09 light completions (~9,300 ft, 160-310 lb/ft):
# HAWKEYE 41-11H (33-025-00783, Nov 2008, 9,294 ft, 307 lb/ft) north-south inside the DSU through Secs 11 & 14 at ~1,330' FEL,
# between the 2C (~480 ft) and 3A (~260 ft); 247 MBO / 176 MMcf cum, ~600 bbl/month in 2026.
# CATALINA 11-23H (33-025-00879, May 2009, 9,324 ft, 161 lb/ft) east-west across Sec 23 (and Sec 24) ~1,300-2,200' south of
# the Sec 14/23 line: every Hawkeye lateral crosses it; 193 MBO cum, ~480 bbl/month (why Sec 24 owners share in these wells).
# FOX TAIL 31-10H (33-025-00781, Nov 2008, 9,340 ft) Secs 10 & 15 ~1,330' west of the DSU (~1,850 ft from the 1B BHL; the 1B
# heel starts in Sec 10 west of it); 213 MBO, ~430 bbl/month. FIREBIRD 11-12H (33-025-00762, Feb 2009, 9,257 ft) Secs 12 & 13
# ~1,200' east of the DSU (~1,500 ft from the 3B); 248 MBO, ~850 bbl/month.
# No other horizontal producer inside the DSU; the 2018 Drake / Veddy / Northrop wells (Sec 16) and Exxon's 2014 Franchuk wells
# are 1.7-2 mi away.
HC0 = os.environ.get("NO_HAIRCUT") == "1"
HAIRCUT = {"1B": 0.075, "1C": 0.05, "2A": 0.05, "2B": 0.10, "2C": 0.15, "3A": 0.15, "3B": 0.10}
WHY = {"1B": "Catalina 11-23H crosses in Sec 23 (5%) + Fox Tail 31-10H ~0.3 mi west near the heel (2.5%)",
       "1C": "Catalina 11-23H crosses in Sec 23",
       "2A": "Catalina 11-23H crosses in Sec 23",
       "2B": "Catalina 11-23H crosses in Sec 23 (5%) + Hawkeye 41-11H ~1,270 ft east over Secs 11 & 14 (5%)",
       "2C": "Catalina 11-23H crosses in Sec 23 (5%) + Hawkeye 41-11H ~480 ft east over Secs 11 & 14 (10%)",
       "3A": "Catalina 11-23H crosses in Sec 23 (5%) + Hawkeye 41-11H ~260 ft west over Secs 11 & 14 (10%)",
       "3B": "Catalina 11-23H crosses in Sec 23 (5%) + Hawkeye 41-11H ~1,000 ft west over Secs 11 & 14 and Firebird 11-12H ~0.3 mi east (5%)"}
GROSS = {n.split()[-1]: dr + COMP.get(n.split()[-1], 4742200.00) + FAC for n, _a, _f, dr, _s, _l in WELLS}
NETCAPEX = sum(GROSS.values()) * WI
FIT_N = len(dd.FIT_SET)
DECK = "NYMEX settlement strip, Dec 3, 2026 (CME Group, read 2026-12-04), held flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): month 0 Dec-26 (closing / election); 3B (DUC, spud Nov 7) drilling Dec-26, completion Mar-27, "
          "sales Apr-27; KellyHawk pad 1C-3A (COP spud Dec 20-26) drilling Jan-27, completion May-27, sales Jun-27; 1B (spud "
          "Feb 17 2027, own pad) drilling Feb-27, completion Jun-27, sales Jul-27.")
SRC = "ConocoPhillips (Burlington Resources) Hawkeye well proposal and AFEs dated Oct 6, 2026 (received Oct 14, 2026)"

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, afe_no, drill, spud, loc) in enumerate(WELLS):
    r = 7 + k
    sfx = nm.split()[-1]
    comp = COMP.get(sfx, 4742200.00)
    n_, o_, p_ = TIMES.get(sfx, PAD)
    note = (f"DSU Secs 11, 14 & 23 T145N-R96W (1,920 ac, NDIC 33456; Sec 24 owners share via the Sec 23-24 unit); {ZONE} "
            f"(COP prognosis: Middle Bakken dolomite, ~11,123' TVD); ~75 stages plug & perf. Modeled at 15,000 ft (3-mile; "
            f"{loc}). AFE {afe_no} ${GROSS[sfx]:,.2f}: drilling ${drill:,.2f}, completion ${comp:,.2f}, facilities "
            f"${FAC:,.2f} (shared facilities, reallocated if more wells connect). WI {WI:.6%}, NRI {NRI:.6%} (Davis; lease NRI "
            f"{LNRI:.4%}). COP est. spud {spud}. Child haircut {HAIRCUT[sfx]:.1%}: {WHY[sfx]}. {TIMING}")
    vals = dict(C=nm, D=api or None, E=LAT15, F=WI, G=LNRI, I=drill, J=comp, K=FAC,
                N=n_, O=o_, P=p_, S=STATUS.get(sfx, "Permitted (Enverus)"), T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
    W[f"Q{r}"] = 0.0 if HC0 else HAIRCUT[sfx]
W["F19"] = NETCAPEX
W["G19"] = (f"0.039066% WI x ${sum(GROSS.values()):,.0f} gross for the seven AFEs (1C / 2A / 2B / 2C / 3A $9,616,488 each, "
            "1B $9,661,963, 3B $9,517,497)")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller or ConocoPhillips. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (0.039066% WI / 0.032343% NRI)"
I["D10"] = ("Paid at closing (Dec-26) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max "
            "premium)")
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q from the DSU parent check (Enverus, Dec 4 2026, "
            "no date cutoff): 1B 7.5%, 1C / 2A 5%, 2B 10%, 2C / 3A 15%, 3B 10%. Parents (all COP 2008-09, ~9,300 ft, 160-310 "
            "lb/ft): Hawkeye 41-11H inside the DSU (Secs 11 & 14, between the 2C and 3A, 247 MBO); Catalina 11-23H east-west "
            "across Sec 23 under every well (193 MBO); Fox Tail 31-10H ~0.25 mi west; Firebird 11-12H ~0.25 mi east")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells, 2020-2025 completions), fitted at 15,000 ft "
            "(3-mile offsets direct, 2-mile offsets moved on the lateral rule). Enverus EUR fields are blank "
            "on this subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Take a {WI:.6%} WI ({NRI:.6%} NRI, {LNRI:.2%} lease NRI) in ConocoPhillips' seven 3-mile {ZONE} wells "
           f"(Hawkeye 1B-3B, Secs 11-14-23 T145N-R96W) and pay its share of the AFEs, ${sum(GROSS.values()):,.0f} gross for the "
           f"seven, ${NETCAPEX:,.0f} net. No price asked, so Summary C7 is the premium (% of net capex) that gives a 20% IRR at "
           f"the strip = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with the seller and ConocoPhillips"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR at the strip = the max premium",
    "- Interest: 0.039066% WI (COP ballot to Lime Rock Resources III-A) / 0.032343% NRI (82.79% lease NRI). The election was due 30 "
    "days after Oct 14, 2026 receipt (~Nov 13): confirm it was made to participate, or the interest is non-consent (risk penalty)",
    f"- AFEs BKK.02364 / 02382 / 02395-02399 (Oct 6 2026): ${sum(GROSS.values()):,.0f} gross for 7 (~$9.5-9.7MM each incl. "
    "$1,007,730 shared facilities per well); overruns not modeled (Inputs C59)",
    "- Timing (ASSUMPTION): 3B sales Apr-27, KellyHawk pad 1C-3A Jun-27, 1B Jul-27; COP gives spud dates only",
    "- Laterals: all wells at 15,000 ft (3-mile, Secs 11-14-23); 7 Middle Bakken wells in one 1-mile-wide DSU (~750 ft apart)",
    "- Parent-child: Hawkeye 41-11H inside the DSU (2C / 3A 15%), Catalina 11-23H across Sec 23 (5% on all), Fox Tail / Firebird "
    "just outside; 1B 7.5%, 1C / 2A 5%, 2B / 3B 10% (Wells Q)",
    "- Price, cost and tax defaults are the Williston (ND) preset, not checked against COP's JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
n3 = sum(1 for a in dd.FIT_SET if abs(dd.WELLS[a][1] - 15000) <= 2500)
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral midpoint "
           f"is inside 5 mi of the Hawkeye DSU centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), first "
           f"production 2019-01..2025-09 (12+ months by Sep 2026), lateral >= 5,000 ft, >= 500 lb/ft (COP's own 3-mile wells "
           f"run 650-850 lb/ft): {FIT_N} wells ({', '.join(ops)}). Fitted at 15,000 ft: the {n3} 3-mile offsets are direct "
           f"comparisons scaled per foot, the {FIT_N - n3} 2-mile offsets are moved to 15,000 ft on the lateral rule; the curve "
           "is then moved to this 10,000 ft basis. Production cut at Sep-26 (Oct-26 gas incomplete). Partial first months "
           "scaled on ProducingDays. Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.2f}")
