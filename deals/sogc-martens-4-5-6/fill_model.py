"""Deal-specific workbook edits for the Martens 4-5-6 3H / 5H / 7H / 9H wells (SOGC LLC, Middle Bakken, Secs 4, 5 & 6
T154N-R92W, Mountrail Co ND; Lime Rock Resources III-CV's WI offered for bids). Run on a copy of the template before
strip.py and write_model.py:
    python3 fill_model.py <template copy.xlsx>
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
NAME, OP, ZONE = "Martens 4-5-6 3H / 5H / 7H / 9H", "SOGC LLC (Sinclair)", "Middle Bakken"
TITLE = f"{NAME} (Lime Rock Resources III-CV WI; {OP}; {ZONE}, Mountrail Co ND)"
WI = 0.00130956                               # 0.130956% (SOGC ballots and Davis), as a decimal
NRI = 0.00104764                              # 0.104764% (Davis)
LNRI = NRI / WI                               # = 80.0% lease NRI
LAT15 = 15000                                 # 3-mile wells modeled at 15,000 ft (fit basis); permit laterals 15,396 ft
COMP = 4904900.00                             # completion AFE, identical on all four (60 stages, 1,500 lb/ft, 28 bbl/ft)
FAC = 1174883.90                              # facilities AFE on EACH well's package (bulk + test facility for the 4 wells)
WELLS = [  # name, API, permit lateral (casing point to TD MD), drilling AFE no., drilling AFE $, BHL, drilling month
    ("MARTENS 4-5-6-3H", "33-061-05717", 26359 - 10963, "2123243", 4103937.73, "1132' FNL 160' FEL Sec 4", D(2027, 3, 1)),
    ("MARTENS 4-5-6-5H", "33-061-05718", 26184 - 10788, "2123246", 4094484.23, "2097' FNL 160' FEL Sec 4", D(2027, 3, 1)),
    ("MARTENS 4-5-6-7H", "33-061-05716", 26140 - 10744, "2123249", 4092107.35, "2225' FSL 160' FEL Sec 4", D(2027, 4, 1)),
    ("MARTENS 4-5-6-9H", "33-061-05719", 26223 - 10827, "2123252", 4096591.01, "1260' FSL 160' FEL Sec 4", D(2027, 5, 1)),
]
# Parent-child haircuts (ASSUMPTION, Osage Manka; parent check Dec 4 2026, Enverus, no first-production cutoff). Inside the DSU:
# eight producing 1-mile N-S SOGC Middle Bakken wells (2010-2017, 4,279-5,116 ft, 397-938 lb/ft; Martens 1-5H, 2-5H, 5-5XH,
# 5-6XH, 2-6H, 4-6H, 2-4H, Anderson 1-6H; ~2.0 MMBO cum, ~400-1,000 bbl/month each now) plus the P&A'd Martens 1-4H (201 MBO)
# and three 1st Three Forks wells; every Martens lateral crosses all of them at right angles. On the DSU's south line:
# Chord's Ogden 41-9HU (Middle Bakken, 3-mile E-W, 2019, 678 lb/ft, 416 MBO cum, ~2,700 bbl/month) ~1,300 ft south of the
# 9H along its whole lateral.
HAIRCUT = {"3H": 0.10, "5H": 0.10, "7H": 0.10, "9H": 0.125}   # Davis, Dec 15 2026: half the Dec 4 set (20 / 20 / 20 / 25%)
NETCAPEX = sum(w[4] + COMP + FAC for w in WELLS) * WI
FIT_N = len(dd.FIT_SET)
DECK = "NYMEX settlement strip, Dec 14, 2026 (CME Group, read 2026-12-15), held flat at the 2030 average after 2030"
TIMING = ("Timing (SOGC letters / AFEs): spud Feb 21, 2027, drilling AFEs start Mar 14 / Mar 30 / Apr 15 / May 2, 2027 "
          "(drilling capex and the premium in those months), completion and facilities Jun-27 (frac Jun 15), first sales "
          "Sep-27 (flowback Aug 15, 2027; first full month).")
SRC = "SOGC LLC well proposals and AFEs dated Oct 6, 2026 (AFEs Sep 15, 2026; facilities Apr 7, 2026), received by Lime Rock Oct 12, 2026"

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, afe_no, drill, bhl, dm) in enumerate(WELLS):
    r = 7 + k
    sfx = nm.split("-")[-1]
    note = (f"DSU Secs 4, 5 & 6 T154N-R92W (1,909.04 ac); {ZONE} (NDIC permit; Enverus tags the 3H and 7H 1st Three Forks, "
            f"but the permits, AFEs and TVDs say Middle Bakken); modeled at 15,000 ft; permit lateral {lat:,} ft (3-mile; BHL {bhl}). "
            f"AFEs: drilling {afe_no} ${drill:,.2f}, completion ${COMP:,.0f}, facilities ${FAC:,.2f} (each well carries the "
            f"same facilities AFE for the 4-well bulk + test facility; modeled as billed per well, ASSUMPTION). WI {WI:.6%}, "
            f"NRI {NRI:.6%} (lease NRI {LNRI:.1%}). Child haircut {HAIRCUT[sfx]*100:g}%: crosses eight producing 1-mile N-S MB parents "
            f"(2010-2017, ~2.0 MMBO cum)" + ("; plus Chord's Ogden 41-9HU (3-mile MB, 2019, 416 MBO) ~1,300 ft south along the whole lateral" if sfx == "9H" else "")
            + f". {TIMING}")
    vals = dict(C=nm, D=api, E=LAT15, F=WI, G=LNRI, I=round(drill, 2), J=COMP, K=FAC,
                N=dm, O=D(2027, 6, 1), P=D(2027, 9, 1), Q=HAIRCUT[sfx], S="Permitted (spud Feb 2027)", T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NETCAPEX
W["G19"] = (f"Net AFE at Lime Rock's {WI:.6%} WI: ${NETCAPEX:,.0f} for the four wells (gross ${NETCAPEX / WI:,.0f}: "
            "drilling $4.09-4.10MM + completion $4.90MM + facilities $1.17MM per well)")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Lime Rock or SOGC. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Lime Rock Resources III-CV, LP)"
I["D10"] = ("Paid with each well's drilling capex (Mar-May 2027) on top of the net capex; bid opportunity, no price asked, so C7 "
            "is solved to a 20% IRR (= the max premium)")
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
LOE_FIXED, LOE_WATER = float(os.environ.get("LOE_FIXED", 9000)), float(os.environ.get("LOE_WATER", 2.00))
I["E52"] = LOE_FIXED                            # Davis, Dec 15 2026: bring LOE down from the Williston default ($12,000)
I["E56"] = LOE_WATER                            # and water from $2.60/bbl
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q (ASSUMPTION, Dec 4 2026): 3H / 5H / 7H 10%, 9H 12.5% (Davis, Dec 15 2026: half the Dec 4 set). "
            "Parents: eight producing 1-mile N-S SOGC MB wells inside the DSU (2010-2017, ~2.0 MMBO cum, plus the P&A'd 1-4H and "
            "three TF wells) crossed by every Martens lateral; Chord's Ogden 41-9HU (3-mile MB, 2019, 416 MBO) on the south line "
            "~1,300 ft from the 9H. The 0% and all-wells 15% cases are on Summary")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells, 2019-2024 first production, >= 900 lb/ft), fitted at 15,000 ft "
            "(one 3-mile offset direct, 27 2-mile offsets moved on the lateral rule). Enverus EUR fields are blank on this "
            "subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (evaluation month; closing assumed ahead of the Mar-27 drilling capex)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Lime Rock Resources III-CV's {WI:.6%} WI ({LNRI:.0%} lease NRI, {NRI:.6%} NRI) in SOGC's four 3-mile {ZONE} "
           f"wells (Martens 4-5-6 3H / 5H / 7H / 9H) and pay its share of SOGC's AFEs, ${NETCAPEX / WI:,.0f} gross for the four, "
           f"${NETCAPEX:,.0f} net. Bid opportunity, no price asked, so Summary C7 is the premium (% of net capex) that gives "
           f"a 20% IRR at the strip = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with Lime Rock and SOGC"
notes = [
    "- Price: bid, none asked; C7 is solved to a 20% IRR at the strip = the max premium",
    "- Interest: WI 0.130956% / NRI 0.104764% (80% lease NRI) per SOGC's ballots, subject to title; confirm Lime Rock's "
    "election (due 30 days from Oct 12, 2026) carries to the buyer and whether any risk-penalty status applies",
    "- AFEs (9/15/26): drilling $4.09-4.10MM, completion $4.90MM, facilities $1.17MM on each well's package ($10.17-10.18MM "
    "per well); confirm the facilities AFE is per well and not one $1.17MM pad facility split four ways; overruns not modeled",
    "- Timing: drilling Mar-May 2027 (spud Feb 21), frac Jun-27, first sales Sep-27 (flowback Aug 15, 2027)",
    "- Laterals: wells and the type curve at 15,000 ft (permits 15,396 ft); only one 3-mile offset passes the screen, so the "
    "curve rests on 2-mile offsets moved to 3 miles on the lateral rule; oil b 1.16 climbs with the fit window",
    "- Parent-child: eight producing 1-mile N-S MB parents in the DSU (~2.0 MMBO) crossed by every lateral; Ogden 41-9HU "
    "(2019) on the south line by the 9H; haircuts 3H / 5H / 7H 10%, 9H 12.5% (Wells Q; half the Dec 4 set). Some offsets are themselves infill",
    "- Spacing: 4 MB wells ~965 ft apart plus the section-line 1LNH (proposal to follow) on the north line; SOGC's design "
    "(1,500 lb/ft) is heavier than most offsets (median ~1,040 lb/ft)",
    f"- LOE lowered for this deal (Davis, Dec 15): fixed ${LOE_FIXED:,.0f}/well/month and water ${LOE_WATER:.2f}/bbl (Williston "
    "defaults $12,000 / $2.60); other price, cost and tax defaults are the Williston (ND) preset, not checked against SOGC's JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral "
           f"midpoint is inside 5 mi of the Martens DSU centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), "
           f"first production 2019-01..2025-10 (12+ months by Sep 2026), lateral >= 5,000 ft, >= 900 lb/ft: {FIT_N} wells "
           f"({', '.join(ops)}). Fitted at 15,000 ft (3-mile deal wells): the one 3-mile offset (15,519 ft) is a direct "
           "comparison scaled per foot, the 27 2-mile offsets are moved to 15,000 ft on the lateral rule; the curve is then "
           "moved to this 10,000 ft basis. Partial first months scaled on ProducingDays. Enverus EUR fields are blank on this "
           "subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.0f}")
