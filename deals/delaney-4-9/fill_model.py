"""Deal-specific workbook edits for the Delaney 4-9 wells (True Oil LLC, Middle Bakken, Richland Co MT; Continental Resources'
WI offered, 78% NRI delivered). Run on a copy of the template before strip.py and write_model.py:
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
NAME, OP, ZONE = "Delaney 4-9 B1H / B3H / B4H", "True Oil LLC", "Middle Bakken"
TITLE = f"{NAME} (Continental WI; {OP}; {ZONE}, Richland Co MT)"
LNRI = 0.78                                   # 78% NRI delivered (Davis, Dec 1, 2026)
DRILL, COMP = 4120171, 5871525                # True Oil AFEs MT 26-02 / 03 / 04, identical per well, 8/8 (total $9,991,696)
WELLS = [  # name, API, lateral (Enverus permit), WI, AFE no., unit, letter received
    ("DELANEY 11-4 4-9 SL B1H", "25-083-23620", 9964, 0.04214549, "MT 26-02", "Secs 4, 5, 8 & 9 (section-line well)", "Nov 16"),
    ("DELANEY FEDERAL 31-4 4-9 B3H", "25-083-23622", 10285, 0.08433050, "MT 26-03", "Secs 4 & 9", "Nov 4"),
    ("DELANEY FEDERAL 41-4 4-9 B4H", "25-083-23621", 10506, 0.08433050, "MT 26-04", "Secs 4 & 9", "Nov 16"),
]
NET = sum(w[3] for w in WELLS) * (DRILL + COMP)
FIT_N = len(dd.FIT_SET)
DECK = "NYMEX settlement strip, Nov 30, 2026 (CME Group, read 2026-12-01), held flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): closing Dec-26 with the drilling capex (True: spud on or after Nov 15, 2026, rig 36); "
          "completion Mar-27 and first sales Apr-27 (True: completion in 1Q-27).")
SRC = "True Oil well proposals and AFEs dated Oct 23, 2026"
TAX1, TAX2 = 0.028, 0.093                     # Montana, see Inputs D50 / D51

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, wi, afe_no, unit, rec) in enumerate(WELLS):
    r = 7 + k
    note = (f"DSU T25N-R58E {unit}; {ZONE}; Enverus permit lateral {lat:,} ft (AFE says ~9,500 ft). AFE {afe_no} "
            f"${DRILL + COMP:,}: drilling ${DRILL:,}, completion ${COMP:,} (incl. $1,643,125 tangible completion: tanks, "
            f"flowlines, production equipment), so the facility column is 0. WI {wi:.6%} per {SRC} (Continental Resources' "
            f"interest); lease NRI 78% delivered (NRI {wi * LNRI:.6%}). Continental received the proposal {rec}, 2026; "
            f"30-day election. {TIMING}")
    vals = dict(C=nm, D=api, E=lat, F=wi, G=LNRI, I=DRILL, J=COMP, K=0,
                N=D(2026, 12, 1), O=D(2027, 3, 1), P=D(2027, 4, 1), S="Permitted (spud on/after 11/15/26)", T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NET
W["G19"] = ("True Oil AFE net shares for Continental: $421,105 (B1H) + $842,605 x 2 (B3H, B4H) = $2,106,315 at $9,991,696 "
            "gross per well")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Continental or True Oil. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Continental Resources)"
I["D10"] = ("Paid at closing (Dec-26) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max "
            "premium)")
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default child haircut, 0% (fund standard). True's Delaney Federal 21-4 4-9H (2015, 396 lb/ft, 9,832 ft) "
            "produces in the Secs 4 & 9 unit, between the B1H and B3H; the 15% haircut case is on Summary")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells, 2018-2024 completions). Enverus EUR fields are blank on "
            "this subscription, so 2 = base")
I["D38"] = DECK
I["E50"] = TAX1
I["E51"] = TAX2
I["D50"] = ("Montana override (Williston preset is ND 9.6%): horizontal wells pay 0.8% working-interest production tax for "
            "the first 18 months, then 9.3% (9% + 0.3% Board of Oil & Gas; MT DOR schedule). 2.8% = the 0.8% / 9.3% split "
            "weighted by the type curve's months 1-18 vs 19-36 volumes (77% / 23%). Royalty-owner tax (15.1%) is not ours")
I["D51"] = "Montana post-1999 horizontal well after 18 months: 9% + 0.3% Board of Oil & Gas (override)"
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Continental Resources' WI in three True Oil {ZONE} 2-mile wells (4.214549% in the B1H, 8.433050% in the B3H "
           f"and B4H; 78% NRI delivered) and pay its share of True's AFEs: ${DRILL + COMP:,} gross per well, ${NET:,.0f} net "
           "for the three. No price asked, so Summary C7 is the premium (% of net capex) that gives a 20% IRR at the strip "
           f"= the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with Continental and True Oil"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR at the strip = the max premium",
    "- Election: 30 days from receipt. Continental received the B3H letter Nov 4 (deadline ~Dec 4) and the B1H / B4H "
    "Nov 16 (~Dec 16). Non-consent carries the Montana risk penalty; late invoices can be converted to non-consent",
    f"- AFEs MT 26-02/03/04 ${DRILL + COMP:,} each (drill ${DRILL:,}, complete ${COMP:,} incl. tanks / flowlines); "
    "10% contingencies are in the AFEs; overruns not modeled (Inputs C59)",
    "- Laterals from the Enverus permits (9,964-10,506 ft); the AFEs say ~9,500 ft",
    "- Timing: closing and drilling capex Dec-26, completion Mar-27, first sales Apr-27 (ASSUMPTION, from True's letters)",
    "- Montana taxes: 0.8% WI production tax for 18 months, then 9.3%, blended 2.8% in months 1-36 (Inputs E50 / E51); "
    "other price, cost and tax defaults are the Williston (ND) preset, not checked against True's JIBs",
    "- Parent: Delaney Federal 21-4 4-9H (2015) in the Secs 4 & 9 unit; 0% child haircut (fund standard), 15% case on Summary",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"5-mile radius comp standard (Nov 2026). Enverus Developer API (Enverus connector): {ZONE} horizontals whose "
           f"lateral midpoint is inside 5 mi of the Delaney DSU centroid {dd.MAP['centroid']}, first production 2017-01..2025-09 "
           f"(12+ months by Sep 2026), lateral >= 5,000 ft; the 2012-15 wells (150-550 lb/ft completions) and Three Forks wells "
           f"out: {FIT_N} wells ({', '.join(ops)}; 2018-2024 first production). Partial first months scaled on ProducingDays. "
           "Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NET:,.0f}")
