"""Deal-specific workbook edits for the Norgaard 6-30-1H / 2H / 3H wells (White Rock Oil & Gas, Middle Bakken, Elm Coulee
field, Richland Co MT; 3-mile laterals). Run on a copy of the template before strip.py and write_model.py:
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
NAME, OP, ZONE = "Norgaard 6-30-1H / 2H / 3H", "White Rock Oil & Gas", "Middle Bakken"
TITLE = f"{NAME} ({OP}; {ZONE}, Elm Coulee, Richland Co MT)"
LAT = 15000                                   # Davis, Dec 18 2026: 3 x 15,000 ft laterals (Enverus permits 15,455-15,559 ft)
DRILL, COMP, FAC = 3344389, 5898340, 1161150  # White Rock AFEs 3582 / 3583 / 3584, identical: IDC+TDC, ICC, TCC (total $10,403,879)
GROSS = DRILL + COMP + FAC
WELLS = [  # name, API, WI, NRI (Davis's table, percent form), AFE no., permit lateral, unit, BHL
    ("NORGAARD 6-30-1H", "25-083-23616", 0.00607899, 0.00511164, "3582", 15532,
     "3,783.52-acre unit, Secs 25 & 36 T24N-R57E, 1 T23N-R57E, 30 & 31 T24N-R58E, 6 T23N-R58E (Order 261-2026; section-line well)",
     "200' FNL 0' FWL Sec 30"),
    ("NORGAARD 6-30-2H", "25-083-23623", 0.01231369, 0.01035420, "3583", 15455,
     "1,867.84-acre unit, Secs 30 & 31 T24N-R58E, 6 T23N-R58E (Order 260-2026)", "200' FNL 2,501' FWL Sec 30"),
    ("NORGAARD 6-30-3H", "", 0.00609039, 0.00512122, "3584", None,
     "3,776.44-acre unit, Secs 29, 30, 31 & 32 T24N-R58E, 5 & 6 T23N-R58E (Order 337-2026; section-line well)",
     "202' FNL 301' FEL Sec 30"),
]
NET = sum(w[2] for w in WELLS) * GROSS
FIT_N = len(dd.FIT_SET)
HAIRCUT = 0.075
PARENTS = {
    "1H": "Anderson Dynneson 1-30H (2007, 4,014 ft) and Johnson 14-31H (2007, 3,941 ft) ~0.1-0.15 mi east in Secs 30 / 31; "
          "TXO's Natasha-Robert 1-16H (2006, 9,363 ft) ~0.4 mi west",
    "2H": "Johnson 14-31H ~0.3 mi west and Dynneson 2-31H (2007, 3,595 ft) ~0.2 mi east in Sec 31; Anderson Dynneson 1-30H "
          "~0.4 mi west in Sec 30",
    "3H": "Dynneson 2-31H ~0.1 mi west in Sec 31; Dynneson 4-32H (2007, 3,561 ft, Sec 32) and Dynneson 11X-5 (2001, 3,522 ft, "
          "Sec 5) ~0.2-0.3 mi east",
}
DECK = "NYMEX settlement strip, Dec 17, 2026 (CME Group, read 2026-12-18), held flat at the 2030 average after 2030"
TIMING = ("Timing (Davis, Dec 18 2026): spud Mar-27, frac Jul-27, first production Oct-27; drilling capex and any premium paid at "
          "spud (Mar-27), completion and facilities at frac (Jul-27); valuation month Dec-26.")
SRC = "White Rock Oil & Gas well proposals and AFEs dated Nov 24, 2026 (MCA 82-11-202 notices; 30-day election)"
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
for k, (nm, api, wi, nri, afe_no, plat, unit, bhl) in enumerate(WELLS):
    r = 7 + k
    sfx = nm.split("-")[-1]
    note = (f"{unit}; {ZONE}; modeled at {LAT:,} ft (Davis); permit lateral "
            + (f"{plat:,} ft (Enverus)" if plat else "~15,500 ft (MD 26,472 ft; not yet in Enverus)")
            + f", BHL {bhl}. AFE {afe_no} ${GROSS:,}: drilling ${DRILL:,} (IDC + TDC), completion ${COMP:,} (ICC), "
            f"facilities ${FAC:,} (TCC: tanks, flowlines, treaters, ESP). WI {wi:.6%} / NRI {nri:.6%} (Davis's table; "
            f"lease NRI {nri / wi:.4%}). Child haircut {HAIRCUT:.1%}: {PARENTS[sfx]}. {TIMING}")
    vals = dict(C=nm, D=api or "n/a (plat only)", E=LAT, F=wi, G=round(nri / wi, 6), I=DRILL, J=COMP, K=FAC,
                N=D(2027, 3, 1), O=D(2027, 7, 1), P=D(2027, 10, 1), Q=HAIRCUT, S="Permitted (White Rock: spud ~Dec 27-29, 2026; Davis: Mar-27)", T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NET
W["G19"] = (f"Net AFE at Davis's WI: 0.607899% (1H) + 1.231369% (2H) + 0.609039% (3H) = 2.448307% x ${GROSS:,} = ${NET:,.0f}")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with White Rock. "
           "ASSUMPTION = added by Osage Manka, not from the operator or Enverus.")
I["B6"] = "Interest offered (Norgaard 6-30 non-op WI)"
I["D10"] = ("Paid with the drilling capex (Mar-27) on top of the net capex; no price asked, so C7 is solved to a 20% IRR "
            "(= the max premium)")
I["B11"] = f"Type curve multiplier (100% = 10 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 10 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts 7.5% on Wells column Q. Elm Coulee legacy parents (2001-2010, 3,500-9,400 ft "
            "laterals, 100-800 lb/ft) sit beside every Norgaard well: Johnson 14-31H, Anderson Dynneson 1-30H, Dynneson 2-31H, "
            "4-32H and 11X-5, Natasha-Robert 1-16H; 180-500 bbl/month each today, ~2.6 MMBOE cum together. The 15% case is on Summary")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 10 mi ({FIT_N} wells, 2020-2025 completions; none inside 5 mi has 12 months), "
            "fitted at 15,000 ft (3-mile offsets direct, 2- and 4.5-mile offsets moved on the lateral rule). Enverus EUR fields "
            "are blank on this subscription, so 2 = base")
I["D38"] = DECK
I["E50"] = TAX1
I["E51"] = TAX2
I["D50"] = ("Montana override (Williston preset is ND 9.6%): horizontal wells pay 0.8% working-interest production tax for "
            "the first 18 months, then 9.3% (9% + 0.3% Board of Oil & Gas). 2.8% = the 0.8% / 9.3% split weighted over months "
            "1-36. Royalty-owner tax is not ours")
I["D51"] = "Montana post-1999 horizontal well after 18 months: 9% + 0.3% Board of Oil & Gas (override)"
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Participate for the Norgaard 6-30 WI in White Rock's three 3-mile {ZONE} wells (0.607899% / 1.231369% / 0.609039% WI, "
           f"84.09% lease NRI) and pay its share of the AFEs: ${GROSS:,} gross per well, ${NET:,.0f} net for the three. "
           f"No price asked, so Summary C7 is the premium (% of net capex) that gives a 20% IRR at the strip = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B24"] = str(S["B24"].value or "").replace("5-mile type curve", "10-mile type curve")
S["B78"] = "Confirm with White Rock"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR at the strip = the max premium",
    "- Interest: WI / NRI per Davis's table (84.09% lease NRI); White Rock's letters (Nov 24, 2026) give 30 days to elect, "
    "non-consent carries the Montana risk penalty",
    f"- AFEs 3582-3584 ${GROSS:,} each (drill ${DRILL:,}, ICC ${COMP:,}, TCC ${FAC:,}); no contingency line; overruns not modeled (Inputs C59)",
    "- Timing: spud Mar-27, frac Jul-27, first production Oct-27 (Davis); White Rock's letters say spud ~Dec 27-29, 2026",
    "- Type curve: no 12-month Middle Bakken well inside 5 mi, so the fit set is the 10-mile screen (22 wells); White Rock's "
    "Rocky 1H-3H (3-mile, 5.1-5.3 mi) run well above it, Kraken's 3-mile Nate / Krista / Stella below",
    "- Parent-child: Elm Coulee legacy wells (2001-2010) beside every lateral; 7.5% haircut each (Wells Q), 15% case on Summary",
    "- Montana taxes: 0.8% WI production tax for 18 months, then 9.3% (Inputs E50 / E51); other defaults are the Williston preset",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"Radius widened to 10 mi (no {ZONE} well inside 5 mi has 12 months; Kraken's Abby #14H / Myla #1H, 4.1 mi, began Jul-26). "
           f"Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral midpoint is inside 10 mi of the Norgaard DSU "
           f"centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), first production 2019 on with 12+ months by Oct 2026, "
           f"lateral >= 5,000 ft: {FIT_N} wells ({', '.join(ops)}). Fitted at 15,000 ft: the 8 3-mile offsets are direct comparisons "
           "scaled per foot, the 13 2-mile offsets and the 23,766 ft Nate 3H are moved on the lateral rule; the curve is then moved to "
           "this 10,000 ft basis. Partial first months scaled on ProducingDays. Enverus EUR fields are blank, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NET:,.0f}")
