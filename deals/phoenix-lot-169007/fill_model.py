"""Deal-specific workbook edits for EfficientMarkets Lot 169007: 7 Phoenix Middle Bakken wells, Divide Co ND.
    python3 fill_model.py pre  <template copy.xlsx>     # wells, inputs, text; then strip.py, recalc, write_model.py
    Recalculate after each step."""
import datetime as dt
import importlib.util
import os
import sys

import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "toolkit"))
import build_tc as bt  # noqa: E402

_s = importlib.util.spec_from_file_location("dd", os.path.join(HERE, "deal_data.py"))
dd = importlib.util.module_from_spec(_s); _s.loader.exec_module(dd)

D = dt.datetime
NAME, OP, ZONE = "Lot 169007 (AJ 30-31-6-7 2H-5H, PK 29-32 4H-LL / 2HS, PK 30-31-6-7 1H-LL)", "Phoenix Operating", "Middle Bakken"
TITLE = f"EfficientMarkets {NAME} ({OP}, {ZONE}, Divide Co ND)"
LNRI = 0.796172                                   # 79.6172% effective (lease) NRI per Davis, Dec 1, 2026
ALIFT = 619000                                    # artificial lift, per Phoenix AFEs (AJ N249DC-N253DC, PK 4H-LL N258DC)
CURVE_FT = 10608                                  # PK 30-31-6-7 1H-LL: MD 31,137 - lateral 20,529 (Enverus permit)
# name, API, lateral ft, lateral source, WI (decimal), dry hole (land + drill), completion incl. lift, facilities, AFE / letter, DSU
WELLS = [
    ("AJ 30-31-6-7 2H", "", 30683 - CURVE_FT, "TMD 30,683 - 10,608 (ASSUMPTION)", 0.00033830, 3954846, 6735000, 3255969, "AFE N249DC (Oct 20, 2026)", "30/31-160N + 6/7-159N-97W (2,470 ac)"),
    ("AJ 30-31-6-7 3H", "", 30729 - CURVE_FT, "TMD 30,729 - 10,608 (ASSUMPTION)", 0.00033830, 3954846, 6735000, 3255969, "AFE N251DC (Oct 20, 2026)", "30/31-160N + 6/7-159N-97W (2,470 ac)"),
    ("AJ 30-31-6-7 4H", "", 30928 - CURVE_FT, "TMD 30,928 - 10,608 (ASSUMPTION)", 0.00033830, 3954846, 6735000, 3255969, "AFE N252DC (Oct 20, 2026)", "30/31-160N + 6/7-159N-97W (2,470 ac)"),
    ("AJ 30-31-6-7 5H", "", 31353 - CURVE_FT, "TMD 31,353 - 10,608 (ASSUMPTION)", 0.00033830, 3954846, 6735000, 3255969, "AFE N253DC (Oct 20, 2026)", "30/31-160N + 6/7-159N-97W (2,470 ac)"),
    ("PK 30-31-6-7 1H-LL", "33-023-01893", 20529, "Enverus permit (MD 31,137)", 0.00024508, 3663346, 6735000, 2946219, "Phoenix letter / AFE Nov 3, 2026", "29-32 + 30/31-160N, 5-8-159N-97W (5,030 ac)"),
    ("PK 29-32 4H-LL", "33-023-01894", 9989, "Enverus permit (MD 20,239)", 0.00015514, 2955689, 3410000, 2946219, "AFE N258DC (Nov 3, 2026)", "29/32-160N-97W (2,560 ac)"),
    ("PK 29-32 2HS", "", 31038 - CURVE_FT, "horseshoe: MD 31,038 - 10,608 incl. the turn (ASSUMPTION)", 0.00031028, 4124846, 6735000, 2946219, "Phoenix letter / AFE Nov 3, 2026", "29/32-160N-97W (1,280 ac)"),
]
NET = sum(w[4] * (w[5] + w[6] + w[7]) for w in WELLS)          # 27,870.45 = the lot's participation cost
NRI_TXT = "lease NRI 79.6172% per Davis"
FIT_N, FIT10_N = len(dd.FIT_SET), len(dd.FIT_SET_10MI)
CENTROID = (48.6353, -103.2411)
DECK = "NYMEX settlement strip, Nov 30, 2026 (CME Group, read 2026-12-01), held flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): closing Dec-26 (auction ends Dec 3; wire within 24 hours), drilling capex booked that "
          "month; completion and facilities Feb-27, first sales Mar-27. Phoenix: AJ spud ~Oct 27, PK wells Nov 13-15, 2026; "
          "all 7 off the PK / AJ pad (SW4SW4 19-160N-97W area; Enverus spud Oct 15-17 for 1H-LL / 4H-LL).")
SRC = "EfficientMarkets Lot 169007 data package (ABJ Oil Company, seller elected to participate) and Phoenix letters / AFEs"

mode, f = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(f)

if mode == "pre":
    W = wb["Wells"]
    for k in range(10):
        r = 7 + k
        for col in "CDEFGIJKNOPSTUX":
            W[f"{col}{r}"] = None
        W[f"R{r}"] = 1
        W[f"Q{r}"] = "=Inputs!$C$12"
    for k, (nm, api, lat, lsrc, wi, dh, comp, fac, afe, dsu) in enumerate(WELLS):
        r = 7 + k
        note = (f"DSU {dsu}; {ZONE}; lateral {lat:,} ft ({lsrc}). {afe}: total ${dh + comp + fac:,.0f}; drilling column = "
                f"dry hole (drilling + land) ${dh:,}; completion ${comp - ALIFT:,}; facility column = facilities ${fac:,} + "
                f"artificial lift ${ALIFT:,} (ASSUMPTION where not itemized: same lift as the other Phoenix AFEs). WI {wi:.6%} "
                f"per {SRC}; {NRI_TXT} (NRI {wi * LNRI:.6%}). {TIMING}")
        vals = dict(C=nm, D=api or None, E=lat, F=wi, G=LNRI, I=dh, J=comp - ALIFT, K=fac + ALIFT,
                    N=D(2026, 12, 1), O=D(2027, 2, 1), P=D(2027, 3, 1),
                    S="Spud ~Oct 27, 2026 (letter)" if nm.startswith("AJ") else "Spud ~Nov 13-15, 2026 (letter)", T=note)
        for col, v in vals.items():
            W[f"{col}{r}"] = v
        for col in "NOP":
            W[f"{col}{r}"].number_format = "mmm-yy"
    W["F19"] = NET
    W["G19"] = f"Lot participation cost (seller's share of the 7 AFEs) = ${NET:,.2f} (data package: $27,870)"

    I = wb["Inputs"]
    I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
    I["B3"] = (f"Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with {OP} or the seller. "
               "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
    I["B6"] = "Interest offered"
    I["D10"] = ("Paid at closing (Dec-26) on top of the net capex. Auction lot, no reserve, $0 start: C7 is solved to a "
                f"20% IRR; max bid = C7 x ${NET:,.2f}")
    I["B11"] = f"Type curve multiplier (100% = 5.5 mi {ZONE} offsets base)"
    I["B13"] = f"Type curve (1 = 5.5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
    I["C18"] = "Working interest"
    I["C19"] = "Williston (ND)"
    I["C20"] = 0
    I["C21"] = None
    I["D12"] = "Default child haircut, 0% (fund standard). Override here or per well (Wells column Q)"
    I["D13"] = (f"Base = 1: {ZONE} offsets inside 5.5 mi of the lot centroid ({FIT_N} wells with 12+ months; only 2 inside 5 mi; "
                f"LOW CONFIDENCE; 10-mile comparison curve from {FIT10_N} wells). Enverus EUR fields are blank, so 2 = base")
    I["D38"] = DECK

    S = wb["Summary"]
    S["B2"] = TITLE + ": Bid or Not"
    S["B3"] = (f"Non-op WI in seven Phoenix {ZONE} wells (Phoenix Energy One in Enverus), Divide Co ND: AJ 30-31-6-7 2H-5H "
               f"(0.033830% WI, 4-mile), PK 30-31-6-7 1H-LL (0.024508%, 4-mile), PK 29-32 4H-LL (0.015514%, 2-mile), PK 29-32 "
               f"2HS (0.031028%, 2-mile horseshoe); {NRI_TXT}. Net capex ${NET:,.2f} (the lot's participation cost). Auction "
               f"(EfficientMarkets Lot 169007, ends Dec 3, 2026), no reserve: Summary C7 is the premium (% of net capex) for a "
               f"20% IRR at the strip. {TIMING}")
    S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
    S["B78"] = f"Confirm with the seller and {OP}"
    notes = [
        f"- Bid: no reserve; C7 (premium for a 20% IRR) x ${NET:,.0f} net capex = max bid, paid on top of the AFE costs",
        "- WIs are Phoenix's title estimates in its letters; lease NRI 79.6172% per Davis. Confirm title, any ORRI and the "
        "assignment's effective date (seller ABJ Oil elected to participate in all 7)",
        "- AFEs: AJ $13,945,815 each; PK 1H-LL $13,344,565; PK 4H-LL $9,311,908; PK 2HS $13,806,065 (incl. frac-water "
        "recovery in facilities); artificial lift $619,000 assumed where not itemized; overruns not modeled (Inputs C59)",
        f"- Laterals: 1H-LL 20,529 / 4H-LL 9,989 ft (Enverus permits); AJ and 2HS = MD less {CURVE_FT:,} ft (ASSUMPTION). "
        "2HS is a horseshoe (out and back in 29/32): modeled as a 20,430 ft straight lateral",
        "- Timing: closing Dec-26, completion Feb-27, first sales Mar-27 for all 7 (ASSUMPTION; one pad)",
        "- Williston basin defaults for pricing, costs and taxes; no Phoenix JIBs or check stubs seen",
        f"- Type curve: {FIT_N} wells inside 5.5 mi (only 2 inside 5 mi), 11-13 months: low confidence; b from the 10-mile "
        "set's 24+ month wells. See the TypeCurve notes and Offset Map",
    ]
    for k in range(8):
        S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

    T = wb["TypeCurve"]
    T["B2"] = f"{ZONE} Type Curve per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month)"
    T["B3"] = (f"Comp standard (Nov 2026). Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral "
               f"midpoint is inside 5.5 mi of the lot centroid {CENTROID} (mean of the 7 lateral midpoints; only the 2 Stoltenberg wells have 12+ months inside 5 mi), first production 2023+, 12+ months by Sep 2026, "
               f"10,000 ft+ laterals (2-, 3- and 4-mile), 900+ lb/ft: {FIT_N} wells (Stoltenberg 2-4HSL / 3-4H, Continental, "
               "1.7 mi; Goodnight 22-15 1H-LL-5H, Phoenix, 5.15-5.48 mi), 11-13 months: LOW CONFIDENCE. b fitted on the 24+ "
               f"month wells of the 10-mile set ({FIT10_N} wells; also the dashed 10-mile comparison curve). Phoenix's "
               "nearest wells (Woods, Willow Gray 4-mile, Terry Nelson; 3.3-4.4 mi, 9-11 months) are checks only (Offset Map). "
               "Offset-frac shut-in months removed (deal_data.py); partial first months scaled on ProducingDays. Enverus EUR "
               "fields are blank on this subscription, so the guardrail is off.")
    for sh in ("Comps", "5mi vs 10mi"):
        if sh in wb.sheetnames:
            del wb[sh]
wb.save(f)
print(mode, "done")
