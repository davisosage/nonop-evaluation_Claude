"""Deal-specific workbook edits for AJ 30-31-6-7 2H / 3H / 4H / 5H (Phoenix Operating, Middle Bakken, Divide / Williams Co ND).
    python3 fill_model.py pre  <template copy.xlsx>     # wells, inputs, strip, text; before write_model.py
    python3 fill_model.py post <model.xlsx>             # Comps 5mi tab, after write_model.py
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
NAME, OP, ZONE = "AJ 30-31-6-7 2H-5H", "Phoenix Operating", "Middle Bakken"
TITLE = f"{NAME} ({OP}, {ZONE}, Divide / Williams Co ND)"
WI, LNRI = 0.00033830, 0.75          # 0.033830% WI (Phoenix ballot); 75% lease NRI per Davis
NRI = WI * LNRI
LAND, DRILL, COMP, ALIFT, FAC = 82500, 3872346, 6116000, 619000, 3255969
AFE = LAND + DRILL + COMP + ALIFT + FAC          # 13,945,815 per well
CURVE_FT = 10608                                  # PK 30-31-6-7 1H-LL (same DSU): MD 31,137 - lateral 20,529
WELLS = [  # name, AFE no., TMD, BHL
    ("AJ 30-31-6-7 2H", "N249DC", 30683, "SW4SW4 7-159N-97W"),
    ("AJ 30-31-6-7 3H", "N251DC", 30729, "SE4SW4 7-159N-97W"),
    ("AJ 30-31-6-7 4H", "N252DC", 30928, "SW4SE4 7-159N-97W"),
    ("AJ 30-31-6-7 5H", "N253DC", 31353, "SE4SE4 7-159N-97W"),
]
CENTROID = (48.633, -103.250)
FIT_N, FIT10_N = len(dd.FIT_SET), len(dd.FIT_SET_10MI)
DECK = ("NYMEX WTI strip Nov 20, 2026 (Nov 3 curve rescaled through the Nov 20 settles; latest deck in the repo), "
        "HH Nov 3, 2026; flat after 2030")
TIMING = ("Timing (ASSUMPTION): closing Dec-26, drilling capex booked that month; completion and facilities Feb-27, first "
          "sales Mar-27. Phoenix's letter: spud on or about Oct 27, 2026; same pad as PK 30-31-6-7 1H-LL / PK 29-32 4H-LL "
          "(SW4SW4 19-160N-97W; Enverus spud Oct 15-17, 2026).")
SRC = "Phoenix well proposal / ballot / AFEs N249DC-N253DC (Oct 20, 2026; ABJ Oil elected to participate Nov 16, 2026)"


def lat(tmd):
    return tmd - CURVE_FT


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
    for k, (nm, afe_no, tmd, bhl) in enumerate(WELLS):
        r = 7 + k
        note = (f"DSU 30/31-160N-97W + 6/7-159N-97W (2,470 ac); {ZONE}; SHL SW4SW4 19-160N-97W, BHL {bhl}; TMD {tmd:,} / "
                f"TVD 9,633 ft (Phoenix exhibit). API pending (not in Enverus yet). ASSUMPTION: lateral = TMD - {CURVE_FT:,} ft "
                f"(vertical + curve of PK 30-31-6-7 1H-LL in the same DSU) = {lat(tmd):,} ft. AFE {afe_no} ${AFE:,.0f}: drilling "
                f"column = drilling ${DRILL:,} + land / regulatory ${LAND:,}; completion ${COMP:,}; facility column = "
                f"facilities ${FAC:,} + artificial lift ${ALIFT:,}. WI {WI:.6%} per {SRC}; lease NRI 75% per Davis "
                f"(NRI {NRI:.6%}). {TIMING}")
        vals = dict(C=nm, D=None, E=lat(tmd), F=WI, G=LNRI, I=LAND + DRILL, J=COMP, K=FAC + ALIFT,
                    N=D(2026, 12, 1), O=D(2027, 2, 1), P=D(2027, 3, 1), S="Spud ~Oct 27, 2026 (proposal); permit pending", T=note)
        for col, v in vals.items():
            W[f"{col}{r}"] = v
        for col in "NOP":
            W[f"{col}{r}"].number_format = "mmm-yy"
    W["F19"] = WI * AFE * len(WELLS)
    W["G19"] = f"Phoenix cash call: {WI:.6%} x ${AFE:,.0f} = $4,717.92 per well x 4 = $18,871.68"

    I = wb["Inputs"]
    I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
    I["B3"] = (f"Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with {OP} or the seller. "
               "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
    I["B6"] = "Interest offered"
    I["D10"] = "Paid at closing (Dec-26) on top of the net capex; no premium asked, so C7 is solved to a 20% IRR"
    I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
    I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
    I["C18"] = "Working interest"
    I["C19"] = "Williston (ND)"
    I["C20"] = 0
    I["C21"] = None
    I["D12"] = "Default child haircut, 0% (fund standard). Override here or per well (Wells column Q)"
    I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells with 12+ months, LOW CONFIDENCE; 10-mile comparison "
                f"curve from {FIT10_N} wells). Enverus EUR fields are blank on this subscription, so 2 = base")
    I["D38"] = DECK

    src = openpyxl.load_workbook(os.path.join(HERE, "..", "pk-29-32-4h", "PK 29-32 4H-LL Williston Non-Op Model.xlsx"))
    P, SP = wb["Prices"], src["Prices"]
    for i in range(400):
        P.cell(6 + i, 4).value = SP.cell(6 + i, 4).value
        P.cell(6 + i, 5).value = SP.cell(6 + i, 5).value
    P["B3"] = DECK + ". Nov/Dec-26 use the Jan-27 contract. Flat decks follow the Summary C6 dropdown."

    S = wb["Summary"]
    S["B2"] = TITLE + ": Participate or Not"
    S["B3"] = (f"Non-op WI {WI:.6%} (NRI {NRI:.6%} at a 75% lease NRI) in four {ZONE} 4-mile wells, DSU 30/31-160N-97W + "
               f"6/7-159N-97W, operated by Phoenix (Phoenix Energy One in Enverus). AFE ${AFE:,.0f} gross per well, "
               f"${WI * AFE * 4:,.2f} net for the four. No premium asked: Summary C7 is the premium (% of net capex) for a "
               f"20% IRR at the strip. {TIMING}")
    S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
    S["B78"] = f"Confirm with the seller and {OP}"
    notes = [
        "- Premium: none given; C7 is solved to a 20% IRR at the strip",
        f"- WI {WI:.6%} is Phoenix's title estimate ('may own'); lease NRI 75% per Davis. Confirm title, any ORRI and the "
        "assignment's effective date (ABJ Oil elected to participate Nov 16, 2026)",
        f"- AFEs N249DC-N253DC ${AFE:,.0f} each (drill ${DRILL:,}, complete ${COMP:,}, facilities ${FAC:,} incl. $1,250,000 "
        f"frac-water recovery, artificial lift ${ALIFT:,}, land ${LAND:,}); overruns not modeled (Inputs C59)",
        f"- Laterals (ASSUMPTION): TMD less {CURVE_FT:,} ft (PK 30-31-6-7 1H-LL, same DSU) = 20,075-20,745 ft; no AJ permits "
        "in Enverus yet",
        "- Timing: closing Dec-26, completion Feb-27, first sales Mar-27 (ASSUMPTION; 6-well pad with the two PK wells)",
        "- Williston basin defaults for pricing, costs and taxes; no Phoenix JIBs or check stubs seen",
        f"- Type curve: 5-mile set of {FIT_N} wells, all 12-13 months (low confidence); b from the 10-mile set's 24+ month "
        "wells. See the TypeCurve notes and Comps 5mi",
    ]
    for k in range(8):
        S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

    T = wb["TypeCurve"]
    T["B2"] = f"{ZONE} Type Curve per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month)"
    T["B3"] = (f"Comp standard (Nov 2026). Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral "
               f"midpoint is inside 5 mi of the DSU centroid {CENTROID}, first production 2023+, 12+ months by Sep 2026, "
               f"10,000 ft+ laterals (2-, 3- and 4-mile), 900+ lb/ft: {FIT_N} wells (Stoltenberg 2-4HSL / 3-4H, Continental, "
               "1.7 mi; Goodnight 22-15 2H-5H, Phoenix, 4.7-5.0 mi), all 12-13 months: LOW CONFIDENCE. b fitted on the 24+ "
               f"month wells of the 10-mile set ({FIT10_N} wells; also the dashed 10-mile comparison curve). Phoenix's "
               "nearest wells (Woods, Willow Gray 4-mile, Terry Nelson; 3.0-4.1 mi, 9-11 months) are checks only (Comps 5mi). "
               "Offset-frac shut-in months removed (deal_data.py); partial first months scaled on ProducingDays. Enverus EUR "
               "fields are blank on this subscription, so the guardrail is off.")
    for sh in ("Comps", "5mi vs 10mi"):
        if sh in wb.sheetnames:
            del wb[sh]
else:
    C = wb["Comps 5mi"]
    for row in C.iter_rows():
        for c in row:
            c.value = None
    C["B2"] = f"Comp selection: {TITLE}, DSU centroid {CENTROID[0]:.4f}, {CENTROID[1]:.4f}"
    C["B2"].font = Font(bold=True, size=14)
    C["B3"] = (f"Distance = offset lateral midpoint to the DSU centroid. Screen: {ZONE} horizontals (Enverus ENVInterval), "
               "first production 2023+ with 12+ months by Sep 2026, 10,000 ft+ laterals, 900+ lb/ft. Fit = inside 5 mi; "
               "10-mile set = comparison curve and b. 12-month volumes per 10,000 ft (linear), after the cleaning in "
               "deal_data.py; partial first months scaled on ProducingDays.")
    hdr = ["Set", "Well", "API", "Operator", "Distance (mi)", "First prod", "Lateral (ft)", "12-mo oil (MBO / 10k ft)",
           "12-mo gas (MMcf / 10k ft)", "Months used"]
    for j, h in enumerate(hdr):
        C.cell(5, 2 + j, h).font = Font(bold=True)
    r = 6
    rest = sorted([a for a in dd.FIT_SET_10MI if a not in dd.FIT_SET], key=lambda a: dd.DIST_MI[a])
    for lab, apis in (("Fit (5 mi)", sorted(dd.FIT_SET, key=lambda a: dd.DIST_MI[a])), ("10-mile set", rest),
                      ("Check (<12 months)", sorted(dd.CHECK, key=lambda a: dd.DIST_MI[a]))):
        for a in apis:
            nm, lt, first, o, g = dd.WELLS[a][:5]
            oc, gc = bt.clean(o, g, dd.DAYS.get(a), first)
            k = 10000 / lt
            n = min(12, len(oc))
            vals = [lab, nm, a, dd.OPERATOR[a], dd.DIST_MI[a], first, lt,
                    round(oc[:n].sum() * k / 1000, 1), round(gc[:n].sum() * k / 1000), len(oc)]
            for j, v in enumerate(vals):
                C.cell(r, 2 + j, v)
            r += 1
    C.cell(r + 1, 2, "Check wells have fewer than 12 months; their 12-month columns sum the months available.")
wb.save(f)
print(mode, "done")
