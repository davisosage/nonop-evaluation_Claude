"""Deal-specific workbook edits for the Potter 4595 33-29 7BX (Chord Energy as Oasis Petroleum North America; Middle Bakken,
DSU Secs 16, 17, 20, 21, 28 & 29 T145N-R95W, Dunn Co ND; Lime Rock Resources III-CV's 1.041667% WI). Run on a copy of
the template before strip.py and write_model.py:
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
NAME, OP, ZONE = "Potter 4595 33-29 7BX", "Chord Energy (Oasis Petroleum North America)", "Middle Bakken"
TITLE = f"{NAME} (Lime Rock III-CV WI; {OP}; {ZONE}, Dunn Co ND)"
WI = 0.01041667                               # Davis: WI 1.041667% (Chord election letter to Lime Rock III-CV, Dec 2, 2026)
LNRI = 0.00868056 / WI                        # Davis: NRI 0.868056% -> 83.333% lease NRI
DRILL, COMP = 3236982, 5169157                # AFE30757 (12/1/26), 8/8; completion column incl. $574,250 / $453,000 production + ESP
CTB, PAD = 737375, 345000                     # 1/8 of CTB AFE31168 $5,899,000 and pad AFE31164 $2,760,000 (Chord supplemental letter)
AFE = DRILL + COMP + CTB + PAD                # $9,488,513 gross (Davis, Dec 17 2026)
LAT = int(os.environ.get("LAT", "15000"))    # Davis, Dec 17 2026: model at 15,000 ft (permit 15,979 ft, MD 27,004, TVD 10,775)
HC0 = os.environ.get("HAIRCUT")
HAIRCUT = float(HC0) if HC0 is not None else 0.20   # Davis, Dec 17 2026 (was 15%)
WHY = ("Middle Bakken parents on both sides for the whole lateral: Exxon Franchuk 44-20NWH (2010, 230 lb/ft, ~417 MBO cum) ~1,040 ft "
       "west over Secs 20 & 17, Franchuk 44-20SWH (2011, ~376 MBO) and Bang 31X-29D (2014, ~272 MBO) ~1,060-1,180 ft west in Sec 29; "
       "ConocoPhillips Bartlet 21-16H (2009, 147 lb/ft, ~327 MBO) ~1,380 ft east over Secs 21 & 16 and Bartlett 21-16MBH (2012, ~207 MBO) "
       "~0.5 mi east; Exxon Johnson 43X-27B / C (2015) toes end ~200 ft east of the heel in Sec 28; TF1 Bartlett 11-16TFH ~660 ft east")
NETCAPEX = AFE * WI
FIT_N = len(dd.FIT_SET)
DECK = "NYMEX settlement strip, Dec 16, 2026 (CME Group, read 2026-12-17), held flat at the 2030 average after 2030"
TIMING = ("Timing (Chord / Davis): election and closing Jan-27; spud Feb-27 (Chord letter: 2/18/2027) with the drilling capex; frac Jul-27 "
          "with the completion and facility capex; first production Oct-27.")
SRC = "Chord Energy election letter and AFEs to Lime Rock Resources III-CV, L.P. (Dec 2, 2026; received Dec 9)"

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
note = (f"DSU Secs 16, 17, 20, 21, 28 & 29 T145N-R95W (3,840 ac); {ZONE}; Enverus permit lateral 15,979 ft (3-mile; MD 27,004 / TVD 10,775; "
        f"SHL 1,667' FSL 1,020' FEL Sec 29, BHL 175' FNL 0' FEL Sec 17, along the 29/28, 20/21 and 17/16 section line); modeled at {LAT:,} ft. "
        f"AFE30757 ${DRILL + COMP:,}: drilling ${DRILL:,}, completion ${COMP:,} (14.8 MMlb proppant, ~926 lb/ft; incl. $574,250 intangible "
        f"and $453,000 tangible production / ESP); facility column = 1/8 CTB AFE31168 ${CTB:,} + 1/8 pad AFE31164 ${PAD:,}. "
        f"WI {WI:.6%} ({SRC}); NRI 0.868056% = {LNRI:.3%} lease NRI. Child haircut {HAIRCUT:.1%}: {WHY}. {TIMING}")
vals = dict(C="POTTER 4595 33-29 7BX", D="33-025-05262", E=LAT, F=WI, G=LNRI, I=DRILL, J=COMP, K=CTB + PAD,
            N=D(2027, 2, 1), O=D(2027, 7, 1), P=D(2027, 10, 1), Q=HAIRCUT, S="Permitted (spud 2/18/27, Chord)", T=note)
for col, v in vals.items():
    W[f"{col}7"] = v
for col in "NOP":
    W[f"{col}7"].number_format = "mmm-yy"
W["F19"] = NETCAPEX
W["G19"] = f"1.041667% WI x ${AFE:,} gross (D&C ${DRILL + COMP:,} + CTB share ${CTB:,} + pad share ${PAD:,})"

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Lime Rock or Chord. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Lime Rock Resources III-CV WI)"
I["D10"] = "Paid at closing (Jan-27) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max premium)"
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = (f"Default 0% (fund standard); the Potter 7BX carries {HAIRCUT:.0%} on Wells Q from the DSU parent check (Enverus, Dec 17 2026, "
            "no date cutoff): 2009-2015 Exxon / ConocoPhillips Middle Bakken wells ~1,000-1,400 ft west and east along the whole lateral "
            "(Franchuk 44-20NWH / SWH, Bang 31X-29D, Bartlet 21-16H; ~1.6 MMBO cum between them) plus TF1 wells. raised from 15% per Davis, Dec 17 2026")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells, 2020-2024 completions), fitted at 15,000 ft (3-mile offsets direct, "
            "2-mile offsets moved on the lateral rule). Enverus EUR fields are blank on this subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2027, 1, 1)
I["D37"] = "Month 0 = Jan 2027 (election / closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Lime Rock Resources III-CV's {WI:.4%} WI ({LNRI:.2%} lease NRI, 0.8681% NRI) in Chord's 3-mile {ZONE} Potter 4595 33-29 7BX "
           f"and pay its share of the costs: ${AFE:,} gross (AFE ${DRILL + COMP:,} + 1/8 CTB ${CTB:,} + 1/8 pad ${PAD:,}), ${NETCAPEX:,.0f} net. "
           f"No price asked, so Summary C7 is the premium (% of net capex) that gives a 20% IRR on the strip = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Jan 2027"
S["B78"] = "Confirm with Lime Rock and Chord"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR on the strip = the max premium",
    "- Interest: 1.041667% WI / 0.868056% NRI (83.33% lease NRI) per Chord's letter to Lime Rock III-CV; election due 30 days from Dec 9 "
    "delivery (~Jan 8, 2027); non-consent = ND risk penalty under NDCC 38-08-08 unless a JOA governs",
    f"- Costs: AFE30757 ${DRILL + COMP:,} + CTB AFE31168 / pad AFE31164 shares ${CTB + PAD:,} (8 wells each); the CTB and pad AFEs name a "
    "different DSU (Secs 17/18/29/20/30) and the 'Hogwarts' / 'Gryffindor' pads; overruns not modeled (Inputs C59)",
    "- Timing: spud Feb-27, frac Jul-27, first production Oct-27 (Davis / Chord letter)",
    f"- Parent-child: {HAIRCUT:.0%} haircut for 2009-2015 Middle Bakken parents along both sides of the lateral; part of Chord's 8-well "
    "development, so sibling interference is in the curve only to the extent the offsets are infill too",
    "- Type curve: Continental (2-mile, 1,000-1,195 lb/ft) and ConocoPhillips (2- and 3-mile, 650-980 lb/ft) offsets; no Chord wells inside 5 mi",
    "- Price, cost and tax defaults are the Williston (ND) preset, not checked against Chord's JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral midpoint is inside "
           f"5 mi of the Potter lateral midpoint ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), first production 2019-01..2025-10, "
           f"lateral >= 5,000 ft: {FIT_N} wells ({', '.join(ops)}; first production 2020-07..2024-11). Fitted at 15,000 ft: the 6 "
           "ConocoPhillips 3-mile offsets are direct comparisons scaled per foot, the 43 2-mile offsets are moved to 15,000 ft on the "
           "lateral rule; the curve is then moved to this 10,000 ft basis. Partial first months scaled on ProducingDays. Enverus EUR "
           "fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.0f}")
