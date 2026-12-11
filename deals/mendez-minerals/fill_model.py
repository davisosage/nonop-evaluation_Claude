"""Deal-specific workbook edits for Mendez Minerals, new wells in Sec 18-T1S-R66W (Chevron Prairie 04N / 05C), Minerals.
    python3 fill_model.py pre <template copy.xlsx> <purchase price $>    # wells, inputs, text; before strip.py / write_model.py
Run from toolkit/. Then: strip.py, recalc, write_model.py, recalc."""
import datetime as dt
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
mode, f = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(f)
D = dt.datetime
NRI = round(6.044 / 960 * 0.1875, 12)          # 0.00118046875 = 0.118047%
TITLE = "Mendez Minerals: Prairie 960-ac unit, Secs 18/19-T1S-R66W (Adams Co CO), 6 Chevron wells, minerals"
TIMING = ("Spud 2026-11-29 to 12-02 from the Prairie pad (Sec 20). ASSUMPTION: pad frac May-27, first sales Jun-27 (Chevron's "
          "2021 Prairie LE pad went spud Feb-21 to first production Jul/Aug-21); closing Dec-26.")
UNIT = ("Unit: Order 407-3529, 960 ac (Secs 18 and 19: E2, E2W2), per the Prairie 01C Form 2 (doc 403453571). Davis: half of the "
        "12.088 NMA (6.044) lie in the unit, so NRI = 6.044 / 960 x 18.75% = 0.118047%.")
# (name, api, lateral, zone, haircut, status, note)   west to east
WELLS = [
    ("PRAIRIE 01C", "05-001-10067", 9635, "Codell", 0.25, "Drilling",
     "Codell (permit; Enverus lists Niobrara B). 9,635 ft, BH 1,823 FWL Sec 18. PARENTS: Prairie LE 18-031HC (Codell, Jul-21) "
     "~950 ft east over the full lateral; Anderson 18-3-11HC / 19-1-10HC (Codell, 2015-16, ~4,500 ft each) ~500-850 ft west "
     "covering both sections. Haircut 25%."),
    ("PRAIRIE 02N", "05-001-10079", 10324, "Niobrara B", 0.05, "Drilling",
     "Niobrara B, 10,324 ft. No Niobrara producer in Secs 18/19; Codell parent 18-031HC below and just east. Haircut 5%."),
    ("PRAIRIE 03N", "05-001-10081", 10336, "Niobrara C", 0.10, "Drilling",
     "Niobrara C (closest bench to the Codell), 10,336 ft; Codell parents 18-031HC ~350 ft and 18-039HC ~1,700 ft away. "
     "Haircut 10%."),
    ("PRAIRIE 04N", "05-001-10075", 10063, "Niobrara B", 0.05, "Drilling",
     "Niobrara B, 10,063 ft. Codell parents below (18-031HC / 18-039HC); Prairie LE 17 Niobrara B wells (Jul-21) ~0.35 mi "
     "east. Haircut 5%."),
    ("PRAIRIE 05C", "05-001-10569", 9971, "Codell", 0.25, "DUC",
     "Codell, 9,971 ft. PARENTS: Prairie LE 18-039HC (~950 ft east) and 18-031HC (~1,200 ft west), Codell, Jul-21, beside it "
     "over the full lateral. Haircut 25%."),
    ("PRAIRIE 06N", "05-001-10570", 9879, "Niobrara A", 0.10, "Drilling",
     "Niobrara A, 9,879 ft (east edge of the unit). Prairie LE 17-021HN (Niobrara B, Jul-21) ~0.18 mi east and 18-039HC "
     "(Codell) below. Haircut 10%."),
]

price = float(sys.argv[3])
W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, zone, hc, st, note) in enumerate(WELLS):
    r = 7 + k
    vals = dict(C=nm, D=api, E=lat, F=0, G=0.8, I=0, J=0, K=0, N=D(2026, 12, 1), O=D(2027, 5, 1), P=D(2027, 6, 1),
                Q=hc, R=1, S=st, T=f"{note} {UNIT} {TIMING}", U=NRI, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"

I = wb["Inputs"]
I["B2"] = TITLE + ": Minerals Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller or Chevron. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered"
I["C18"] = "Minerals"
I["C19"] = "DJ (CO)"
I["C20"] = price
I["D20"] = ("No asking price given. Set to the most we could pay for a 20% IRR at the strip (engine.max_price); split across "
            "the wells by mineral NRI x lateral")
I["C21"] = D(2026, 12, 1)
I["D21"] = "ASSUMPTION: closing Dec-26"
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing month)"
I["B11"] = "Type curve multiplier (100% = 5-mile zone curves, modern completions)"
I["B13"] = "Type curve (1 = 5-mile zone curves, 2 = Enverus fit-set P50 on our shape)"
I["D12"] = ("Fund default 0%; parent haircuts per well on Wells column Q: Codell 01C / 05C 25% (Jul-21 Codell parents "
            "~950-1,200 ft away over the full lateral, Anderson wells west of 01C), Niobrara C 03N 10%, Niobrara A 06N 10%, "
            "Niobrara B 02N / 04N 5%")
I["D13"] = ("Base = 1: Codell (TypeCurve tab, 32 wells), Niobrara B (21), Niobrara C (15) and Niobrara A (14, LOW CONFIDENCE; "
            "10-mile set of 30 is the comparison curve) on 'Zone Curves', each from its own 5-mile modern-completion offsets "
            "(2020-01 to 2025-09 first production, >= 1,100 lb/ft). Enverus EUR fields are blank on this subscription, so 2 = base")
I["D38"] = "NYMEX settlement strip, Dec 9, 2026 (CME), held flat at the 2030 average after 2030"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Not"
S["B3"] = ("Mineral / royalty interest: 6.044 of Mendez's 12.088 NMA (18.75% royalty) lie in the 960-ac Prairie unit "
           "(Order 407-3529, Secs 18/19 E2 + E2W2), 0.118047% NRI in each of 6 Chevron wells drilling now (01C, 05C Codell; 02N, "
           "04N Niobrara B; 03N Niobrara C; 06N Niobrara A). Minerals: no capex or LOE; revenue at the mineral NRI less production "
           "taxes and the royalty's share of gas G&P; purchase price paid at closing (Dec-26). The 3 producing Codell wells (all "
           "12.088 NMA) are in the companion PDP model (Mendez Minerals Sec 18 DJ PDP Model.xlsx). No asking price given: "
           "Inputs C20 = the max purchase price for a 20% IRR at the strip.")
S["D6"] = '=IF(C6="Strip","NYMEX strip Dec 9, 2026","Flat "&C6&" (oil / gas)")'
S["B78"] = "Confirm with the seller and Chevron"
notes = [
    "- Asking price: none given; Inputs C20 = the max purchase price for a 20% IRR at the strip",
    "- Interest: 6.044 NMA in the 960-ac unit (Davis); confirm with the pooling order / division order",
    "- Timing: spud Nov 29-Dec 2, 2026; pad frac May-27, first sales Jun-27 assumed. 6 more Prairie wells permitted south",
    "- Parents: Codell 01C / 05C sit between Jul-21 and 2015-16 Codell producers (25% haircuts); Niobrara 5-10%",
    "- Type curves: Niobrara A low confidence (14 wells at 5 mi); gas b at the 2.0 cap for Niobrara A / B, 0.05 floor for Codell",
    "- Gas / NGL netback, CO taxes: DJ basin defaults (revenue-statement calibrated), not checked against Chevron stubs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = "Codell Type Curve per 10,000 ft lateral (zone 1; gross 8/8; oil bbl/month, gas Mcf/month)"
T["B3"] = ("Comp standard. Enverus Developer API (Enverus connector): Codell horizontals with lateral midpoints inside 5 mi of "
           "the Secs 19/18 DSU centroid (39.958, -104.814), first production 2020-01 to 2025-09, lateral >= 5,000 ft, "
           ">= 1,100 lb/ft: 32 wells (Chevron Brant / Gus / Kortum, Dunamis Buckley / Barr Lake / Brighton Lakes, SM Alma "
           "West / Warbler, Petro Homestead, Bison Dittmer). Excluded: Chevron's 2019-21 ~750 lb/ft wells (incl. the Prairie "
           "LE 18 parents), pre-2020 designs, short laterals. Niobrara B, C and A curves are on 'Zone Curves'.")
for sh in ("Comps", "5mi vs 10mi", "Comps 5mi"):
    if sh in wb.sheetnames:
        del wb[sh]
wb.save(f)
print(mode, "done")
