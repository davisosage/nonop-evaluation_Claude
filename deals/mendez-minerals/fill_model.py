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
NRI = round(12.088 / 1280 * 0.1875, 10)          # 0.0017707031 = 0.17707%
TITLE = "Mendez Minerals: Sec 18-T1S-R66W (Adams Co CO), Prairie 04N / 05C (Chevron), minerals"
TIMING = ("Spud 2026-11-30 from the Prairie pad (Sec 20; 6 more Prairie wells permitted on the pad). ASSUMPTION: pad frac "
          "Jun-27, first sales Jul-27; closing Dec-26.")
UNIT = ("ASSUMPTION: 1,280-ac unit (Secs 18 + 19), so NRI = 12.088 / 1,280 x 18.75% = 0.177070%; confirm with the pooling "
        "order / division order.")
# (name, api, lateral, zone, haircut, note)
WELLS = [
    ("PRAIRIE 05C", "05-001-10569", 9971, "Codell", 0.25,
     "Codell, DUC. Enverus permit 9,971 ft, BH 39.97185 / -104.81366, N-S across Secs 19/18. PARENTS: Prairie LE 18-039HC "
     "(Codell, Jul-21, ~950 ft east) and 18-031HC (Codell, Jul-21, ~1,200 ft west) run beside it over the full lateral; "
     "Anderson 18-3-11HC / 19-1-10HC (Codell, 2015-16, ~0.5 mi west). Haircut 25%."),
    ("PRAIRIE 04N", "05-001-10075", 10063, "Niobrara B", 0.10,
     "Niobrara B, drilling. Enverus permit 10,063 ft, BH 39.97184 / -104.81518, N-S across Secs 19/18. No Niobrara parent in "
     "Secs 18/19; Codell parents below (18-031HC / 18-039HC) and the Prairie LE 17 Niobrara B wells ~0.35 mi east (Jul-21). "
     "Haircut 10%."),
]

price = float(sys.argv[3])
W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, zone, hc, note) in enumerate(WELLS):
    r = 7 + k
    vals = dict(C=nm, D=api, E=lat, F=0, G=0.8, I=0, J=0, K=0, N=D(2026, 12, 1), O=D(2027, 6, 1), P=D(2027, 7, 1),
                Q=hc, R=1, S="DUC" if "05C" in nm else "Drilling", T=f"{note} {UNIT} {TIMING}", U=NRI, X=zone)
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
I["D12"] = ("Fund default 0%; parent haircuts set per well on Wells column Q: 05C 25% (Codell between two Jul-21 Codell "
            "parents ~950-1,200 ft away over its full length), 04N 10% (Codell parents below, Niobrara B wells ~0.35 mi east)")
I["D13"] = ("Base = 1: Codell (TypeCurve tab, 32 wells) and Niobrara B ('Zone Curves', 21 wells), each from its own 5-mile "
            "modern-completion offsets (2020-01 to 2025-09 first production, >= 1,100 lb/ft). Enverus EUR fields are blank on "
            "this subscription, so 2 = base")
I["D38"] = "NYMEX settlement strip, Dec 9, 2026 (CME), held flat at the 2030 average after 2030"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Not"
S["B3"] = ("Mineral / royalty interest: 12.088 NMA x 18.75% royalty in Sec 18, modeled at 0.177070% NRI (1,280-ac Secs 18/19 "
           "unit) in each of the two new Chevron wells. Minerals: no capex or LOE; revenue at the mineral NRI less production "
           "taxes and the royalty's share of gas G&P; purchase price paid at closing (Dec-26). The three producing Sec 18 Codell "
           "wells are in the companion PDP model (Mendez Minerals Sec 18 DJ PDP Model.xlsx). No asking price given: Inputs C20 "
           "= the max purchase price for a 20% IRR at the strip.")
S["D6"] = '=IF(C6="Strip","NYMEX strip Dec 9, 2026","Flat "&C6&" (oil / gas)")'
S["B78"] = "Confirm with the seller and Chevron"
notes = [
    "- Asking price: none given; Inputs C20 = the max purchase price for a 20% IRR at the strip",
    "- Unit: 1,280-ac Secs 18/19 assumed for both wells (0.177070% NRI); confirm the pooling order and that the 12.088 NMA "
    "are in the unit",
    "- Timing: spud 2026-11-30; pad frac / first sales Jul-27 assumed (6 more Prairie wells permitted on the pad)",
    "- Parents: 05C is a Codell infill between two Jul-21 Codell producers (25% haircut); 04N 10%",
    "- Type curves: Codell gas b at the 0.05 floor; Niobrara B gas b at the 2.0 cap (see TypeCurve / Zone Curves)",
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
           "LE 18 parents), pre-2020 designs, short laterals. Niobrara B curve is on 'Zone Curves'.")
for sh in ("Comps", "5mi vs 10mi", "Comps 5mi"):
    if sh in wb.sheetnames:
        del wb[sh]
wb.save(f)
print(mode, "done")
