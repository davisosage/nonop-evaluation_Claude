"""Fills a copy of the Non-Op Evaluation Template for the Valiant 2-13 DUCs (2026-11-29).
Terms: seller well list (Platform Energy Fund, LLC et al.; WI / NRI already decimals), Davis 2026-11-29: frac Mar-2027,
first production Jul-2027, buyer pays all unpaid capex, amended (longer) laterals for the A 4201H and B 4302H."""
import datetime as dt, os, shutil, sys
import openpyxl
H = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(H, "..", "..")
out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(H, "Valiant filled.xlsx")
shutil.copy(os.path.join(ROOT, "Non-Op Evaluation Template.xlsx"), out)
wb = openpyxl.load_workbook(out)
D = lambda y, m: dt.datetime(y, m, 1)
SPLIT = 0.35          # ASSUMPTION: gross AFE split 35% drilling (paid at closing) / 65% completion + facilities (paid at frac)
# (name, api, Enverus lateral ft (amended permit for 4201H / 4302H), WI, NRI, gross capex $, zone, spud)
WELLS = [
    ("VALIANT A 2-13 4201H", "42-383-42271", 18957, 0.00420899, 0.0031567425, 9067757.51, "Wolfcamp A", "1/31/26"),
    ("VALIANT A 2-13 4401H", "42-383-42270", 19003, 0.00424027, 0.0031802025, 9085757.51, "Wolfcamp B Lower", "2/1/26"),
    ("VALIANT B 2-13 4302H", "42-383-42272", 18966, 0.00419659, 0.0031474425, 10103883.19, "Wolfcamp B Upper", "2/1/26"),
    ("VALIANT D 2-13 4204H", "42-383-42273", 19164, 0.00417337, 0.0031300275, 8895456.45, "Wolfcamp A", "2/2/26"),
    ("VALIANT E 2-13 4405H", "42-383-42274", 18766, 0.00425727, 0.0031929525, 9139622.52, "Wolfcamp B Lower", "2/2/26"),
    ("VALIANT F 2-13 4306H", "42-383-42275", 19212, 0.00415156, 0.00311367, 10167818.5, "Wolfcamp B Upper", "2/3/26"),
    ("VALIANT G 2-13 4207H", "42-383-42276", 19387, 0.00413683, 0.0031026225, 8949063.69, "Wolfcamp A", "2/3/26"),
]
SELLER_ZONE = {"Wolfcamp A": "Wolfcamp A", "Wolfcamp B Upper": "Wolfcamp B1", "Wolfcamp B Lower": "Wolfcamp B2"}
W = wb["Wells"]
for i, (nm, api, lat, wi, nri, capex, zone, spud) in enumerate(WELLS):
    r = 7 + i
    W.cell(r, 3, nm); W.cell(r, 4, api); W.cell(r, 5, lat); W.cell(r, 6, wi); W.cell(r, 7, round(nri / wi, 10))
    W.cell(r, 9, round(capex * SPLIT, 2)); W.cell(r, 10, round(capex * (1 - SPLIT), 2)); W.cell(r, 11, 0)
    W.cell(r, 14, D(2026, 12)); W.cell(r, 15, D(2027, 3)); W.cell(r, 16, D(2027, 7))
    W.cell(r, 18, 1); W.cell(r, 19, "DUC")
    amend = " (amended permit; the original permit read 13,660 ft)" if api.endswith("42271") else (
        " (amended permit; the original permit read 17,359 ft)" if api.endswith("42272") else "")
    W.cell(r, 20, f"{zone} (seller: {SELLER_ZONE[zone]}). Enverus lateral {lat:,} ft{amend}. Spud {spud}. Gross capex "
                  f"${capex:,.0f} from the seller well list, none paid yet (buyer pays all). ASSUMPTION: split 35% drilling "
                  f"(paid at closing Dec-26) / 65% completion + facilities (Mar-27). Frac Mar-27, first sales Jul-27 (Davis).")
    W.cell(r, 21, None); W.cell(r, 24, zone)
for r in range(7 + len(WELLS), 17):                  # unused rows
    for c in (3, 4, 5, 6, 7, 9, 10, 11, 14, 15, 16, 19, 20, 21, 24):
        W.cell(r, c, None)
    W.cell(r, 18, 1)
I = wb["Inputs"]
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller (Platform Energy "
           "Fund) or Double Eagle. ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Platform Energy Fund, LLC et al.)"
I["D10"] = ("Paid at closing (Dec-26) on top of the net capex; no asking price given, so Summary C7 is solved for a 20% IRR "
            "(the fund screen)")
I["C18"] = "Working interest"; I["C19"] = "Permian (TX)"
I["C37"] = D(2026, 12); I["D37"] = "Month 0 = Dec 2026 (closing)"

# ---- deal text (write_model.py builds on Summary B2 and TypeCurve B3)
import importlib.util, json
spec = importlib.util.spec_from_file_location("dd", os.path.join(H, "deal_data.py")); dd = importlib.util.module_from_spec(spec); spec.loader.exec_module(dd)
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
netcap = sum(w[3] * w[5] for w in WELLS)
S = wb["Summary"]
S["B2"] = "Valiant 2-13 DUCs (Double Eagle; Wolfcamp A / B Upper / B Lower, Reagan Co TX): Buy the ~0.42% WI or Not"
S["B3"] = ("Pure non-op economics on 7 drilled-uncompleted wells at the seller well-list capex (gross $65.4MM, net $274,361 at "
           "0.413-0.426% WI, none paid yet: the buyer pays all of it) plus the premium. No asking price was given; Summary C7 is "
           "solved for a 20% IRR. Frac Mar-27, first sales Jul-27 (Davis). Three zone curves, 58-63 offsets each inside 5 mi.")
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with the seller (Platform Energy Fund) and Double Eagle"
notes = [
    "- Asking price: none given; the model solves the premium (% of net capex, paid at closing) for a 20% IRR",
    "- Capex: gross from the seller well list; the 35/65 drilling / completion split and paying the drilling share at closing (Dec-26) are assumptions. Ask for the AFEs and any JIBs already billed (spud Feb-26)",
    "- Timing: frac Mar-27 and first sales Jul-27 per Davis; each 3 months of delay costs ~10 points of max premium (Summary row 62)",
    "- Laterals: A 4201H 18,957 ft and B 4302H 18,966 ft are the amended permits (originals 13,660 / 17,359 ft); confirm the drilled TD",
    "- Title to the 0.413-0.426% WI / 75% lease NRI in the W/2 Secs 2 & 9 Blk G, Sec 14 Blk L, Sec 13 Blk 2 units; JOA and election status",
    "- Gas: curve lowered per Davis (11/30): gas b 1.0 in every zone (fitted b sat at the 2.0 cap) and Wolfcamp A gas x0.82 to the offsets' P50; Waha pricing, gathering and NGL netback are Permian basin defaults, not re-sourced",
]
for i, t in enumerate(notes):
    S.cell(79 + i, 2, t)
for r in range(79 + len(notes), 92):
    S.cell(r, 2, None)
I["B2"] = "Valiant 2-13 DUCs (Double Eagle, 7 wells, Reagan Co TX): Non-Op Participation Model Inputs"
I["B11"] = "Type curve multiplier (100% = 5-mile zone comp base)"
I["B13"] = "Type curve (1 = 5-mile Wolfcamp A comp base, 2 = Enverus fit-set P50 on our shape)"
W["C19"] = "Seller-stated total net capex ($)"; W["F19"] = 274361; W["G19"] = "Seller well list, Net CAPEX Exposure summed over the 7 wells"
TC = wb["TypeCurve"]
TC["B2"] = "Wolfcamp A (zone 1) Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
z1 = sel["zones"]["Wolfcamp A"]
ops = sorted({dd.WELLS[a][7] for a in z1})
TC["B3"] = ("5-mile radius comp standard (Nov 29, 2026). Enverus Developer API (Enverus connector): Wolfcamp A (Enverus WOLFCAMP A) "
            "horizontals, first prod 2018-01 to 2025-10 (12+ months), lateral >= 5,000 ft, proppant >= 1,400 lb/ft, lateral midpoint "
            f"within 5 mi of the Valiant 2-13 centroid (31.40682, -101.58911): {len(z1)} wells ({', '.join(o.title() for o in ops)}). "
            "Mean of lateral-normalized volumes, months where at least half the fit set reports. Charts at N2 (oil) and N42 (gas): "
            "TC vs offsets with monthly box plots; month-by-month table at H20.")
wb.save(out)
sys.path.insert(0, os.path.join(ROOT, "toolkit"))
import strip                          # the newest NYMEX strip in prices/, aligned to the valuation month (Inputs C37)
strip.apply(out, flat=getattr(dd, "PRICE_FLAT", None))   # flat deck if deal_data sets PRICE_FLAT
print("filled", out)
