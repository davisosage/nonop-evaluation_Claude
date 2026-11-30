"""Deal-specific workbook edits for the Tetris DSU (Prairie Operating Co., Weld Co CO), Minerals.
    python3 fill_model.py <template copy.xlsx> <purchase price $>    # wells, inputs, strip, text; before write_model.py
Run from toolkit/. Recalculate afterwards.

42 planned wells; the template holds 10 rows, so wells that share a pad, zone, lateral direction / length and drilling occupation
are grouped into one row (8 rows). Each row carries the unit NRI per well (0.0032512% as given = 0.000032512) and the well count in
the Well TC factor (Wells R), so volumes and the price split scale with the count. Layout and the groupings: wells_layout.py."""
import collections, datetime as dt, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE); sys.path.insert(0, os.path.join(HERE, "..", "..", "toolkit"))
from wells_layout import LAYOUT  # noqa: E402

f, price = sys.argv[1], float(sys.argv[2])
wb = openpyxl.load_workbook(f)
D = dt.datetime
UNIT_NRI = 0.0032512 / 100         # Davis: 0.0032512% (percent form) = 0.000032512
TITLE = "Tetris DSU: 42 planned Niobrara / Codell wells (Prairie Operating; Weld Co CO), minerals"
# Davis 2026-11-30: first production Jan-2029 for every well (both occupations); completion and drilling set 3 and 6 months
# before it (no capex in a minerals deal, so only first production moves the cash flow)
FP = {1: D(2029, 1, 1), 2: D(2029, 1, 1)}          # first production
CP = {1: D(2028, 10, 1), 2: D(2028, 10, 1)}        # completions
SP = {1: D(2028, 7, 1), 2: D(2028, 7, 1)}          # drilling
G = collections.OrderedDict()
for w in LAYOUT:
    G.setdefault((w["pad"], w["leg"], w["zone"], w["occ"]), []).append(w)
ORDER = [("Mega Man", "N-S", "Niobrara", 1), ("Mega Man", "N-S", "Codell", 1), ("Pac-Man", "North", "Niobrara", 1),
         ("Pac-Man", "North", "Codell", 1), ("Mega Man", "N-S", "Niobrara", 2), ("Mega Man", "N-S", "Codell", 2),
         ("Pac-Man", "South", "Niobrara", 2), ("Pac-Man", "South", "Codell", 2)]
DESC = {"N-S": "2-mile N-S laterals across Secs 13/24 (T8N R66W) and 18/19 (T8N R65W) from the Mega Man pad (NENW Sec 18)",
        "North": "2-mile laterals north from the Sec 17/20 line through Secs 17 and 8 (T8N R65W) from the Pac-Man pad (NWNE Sec 20)",
        "South": "3-mile laterals south from the Sec 17/20 line through Secs 20, 29 and 32 (T8N R65W) from the Pac-Man pad"}

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, key in enumerate(ORDER):
    pad, leg, zone, occ = key; ws = G[key]; n = len(ws); r = 7 + k
    legname = "" if leg == "N-S" else f" {leg.lower()}"
    nm = f"{pad}{legname} {zone}, occupation {occ} ({n} wells)"
    note = (f"{n} planned wells, {zone} ({DESC[leg]}). Lateral {ws[0]['lat_ft']:,} ft (section lines less setbacks, ASSUMPTION; "
            f"no permits yet). Unit NRI 0.0032512% per well (Davis); Well TC factor = {n} (well count). First production "
            f"{FP[occ]:%b-%y} for every well (Davis, 11/30; the ECMC application shows Q4-27 for occupation 1 and Q4-28 for "
            f"occupation 2). Occupation {occ} grouping is an ASSUMPTION; the filing gives pad counts only.")
    vals = dict(C=nm, D=f"Planned ({ws[0]['id']}-{ws[-1]['id']})", E=ws[0]["lat_ft"], F=0, G=0.8, I=0, J=0, K=0, N=SP[occ],
                O=CP[occ], P=FP[occ], R=n, S="Planned", T=note, U=UNIT_NRI, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = None; W["G19"] = None

I = wb["Inputs"]
I["B2"] = TITLE + ": Minerals Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller or Prairie. "
           "ASSUMPTION = added by Osage Manka, not from the seller, the ECMC filing or Enverus.")
I["B6"] = "Interest offered"
I["C18"] = "Minerals"; I["C19"] = "DJ (CO)"
I["C20"] = price
I["D20"] = ("No asking price given. Set to the most we could pay for a 20% IRR at the strip (solved by write_model.py / "
            "engine.max_price); split across the rows by mineral NRI x lateral x well count")
I["C21"] = D(2026, 12, 1); I["D21"] = "ASSUMPTION: closing Dec-26"
I["C37"] = D(2026, 12, 1); I["D37"] = "Month 0 = Dec 2026 (closing)"
I["B11"] = "Type curve multiplier (100% = 5-mile zone curves, modern completions)"
I["B13"] = "Type curve (1 = 5-mile zone curves, 2 = Enverus fit-set P50 on our shape)"
I["D12"] = ("Default child haircut, 0% (fund standard). Tetris is a new 42-well unit; nearest producing wells are Prairie's Simpson 36 "
            "pad (1.3-1.7 mi, first produced Dec-25). Override here or per row (Wells column Q)")
I["D13"] = ("Base = 1: Niobrara (TypeCurve tab, A / B / C combined, 44 wells inside 5 mi) and Codell ('Zone Curves', 17 wells); "
            "Rusch W-series and Simpson 36 weighted 2x. Enverus EUR fields are blank on this subscription, so 2 = base")

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Not"
S["B3"] = ("Mineral / royalty interest, unit NRI 0.0032512% in each of the 42 wells Prairie plans in the 5,767-acre Tetris DSU "
           "(ECMC Docket 261000253; Mega Man pad 21 Niobrara / 7 Codell, Pac-Man pad 8 / 6), grouped into 8 rows by pad, zone, "
           "lateral and drilling occupation. Minerals: no capex or LOE; revenue at the mineral NRI less production taxes; purchase "
           "price paid at closing (Dec-26). No asking price given: Inputs C20 is set to the most we could pay for a 20% IRR at the "
           "strip. Live case follows Inputs, the deck selector (C6) and the price (Inputs C20).")
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with the seller and Prairie Operating"
notes = [
    "- Asking price: none given; Inputs C20 = the max purchase price for a 20% IRR at the strip",
    "- Unit NRI 0.0032512% applied to all 42 wells as given (one 5,767-acre DSU); confirm it is the unit-wide royalty and not a tract NRI",
    "- Timing: first production Jan-29 for all 42 wells (Davis); the ECMC application shows Q4-27 / Q4-28 by occupation, and the "
    "OGDP is not yet approved",
    "- Well layout: zone split by pad from the filing; laterals (10,260 / 10,410 / 15,690 ft) and which wells sit in each occupation "
    "are assumptions from the Lat40 drawing; no Form 2 permits in Enverus yet",
    "- Royalty deducts: modeled cost-free (gross proceeds less taxes); Colorado leases can bear post-production costs, check the lease",
    "- Type curves: Niobrara benches A / B / C combined (the filing gives no split); Simpson 36 (10 months) included and the Rusch "
    "W-series / Simpson wells weighted 2x (Davis); the weight lowers years 1-5 but they are too young to move the 30-year EUR",
    "- Gas / NGL netback, CO severance and ad valorem: DJ basin defaults, not checked against Prairie check stubs",
    "- Downside: the Rusch W-series and Simpson 36 wells run ~16% (Niobrara) / ~25% (Codell) below the weighted curves on 9-month "
    "oil (Rusch partly offset-frac downtime in Mar-Apr 2026); on curves cut that much for life the max price for 20% is ~$5,800",
]
for k in range(10):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = "Niobrara Type Curve per 10,000 ft lateral (zone 1, benches A / B / C combined; gross 8/8; oil bbl/month, gas Mcf/month)"
T["B3"] = ("Comp standard (Nov 30, 2026). Enverus Developer API (Enverus connector): Niobrara A / B / C horizontals, lateral midpoint "
           "within 5 mi of the Tetris DSU centroid (40.6533, -104.7075), lateral >= 5,000 ft, first production 2020-01 to 2025-12, "
           "proppant >= 1,100 lb/ft: 44 wells, all Prairie Operating (Topaz / Ruby 2023, Rusch 2025, Simpson 36 Dec-25, East Ault "
           "2021). Rusch W-series and Simpson 36 wells weighted 2x in the monthly mean (Davis, 11/30). Excluded: Chevron Reeman "
           "(750 lb/ft), Topaz East 17 / West 9 (no completion data), Simpson 36-1H (4,046 ft). Codell curve on 'Zone Curves'.")
for sh in ("Comps", "5mi vs 10mi"):
    if sh in wb.sheetnames:
        del wb[sh]
wb.save(f)
import strip  # noqa: E402
strip.apply(f)
print("filled", f, "price", price)
