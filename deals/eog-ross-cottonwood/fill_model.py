"""Deal-specific workbook edits for EOG's Ross 114-0616H, Ross 56-0616H, Cottonwood 101-3321H, 14-3321H and 16-3321H
(Alger-Bakken (Ross) Unit, Stanley prospect, T156-157N R92W, Mountrail Co ND; Lime Rock Resources IV-A's unit WI offered).
Run on a copy of the template before strip.py and write_model.py:
    python3 fill_model.py <template copy.xlsx> [--lat15]
--lat15 puts the two Ross wells at 15,000 ft too (sensitivity). Recalculate afterwards."""
import datetime as dt
import importlib.util
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
_s = importlib.util.spec_from_file_location("dd", os.path.join(HERE, "deal_data.py"))
dd = importlib.util.module_from_spec(_s); _s.loader.exec_module(dd)

D = dt.datetime
NAME, OP = "Ross 0616H / Cottonwood 3321H (5 wells)", "EOG Resources"
TITLE = f"EOG {NAME} (Lime Rock IV-A WI; Alger-Bakken (Ross) Unit; Middle Bakken & Three Forks, Mountrail Co ND)"
WI = 0.00149545        # Davis: 0.149545% (EOG ballot 0.14954506%; ties: $12,060,375.11 x WI = $18,035.70 net)
NRI = 0.00115524       # Davis: 0.115524%
LNRI = NRI / WI        # 77.25% lease NRI
LAT15 = "--lat15" in sys.argv
# AFEs dated 10/6/2026 (EOG 335428-335432). Template columns: drilling = Drilling + Land; completion = Completion + Flowback;
# facility = Facility column on the D&C page ($390,000) + IAL page ($677,000) + FAC page ($957,000) = $2,024,000.
ROSS = dict(drill=3902885.48 + 120000, comp=5703489.63 + 310000, fac=390000 + 677000 + 957000)        # $12,060,375.11
CW = dict(drill=3696839.50 + 120000, comp=5071000.00 + 310000, fac=390000 + 677000 + 957000)          # $11,221,839.50
# name, API (Enverus permit), zone (EOG letter / AFE / numbering), lateral est., AFE, cost, spud (EOG letter), MD, TVD, BHL
WELLS = [
    ("ROSS 114-0616H", "33-061-05715", "Three Forks", 19500, "335428", ROSS, "11/23/26", 30083, 9825, "SE/4SE/4 Sec 16 T156N"),
    ("ROSS 56-0616H", "33-061-05714", "Middle Bakken", 18900, "335429", ROSS, "12/8/26", 29220, 9838, "SW/4SE/4 Sec 16 T156N"),
    ("COTTONWOOD 101-3321H", "33-061-05712", "Three Forks", 15000, "335430", CW, "12/23/26", 26745, 9943, "NE/4NW/4 Sec 21 T157N"),
    ("COTTONWOOD 14-3321H", "33-061-05739", "Middle Bakken", 15000, "335431", CW, "1/4/27", 27960, 9838, "NW/4NW/4 Sec 21 T157N"),
    ("COTTONWOOD 16-3321H", "33-061-05713", "Middle Bakken", 15000, "335432", CW, "1/16/27", 26417, 9838, "NE/4NW/4 Sec 21 T157N"),
]
EST_LAT = {"ROSS 114-0616H": "~19,500", "ROSS 56-0616H": "~18,900", "COTTONWOOD 101-3321H": "~16,000",
           "COTTONWOOD 14-3321H": "~16,600", "COTTONWOOD 16-3321H": "~16,000"}
DRILL_M = {"ROSS 114-0616H": D(2026, 12, 1), "ROSS 56-0616H": D(2026, 12, 1), "COTTONWOOD 101-3321H": D(2026, 12, 1),
           "COTTONWOOD 14-3321H": D(2027, 1, 1), "COTTONWOOD 16-3321H": D(2027, 1, 1)}
# Parent-child haircuts (parents.py; Enverus, no first-production cutoff). 2009-2011 EOG 1- and 2-mile Middle Bakken wells
# (300-600 lb/ft, 120-340 MBO cum each, now 150-1,000 bbl/month) run along both corridors; EOG's 2025 Ross 39/102/103-1606H
# sit 800-860 ft from Ross 56.
HAIRCUT = {"ROSS 114-0616H": 0.05, "ROSS 56-0616H": 0.10, "COTTONWOOD 101-3321H": 0.05,
           "COTTONWOOD 14-3321H": 0.10, "COTTONWOOD 16-3321H": 0.10}
PARENT_NOTE = {
    "ROSS 114-0616H": "Three Forks under Ross 12-06H (2010, 270 ft in plan), 5-08H and 20-16H (2009-10, ~750 ft) Middle Bakken parents; "
                      "Ross 103-1606H (2025 TF) ~1,600 ft",
    "ROSS 56-0616H": "Ross 12-06H (2010) 250 ft, Ross 5-08H (2009) 425 ft, Ross 29-1716H (2011) 570 ft over ~10,000 ft of the lateral; "
                     "EOG's 2025 Ross 39/102/103-1606H 800-860 ft along the whole lateral",
    "COTTONWOOD 101-3321H": "Three Forks under Cottonwood 9-28H (2011), 7-21H (2009) and Ross 34-0533H (2011) Middle Bakken parents along "
                            "Secs 33, 28 & 21",
    "COTTONWOOD 14-3321H": "Cottonwood 9-28H (2011), 7-21H (2009), Ross 34-0533H (2011) and 6-33H (2010) Middle Bakken parents on the "
                           "same path through Secs 33, 28 & 21; Chord Jammer 43-32 4B (2024) ~1,150 ft west",
    "COTTONWOOD 16-3321H": "Ross 34-0533H (2011), Cottonwood 7-21H (2009), 9-28H (2011) and 6-33H (2010) Middle Bakken parents on the "
                           "same path through Secs 33, 28 & 21",
}
GROSS = sum(sum(w[5].values()) for w in WELLS)
NETCAPEX = GROSS * WI
MB_N, TF_N = len(dd.ZONES["Middle Bakken"]["fit"]), len(dd.ZONES["Three Forks"]["fit"])
DECK = "NYMEX settlement strip, Dec 3, 2026 (CME Group; latest posted settlement, read 2026-12-04), held flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): closing Dec-26; drilling capex Dec-26 (Ross 114, Ross 56, Cottonwood 101; spud Nov 23 - Dec 23) "
          "and Jan-27 (Cottonwood 14 & 16; spud Jan 4 & 16); one pad frac Mar-27 and first sales Apr-27 (EOG's unit budget "
          "puts most of the spend in Q1-27 and the tail in Q2-27).")

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, zone, lat, afe, cost, spud, md, tvd, bhl) in enumerate(WELLS):
    r = 7 + k
    lat_m = 15000 if LAT15 else lat
    gross = sum(cost.values())
    note = (f"{zone} (EOG letter / AFE; Enverus permit interval differs). Modeled lateral {lat_m:,} ft; estimated {EST_LAT[nm]} ft "
            f"(MD {md:,} ft, TVD {tvd:,} ft, BHL {bhl}; no permitted lateral in Enverus)"
            + ("; Cottonwood wells at 15,000 ft per the 3-mile standard" if lat_m == 15000 and nm.startswith("COTT") else "")
            + f". EOG AFE {afe} (10/6/26) ${gross:,.2f} gross: drilling + land ${cost['drill']:,.2f}, completion + flowback "
            f"${cost['comp']:,.2f}, facilities ${cost['fac']:,.0f} (D&C $390,000 + IAL $677,000 + FAC $957,000). "
            f"WI {WI:.6%}, lease NRI {LNRI:.4%} (NRI {NRI:.6%}). Spud ~{spud} (EOG letter). Child haircut {HAIRCUT[nm]:.0%}: "
            f"{PARENT_NOTE[nm]}. {TIMING}")
    vals = dict(C=nm, D=api, E=lat_m, F=WI, G=LNRI, I=round(cost["drill"], 2), J=round(cost["comp"], 2), K=cost["fac"],
                N=DRILL_M[nm], O=D(2027, 3, 1), P=D(2027, 4, 1), Q=HAIRCUT[nm], S=f"Permitted; spud ~{spud}", T=note, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NETCAPEX
W["G19"] = ("Net AFE at Lime Rock's 0.14954506% WI (EOG letter): $18,035.70 x 2 (Ross) + $16,781.71 x 3 (Cottonwood) "
            "= $86,416.51")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Lime Rock or EOG. "
           "ASSUMPTION = added by Osage Manka, not from the seller, the operator or Enverus.")
I["B6"] = "Interest offered (Lime Rock Resources IV-A, LP)"
I["D10"] = ("Paid at closing (Dec-26) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max "
            "premium)")
I["B11"] = "Type curve multiplier (100% = zone offsets base)"
I["B13"] = "Type curve (1 = zone offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q: Middle Bakken wells 10% (Ross 56, Cottonwood 14 & 16), "
            "Three Forks wells 5% (Ross 114, Cottonwood 101). Parents: EOG's 2009-2011 1- and 2-mile Middle Bakken wells "
            "(Cottonwood 7-21H, 9-28H, 6-33H, Ross 34-0533H on the Cottonwood path; Ross 12-06H, 5-08H, 29-1716H, 20-16H on the "
            "Ross path; 120-340 MBO cum each) plus EOG's 2025 Ross 39/102/103-1606H 800-860 ft from Ross 56. The offsets are "
            "mostly infill in the same 2009-2014 field, so part of the effect is already in the curves")
I["D13"] = (f"Base = 1: Middle Bakken {MB_N} wells inside 5 mi (TypeCurve tab) and Three Forks {TF_N} wells inside 10 mi "
            "('Zone Curves'), fitted at 15,000 ft (3-mile offsets direct, 2-mile offsets moved on the lateral rule). "
            "Enverus EUR fields are blank on this subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Lime Rock Resources IV-A's {WI:.6%} unit WI ({LNRI:.2%} lease NRI, {NRI:.6%} NRI) in EOG's five Alger-Bakken (Ross) "
           f"Unit wells (Ross 114-0616H TF, Ross 56-0616H MB, Cottonwood 101-3321H TF, 14-3321H MB, 16-3321H MB) and pay its share "
           f"of EOG's AFEs, ${GROSS:,.2f} gross, ${NETCAPEX:,.2f} net. No price asked, so Summary C7 is the premium (% of net capex) "
           f"that gives a 20% IRR at the strip = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with Lime Rock and EOG"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR at the strip = the max premium",
    "- Election: EOG's letter (Oct 21, 2026) gives 30 days from receipt; confirm Lime Rock elected to participate (non-consent "
    "carries the NDAC 43-02-03-16.3 risk penalty) and that the assignment carries the election and any capex billed",
    "- Zones per EOG (letter, AFE headers, 1xx = Three Forks): Enverus permits show Ross 56 as Three Forks and Ross 114 / "
    "Cottonwood 101 as Middle Bakken; Ross 114's 9,825 ft TVD is shallower than Ross 56's. Confirm landing zones with EOG",
    "- Laterals: no permitted lateral in Enverus; Ross ~18,900-19,500 ft and Cottonwood ~16,000-16,600 ft from MD - TVD and the "
    "plats. Cottonwood at 15,000 ft (3-mile standard), Ross at the estimate; Ross at 15,000 ft is a sensitivity",
    "- AFEs 335428-335432 (10/6/26) incl. $2,024,000 facilities per well; overruns not modeled. EOG's unit budget also shows the "
    "next four unit wells (Ross 115/116/58/59-0515H, $39.7MM gross in Q2-Q4 2027): unit WI capital not in this model",
    "- Type curves: MB oil b fits at 0.055 on 30 months (gas at the 0.05 floor); MB offsets with 4+ years fit oil b 0.54. "
    "TF fit set is 10 mi (only EOG's Ross 103-1606H inside 5 mi), mostly Chevron 2-mile wells; gas b 1.35",
    "- Parent-child: 2009-2011 EOG Middle Bakken parents along both corridors; haircuts MB 10%, TF 5% (Wells Q)",
    "- Price, cost and tax defaults are the Williston (ND) preset, not checked against EOG's JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = "Middle Bakken Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.ZONES["Middle Bakken"]["fit"]})
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): Middle Bakken horizontals whose lateral "
           f"midpoint is inside 5 mi of the Ross / Cottonwood DSU centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), "
           f"first production 2019-01..2025-11 (12+ months), lateral >= 5,000 ft, >= 900 lb/ft: {MB_N} wells ({', '.join(ops)}). "
           "Fitted at 15,000 ft: 3-mile offsets are direct comparisons scaled per foot, 2-mile offsets are moved to 15,000 ft on "
           "the lateral rule; the curve is then moved to this 10,000 ft basis. Partial first months scaled on ProducingDays. "
           "Three Forks curve: 'Zone Curves' tab (10 mi). Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"gross ${GROSS:,.2f} net capex ${NETCAPEX:,.2f}", "LAT15" if LAT15 else "")
