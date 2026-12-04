"""Deal-specific workbook edits for Groves Fed 5892 31-33 2B / 3B / 4B / 5B / 6BX (Lime Rock Resources wellbore WI sale; Chord Energy as
Oasis Petroleum North America, Middle Bakken, Mountrail Co ND). Run before strip.py and write_model.py:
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
NAME, OP, ZONE = "Groves Fed 5892 31-33 2B-6BX", "Chord Energy (Oasis Petroleum North America)", "Middle Bakken"
TITLE = f"{NAME} (Lime Rock wellbore WI; {OP}; {ZONE}, Mountrail Co ND)"
LNRI = 0.875                                  # Lime Rock: NRI / WI = 0.136719 / 0.15625 = 87.5% (6BX 0.068298 / 0.078054 = 87.50%)
DRILL, COMP = 3946576, 5690206                # Chord AFEs AFE30696-30700 (identical per well), 8/8
CTB, PAD = 670900, 340485                     # per-well CTB and pad per EOG Exhibit A (CTB = 1/10 of AFE29930 $6,709,000)
AFE = DRILL + COMP + CTB + PAD                # 10,648,167 per well (EOG Exhibit A total)
WELLS = [  # name, API, lateral (Enverus permit), TMD, TVD, WI, AFE no., Enverus status / spud
    ("GROVE FEDERAL 5892 31-33 2B", "33-061-05638", 21369, 31107, 9488, 0.0015625, "AFE30696", "Drilling (spud 11/12/26)"),
    ("GROVE FEDERAL 5892 31-33 3B", "33-061-05639", 21028, 30777, 9499, 0.0015625, "AFE30697", "Permitted (prop. spud 11/11/26)"),
    ("GROVE 5892 31-33 4B", "33-061-05640", 20889, 30649, 9510, 0.0015625, "AFE30698", "Permitted (prop. spud 11/10/26)"),
    ("GROVE 5892 31-33 5B", "33-061-05641", 20965, 30739, 9524, 0.0015625, "AFE30699", "DUC (spud 11/8/26)"),
    ("GROVE 5892 31-33 6BX", "33-061-05642", 21229, 31015, 9536, 0.00078054, "AFE30700", "DUC (spud 11/8/26)"),
]
NET = sum(w[5] for w in WELLS) * AFE
FIT_N, FIT10_N = len(dd.FIT_SET), len(dd.FIT_SET_10MI)
DECK = "NYMEX settlement strip, Dec 3, 2026 (CME Group, read 2026-12-04), held flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): closing Dec-26 with the drilling capex (Lime Rock bid date not given); completion "
          "and facilities Apr-27, first sales May-27 (Chord's Rystedt / Craig 4-mile wells 1 mile north went from spud to "
          "first sales in 5-7 months).")
SRC = "Lime Rock Resources bid notice (Dec 4, 2026); AFEs per Chord's well proposals / AFEs (Nov 18-19, 2026) and EOG Exhibit A"

# Parent-child haircuts (DSU parent check, Enverus 2026-12-04: offset_wells 1.5 mi from the DSU centroid, first production
# from 2000, no interval filter). Middle Bakken parents: BANKS 5892 44-34H (33-061-01366, 2010, 9,720 ft, 638 lb/ft, Secs 34 & 33
# between the 4B and 5B, 148 MBO cum, plugged 2021); MARIT 5892 44-34B (33-061-02666, 2014, 9,624 ft, 456 lb/ft, Secs 34 & 33
# ~400 ft south of the 5B / ~800 ft north of the 6BX, 142 MBO cum, ~270 bbl/month); MANHATTAN FEDERAL 5792 11-2 3B
# (33-061-02797, 2014, 9,415 ft, 946 lb/ft, T157N Secs 2 & 1 ~550 ft south of the 6BX under Secs 35-36, 183 MBO, ~780 bbl/month);
# MANHATTAN FEDERAL 5792 11-2H (33-061-01354, 2010, 7,136 ft, T157N Sec 2 ~1,600 ft south of the 6BX, 217 MBO, plugged 2024);
# WARREN FEDERAL 5892 42-23H (33-061-02405, 2013, 10,077 ft, north-south through Sec 35 across the 2B-5B, 188 MBO, ~shut in);
# CRAIG 5892 31-28H (33-061-02276, 2013, 9,593 ft, Secs 28-29 ~0.5 mi north of the 2B, 185 MBO). Three Forks wells (Freya 44-34T,
# Manhattan 11-2 2T, Nels 13-3T, Grove 11-36H) are in another bench: listed, no haircut.
HC0 = os.environ.get("NO_HAIRCUT") == "1"
HAIRCUT = {"2B": 0.05, "3B": 0.05, "4B": 0.05, "5B": 0.05, "6BX": 0.05}   # Davis 2026-12-04: 5% on every well (check suggested 5/5/10/15/15%)
WHY = {"2B": "Craig 31-28H (2013) ~0.5 mi north over Secs 33-34; Warren Fed 42-23H crosses in Sec 35",
       "3B": "Banks 44-34H (2010) ~1,900 ft south over Secs 33-34; Warren Fed 42-23H crosses in Sec 35",
       "4B": "Banks 44-34H (2010) ~650 ft south over Secs 33-34; Warren Fed 42-23H crosses in Sec 35",
       "5B": "between Banks 44-34H (2010, ~600 ft) and Marit 44-34B (2014, ~400 ft) over Secs 33-34; Warren Fed crosses in Sec 35",
       "6BX": "Marit 44-34B (2014) ~800 ft north over Secs 33-34 and Manhattan Fed 11-2 3B (2014) ~550 ft south over Secs 35-36"}

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, tmd, tvd, wi, afe_no, status) in enumerate(WELLS):
    r = 7 + k
    sfx = nm.split()[-1]
    dsu = ("T158N-R92W Secs 33-36 (2,560 ac)" if "6BX" not in nm else
           "T157N-R92W Secs 1-4 + T158N-R92W Secs 33-36 (5,124.64 ac; the 6BX is drilled on the township line)")
    note = (f"DSU {dsu}; {ZONE}; Enverus permit lateral {lat:,} ft (TMD {tmd:,} / TVD {tvd:,}). {afe_no} ${DRILL + COMP:,}: "
            f"drilling ${DRILL:,}; completion ${COMP:,} (incl. $680,000 intangible and $503,000 tangible production / ESP); "
            f"facility column = CTB share ${CTB:,} (EOG Exhibit A = 1/10 of AFE29930 $6,709,000; the AFE says 9 wells, which would be "
            f"$745,444) + pad ${PAD:,} (EOG Exhibit A). "
            f"WI {wi:.6%} per {SRC}; lease NRI 87.5% (NRI {wi * LNRI:.6%}). Child haircut {HAIRCUT[sfx]:.1%}: {WHY[sfx]}. {TIMING}")
    vals = dict(C=nm, D=api, E=lat, F=wi, G=LNRI, I=DRILL, J=COMP, K=CTB + PAD,
                N=D(2026, 12, 1), O=D(2027, 4, 1), P=D(2027, 5, 1), S=status, T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
    W[f"Q{r}"] = 0.0 if HC0 else HAIRCUT[sfx]
W["F19"] = NET
W["G19"] = (f"Lime Rock WI (0.15625% x 4 wells + 0.078054% 6BX) x ${AFE:,.0f} per well "
            "(D&C $9,636,782 + CTB $670,900 + pad $340,485)")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Lime Rock or Chord. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Lime Rock wellbore WI)"
I["D10"] = ("Paid to Lime Rock at closing (Dec-26) on top of the net capex; bid sale, no price asked, so C7 is solved to a 20% IRR "
            "(= the max bid)")
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q from the DSU parent check (Enverus, Dec 4 2026, "
            "no date cutoff), 5% on every well per Davis (Dec 4 2026; the check suggested 2B / 3B 5%, 4B 10%, 5B / 6BX 15%). Middle Bakken parents: Banks 5892 44-34H (2010, plugged) and "
            "Marit 5892 44-34B (2014) inside the DSU in Secs 33-34; Manhattan Fed 5792 11-2 3B (2014) and 11-2H (2010, plugged) just "
            "south of the 6BX; Warren Fed 5892 42-23H (2013) north-south across Sec 35; Craig 5892 31-28H (2013) ~0.5 mi north")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells with 12+ months, LOW CONFIDENCE; 10-mile comparison curve "
            f"from {FIT10_N} wells). Enverus EUR fields are blank on this subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2026, 12, 1); I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Bid or Pass"
S["B3"] = (f"Buy Lime Rock Resources' WI in five {ZONE} 4-mile wells (0.15625% in the 2B-5B, 0.078054% in the 6BX; 87.5% "
           f"lease NRI) and pay its share of Chord's AFEs: ${AFE:,.0f} gross per well, ${NET:,.0f} net for the five. "
           "Bid sale, no price asked, so Summary C7 is the premium (% of net capex) that gives a 20% IRR at the strip = the max bid. "
           f"Same wells, AFEs and type curve as the EOG evaluation of Nov 30 (deals/groves-fed-5892). {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["B78"] = "Confirm with Lime Rock and Chord"
S["F14"] = "Mid-month from Dec 2026"
notes = [
    "- Bid: none asked (Lime Rock bid sale; bid date not given); C7 is solved to a 20% IRR at the strip = the max bid",
    "- Lime Rock WI 0.15625% (2B-5B) / 0.078054% (6BX), NRI 0.136719% / 0.068298% = 87.5% lease NRI. Confirm title, depths, "
    "effective date and whether the buyer reimburses cash calls already paid",
    f"- AFEs AFE30696-30700 ${DRILL + COMP:,} each + CTB ${CTB:,} + pad ${PAD:,} per well (EOG Exhibit A; the CTB AFE covers "
    "9 wells, so a 1/9 share would add $74,544 gross); overruns not modeled (Inputs C59)",
    "- Laterals from the Enverus permits (20,889-21,369 ft, 4-mile); 3B / 4B BHLs interpolated for the map",
    "- Timing: closing Dec-26, completion Apr-27, first sales May-27 (ASSUMPTION); Williston basin defaults for prices, costs, taxes",
    "- Parents (Enverus, no date cutoff): Banks 44-34H, Marit 44-34B in Secs 33-34; Manhattan Fed 11-2 3B / 11-2H south of the "
    "6BX; Warren Fed 42-23H across Sec 35. Haircut 5% all wells per Davis. Craig 3B-6B offsets are infill too",
    f"- Type curve: 5-mile set of {FIT_N} wells incl. Chord's Craig 3B-6B with 2-3 months (LOW CONFIDENCE); oil b 0.8 per "
    "Davis (10-mile set fits 0.34); ramp to a month-4 peak; oil peak x0.95 and De 0.78 (fitted 0.82) per Davis",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
T["B3"] = (f"Comp standard (Nov 2026). Enverus Developer API (Enverus connector): {ZONE} horizontals whose lateral midpoint is "
           f"inside 5 mi of the DSU centroid {dd.MAP['centroid']}, first production 2023-01..2025-09 (12+ months by Sep 2026), "
           f"9,000 ft+ laterals, 900+ lb/ft, TF-named and old DUCs out, plus Chord's Craig 5892 31-28 3B-6B (4-mile, first "
           "production Jul / Aug 2026, 2-3 months; added per Davis; laterals = permitted MD - 9,619 ft as Enverus has partial "
           f"surveys): {FIT_N} wells (Chord Craig 3B-6B and Rystedt 5892 31-28 2B, 4-mile, 4.1-4.2 mi; Phoenix Pladson 33-28-21 #1H/#3H and 4-9 #2H/#3H, 4.2-4.5 mi; Silver Hill NM 158-92-18-19 2MBH/10MBH, "
           f"4.6-4.8 mi): LOW CONFIDENCE. Oil b 0.8 per Davis (the 5-mile set's own 24+ month fit; the 10-mile set gave 0.34); "
           f"gas b fitted on the 24+ month wells of the 10-mile set ({FIT10_N} wells; also the dashed 10-mile comparison curve). "
           "Both streams ramp from month 1 to a month-4 peak (Chord's Craig wells still rising). Oil shape per Davis: peak x0.95 "
           "(20.4k -> 19.4k bbl / 10k ft; offsets' mean 19.6k) and first-year decline from the peak 0.78 (fitted 0.82). Other 2026 wells are checks only. Offset-frac shut-in months removed (deal_data.py); partial first months scaled on "
           "ProducingDays. Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NET:,.0f}")
