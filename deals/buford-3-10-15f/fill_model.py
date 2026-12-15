"""Deal-specific workbook edits for the Buford 3-10-15F 2H / 3H / 4H / 5H wells (Devon Energy Williston, Middle Bakken,
Secs 3, 10 & 15 T152N-R104W, Williams & McKenzie Cos ND; Kraken Oil & Gas IV LLC's WI offered). Run on a copy of the
template before strip.py and write_model.py:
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
NAME, OP, ZONE = "Buford 3-10-15F 2H / 3H / 4H / 5H", "Devon Energy Williston", "Middle Bakken"
TITLE = f"{NAME} (Kraken Oil & Gas IV WI; {OP}; {ZONE}, Williams & McKenzie Cos ND)"
WI = 0.0124777                                # Kraken's estimated WI per Devon's ballots (0.01247770), 25.4625 net acres
LAT15 = 15000                                 # Davis, Dec 15 2026: every well modeled at an actual 15,000 ft lateral (permits 16,594-17,135 ft)
LNRI = 0.75                                   # 0.009358 NRI / 0.012478 WI (Davis's deal table, Dec 3 2026)
COMP = 6604753.87                             # completion column, identical on all four AFEs (tangible $2,412,881.84)
NET = {"2H": 130889, "3H": 121114, "4H": 120751, "5H": 121226}   # Davis's deal table (net AFE at Kraken's WI)
WELLS = [  # name, API, lateral (Enverus permit), AFE no., BHL (Devon letter), gross AFE
    ("BUFORD 3-10-15F 2H", "33-105-06882", 17135, "XX-178481.01", "151' FSL 557' FWL Sec 15", 10489841.00),
    ("BUFORD 3-10-15F 3H", "33-105-06834", 16806, "XX-178482.01", "150' FSL 1943' FWL Sec 15", NET["3H"] / WI),
    ("BUFORD 3-10-15F 4H", "33-105-06883", 16594, "XX-178483.01", "153' FSL 1943' FEL Sec 15", NET["4H"] / WI),
    ("BUFORD 3-10-15F 5H", "33-105-06884", 16658, "XX-178484.01", "150' FSL 544' FEL Sec 15", NET["5H"] / WI),
]
# Parent-child haircuts (Davis, Dec 3 2026). Parents (Enverus): Devon BUFORD 10-3 1H (33-105-03409, Middle Bakken, 1st prod
# Jul 2014, 11,255 ft, 403 lb/ft, Secs 10 & 3, between the 2H and 3H paths; ~330 MBO cum, ~1,000 bbl/month in 2026) and Devon
# HOUSTON 11-2 1H (33-105-02986, Jul 2013, 10,875 ft, Secs 11 & 2, ~0.5 mi east of the 5H; ~280 MBO cum). Sec 15 has no parent.
HAIRCUT = {"2H": 0.075, "3H": 0.075, "4H": 0.0375, "5H": 0.025}   # Davis, Dec 15 2026: half the Dec 3 haircuts
SPUD = {"2H": "10/18/26", "3H": "10/16/26", "4H": "10/13/26", "5H": "10/11/26"}   # Enverus (status: spud date only)
NETCAPEX = sum(w[5] for w in WELLS) * WI
FIT_N = len(dd.FIT_SET)
DECK = "NYMEX strip Dec 14, 2026 (CME Group, read 2026-12-15) with WTI held at $75 once it reaches $75 (May-27 on); HH on the strip, flat at the 2030 average after 2030"
TIMING = ("Timing (ASSUMPTION): closing Dec-26 with the drilling capex (Enverus: spud Oct 11-18, 2026); completion Mar-27 and "
          "first sales Apr-27 (no frac or first-sales date in the packet).")
SRC = "Devon Energy Williston well proposals and AFEs dated Sep 14 / Sep 24, 2026 (Kraken elected to participate Oct 27, 2026)"

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, afe_no, bhl, gross) in enumerate(WELLS):
    r = 7 + k
    sfx = nm.split()[-1]
    drill = gross - COMP
    note = (f"DSU Secs 3, 10 & 15 T152N-R104W; {ZONE}; full permitted lateral {lat:,} ft (Enverus permit; 3-mile; BHL {bhl}, Devon letter). "
            f"AFE {afe_no} ${gross:,.0f} gross" + (" (from the packet)" if sfx == "2H" else " (= Davis's net / WI; completion "
            "column identical to the 2H AFE, drilling = the rest)") + f": drilling ${drill:,.0f}, completion ${COMP:,.0f} "
            f"(incl. $2,412,882 tangible completion: production equipment, tanks, flowlines), so the facility column is 0. "
            f"WI {WI:.6%} (Kraken's estimated WI on Devon's ballot), lease NRI 75% (NRI {WI * LNRI:.6%}). Enverus spud "
            f"{SPUD[sfx]}. Child haircut {HAIRCUT[sfx]*100:g}%: " + {"2H": "Buford 10-3 1H parent (2014) alongside over Secs 3 & 10", "3H": "Buford 10-3 1H parent (2014) alongside over Secs 3 & 10", "4H": "one well removed from the Buford 10-3 1H parent", "5H": "Houston 11-2 1H parent (2013) ~0.5 mi east"}[sfx] + f". {TIMING}")
    vals = dict(C=nm, D=api, E=lat, F=WI, G=LNRI, I=round(drill, 2), J=COMP, K=0,
                N=D(2026, 12, 1), O=D(2027, 3, 1), P=D(2027, 4, 1), Q=HAIRCUT[sfx], S=f"Spud {SPUD[sfx]} (Enverus)", T=note)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NETCAPEX
W["G19"] = ("Net AFE at Kraken's 1.24777% WI (Davis's table): $130,889 (2H) + $121,114 (3H) + $120,751 (4H) + $121,226 (5H) "
            "= $493,980")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Kraken or Devon. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Kraken Oil & Gas IV LLC)"
I["D10"] = ("Paid at closing (Dec-26) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max "
            "premium)")
I["B11"] = f"Type curve multiplier (100% = 5 mi {ZONE} offsets base)"
I["B13"] = f"Type curve (1 = 5 mi {ZONE} offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q (Davis, Dec 15 2026, half the Dec 3 set): 2H / 3H 7.5%, 4H 3.75%, 5H 2.5%. "
            "Parents: Devon's Buford 10-3 1H (2014, 403 lb/ft, Secs 10 & 3, ~330 MBO cum) inside the DSU between the 2H and 3H, and "
            "Houston 11-2 1H (2013, ~280 MBO) ~0.5 mi east of the 5H; Sec 15 has no parent. The all-wells 15% case is on Summary")
I["D13"] = (f"Base = 1: {ZONE} offsets inside 5 mi ({FIT_N} wells, 2022-2025 completions), fitted at 15,000 ft "
            "(3-mile offsets direct, 2- and 4-mile offsets moved on the lateral rule). Enverus EUR fields are blank "
            "on this subscription, so 2 = base")
I["D38"] = DECK
# Water: Williston default $2.60/bbl (no override) gives LOE ~20% of net revenue in years 1-3 at the permitted laterals on the
# $75-hold deck (Davis, Dec 15 2026). Earlier runs: $2.25 (plain strip), $2.35 (15,000 ft, $70 hold) as Inputs E56 overrides.
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (closing)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Kraken Oil & Gas IV's {WI:.4%} WI (75% lease NRI, {WI * LNRI:.4%} NRI) in Devon's four 3-mile {ZONE} wells "
           f"(Buford 3-10-15F 2H-5H; Kraken elected to participate) and pay its share of Devon's AFEs, ${sum(w[5] for w in WELLS):,.0f} "
           f"gross for the four, ${NETCAPEX:,.0f} net. No price asked, so Summary C7 is the premium (% of net capex) that gives "
           f"a 20% IRR on the deck (strip, WTI held at $75) = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with Kraken and Devon"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR on the deck (strip, WTI held at $70) = the max premium",
    "- Interest: Kraken's estimated WI 1.24777% (Devon ballot 0.01247770, 25.4625 net acres) and 0.9358% NRI (75% lease NRI); "
    "confirm the assignment carries Kraken's participation election and any capex already billed",
    "- AFEs XX-178481-484.01 (9/14/26): 2H $10,489,841 (incl. pad, mob, road); 3H-5H from Davis's net table ($9.68-9.72MM); "
    "completion $6,604,754 each; overruns not modeled (Inputs C59)",
    "- Timing: closing and drilling capex Dec-26 (spud Oct 11-18, 2026), completion Mar-27, first sales Apr-27 (ASSUMPTION)",
    "- Type curve: post-2020 Kraken offsets (Foster 4-9-16, Heen S, Heen) weighted 2x (Davis, Dec 15 2026); oil EUR +6% vs equal weights",
    "- Laterals: each well at its full permitted lateral (16,594-17,135 ft; Davis, Dec 15 2026); type curve fitted at 15,000 ft and moved to each lateral on the lateral rule; capex per the AFEs; gas b fits at the 2.0 cap (offsets' gas nearly flat "
    "for 2 years), see the b sensitivities",
    "- Parent-child: Buford 10-3 1H (2014) inside the DSU, Houston 11-2 1H (2013) to the east; haircuts 2H / 3H 7.5%, 4H 3.75%, "
    "5H 2.5% (Wells Q; half the Dec 3 set). The offsets are mostly infill near 2012-14 wells, so part of the effect may already be in the curve",
    "- Price, cost and tax defaults are the Williston (ND) preset, not checked against Devon's JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = f"{ZONE} Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): {ZONE} horizontals (ND and MT) whose "
           f"lateral midpoint is inside 5 mi of the Buford DSU centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), "
           f"first production 2019-01..2025-09 (12+ months by Sep 2026), lateral >= 5,000 ft, >= 900 lb/ft: {FIT_N} wells "
           f"({', '.join(ops)}). Fitted at 15,000 ft (3-mile basis; wells then moved to their permitted laterals): the 31 3-mile offsets (14,343-17,347 ft) "
           "are direct comparisons scaled per foot, the 14 2-mile / short offsets are moved to 15,000 ft on the lateral rule; "
           "the 11 post-2020 Kraken offsets next to the DSU (Foster 4-9-16 #1-4H, Heen S 152-104-5-17 1H/2H, Heen South 5-8-17 #6H/7H, "
           "Heen 153-104-35-26 3H/4H, Heen 35-26 #5H) count 2x in the monthly mean (Davis, Dec 15 2026); "
           "the curve is then moved to this 10,000 ft basis. Partial first months scaled on ProducingDays. Enverus EUR fields "
           "are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.0f}")
