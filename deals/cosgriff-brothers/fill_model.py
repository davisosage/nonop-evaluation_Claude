"""Deal-specific workbook edits for Cosgriff Brothers 4174-28-33 1NH / 2NH / 3NH (WRC Energy; Niobrara C / B / C,
T41N-R74W Secs 28 & 33, Converse Co WY), Citation (CILP-VI) 48.9225% WI. Run on a copy of the template before strip.py and
write_model.py:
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
NAME, OP = "Cosgriff Brothers 4174-28-33 1NH / 2NH / 3NH", "WRC Energy"
TITLE = f"{NAME} ({OP}; Niobrara C / B, Converse Co WY)"
WI = 0.489225                                  # 48.9225% (CILP-VI-WI, Davis's table), as a decimal
NRI = 0.37511                                  # 37.5110% (CILP-VI-NRI)
LNRI = NRI / WI                                # = 76.67% lease NRI (table NRI/WI 76.67%)
DRILL_SHARE = 0.25                             # ASSUMPTION: no drilling / completion split given; WRC's Mystical Fed 2NH / 3NH
                                               # AFEs (10/22/2026, 2-mile Niobrara) were 24-26% drilling
# name, API, Enverus permit lateral, zone, gross AFE, net AFE (table)
WELLS = [
    ("COSGRIFF BROTHERS 4174-28-33-1NH", "49-009-50777", 9451, "Niobrara C", 11700000.00, 5724221.10),
    ("COSGRIFF BROTHERS 4174-28-33-2NH", "49-009-50776", 9517, "Niobrara B", 11699103.00, 5723493.70),
    ("COSGRIFF BROTHERS 4174-28-33-3NH", "49-009-50775", 9890, "Niobrara C", 11765916.00, 5756180.30),
]
NETCAPEX = sum(w[4] for w in WELLS) * WI     # gross x WI; the table nets sum $289 higher (1NH)
TABLE_NET = sum(w[5] for w in WELLS)
GROSS = sum(w[4] for w in WELLS)
DECK = "NYMEX settlement strip, Dec 4, 2026 (CME Group, read 2026-12-05), held flat at the 2030 average after 2030"
TIMING = ("ASSUMPTION (no dates given): closing / drilling Mar-27 (drilling capex and the premium), completion Jun-27, first "
          "sales Jul-27, as for WRC's Mystical Fed proposal.")
zb, zc = dd.ZONES["Niobrara B"], dd.ZONES["Niobrara C"]

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, zone, gross, net) in enumerate(WELLS):
    r = 7 + k
    drill = round(gross * DRILL_SHARE, 2)
    note = (f"{zone} (Davis's table: {'NIO B' if zone.endswith('B') else 'NIO C'}; Enverus permit {zone.upper()}). Enverus permit "
            f"lateral {lat:,} ft, Secs 28-33 T41N-R74W, N to S. Gross AFE ${gross:,.0f}, net ${net:,.2f} at {WI:.4%} WI "
            f"(table); drilling / completion split {DRILL_SHARE:.0%} / {1 - DRILL_SHARE:.0%} is an ASSUMPTION (no split given). "
            f"WI {WI:.4%}, NRI {NRI:.4%} (lease NRI {LNRI:.2%}). Type curve: {zone} zone curve. No parent in or beside the DSU "
            f"(0% haircut). {TIMING}")
    vals = dict(C=nm, D=api, E=lat, F=WI, G=LNRI, I=drill, J=round(gross - drill, 2), K=0,
                N=D(2027, 3, 1), O=D(2027, 6, 1), P=D(2027, 7, 1), S="Permitted", T=note, U=0, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = NETCAPEX
W["G19"] = (f"Gross AFEs x the CILP-VI {WI:.4%} WI: ${NETCAPEX:,.2f} for the three wells (gross ${GROSS:,.0f}). Davis's table "
            f"nets sum to ${TABLE_NET:,.2f}: the 1NH table net ($5,724,221.10) is $289 above $11,700,000 x WI")

I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller (Citation / CILP-VI) or "
           "WRC Energy. ASSUMPTION = added by Osage Manka, not from the seller, the AFE or Enverus.")
I["B6"] = "Interest offered (Citation 2002 Investment / CILP-VI)"
I["D10"] = ("Paid with the Mar-27 drilling capex on top of the net capex; no asking premium given, so C7 is solved to a 20% IRR "
            "(= the max premium)")
I["B11"] = "Type curve multiplier (100% = zone curves base)"
I["B13"] = "Type curve (1 = zone curves base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Powder River (WY)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); no per-well haircut. Parent check Dec 5 2026 (Enverus, no first-production cutoff, all "
            "intervals, 3 mi): no producer inside the DSU (Secs 28 & 33). Nearest: WRC Antelope Butte 4174-32-29-1NH (Nio A, "
            "2025) ~1.1 mi west of the 3NH, and WRC Nine Mile 4174-2116-001NH (Nio A, 2019) heel-to-heel to the north in Secs "
            "21-16; neither runs beside a deal lateral")
I["D13"] = (f"Base = 1: zone curves (Niobrara B, TypeCurve tab: {len(zb['fit'])} wells inside 5 mi, LOW CONFIDENCE, 10-mile "
            f"comparison {len(zb['fit_10mi'])} wells; Niobrara C, Zone Curves tab: {len(zc['fit'])} wells at 20 mi, none inside "
            "15 mi). Enverus EUR fields are blank on this subscription, so 2 = base")
I["D38"] = DECK
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (evaluation month)"

S = wb["Summary"]
S["B2"] = TITLE + ": Buy the Citation WI or Not"
S["B3"] = (f"Pure non-op economics at WRC's AFEs for Citation's (CILP-VI) {WI:.4%} WI ({LNRI:.2%} lease NRI, {NRI:.4%} NRI) in "
           f"three 2-mile Niobrara wells: 1NH (Nio C), 2NH (Nio B), 3NH (Nio C); gross ${GROSS:,.0f}, net ${NETCAPEX:,.0f}, plus "
           "the premium. No asking premium given: C7 is solved for a 20% IRR (the most we could pay). " + TIMING)
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with the seller (Citation / CILP-VI) and WRC Energy"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR at the strip = the max premium (% of net capex)",
    "- Timing: no spud, frac or first-sales dates given; Mar-27 drilling / Jun-27 completion / Jul-27 first sales assumed",
    f"- AFEs: gross $11.70-11.77MM per 2-mile well (Davis's table); drilling / completion split not given ({DRILL_SHARE:.0%} "
    "drilling assumed); facilities assumed inside the AFE; overruns not modeled",
    f"- Interest: {WI:.4%} WI / {NRI:.4%} NRI (76.67% lease NRI), subject to title; WRC pooling / participation terms and any "
    "election deadline to confirm",
    f"- Niobrara C curve: no Nio C well inside 15 mi; the {len(zc['fit'])} offsets sit 15-20 mi NE / E (Anschutz, EOG) and are "
    "gassier than the Nio B set; the 1NH and 3NH ride on it",
    f"- Niobrara B curve: {len(zb['fit'])} wells inside 5 mi (EOG Loveland / Rollins, WRC Cayenne W), LOW CONFIDENCE; gas b "
    "1.61 (fitted on the 10-mile set) carries a long gas tail",
    "- Gas marketing, NGL netback and LOE: Powder River basin defaults, not checked against WRC JIBs or contracts",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
T["B2"] = "Niobrara B Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
T["B3"] = (f"Zone 1 of 2 (Niobrara B; Niobrara C is on 'Zone Curves'). Enverus Developer API (Enverus connector): Niobrara B "
           f"horizontals whose lateral midpoint is inside 5 mi of the Cosgriff DSU centroid ({dd.MAP['centroid'][0]:.4f}, "
           f"{dd.MAP['centroid'][1]:.4f}), first production 2017-01..2025-09 (12+ months by Sep 2026), lateral >= 5,000 ft, "
           f">= 1,600 lb/ft: {len(zb['fit'])} wells (EOG Loveland 2418-55/56/57H and 1719-53/54H, EOG Rollins 0112-01H, WRC "
           "Cayenne W 4174-10-3-1NH). LOW CONFIDENCE (< 15 wells): the 10-mile comparison curve uses "
           f"{len(zb['fit_10mi'])} wells. Offsets normalized to 10,000 ft on the lateral rule; partial first months scaled on "
           "ProducingDays. Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.2f}")
