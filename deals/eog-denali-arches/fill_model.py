"""Deal-specific workbook edits for EOG Denali 0223-01H / 0124-02H..05H (Niobrara B / A) and Arches 0409-17H / -18H
(Frontier-Turner), T41N-R74W Sec 35 + T40N-R74W Secs 1-4, 9-16, 21-24 (10,840-acre DSU), Converse Co WY. MEG Fund I LLC
participation at 0.152403% WI / 0.121479% NRI (Davis, Dec 16 2026). Run on a copy of the template before strip.py and write_model.py:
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
TITLE = "EOG Denali 0223-01H / 0124-02H..05H + Arches 0409-17H / 18H (Niobrara B / A, Frontier-Turner; Converse Co WY)"
WI = 0.00152403                 # Davis Dec 16 2026: WI 0.152403% (given in percent form) for every Denali and Arches well
# (was 0.184499% / 0.161437% from the MEG Fund I CapEx workbook)
NRI = 0.00121479                # NRI 0.121479% -> lease NRI 79.71%
LNRI = NRI / WI
# AFE splits (EOG AFEs dated 12/01/2026): drilling = drilling + land (Denali: less the $65,000 bonus line that sits outside the
# AFE total); completion = completion + flowback; facility = facility column + IAL + FAC sheets.
DEN = (4511797.06, 7410542.91, 1331327.50)          # = $13,253,667.47
# Arches re-run (Davis, Dec 16 2026): $10.5MM gross per well (AFE $7,831,843.07); the extra $2,668,156.93 is added to completion
# (assumed heavier frac than the AFE's light Frontier job); drilling and facilities kept at the AFE
ARC = (3604823.00, 10500000.00 - 3604823.00 - 1431327.50, 1431327.50)          # = $10,500,000.00
# name, API, Enverus permit lateral, zone, AFE no., split, haircut, haircut note
WELLS = [
    ("DENALI 0223-01H", "49-009-50620", 21300, "Niobrara B", "335731", DEN, 0.025,
     "2.5% haircut: EOG Glacier 3511-04H (Nio A, 16,775 ft, first sales May-26) sits ~0.5 mi west beside the north half of the lateral"),
    ("DENALI 0124-02H", "49-009-50619", 21166, "Niobrara B", "335661", DEN, 0.0, "no parent within 0.5 mi"),
    ("DENALI 0124-03H", "49-009-50618", 21107, "Niobrara B", "335709", DEN, 0.0,
     "no haircut: EOG Katara 1018-1918H (Nio B, 2019) ~0.7 mi east"),
    ("DENALI 0124-04H", "49-009-50617", 21122, "Niobrara A", "335710", DEN, 0.05,
     "5% haircut: EOG Katara 1018-1918H (Nio B, Apr-19, 9,656 ft) ~0.5 mi east beside ~1.8 mi of the 4-mile lateral"),
    ("DENALI 0124-05H", "49-009-50616", 21212, "Niobrara A", "335662", DEN, 0.075,
     "7.5% haircut: EOG Katara 1018-1918H (Nio B, Apr-19, 9,656 ft) ~0.3 mi east beside ~1.8 mi of the 4-mile lateral (different bench)"),
    ("ARCHES 0409-17H", "49-009-50423", 20365, "Frontier", "335467", ARC, 0.0, "no parent: nearest Frontier is WRC Bald Mountain 1FH ~1.8 mi west"),
    ("ARCHES 0409-18H", "49-009-50424", 20214, "Frontier", "335468", ARC, 0.0, "no parent: nearest Frontier is WRC Bald Mountain 1FH ~1.8 mi west"),
]
GROSS = sum(sum(w[5]) for w in WELLS)
# Conservative case (Davis, Dec 14 2026): EUR at 85% of linear for every 4-mile well (Wells R). Enverus lateral calibration
# (toolkit/lateral.py) has 3-mile wells at 0.88-0.90 of 2-mile per-foot output at 36 months; 0.85 extends that to 4 miles.
TC_FACTOR = 0.85
NETCAPEX = GROSS * WI
DECK = "NYMEX settlement strip, Dec 15, 2026 (CME Group; latest settlement posted when read 2026-12-16), held flat at the 2030 average after 2030"
TIMING = ("ASSUMPTION (no dates given): elections due Jan 7 2027 (pooling hearing Jan 12); drilling Feb-27, completion Jun-27, "
          "first sales Jul-27 (EOG's Glacier wells in the same DSU: spud Nov-25, completed Apr-26, first sales May-26)")
# EOG realized terms from MEG Fund I's EOG statement (Glacier 3510-01H / 3511-02H..04H, May-Sep 2026; statement/revenue_terms.md)
OVR = {41: -3.50, 42: 0.0, 43: -0.70, 44: 0.21, 45: 92, 46: 0.35, 47: 1.42, 50: 0.118, 51: 0.118}
OVR_NOTE = {41: "EOG statement: Glacier oil May-Sep 26 vs EIA WTI +0.48 / -3.00 / -3.80 / -7.11 / -4.29 (avg -3.54)",
            42: "EOG statement shows no oil transport / gathering deduct (lease netback; the same interest bears gas and NGL deducts)",
            43: "EOG statement: residue $1.49-2.71/Mcf vs HH, avg -0.70",
            44: "EOG statement: wellhead ~ residue + field fuel (8.8%) + NGL shrink (~1.5 Mcf/bbl) = 1.267 x residue -> 21%",
            45: "EOG statement: 116.5 bbl NGL per MMcf residue / 1.267 = 92 per MMcf wellhead",
            46: "EOG statement: NGL $32.26/bbl sample average, 29-41% of WTI by stream and month -> 35%",
            47: "EOG statement: gas ZW / T5 / F1 $0.52 per residue Mcf + NGL PT / P1 / TN $10.97/bbl x 0.1165 bbl/Mcf -> $1.42/wellhead Mcf",
            50: "EOG statement: oil 12.24% (6.19% ad valorem + 6.00% severance + 0.05% conservation); gas / NGL taxed after deducts -> 11.8% blended",
            51: "As months 1-36"}

f = sys.argv[1]
wb = openpyxl.load_workbook(f)

W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, zone, afe, (dr, cp, fa), hc, hnote) in enumerate(WELLS):
    r = 7 + k
    note = (f"{zone} (Enverus permit {'FRONTIER (EOG: Frontier-Turner)' if zone == 'Frontier' else zone.upper()}), Enverus permit lateral "
            f"{lat:,} ft, 4-mile N-S lateral. {"capex per Davis Dec 16 (EOG AFE " + afe + " was $7,831,843.07)" if zone == "Frontier" else "EOG AFE " + afe + " (12/01/2026)"} gross ${dr + cp + fa:,.2f}: drilling ${dr:,.2f}, completion "
            f"${cp:,.2f}, facilities ${fa:,.2f}; MEG Fund I net ${(dr + cp + fa) * WI:,.2f} at {WI:.6%} WI, NRI {NRI:.6%} (lease NRI "
            f"{LNRI:.2%}). Type curve: {zone} zone curve fitted at 20,000 ft, b pinned at 1.0 (conservative), well factor {TC_FACTOR:.0%} for the 4-mile lateral. {hnote}. {TIMING}.")
    vals = dict(C=nm, D=api, E=lat, F=WI, G=LNRI, I=dr, J=cp, K=fa, N=D(2027, 2, 1), O=D(2027, 6, 1), P=D(2027, 7, 1),
                S="Permitted", T=note, U=0, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    W[f"Q{r}"] = hc
    W[f"R{r}"] = TC_FACTOR
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = round(NETCAPEX, 2)
W["G19"] = (f"Gross ${GROSS:,.2f} (Denali AFEs 5 x $13,253,667.47; Arches 2 x $10,500,000 per Davis Dec 16) x {WI:.6%} WI")

I = wb["Inputs"]
I["B2"] = TITLE + ": MEG Fund I Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with EOG. ASSUMPTION = added by Osage Manka, "
           "not from the AFEs, EOG's statements or Enverus.")
I["B6"] = "Interest held (MEG Fund I LLC, EOG election by Jan 7 2027)"
I["D10"] = ("MEG Fund I owns the WI: participating pays no premium, so the 0% row is the participation case; C7 is solved to a 20% "
            "IRR to show the headroom (what an outside buyer could pay)")
I["B11"] = "Type curve multiplier (100% = zone curves base)"
I["B13"] = "Type curve (1 = zone curves base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Powder River (WY)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells Q. Parent check Dec 14 2026 (Enverus, no first-production cutoff, "
            "all intervals, 4 mi, plus wells with no first-production date): EOG Glacier 3510-01H / 3511-02H..04H (Nio A, ~16,900 ft, "
            "first sales May-26) run N-S inside the DSU between the Denali and Arches wells (Glacier 05H permit pending); EOG Katara "
            "1018-1918H (Nio B, Apr-19, 9,656 ft) sits 0.3-0.7 mi east of Denali 03H-05H. Haircuts: Denali 01H 2.5%, 04H 5%, 05H 7.5%; "
            "Arches none (nearest Frontier 1.8 mi)")
I["D13"] = ("Base = 1: zone curves fitted at 20,000 ft (Niobrara B TypeCurve tab, Niobrara A and Frontier on 'Zone Curves'), 10-mile "
            "fit sets (fewer than 6 screened wells inside 5 mi in every zone). CONSERVATIVE (Davis, Dec 14): b pinned at 1.0 for oil and gas in every "
            "zone and a 0.85 well factor (Wells R) on the 4-mile laterals. Enverus EUR fields are blank on this subscription, so 2 = base")
for row, v in OVR.items():
    I[f"E{row}"] = v
I["D38"] = DECK
I["C37"] = D(2026, 12, 1)
I["D37"] = "Month 0 = Dec 2026 (evaluation month)"

S = wb["Summary"]
S["B2"] = TITLE + ": Participate or Not (MEG Fund I)"
S["B3"] = (f"Non-op economics at EOG's AFEs for MEG Fund I's {WI:.6%} WI ({LNRI:.2%} lease NRI, {NRI:.6%} NRI) in five 4-mile Niobrara "
           f"wells (Denali 01H-03H Nio B, 04H-05H Nio A, $13.25MM each) and two 4-mile Frontier-Turner wells (Arches 17H / 18H, $10.5MM gross per Davis vs $7.83MM AFE, "
           f"each); gross ${GROSS:,.0f}, net ${NETCAPEX:,.0f}. Participation pays no premium: read the 0% premium row; C7 is solved "
           f"for a 20% IRR as headroom. Pricing and deducts from MEG Fund I's EOG statement (Glacier wells, May-Sep 2026). " + TIMING)
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Dec 2026"
S["B78"] = "Confirm with EOG"
notes = [
    "- Elections due 5:00 pm MST Thu Jan 7 2027 (statutory pooling hearing ~Jan 12 2027); participation pays no premium",
    "- Timing: no spud / frac / first-sales dates given; Feb-27 drilling / Jun-27 completion / Jul-27 first sales assumed",
    "- Capex: Denali $13.25MM AFE; Arches $10.5MM per well (Davis, vs $7.83MM AFE; +$2.67MM on completion); overruns: see cost +10% rows",
    "- Deducts / pricing from MEG Fund I's EOG statement (Glacier, May-Sep 26, OCR sample): oil -$3.50 with no oil transport, "
    "residue -$0.70, NGL 35% WTI at 92 bbl/MMcf, shrink 21%, G&P $1.42/Mcf, taxes 11.8%",
    "- Conservative curves (Dec 14): b pinned at 1.0 in all zones (fitted 1.2-2.0, three streams at the 2.0 cap) and EUR at 85% of linear "
    "for the 4-mile laterals (Wells R); 10-mile fit sets, offsets are 2-mile wells moved to 20,000 ft",
    "- EOG's Glacier Nio A wells (same DSU, 3.2 mi, May-Sep 26) fall to ~10k bbl/mo by month 5; the conservative Nio A curve sits ~25% above that rate at month 5 but below their 5-month total",
    "- LOE and water: Powder River defaults, not checked against EOG JIBs",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None

T = wb["TypeCurve"]
zb = dd.ZONES["Niobrara B"]
T["B2"] = "Niobrara B Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
T["B3"] = (f"Zone 1 of 3 (Niobrara B; Niobrara A and Frontier are on 'Zone Curves'). Enverus Developer API (Enverus connector): "
           f"Niobrara B horizontals whose lateral midpoint is inside 10 mi of the Denali / Arches DSU centroid ({dd.MAP['centroid'][0]:.4f}, "
           f"{dd.MAP['centroid'][1]:.4f}) (only 1 inside 5 mi), first production 2016-01..2025-10 (12+ months by Sep 2026), lateral >= "
           f"5,000 ft, >= 1,600 lb/ft: {len(zb['fit'])} wells. Fitted at 20,000 ft (4-mile deal wells): offsets (all ~2-mile) moved to "
           "20,000 ft on the lateral rule, then the curve moved to the 10,000 ft basis. Partial first months scaled on ProducingDays. "
           "Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.2f}")
