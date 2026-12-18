"""Deal-specific workbook edits for EOG's Bear Den 29-3130H / 33-3130H / 34-3130H (Middle Bakken x2, Three Forks x1; DSU Sec 30
E/2 & Sec 31 E/2 T150N-R94W, McKenzie Co ND; Lime Rock Resources IV-A's 4.799602% WI offered). Run on a copy of the template
before strip.py and write_model.py:   python3 fill_model.py <template copy.xlsx>   then recalculate."""
import datetime as dt, importlib.util, json, os, sys
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
_s = importlib.util.spec_from_file_location("dd", os.path.join(HERE, "deal_data.py"))
dd = importlib.util.module_from_spec(_s); _s.loader.exec_module(dd)
T_EOG = json.load(open(os.path.join(HERE, "..", "bear-den-ccei", "eog_terms.json")))
JIB = json.load(open(os.path.join(HERE, "..", "bear-den-ccei", "jib_terms.json")))   # EOG JIBs Aug-Nov 2026 (Davis, Dec 18)
OGATH = 6.48   # oil deducts Aug-Oct 2026 production, volume-weighted (statements: $9.27 Jul, $7.77 Aug, $6.41 Sep, $5.15 Oct)
AVG_AFE = (9669602.06 * 2 + 9188914.38) / 3
LIFT = round(JIB["lift_capex_per_well"] / AVG_AFE, 3)   # post-completion lift capex as a share of the AFE
D = dt.datetime
NAME, OP = "Bear Den 29-3130H / 33-3130H / 34-3130H", "EOG Resources"
TITLE = f"{NAME} (Lime Rock IV-A WI; {OP}; Middle Bakken / Three Forks, McKenzie Co ND)"
WI = 0.04799602                     # Davis: WI 4.799602% (ties: EOG letter net share $464,102.41 on $9,669,602.06)
NRI = 0.03713515                    # Davis: NRI 3.713515%
LNRI = round(NRI / WI, 6)           # 77.3713% lease NRI
# AFE columns (EOG AFEs 335321 / 335322 / 335323 dated 12/2/2026): drilling + land -> drilling; completion + flowback ->
# completion; AFE facility column + the IAL and FAC facility pages -> facility share
AFE = {"29": (2860519.00 + 195000.00, 4024333.06 + 350000.00, 394000 + 722750 + 1123000, 9669602.06, "335321"),
       "33": (2860519.00 + 195000.00, 3543645.38 + 350000.00, 394000 + 722750 + 1123000, 9188914.38, "335322"),
       "34": (2860519.00 + 195000.00, 4024333.06 + 350000.00, 394000 + 722750 + 1123000, 9669602.06, "335323")}
WELLS = [  # name, API (Enverus permit), lateral (Enverus permit), zone, key, TMD (EOG letter), BHL (EOG letter)
    ("BEAR DEN 29-3130H", "33-053-10761", 9584, "Middle Bakken", "29", 21614, "NW/4NE/4 Sec 30"),
    ("BEAR DEN 33-3130H", "33-053-10762", 9498, "Three Forks", "33", 21549, "NE/4NE/4 Sec 30"),
    ("BEAR DEN 34-3130H", "33-053-10763", 9463, "Middle Bakken", "34", 21379, "NE/4NE/4 Sec 30"),
]
# Parent-child (Enverus parent check, 1.5 mi, no date cutoff): see deal.json notes / readout
HAIRCUT = {"29": 0.10, "33": 0.10, "34": 0.075}
PARENT = {
    "29": "parents: Vitesse Bear Chase 1MBH / 2MBH (MB 2019, 1,800-1,900 lb/ft, 744 / 412 MBO cum) ~1,750-2,400 ft west over the whole lateral; "
          "Vitesse Chase 21-30H (TF 2008, 3,469 ft) on the path in Sec 30; EOG Bear Den 05-31H (TF 2011, 4,775 ft, 309 MBO) crossing it in Sec 31",
    "33": "parents: EOG Bear Den 05-31H (1st TF 2011, 4,775 ft, 522 lb/ft, 309 MBO cum) on the same bench crossing the path in Sec 31; "
          "Bear Chase 1TFH (TF 2019, 453 MBO) ~2,650 ft west and Chord Mandan TF (2015, 397 MBO) ~2,600 ft east",
    "34": "parents: Chord Ft. Berthold 150-94-32C-29H (MB 2018, 733 MBO cum) ~2,060 ft east (1,475 ft at the closest) over the whole lateral, "
          "Hidatsa MB (2015, 426 MBO) ~2,600 ft east; Bear Den 05-31H (TF 2011) crossing it in Sec 31",
}
SPUD = {"29": "permitted", "33": "drilling (Enverus spud 12/6/2026)", "34": "permitted"}
NETCAPEX = sum(AFE[k][3] for k in AFE) * WI
DECK = "NYMEX strip Dec 17, 2026 (CME Group, read 2026-12-18) with WTI held at $70 once it reaches $70 (Feb-28 on; Davis 12/18/26); HH on the strip, flat at the 2030 average after 2030"
TIMING = "Timing (Davis): closing and drilling Jan-27, frac Apr-27 (completion and facility capex), first production Jul-27."
f = sys.argv[1]
wb = openpyxl.load_workbook(f)
W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX":
        W[f"{col}{r}"] = None
    W[f"R{r}"] = 1
    W[f"Q{r}"] = "=Inputs!$C$12"
for k, (nm, api, lat, zone, key, tmd, bhl) in enumerate(WELLS):
    r = 7 + k
    drl, comp, fac, gross, afe_no = AFE[key]
    note = (f"DSU Sec 30 E/2 & Sec 31 E/2 T150N-R94W (tract allocation with CA NDM 38392 / 101140 for the W/2), 640 ac; {zone}"
            + (" (EOG letter: Three Forks; Enverus permit interval 2nd Three Forks, formation Three Forks First Bench; modeled on 1st TF offsets)" if key == "33" else "")
            + f"; SHL SE/4SE/4 Sec 31, BHL {bhl}, TMD ~{tmd:,} ft, TVD ~9,560 ft (EOG letter 11/24/26); lateral {lat:,} ft (Enverus permit). "
            f"AFE {afe_no} (12/2/26) ${gross:,.2f} gross: drilling + land ${drl:,.0f}, completion + flowback ${comp:,.2f}, facility "
            f"${fac:,.0f} (AFE facility column $394,000 + IAL $722,750 + FAC $1,123,000). Net at {WI:.6%} WI = ${gross * WI:,.2f} "
            f"(EOG letter). Child haircut {HAIRCUT[key]:.1%}: {PARENT[key]}.")
    vals = dict(C=nm, D=api, E=lat, F=WI, G=LNRI, I=round(drl, 2), J=round(comp, 2), K=fac,
                N=D(2027, 1, 1), O=D(2027, 4, 1), P=D(2027, 7, 1), Q=HAIRCUT[key], S=f"EOG: {SPUD[key]}", T=note, X=zone)
    for col, v in vals.items():
        W[f"{col}{r}"] = v
    for col in "NOP":
        W[f"{col}{r}"].number_format = "mmm-yy"
W["F19"] = round(NETCAPEX, 2)
W["G19"] = "EOG letter net shares at 4.799602% WI: $464,102.41 (29) + $441,031.32 (33) + $464,102.41 (34) = $1,369,236.14"
I = wb["Inputs"]
I["B2"] = TITLE + ": Non-Op Participation Model Inputs"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with Lime Rock or EOG. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Lime Rock Resources IV-A, L.P.)"
I["D10"] = "Paid at closing (Jan-27) on top of the net capex; no price asked, so C7 is solved to a 20% IRR (= the max premium)"
I["B11"] = "Type curve multiplier (100% = 5 mi Middle Bakken / Three Forks offsets base)"
I["B13"] = "Type curve (1 = 5 mi offsets base, 2 = Enverus fit-set P50 on our shape)"
I["C18"] = "Working interest"
I["C19"] = "Williston (ND)"
I["C20"] = 0
I["C21"] = None
I["D12"] = ("Default 0% (fund standard); per-well haircuts on Wells column Q: 29 10%, 33 10%, 34 7.5%. The DSU is infill between "
            "Vitesse's Bear Chase wells (W/2 of Secs 30/31: 2019 MB/TF, 2025 MB/TF) and Chord's 2015-18 Sec 32 wells, with EOG's "
            "Bear Den 05-31H (TF 2011) and Vitesse's Chase 21-30H (TF 2008) on the paths. The no-haircut and Bear Den-matched cases are on Summary")
zz = {z["name"]: z for z in json.load(open(os.path.join(HERE, "tc_zones.json")))["zones"]}
I["D13"] = (f"Base = 1: 5 mi offsets, Middle Bakken {zz['Middle Bakken']['wells']} wells (oil {zz['Middle Bakken']['oil']['eur']/1e3:.0f} MBO, gas "
            f"{zz['Middle Bakken']['gas']['eur']/1e6:.2f} Bcf per 10,000 ft) and 1st Three Forks {zz['Three Forks']['wells']} wells (oil "
            f"{zz['Three Forks']['oil']['eur']/1e3:.0f} MBO, gas {zz['Three Forks']['gas']['eur']/1e6:.2f} Bcf), 2021-2025 completions; low performers under 60% of the zone median out (Davis 12/18). Enverus EUR fields are blank, so 2 = base")
# EOG realized terms (Bear Den 60/61/62 revenue statements, Jul-Sep 2026; bear-den-ccei/eog_terms.py) and JIB LOE
I["E41"] = round(T_EOG["odiff"], 2); I["E42"] = OGATH; I["E43"] = round(T_EOG["gdiff"], 2)
I["E44"] = round(T_EOG["shrink"], 4); I["E45"] = round(T_EOG["ngly"], 1); I["E46"] = round(T_EOG["nglp"], 3)
I["E47"] = round(T_EOG["gp"], 2); I["E50"] = round(T_EOG["tax_blend"], 4); I["E51"] = round(T_EOG["tax_blend"], 4)
I["E52"] = round(JIB["fixed_per_well_month"], -2); I["E53"] = round(JIB["compression_per_mcf"], 2); I["E54"] = 0
I["E55"] = round(JIB["wor"], 2); I["E56"] = round(JIB["swd_per_bbl"], 2)
I["F41"] = ("EOG realized terms from the Bear Den 60/61/62 revenue statements (Corps Capital; Jul-Sep 2026 production, "
            "deals/bear-den-ccei/eog_terms.py); oil deducts Aug-Oct 2026 ($6.48/bbl, falling: $9.27 Jul to $5.15 Oct)")
I["F52"] = (f"EOG JIBs Aug-Nov 2026 for the Bear Den 60/61/62 (deals/bear-den-ccei/jib_terms.py, all packages tie): "
            f"${JIB['loe_per_well_month']:,.0f}/well/month gross = ${JIB['fixed_per_well_month']:,.0f} fixed + compression "
            f"${JIB['compression_per_mcf']:.2f}/Mcf (C53; started Oct 2026 after the gas-lift conversions) + SWD "
            f"${JIB['swd_per_bbl']:.2f}/bbl at WOR {JIB['wor']:.2f}")
I["C58"] = 1
I["D58"] = ("1 = royalty owners bear their share: EOG's statements charge every deduct at the owner's NRI decimal "
            "(Bear Den 60: 0.01220154 NRI vs 1.497908% WI)")
I["C59"] = LIFT
I["D59"] = (f"Post-completion lift capex from the Bear Den 60/61/62 JIBs: gas-lift conversions $357k / $418k / $339k and a "
            f"$370k ESP replacement on the 62, ~11-12 months after first production = ${JIB['lift_capex_per_well']:,.0f}/well, "
            f"{LIFT:.1%} of the average AFE; booked with the AFE capex (earlier than actual, slightly conservative)")
I["C37"] = D(2027, 1, 1)
I["D37"] = "Month 0 = Jan 2027 (closing)"
I["D38"] = DECK
S = wb["Summary"]
S["B2"] = TITLE + ": Buy or Pass"
S["B3"] = (f"Buy Lime Rock Resources IV-A's {WI:.4%} WI ({LNRI:.2%} lease NRI, {NRI:.4%} NRI) in EOG's Bear Den 29-3130H (Middle "
           f"Bakken), 33-3130H (Three Forks) and 34-3130H (Middle Bakken), 2-mile laterals from one pad in Sec 31 T150N-R94W, and pay "
           f"its share of EOG's AFEs, ${sum(AFE[k][3] for k in AFE):,.2f} gross for the three, ${NETCAPEX:,.0f} net. No price asked, so "
           f"Summary C7 is the premium (% of net capex) that gives a 20% IRR on the deck (strip, WTI held at $70) = the max premium. {TIMING}")
S["D6"] = '=IF(C6="Strip","' + DECK + '","Flat "&C6&" (oil / gas)")'
S["F14"] = "Mid-month from Jan 2027"
S["B78"] = "Confirm with Lime Rock and EOG"
notes = [
    "- Price: none asked; C7 is solved to a 20% IRR on the deck (Dec 17, 2026 strip, WTI held at $70 from Feb-28) = the max premium",
    "- Interest: 4.799602% WI / 3.713515% NRI (77.37% lease NRI); the 30-day ND election (letter 11/24/26, FedEx 12/3/26) "
    "and any capex already billed (33-3130H spudded 12/6/26) need to move with the assignment",
    "- AFEs 335321-335323 (12/2/26): $9,669,602 (29, 34), $9,188,914 (33), incl. $2,239,750 facility per well; plus "
    f"{LIFT:.1%} for post-completion lift (gas-lift conversions / ESP replacement on the Bear Den 60-62 JIBs, Inputs C59)",
    "- Timing (Davis): close / drill Jan-27, frac Apr-27, first production Jul-27; EOG's letter had spuds Dec 1-20, 2026",
    "- Newer Bear Den wells (EOG 61/62, Oct 2025, 1.1-2.4 mi N; 60 excluded for operational issues, Davis 12/18) run 90% of the MB "
    "curve at 13 months; Vitesse's 2025 Bear Chase North MB / TF in the W/2 of the same sections run 42% / 31%",
    "- 33-3130H: Enverus permit interval reads 2nd Three Forks (formation First Bench); modeled on 1st Three Forks offsets",
    "- Pricing, deducts and LOE: EOG statements (royalty bears its NRI share of deducts) and JIBs Aug-Nov 2026 (~$60,800/well/month "
    "incl. SWD and compression), not the Williston defaults",
    "- Parent-child haircuts 29 10%, 33 10%, 34 7.5% (Wells Q); many offsets are themselves infill, so part may be in the curve",
]
for k in range(8):
    S[f"B{79 + k}"] = notes[k] if k < len(notes) else None
T = wb["TypeCurve"]
T["B2"] = "Middle Bakken Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7].title() for a in dd.FIT_SET})
T["B3"] = (f"5-mile radius comp standard. Enverus Developer API (Enverus connector): Middle Bakken horizontals whose lateral midpoint "
           f"is inside 5 mi of the Bear Den 3130 DSU centroid ({dd.MAP['centroid'][0]:.4f}, {dd.MAP['centroid'][1]:.4f}), first production "
           f"2021-01..2025-10 (12+ months by Oct 2026; Davis 12/18: 2021+ only, wells under 60% of the median on months 2-13 oil out), lateral >= 5,000 ft: {len(dd.FIT_SET)} wells ({', '.join(ops)}), incl. EOG's "
           "Bear Den 61/62 (Oct 2025; the 60 is excluded for operational issues, Davis 12/18/26). Offsets normalized to 10,000 ft on the lateral rule; partial first months scaled on "
           "ProducingDays. Three Forks curve on 'Zone Curves'. Enverus EUR fields are blank on this subscription, so the guardrail is off.")
wb.save(f)
print("filled", f, f"net capex ${NETCAPEX:,.2f}", "lease NRI", LNRI)
