"""Fills a copy of the Non-Op Evaluation Template for one half of the Cobra State 53-46 WIPs (2026-12-18).
Usage: python3 fill_template.py bs|wc <out.xlsx>
Terms (Davis 2026-12-18, TenOaks teaser): Bunker Hill Oil's 40% WI / 30% NRI (lease NRI 75%) in the Cobra State 53-46 unit,
Petro-Hunt operated; 19 WIPs, $60MM gross capex (Davis; the seller's estimate is $64MM), all online mid-2027; effective date
Jan 1, 2027. No AFEs yet (VDR opens Dec 21)."""
import datetime as dt, os, shutil, sys, importlib.util
import openpyxl
H = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.join(H, "..", "..")
half, out = sys.argv[1], sys.argv[2]
DEAL_DIR = os.path.join(H, "..", f"cobra-state-53-46-{half}")
shutil.copy(os.path.join(ROOT, "Non-Op Evaluation Template.xlsx"), out)
wb = openpyxl.load_workbook(out)
D = lambda y, m: dt.datetime(y, m, 1)
WI, NRI = 0.40, 0.30
# ASSUMPTION (no AFEs): $60MM gross remaining capex from Jan-27 = 10 DUCs x $2.4MM (completion + facilities) + 9 wells to drill
# x $4.0MM (D&C + facilities; $1.6MM drilling + $2.4MM completion), i.e. a $4.0MM 1-mile well with completion at 60%.
DRILL, COMP = 1_600_000, 2_400_000
# (seller name, api, lateral ft (Enverus; permit or drilled), zone, status (teaser p.4), parent haircut, parent note)
GAL = "Parent: Galapagos 53-2-45 1H (Oxy, Wolfcamp XY, 2012-06, 4,090 ft, 830 lb/ft, 135 MBO cum, ~0 bbl/month now) runs N-S along the west side of the DSU"
WELLS = {"bs": [
    ("B101HS", "42-301-36858", 5266, "1st Bone Spring", "DUC", 0, ""),
    ("B102HC", "42-301-36860", 5180, "1st Bone Spring", "DUC", 0, ""),
    ("B102HS", "42-301-36862", 5282, "1st Bone Spring", "DUC", 0, ""),
    ("B101HC", "42-301-37259", 5200, "1st Bone Spring", "Drilling", 0, ""),
    ("B201HS", "42-301-36859", 5363, "2nd Bone Spring", "DUC", 0, ""),
    ("B202HS", "42-301-36863", 5267, "2nd Bone Spring", "DUC", 0, ""),
    ("B200HS", "42-301-36864", 5252, "2nd Bone Spring", "To drill", 0, ""),
    ("B301HC", "42-301-37258", 5200, "3rd Bone Spring", "To drill", 0, ""),
    ("B301HS", "42-301-36861", 5200, "3rd Bone Spring", "To drill", 0, "")],
 "wc": [
    ("W103HA", "42-301-36873", 5239, "Wolfcamp A", "DUC", 0, ""),
    ("W101HA", "42-301-37253", 5200, "Wolfcamp A", "To drill", 0.025, GAL + ", ~0.3 mi west, one bench up: 2.5%"),
    ("W102HA", "42-301-36870", 5200, "Wolfcamp A", "To drill", 0, ""),
    ("W102HS", "42-301-36871", 5204, "Wolfcamp XY", "DUC", 0, ""),
    ("W103HS", "42-301-36875", 5019, "Wolfcamp XY", "DUC", 0, ""),
    ("W101HS", "42-301-36868", 5200, "Wolfcamp XY", "To drill", 0.05, GAL + ", ~0.45 mi west, same bench, full overlap: 5%"),
    ("W302HB", "42-301-36874", 5325, "Wolfcamp B", "DUC", 0, ""),
    ("W402HB", "42-301-36872", 5228, "Wolfcamp B", "DUC", 0, ""),
    ("W301HB", "42-301-36869", 5200, "Wolfcamp B", "To drill", 0, ""),
    ("W401HB", "42-301-36867", 5200, "Wolfcamp B", "To drill", 0, "")]}[half]
W = wb["Wells"]
for i, (nm, api, lat, zone, st, hc, pnote) in enumerate(WELLS):
    r = 7 + i; duc = st == "DUC"
    W.cell(r, 3, f"COBRA STATE 53-46 {nm}"); W.cell(r, 4, api); W.cell(r, 5, lat); W.cell(r, 6, WI); W.cell(r, 7, NRI / WI)
    W.cell(r, 9, 0 if duc else DRILL); W.cell(r, 10, COMP); W.cell(r, 11, 0)
    W.cell(r, 14, D(2027, 1) if duc else D(2027, 2)); W.cell(r, 15, D(2027, 5)); W.cell(r, 16, D(2027, 7))
    W.cell(r, 17, hc if hc else "=Inputs!$C$12")
    W.cell(r, 18, 1); W.cell(r, 19, "DUC" if duc else "WIP (drill)")
    lnote = "Enverus permit/drilled lateral" if lat != 5200 else "lateral not in Enverus (surface hole only / drilling): 5,200 ft assumed (1-mile unit)"
    W.cell(r, 20, f"{zone} (seller bench). {st} per teaser p.4 (Enverus {'DUC' if duc else 'drilling / surface only'}). {lnote} {lat:,} ft. "
                  f"ASSUMPTION capex (no AFE): {'$2.4MM completion + facilities' if duc else '$1.6MM drilling (Feb-27) + $2.4MM completion + facilities'}, "
                  f"frac May-27, first sales Jul-27 (teaser: all WIPs online mid-2027). {pnote}".strip())
    W.cell(r, 21, None); W.cell(r, 24, zone)
for r in range(7 + len(WELLS), 17):
    for c in (3, 4, 5, 6, 7, 9, 10, 11, 14, 15, 16, 19, 20, 21, 24): W.cell(r, c, None)
    W.cell(r, 17, "=Inputs!$C$12"); W.cell(r, 18, 1)
netcap = sum(WI * ((0 if w[4] == "DUC" else DRILL) + COMP) for w in WELLS)
I = wb["Inputs"]
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm in the VDR (opens Dec 21). "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
I["B6"] = "Interest offered (Bunker Hill Oil, LLC via TenOaks Energy Advisors)"
I["D10"] = ("Paid at the Jan-27 effective date on top of the net capex; this is the WIP share of the purchase price. Summary C7 "
            "is solved for a 20% IRR (the fund screen); the 4 PDP wells are priced in ../cobra-state-53-46-pdp")
I["D12"] = ("0% fund default. Parent check (Dec 18, 2026, 1.5 mi, no date cutoff): no producer inside the DSU; Oxy's Galapagos 53-2-45 1H "
            "(Wolfcamp XY, 2012, 4,090 ft, 830 lb/ft, 135 MBO, now ~0) runs along the west side: W101HS 5%, W101HA 2.5% (Wells Q). "
            "Oxy's Bagwell / MDJ C27-1 1H (2012 XY) sit end-on to the south and Petro-Hunt's Moccasin / Dimmit (2013-14 XY) to the "
            "north and NE, not beside any deal lateral. The 4 Cobra PDP wells and Viper 53-47 (east) came on in Apr-26 with this program.")
I["C18"] = "Working interest"; I["C19"] = "Permian (TX)"
I["E55"] = {"bs": 4.7, "wc": 5.9}[half]
I["C37"] = D(2027, 1); I["D37"] = "Month 0 = Jan 2027 (effective date; offers due Jan 28, 2027)"
dd_spec = importlib.util.spec_from_file_location("dd", os.path.join(DEAL_DIR, "deal_data.py")); dd = importlib.util.module_from_spec(dd_spec); dd_spec.loader.exec_module(dd)
zones = list(dd.ZONES)
title = {"bs": "Bone Spring", "wc": "Wolfcamp"}[half]
S = wb["Summary"]
S["B2"] = f"Cobra State 53-46 WIPs, {title} half (Petro-Hunt; {' / '.join(zones)}, Loving Co TX): Buy the 40% WI or Not"
S["B3"] = (f"{len(WELLS)} of the 19 work-in-progress wells (10 DUCs + 9 to drill in the unit; the template holds 10 wells, so the WIPs run in "
           f"two models and the 4 PDP wells in a PDP model, combined in ../cobra-state-53-46). 40% WI / 30% NRI. ASSUMPTION capex "
           f"(no AFEs): $2.4MM per DUC, $4.0MM per well to drill (unit total $60MM gross, Davis); net ${netcap/1e6:.2f}MM here. "
           f"First sales Jul-27. One curve per bench on its own offsets, fitted at the 1-mile deal lateral.")
S["F14"] = "Mid-month from Jan 2027"
S["B78"] = "Confirm in the VDR (opens Dec 21) and with Petro-Hunt"
notes = [
    "- Price: none asked (bid date Jan 28, 2027, noon CST); the model solves the premium (% of net capex, paid at the Jan-27 effective date) for a 20% IRR",
    "- Capex: no AFEs. Unit $60MM gross (Davis; seller estimate $64MM) split $2.4MM per DUC / $4.0MM per well to drill; get the AFEs and the JIBs billed to date",
    "- Timing: teaser says all WIPs online mid-2027 with a rig on location; modeled frac May-27, first sales Jul-27",
    "- Status: teaser lists 10 DUCs and 9 drilling / to drill; Enverus also carries a B303HC DUC permit not in the seller list (excluded)",
    "- Water: WOR from the offsets' first 36 months (BS 4.7, WC 5.9 bbl/bbl; Wolfcamp B 9.3); disposal at the Permian default $0.85/bbl, confirm Petro-Hunt's SWD terms",
    "- Pricing: Permian basin defaults (Midland-calibrated oil +$0.75, Waha -$1.00); confirm Loving Co oil and gas marketing in the VDR",
]
for i, t in enumerate(notes): S.cell(79 + i, 2, t)
for r in range(79 + len(notes), 92): S.cell(r, 2, None)
I["B2"] = f"Cobra State 53-46 WIPs, {title} half (Petro-Hunt, {len(WELLS)} wells, Loving Co TX): Non-Op Participation Model Inputs"
I["B11"] = "Type curve multiplier (100% = bench comp base)"
I["B13"] = f"Type curve (1 = {zones[0]} comp base, 2 = Enverus fit-set P50 on our shape)"
W["C19"] = "Net capex, this half (40% of the gross split) ($)"; W["F19"] = netcap; W["G19"] = f"40% of ${netcap/0.4/1e6:.1f}MM gross for these {len(WELLS)} wells; unit total $60MM gross / $24MM net for the 19 WIPs (Davis 2026-12-18; teaser $64MM, Bunker Hill estimate). No AFEs: the per-well split is an assumption"
TC = wb["TypeCurve"]
z1 = dd.ZONES[zones[0]]
TC["B2"] = f"{zones[0]} (zone 1) Type Curves per 10,000 ft lateral (gross 8/8; oil bbl/month, gas Mcf/month; before the child haircut)"
ops = sorted({dd.WELLS[a][7] for a in z1["fit"]})
TC["B3"] = (f"{z1['radius']} comp radius{(' (' + z1['note'] + ')') if z1['note'] else ''}. Enverus Developer API: {zones[0]} horizontals, first prod "
            f"2019-01 to 2025-11 (12+ months), lateral >= 4,000 ft, proppant >= 1,400 lb/ft, lateral midpoint within {z1['radius']} of the "
            f"Cobra State centroid (31.77444, -103.53973): {len(z1['fit'])} wells ({', '.join(o.title() for o in ops)}). Fitted at 5,200 ft "
            "(1-mile offsets direct, 2-mile moved on the lateral rule), then moved to 10,000 ft. Charts at N2 (oil) and N42 (gas); table at H20.")
wb.save(out)
sys.path.insert(0, os.path.join(ROOT, "toolkit"))
import strip
strip.apply(out)
print("filled", out, "net capex", netcap)
