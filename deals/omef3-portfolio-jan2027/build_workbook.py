"""Builds 'OMEF III Portfolio Valuation.xlsx' from portfolio.json (run portfolio_value.py first)."""
import json, os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
H = os.path.dirname(os.path.abspath(__file__))
d = json.load(open(os.path.join(H, "portfolio.json")))
lst = pd.read_excel(os.path.join(H, "raw", "OMEFIII_Assets_12.7.2026.xlsx"), dtype={"API": str})
lst["k"] = lst.API.fillna("").str.strip().str.zfill(14).str[:10]
import sys; sys.path.insert(0, H); from portfolio_config import EXCLUDE_LEASES
lst = lst[~lst.LEASE.isin(EXCLUDE_LEASES)]
fit = {w["api"]: w for w in json.load(open(os.path.join(H, "pdp_fit.json")))["wells"]}
import importlib.util
s = importlib.util.spec_from_file_location("pd_", os.path.join(H, "pdp_data.py")); pdd = importlib.util.module_from_spec(s); s.loader.exec_module(pdd)

F = "Arial"; B = Font(name=F, bold=True); N = Font(name=F); T = Font(name=F, bold=True, size=14); I = Font(name=F, italic=True, color="555555")
BLUE = Font(name=F, color="0000FF"); HDR = PatternFill("solid", fgColor="1F3864"); HF = Font(name=F, bold=True, color="FFFFFF")
TOT = PatternFill("solid", fgColor="D9E1F2"); thin = Side(style="thin", color="999999")
USD = '$#,##0;($#,##0);"-"'; PCT = '0.0%;(0.0%);"-"'; NUM1 = '#,##0.0;(#,##0.0);"-"'; IPCT = '0.000000"%"'
wb = Workbook()

def header(ws, r, cols, widths=None):
    for c, h in enumerate(cols, 1):
        x = ws.cell(r, c, h); x.font = HF; x.fill = HDR; x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[r].height = 42
    if widths:
        for c, w in enumerate(widths, 1): ws.column_dimensions[L(c)].width = w

# ------------------------------------------------------------------ Asset Detail (one row per listed asset)
ad = wb.active; ad.title = "Asset Detail"
A = {a["key"]: a for a in d["assets"]}; SP = {x["api"]: x for x in d["specs"]}; Z = {(z["lease"], z["well"]): z for z in d["zero"]}
cols = ["Deal Name", "Project", "Lease", "Well", "API (as listed)", "Operator", "Res Cat (list)", "Res Cat (valued)", "WI (%)", "NRI (%)",
        "Zone", "Lateral (ft)", "Method", "PV0 ($)", "PV8 ($)", "PV10 ($)", "PV12 ($)", "PV15 ($)", "PV20 ($)",
        "Net oil (bbl)", "Net gas (Mcf)", "Next-12-mo cash flow ($)", "Notes"]
header(ad, 4, cols, [22, 10, 20, 20, 17, 22, 9, 9, 10, 11, 12, 9, 34, 11, 11, 11, 11, 11, 11, 11, 12, 12, 70])
ad["A1"] = "OMEF III portfolio: remaining value by asset"; ad["A1"].font = T
ad["A2"] = "Effective 1/1/2027; flat $70.00 WTI / $3.25 HH; mid-month discounting. Values are outputs of the PDP model and type-curve engine (portfolio_value.py). WI / NRI in percent, as listed."; ad["A2"].font = I
from revenue_terms import REALIZED as REAL, WELL_GROUP, TERMS, backtest
import portfolio_value as PV
mult0 = {a for a, v in pdd.OVERRIDES.items() if v.get("mult") == 0}
r = 5
for _, x in lst.sort_values(["DEAL_NAME", "RES_CAT", "LEASE", "WELL_NO"]).iterrows():
    key = "4900579263" if x.LEASE == "RILEY FED" else x.k
    a = A.get(key); sp = SP.get(key); z = Z.get((x.LEASE, x.WELL_NO))
    nri = (x.APO_WI * 0.8) if x.LEASE == "TORCH FEDS" else x.APO_NRI
    note = ""
    if x.RES_CAT == "1PDP" and key in fit:
        f = fit[key]; zone = pdd.SUBJECT[key][5]; lat = pdd.SUBJECT[key][1]
        method = "PDP: hyperbolic fit to own history (PDP model)"
        if key in mult0: note = "Inactive / shut in (few producing days in the last 6 reported months): no value; confirm status with the operator. "
        if key in REAL: note = f"Pricing, deducts and taxes from the {WELL_GROUP[key][1]} revenue statements (Jul-Nov 2026 checks), not basin defaults. "
        if key == "3306105494": note = "Oil set to the offsets' P50 (12 months, loose fit), carried from the Nov 24 package. "
        cat = "1PDP"
    elif sp and x.LEASE == "RILEY FED":
        zone, lat, cat = sp["zone"], sp["lat"], "1PDP"
        method = "Producing (Anschutz statements), not yet in Enverus: Torch Feds Mowry type curve from first production Jun 2026"
        note = ("Listed 1PDP with no API. Anschutz statements show it producing (Aug 13,749 / Sep 12,778 bbl gross, decimal 0.00004058), "
                "matching curve months 3-4; not in Enverus yet. Lateral 9,567 ft from its sister Riley Fed 16 MH (49-005-79267). ")
    elif sp:
        zone, lat, cat = sp["zone"], sp["lat"], sp["cat"]
        method = f"Type curve: {sp['curve']} moved to the lateral; first production {'Jan 2028' if cat == '2DUC' else 'Jan 2029'}"
        if x.LEASE == "ACACIA" and x.WELL_NO == "17-1HZ": note = "Permit lateral 21,792 ft exceeds the well's 18,294 ft MD: 10,500 ft used (sibling laterals). "
        if x.LEASE == "TORCH FEDS": note = "Non-op WI 0.04%, NRI 0.032% (0.04% x 80%, per Davis). Net D&C 3 months before first production: " + ("$14.13MM gross (Anschutz Overtime Fed MH AFE, Nov 2026). " if zone == "MOWRY" else "$12.0MM gross (assumed). ")
        if x.LEASE == "SLUICE" and x.WELL_NO.endswith("2TH"): note = "Enverus: permit expired (Rockies Resources); valued as a 3PUD per Davis. "
    else:
        zone, lat, cat, method = (z or {}).get("zone", ""), (z or {}).get("lat", None), "None", "Not valued"
        note = (z or {}).get("reason", "") + "."
    vals = [x.DEAL_NAME, x.PROJECT, x.LEASE, x.WELL_NO, str(x.API).strip() if isinstance(x.API, str) else "(blank)", x.OPERATOR, x.RES_CAT, cat,
            x.APO_WI, None if pd.isna(nri) else nri, (zone or "").title(), lat, method]
    for c, v in enumerate(vals, 1): ad.cell(r, c, v).font = N
    for c, k in enumerate(["pv0", "pv8", "pv10", "pv12", "pv15", "pv20", "net_oil", "net_gas", "cf12"], 14):
        ad.cell(r, c, round(a[k], 2) if a else 0).font = N
    ad.cell(r, 23, note.strip()).font = N
    ad.cell(r, 9).number_format = IPCT; ad.cell(r, 10).number_format = IPCT; ad.cell(r, 12).number_format = "#,##0"
    for c in range(14, 20): ad.cell(r, c).number_format = USD
    for c in (20, 21): ad.cell(r, c).number_format = '#,##0;(#,##0);"-"'
    ad.cell(r, 22).number_format = USD
    r += 1
last = r - 1
ad.cell(r, 1, "Total").font = B
for c in range(14, 23):
    if c == 23: continue
    x = ad.cell(r, c, f"=SUM({L(c)}5:{L(c)}{last})"); x.font = B; x.number_format = ad.cell(5, c).number_format
for c in range(1, 23): ad.cell(r, c).fill = TOT
ad.freeze_panes = "E5"; ad.auto_filter.ref = f"A4:W{last}"
AD = f"'Asset Detail'!"

# ------------------------------------------------------------------ Summary (formulas over Asset Detail)
sm = wb.create_sheet("Summary", 0)
sm["A1"] = "Osage Manka Energy Fund III: portfolio value"; sm["A1"].font = T
sm["A2"] = "Effective date 1/1/2027. Flat $70.00/bbl WTI and $3.25/MMBtu HH. Remaining value = PV of net cash flow to the fund's interest from 1/1/2027 (mid-month). Totals sum the 'Asset Detail' tab."; sm["A2"].font = I
sm["A3"] = "Discount rate for the 'by deal' table"; sm["A3"].font = B
sm["E3"] = "PV10"; sm["E3"].font = BLUE; sm["E3"].fill = PatternFill("solid", fgColor="FFFF00")
sm["F3"] = "Type PV0, PV8, PV10, PV12, PV15 or PV20"; sm["F3"].font = I
cols = ["Deal Name", "Producing wells", "DUC wells", "3PUD wells", "Not valued", "PDP value ($)", "DUC value ($)", "3PUD value ($)", "Total value ($)", "% of portfolio",
        "PV0 ($)", "PV10 ($)", "PV20 ($)", "Net oil (MBO)", "Net gas (MMcf)", "Next-12-mo cash flow ($)"]
header(sm, 5, cols, [24, 10, 9, 9, 9, 14, 13, 13, 14, 10, 14, 14, 14, 11, 11, 14])
deals = sorted(lst.DEAL_NAME.unique())
pvcol = f'MATCH($E$3&" ($)",{AD}$N$4:$S$4,0)'
for i, dn in enumerate(deals):
    r = 6 + i; sm.cell(r, 1, dn).font = N
    rng = lambda c: f"{AD}${c}$5:${c}${last}"
    sm.cell(r, 2, f'=COUNTIFS({rng("A")},$A{r},{rng("H")},"1PDP")')
    sm.cell(r, 3, f'=COUNTIFS({rng("A")},$A{r},{rng("H")},"2DUC")')
    sm.cell(r, 4, f'=COUNTIFS({rng("A")},$A{r},{rng("H")},"3PUD")')
    sm.cell(r, 5, f'=COUNTIFS({rng("A")},$A{r},{rng("H")},"None")')
    for c, cat in ((6, "1PDP"), (7, "2DUC"), (8, "3PUD")):
        sm.cell(r, c, f'=SUMPRODUCT(({rng("A")}=$A{r})*({rng("H")}="{cat}")*INDEX({AD}$N$5:$S${last},0,{pvcol}))')
    sm.cell(r, 9, f"=SUM(F{r}:H{r})"); sm.cell(r, 10, f"=IF($I${6+len(deals)}=0,0,I{r}/$I${6+len(deals)})")
    sm.cell(r, 11, f'=SUMIFS({rng("N")},{rng("A")},$A{r})'); sm.cell(r, 12, f'=SUMIFS({rng("P")},{rng("A")},$A{r})'); sm.cell(r, 13, f'=SUMIFS({rng("S")},{rng("A")},$A{r})')
    sm.cell(r, 14, f'=SUMIFS({rng("T")},{rng("A")},$A{r})/1000'); sm.cell(r, 15, f'=SUMIFS({rng("U")},{rng("A")},$A{r})/1000'); sm.cell(r, 16, f'=SUMIFS({rng("V")},{rng("A")},$A{r})')
tr = 6 + len(deals)
sm.cell(tr, 1, "Total portfolio").font = B
for c in range(2, 17):
    x = sm.cell(tr, c, f"=SUM({L(c)}6:{L(c)}{tr-1})"); x.font = B
for r in range(6, tr + 1):
    for c in range(1, 17):
        x = sm.cell(r, c); x.font = B if r == tr else N
        x.number_format = {10: PCT, 14: NUM1, 15: NUM1}.get(c, USD if c >= 6 else "0")
        if r == tr: x.fill = TOT; x.border = Border(top=thin)
sm.cell(tr + 1, 1, "Columns F:J follow the discount rate in E3; K:M are fixed at PV0 / PV10 / PV20.").font = I
# headline block
hr = tr + 3
sm.cell(hr, 1, "Headline").font = B
lines = [("Total portfolio PV10", f"=SUM({AD}P5:P{last})", USD), ("  Producing (PDP)", f'=SUMIFS({AD}P5:P{last},{AD}H5:H{last},"1PDP")', USD),
         ("  DUC (first production Jan 2028)", f'=SUMIFS({AD}P5:P{last},{AD}H5:H{last},"2DUC")', USD),
         ("  3PUD (first production Jan 2029)", f'=SUMIFS({AD}P5:P{last},{AD}H5:H{last},"3PUD")', USD),
         ("Undiscounted (PV0)", f"=SUM({AD}N5:N{last})", USD), ("Net reserves (MBOE, gas at 6:1)", f"=(SUM({AD}T5:T{last})+SUM({AD}U5:U{last})/6)/1000", NUM1),
         ("Next-12-month cash flow", f"=SUM({AD}V5:V{last})", USD), ("PV10 / next-12-month cash flow", f"=B{hr+1}/B{hr+7}", '0.0"x"')]
for i, (lab, fml, fmt) in enumerate(lines):
    sm.cell(hr + 1 + i, 1, lab).font = N; x = sm.cell(hr + 1 + i, 2, fml); x.number_format = fmt; x.font = B if i == 0 else N
sm.freeze_panes = "B6"

# ------------------------------------------------------------------ Sensitivities (engine outputs)
se = wb.create_sheet("Sensitivities", 1)
se["A1"] = "Sensitivities (portfolio total)"; se["A1"].font = T
se["A2"] = "Each case re-runs the PDP engine and the type-curve engine (portfolio_value.py); values are model outputs, not formulas."; se["A2"].font = I
header(se, 4, ["Price deck (WTI / HH, flat)", "PV0 ($)", "PV8 ($)", "PV10 ($)", "PV12 ($)", "PV15 ($)", "PV20 ($)"], [44, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14])
for i, (k, v) in enumerate(d["grid"].items()):
    r = 5 + i; se.cell(r, 1, k + (" (base)" if k == "$70 / $3.25" else "")).font = B if k == "$70 / $3.25" else N
    for c, p in enumerate(["pv0", "pv8", "pv10", "pv12", "pv15", "pv20"], 2):
        x = se.cell(r, c, round(v[p])); x.number_format = USD; x.font = B if k == "$70 / $3.25" else N
r0 = 5 + len(d["grid"]) + 2
se.cell(r0, 1, "Scenario cases at $70 / $3.25 unless named").font = B
header(se, r0 + 1, ["Case", "PV0 ($)", "PV8 ($)", "PV10 ($)", "PV12 ($)", "PV15 ($)", "PV20 ($)", "PV10 change vs base"])
base10 = sum(x["pv10"] for x in d["sens"]["$70 / $3.25 (base)"].values())
for i, (k, v) in enumerate(d["sens"].items()):
    r = r0 + 2 + i; se.cell(r, 1, k).font = N
    for c, p in enumerate(["pv0", "pv8", "pv10", "pv12", "pv15", "pv20"], 2):
        x = se.cell(r, c, round(sum(y[p] for y in v.values()))); x.number_format = USD; x.font = N
    x = se.cell(r, 8, f"=IF(D${r0+2+2}=0,0,D{r}/D${r0+2+2}-1)"); x.number_format = PCT
r1 = r0 + 2 + len(d["sens"]) + 2
se.cell(r1, 1, "PV10 by Deal Name and case").font = B
names = list(d["sens"].keys())
header(se, r1 + 1, ["Deal Name"] + names)
for i, dn in enumerate(deals):
    r = r1 + 2 + i; se.cell(r, 1, dn).font = N
    for c, k in enumerate(names, 2):
        x = se.cell(r, c, round(d["sens"][k].get(dn, {}).get("pv10", 0))); x.number_format = USD; x.font = N
rt = r1 + 2 + len(deals); se.cell(rt, 1, "Total").font = B
for c in range(2, 2 + len(names)):
    x = se.cell(rt, c, f"=SUM({L(c)}{r1+2}:{L(c)}{rt-1})"); x.number_format = USD; x.font = B; x.fill = TOT
se.cell(rt + 2, 1, "Notes").font = B
notes = ["PDP forecast -15% / +15%: every producing well's forecast volumes scaled (PDP model forecast multiplier).",
         f"PDP downside: the {len(d['down_changed'])} oil or gas streams forecast above their offsets' anchored P50 over the full overlap are re-declined from their actual anchor to match it (same method as the Nov 24 package).",
         "DUC / 3PUD timing: first production moved 6 or 12 months later than Davis's 12/31/2027 (DUC) and 12/31/2028 (3PUD).",
         "Risked cases scale each DUC / 3PUD well's cash flow (capex included for the Torch Feds WI) by the factor shown."]
for i, t in enumerate(notes): se.cell(rt + 3 + i, 1, t).font = N
se.freeze_panes = "B5"

# ------------------------------------------------------------------ Type Curves
tc = wb.create_sheet("Type Curves")
tc["A1"] = "Type curves for the DUC / 3PUD wells (per 10,000 ft lateral)"; tc["A1"].font = T
tc["A2"] = "Built with toolkit/build_tc.py on Enverus offsets (production through Sep 2026): multi-phase, oil and gas fitted separately, b fitted on the data, 7% terminal decline. Each well's curve is moved to its permit lateral on the lateral rule (months 1-3 shaped, EUR linear)."; tc["A2"].font = I
header(tc, 4, ["Group / zone", "Used for", "Offsets in fit", "With 24+ months", "Radius", "Oil EUR (MBO)", "Oil b", "Gas EUR (MMcf)", "Gas b", "Notes"], [30, 38, 10, 10, 9, 11, 8, 12, 8, 70])
rows = []
def one(group, label, used, note=""):
    s_ = json.load(open(os.path.join(H, "tc", group, "tc_summary.json")))
    rows.append((label, used, s_["wells"], s_["long_wells"], "5 mi", s_["oil"]["eur"] / 1000, s_["oil"]["b"], s_["gas"]["eur"] / 1000, s_["gas"]["b"], note))
def zones(group, used, notes):
    for z in json.load(open(os.path.join(H, "tc", group, "tc_zones.json")))["zones"]:
        rows.append((f"{group} / {z['name']}", used[z["zone"] - 1], z["wells"], z["long_wells"], z["radius"], z["oil"]["eur"] / 1000, z["oil"]["b"], z["gas"]["eur"] / 1000, z["gas"]["b"], (z["note"] + "; " if z["note"] else "") + notes[z["zone"] - 1]))
one("mountain-view", "Mountain View: Niobrara A/B/C", "10_STEINBOCK: 10 DUC + 12 3PUD (Chevron)", "Fitted at 15,000 ft (deal laterals 14,700-16,900 ft; six 3PUDs at ~10,800 ft); 8 offsets of 12,500+ ft used directly, the rest moved to 15,000 ft. EUR shown per 10,000 ft. Oxy / Chevron 2019-2024 wells near Windsor.")
one("ruh-state", "Ruh State: Niobrara A/B/C", "11_OMEF II MINERALS: 8 DUC (Verdad)", "Only 5 of 21 offsets have 24+ months (2024-25 Purcell / Whitetail Fed wells): b less certain.")
zones("acacia", ["11_OMEF II MINERALS: 5 Niobrara 3PUD (Oxy)", "11_OMEF II MINERALS: 3 Codell 3PUD (Oxy)"], ["", "gas b near the 2.0 cap; older (2019) Oxy Codell completions dominate the 10-mile set"])
one("sluice", "Sluice: Turner", "11_OMEF II MINERALS: 2 3PUD")
zones("torch-feds", ["11_OMEF II MINERALS: Torch Feds 14 MH (WI) and Riley Fed 15 MH (producing)", "11_OMEF II MINERALS: Torch Feds 15 NH (WI)"],
      ["only 16 months in the mean; gas b near the 2.0 cap", "only 18 months in the mean; oil b 1.5 (young Anschutz wells)"])
for i, row_ in enumerate(rows):
    for c, v in enumerate(row_, 1):
        x = tc.cell(5 + i, c, v); x.font = N
        x.number_format = {6: '#,##0', 7: '0.00', 8: '#,##0', 9: '0.00'}.get(c, "General")
r = 5 + len(rows) + 1
tc.cell(r, 1, "Zones not valued (Torch Feds, WI 0.04%)").font = B
for i, t in enumerate(["Parkman 13 PH: 3 Parkman wells with 12+ months within 20 mi (15.8-18.9 mi, one temporarily abandoned); the zone rule needs 6.",
                       "Shannon 15 SH: 1 Shannon well within 20 mi (Kaya Fed, 14.3 mi, 2019).",
                       "Sussex 16 SXH: no Sussex well with 12+ months within 20 mi (3 Ballard wells at 19-20 mi came online Mar-Jun 2026).",
                       "Muddy 14 MDH: no Muddy horizontal within 20 mi."]):
    tc.cell(r + 1 + i, 1, t).font = N

# ------------------------------------------------------------------ Assumptions
asm = wb.create_sheet("Assumptions")
asm["A1"] = "Assumptions and sources"; asm["A1"].font = T
asm.column_dimensions["A"].width = 34; asm.column_dimensions["B"].width = 120
items = [
 ("Effective date", "1/1/2027 (Davis). Cash flow from Jan 2027; mid-month discounting, annual rates."),
 ("Prices", "Flat $70.00/bbl WTI and $3.25/MMBtu HH, every month (Davis). Sensitivities $60/$2.75 to $80/$3.75."),
 ("Interests", "WI and NRI from Davis's OMEF III list (12/7/2026), in percent (0.144782 = 0.144782%), converted to decimals in the engine. Torch Feds NRI = 0.04% x 80% = 0.032% (Davis)."),
 ("Producing wells", "113 wells (Sullivan's 10 removed per Davis), all matching deals/pdp-package-jan2027 (same APIs and interests). Each well's oil and gas fitted with a modified hyperbolic decline (b fitted, 7% terminal) on its Enverus history through Sep 2026, forecast from the fitted anchor; offset check vs same-zone offsets within 5 mi (OMEF III Portfolio PDP Model.xlsx, engine ties, All checks OK)."),
 ("Sullivan", "The 10 Sullivan wells (SM Energy, 11_OMEF II MINERALS) are on the list but were included by mistake (Davis, 12/7/2026): removed from the valuation."),
 ("Inactive producers", "Will Trust 6-62-10-3230B2 had few producing days in their last 6 reported months: no value (multiplier 0), as in the Nov 24 package. Confirm status with SM."),
 ("DUC timing", "First production Jan 2028 (Davis: producing 12/31/2027)."),
 ("3PUD timing", "First production Jan 2029 (Davis: producing 12/31/2028)."),
 ("Riley Fed 15 MH", "Listed 1PDP with no API and not yet in Enverus, but producing on the Anschutz statements (Aug 2026 13,749 bbl, Sep 12,778 bbl gross; decimal 0.00004058). Valued as producing on the Torch Feds Mowry curve from first production Jun 2026 (the statement months match curve months 3-4), at its sister Riley Fed 16 MH's 9,567 ft lateral."),
 ("Not valued", "Huett / Parsnip Fed 11 DUCs (NRI blank; Davis: leave at zero); Gravity (EOG, 4) and HLR 3769-17-8 (Finley, 3) 3PUDs (NRI 0); Torch Feds Parkman, Shannon, Sussex and Muddy wells (too few offsets for a type curve)."),
 ("Sluice", "Valued as 3PUDs at the listed NRI (Davis), although Enverus shows the 2TH permit expired and the 1TH pending (EMEP II)."),
 ("Statement terms", "Wells paid on Davis's revenue statements (Oxy, Bison IV, Anschutz, Petro-Hunt; checks Jul-Nov 2026; every check ties) use their statement group's realized terms in the PDP model (Wells p_* columns, blue; revenue_terms.py, calibration/calibrate.py): " + "; ".join(f"{g}: oil {t['odiff']:+.2f} to WTI (net of oil transport), residue {1 - t['shrink']:.0%} of wellhead at HH {t['gdiff']:+.2f}, NGL {t['ngly']:.0f} bbl/MMcf at {t['nglp']:.0%} of WTI, G&P ${t['gp']:.2f}/Mcf, taxes {t['tax1']:.1%}" for g, t in TERMS.items()) + ". Back-test at each month's actual prices: " + ", ".join(f"{g} {m / s_ - 1:+.1%}" for g, s_, m in backtest()) + " vs the statements."),
 ("Pricing and costs", f"Wells without statements: the model's basin defaults, recalibrated on the statements (Dec 2026). DJ: oil {PV.P_DJ['odiff']:+.2f}, gas {PV.P_DJ['gdiff']:+.2f}, {PV.P_DJ['shrink']:.0%} shrink, {PV.P_DJ['ngly']:.0f} bbl/MMcf NGL at {PV.P_DJ['nglp']:.0%} of WTI, G&P ${PV.P_DJ['gp']:.2f}/Mcf, {PV.P_DJ['tax1']:.0%} taxes. PRB: oil {PV.P_PRB['odiff']:+.2f}, gas {PV.P_PRB['gdiff']:+.2f}, {PV.P_PRB['shrink']:.0%} shrink, {PV.P_PRB['ngly']:.0f} bbl/MMcf at {PV.P_PRB['nglp']:.0%} of WTI, G&P ${PV.P_PRB['gp']:.2f}/Mcf, {PV.P_PRB['tax1']:.1%} taxes. Royalty and mineral interests bear their NRI share of gas gathering / processing (as on every statement) but no oil transport or LOE (Inputs C43 = 1)."),
 ("Torch Feds WI costs", "Its share of deducts, LOE ($8,500/well/month fixed + variable, PRB defaults), P&A ($175,000 8/8) and D&C 3 months before first production: Mowry $14.13MM gross (Anschutz Overtime Fed 4676-35-14-15 MH AFE, Nov 2026), Niobrara $12.0MM gross (assumed). Both are negative at PV10 at 0.04% WI."),
 ("Economic limit", "A well stops the first month its 8/8 operating cash flow at an 80% lease NRI is not positive (royalty wells too, since the operator plugs them). 40-year cap."),
 ("Laterals", "Enverus permit laterals. Acacia 17-1HZ permit lateral (21,792 ft) exceeds its 18,294 ft MD: 10,500 ft used."),
 ("Sources", "Enverus Developer API (well headers, offsets, monthly production and producing days through Sep 2026, pulled Nov 24 and Dec 7, 2026); Davis's OMEF III asset list (OMEFIII_Assets_12.7.2026.xlsx). Files: deals/omef3-portfolio-jan2027 in davisosage/nonop-evaluation_Claude."),
]
for i, (k, v) in enumerate(items):
    asm.cell(3 + i, 1, k).font = B; x = asm.cell(3 + i, 2, v); x.font = N; x.alignment = Alignment(wrap_text=True, vertical="top")
    asm.cell(3 + i, 1).alignment = Alignment(vertical="top")
out = os.path.join(H, "OMEF III Portfolio Valuation.xlsx"); wb.save(out); print(out)
