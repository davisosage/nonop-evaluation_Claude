"""Platform Energy Fund well list 53883: Papagiorgio (4 PDP wells, SM Energy, Howard Co) + Valiant 2-13 (7 DUCs, Double Eagle,
Reagan Co) combined into one package model (Davis, 2026-11-30).

Each deal keeps its own model (deals/papagiorgio, deals/valiant-2-13). This script re-runs both under each price deck with no
price / premium (LibreOffice headless), takes their monthly net cash flows (Papagiorgio: Package R, operating cash flow incl. the
month-0 closing adjustments; Valiant: Package N with the premium set to 0, i.e. capex + operating cash flow), and writes
"Platform 53883 Package Model.xlsx": one timeline from the Dec-2026 closing, a price for each deal (Papagiorgio $, Valiant premium
% of net capex) and live package IRR / MOIC / NPV10 / payout, the max package price for the target IRR, and the deck table.
Re-run after either model changes:  cd toolkit && python3 ../deals/platform-53883/combine.py
"""
import datetime as dt, json, os, shutil, subprocess, sys
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

H = os.path.dirname(os.path.abspath(__file__))
DEALS = os.path.dirname(H)
RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
PAP = os.path.join(DEALS, "papagiorgio", "Papagiorgio Thelma-Louise Permian PDP Model.xlsx")
VAL = os.path.join(DEALS, "valiant-2-13", "Valiant 2-13 Permian Non-Op Model.xlsx")
DECKS = ["Strip", "$65/$3.00", "$75/$3.50", "$85/$4.00"]      # model dropdown values
DLAB = ["$70/$3.25 flat (base)", "$65/$3.00", "$75/$3.50", "$85/$4.00"]   # the Strip slot carries the $70 / $3.25 flat deck (Davis 12/6)
NM = 480
OUT = os.path.join(H, "Platform 53883 Package Model.xlsx")


def recalc(f):
    subprocess.run([sys.executable, RECALC, f, "900"], check=True, capture_output=True)


def pap_flows(deck):
    t = f"/tmp/pap_{DECKS.index(deck)}.xlsx"; shutil.copy(PAP, t)
    wb = openpyxl.load_workbook(t); wb["Summary"]["C5"] = deck; wb["Inputs"]["C11"] = 0; wb.save(t); recalc(t)
    P = openpyxl.load_workbook(t, data_only=True)["Package"]
    d0 = P.cell(6, 2).value
    return d0, [float(P.cell(6 + j, 18).value or 0) for j in range(NM)]


def val_flows(deck):
    t = f"/tmp/val_{DECKS.index(deck)}.xlsx"; shutil.copy(VAL, t)
    wb = openpyxl.load_workbook(t); wb["Summary"]["C6"] = deck; wb["Summary"]["C7"] = 0; wb.save(t); recalc(t)
    w = openpyxl.load_workbook(t, data_only=True); P = w["Package"]
    d0 = P.cell(6, 3).value
    f = [float(P.cell(6 + j, 14).value or 0) for j in range(400)] + [0.0] * (NM - 400)
    return d0, f, float(w["Summary"]["C9"].value)


def pv(flows, r):
    return sum(c / (1 + r) ** (j / 12) for j, c in enumerate(flows))


def main():
    pap, val = {}, {}
    for dk in DECKS:
        d0p, pap[dk] = pap_flows(dk)
        d0v, val[dk], netcap = val_flows(dk)
        print(f"{dk:<10} Papagiorgio max {pv(pap[dk], 0.2):>10,.0f}   Valiant max premium {pv(val[dk], 0.2):>10,.0f} "
              f"({pv(val[dk], 0.2) / netcap:.1%} of net capex)")
    assert d0p == d0v, (d0p, d0v)
    pj = json.load(open(os.path.join(DEALS, "papagiorgio", "deal.json")))
    vj = json.load(open(os.path.join(DEALS, "valiant-2-13", "deal.json")))
    vwb = openpyxl.load_workbook(VAL, data_only=True); vS = vwb["Summary"]
    pwb = openpyxl.load_workbook(PAP, data_only=True); pS = pwb["Summary"]

    wb = openpyxl.Workbook(); S = wb.active; S.title = "Summary"
    M = wb.create_sheet("Monthly"); D = wb.create_sheet("Deals"); OM = wb.create_sheet("Offset Maps")
    B, T, BL = Font(bold=True), Font(bold=True, size=14), Font(color="0000FF", bold=True)
    HF, IF = PatternFill("solid", fgColor="D9E1F2"), PatternFill("solid", fgColor="FFF2CC")
    W = Alignment(wrap_text=True, vertical="top")

    # ---- Monthly
    M["B2"] = "Package monthly cash flow (net to the offered interests), month 0 = Dec 2026 closing"; M["B2"].font = T
    M["B3"] = ("Papagiorgio = PDP model Package R (operating cash flow incl. the month-0 revenue owed since Apr-26 and capex owed); "
               "Valiant = Non-Op model Package N with the premium at 0 (capex + operating cash flow). Values from combine.py for each "
               "deck; the deck and prices on Summary drive columns K:R.")
    M["B3"].alignment = W; M.merge_cells("B3:R3"); M.row_dimensions[3].height = 45
    heads = ["Month", "Date"] + [f"Papagiorgio, {d}" for d in DLAB] + [f"Valiant (before premium), {d}" for d in DLAB] + \
            ["Papagiorgio (deck used)", "Valiant (deck used)", "Package before price", "Price / premium paid", "Package net cash flow",
             "Cumulative", "Discount factor 10% (mid-month)", "Discount factor, target IRR", "Year"]
    for j, h in enumerate(heads):
        c = M.cell(5, 1 + j, h); c.font = B; c.fill = HF; c.alignment = Alignment(wrap_text=True, horizontal="center")
        M.column_dimensions[L(1 + j)].width = 13 if j > 1 else 8
    M.row_dimensions[5].height = 45
    R0, R1 = 6, 6 + NM - 1
    for j in range(NM):
        r = R0 + j
        M.cell(r, 1, j)
        M.cell(r, 2, f"=EDATE(DATE(2026,12,1),A{r})").number_format = "mmm-yy"
        for i, dk in enumerate(DECKS):
            M.cell(r, 3 + i, round(pap[dk][j], 2)).number_format = "#,##0"
            M.cell(r, 7 + i, round(val[dk][j], 2)).number_format = "#,##0"
        M.cell(r, 11, f"=INDEX(C{r}:F{r},Summary!$C$6)")
        M.cell(r, 12, f"=INDEX(G{r}:J{r},Summary!$C$6)")
        M.cell(r, 13, f"=K{r}+L{r}")
        M.cell(r, 14, "=-Summary!$C$11" if j == 0 else 0)
        M.cell(r, 15, f"=M{r}+N{r}")
        M.cell(r, 16, f"=O{r}" if j == 0 else f"=P{r - 1}+O{r}")
        M.cell(r, 17, f"=1/(1.1)^((A{r}+0.5)/12)")
        M.cell(r, 18, f"=1/(1+Summary!$C$12)^(A{r}/12)")
        M.cell(r, 19, f"=INT(A{r}/12)+1")
        for c in range(11, 17):
            M.cell(r, c).number_format = "#,##0"
        M.cell(r, 17).number_format = M.cell(r, 18).number_format = "0.0000"
    M.freeze_panes = "C6"
    rng = lambda c: f"Monthly!${c}${R0}:${c}${R1}"

    # ---- Summary
    S["B2"] = "Platform Energy Fund well list 53883: Papagiorgio PDP + Valiant 2-13 DUCs, combined package"; S["B2"].font = T
    S["B3"] = (f"Papagiorgio: 4 SM Energy Wolfcamp A PDP wells, Howard Co TX (0.305-0.382% WI); buyer pays ${pj['closing']['capex_owed']:,.0f} unpaid "
               f"capex and receives revenue from first production (Apr-26). Valiant 2-13: 7 Double Eagle DUCs, Reagan Co TX (0.413-0.426% WI, "
               f"${vS['C9'].value:,.0f} net capex, none paid); frac Mar-27, first sales Jul-27. Closing / month 0 Dec 2026. Base deck: $70 WTI / "
               f"$3.25 HH flat from Dec-26 (Davis, Dec 6, 2026); Papagiorgio's revenue owed Apr-Nov 26 at actual monthly prices (EIA). Each "
               f"deal's own model holds the detail; this file adds them month by month (combine.py).")
    S["B3"].alignment = W; S.merge_cells("B3:H3"); S.row_dimensions[3].height = 62
    S.column_dimensions["A"].width = 2; S.column_dimensions["B"].width = 52
    for c in "CDEFGH":
        S.column_dimensions[c].width = 15
    S["B5"] = "Inputs"; S["B5"].font = B; S["B5"].fill = HF
    inputs = [
        (6, "Price deck (1 $70/$3.25 flat, 2 $65/$3.00, 3 $75/$3.50, 4 $85/$4.00)", 1, "0", "Picks the deck columns on Monthly"),
        (7, "Papagiorgio price to the seller ($, at closing)", round(pv(pap["Strip"], 0.2)), "$#,##0",
         "Default = its max for a 20% IRR on the $70/$3.25 flat deck"),
        (8, "Valiant premium (% of net capex, at closing)", round(pv(val["Strip"], 0.2) / vS["C9"].value, 4), "0.0%",
         "Default = its max for a 20% IRR on the $70/$3.25 flat deck"),
        (9, "Valiant net capex ($, seller well list)", round(vS["C9"].value, 2), "$#,##0", "Paid on the AFE schedule; in the Valiant cash flow"),
        (10, "Valiant premium ($)", "=C8*C9", "$#,##0", ""),
        (11, "Package price paid at closing ($)", "=C7+C10", "$#,##0", "Papagiorgio price + Valiant premium"),
        (12, "Target IRR", 0.20, "0.0%", "Fund screen"),
    ]
    for r, lab, v, fmt, note in inputs:
        S.cell(r, 2, lab); c = S.cell(r, 3, v); c.number_format = fmt; S.cell(r, 4, note).alignment = W
        if not (isinstance(v, str) and v.startswith("=")):
            c.font = BL; c.fill = IF
    dv = DataValidation(type="list", formula1='"1,2,3,4"'); S.add_data_validation(dv); dv.add("C6")
    S["E6"] = '=CHOOSE(C6,"$70/$3.25 flat","$65/$3.00","$75/$3.50","$85/$4.00")'; S["E6"].font = B
    S["B14"] = "Package results (deck and prices above)"; S["B14"].font = B; S["B14"].fill = HF
    res = [
        (15, "Package IRR", f'=IFERROR((1+IRR({rng("O")},0.01))^12-1,"n/a")', "0.0%", "Monthly cash flows, annualized"),
        (16, "MOIC", f'=SUMIF({rng("O")},">0")/-SUMIF({rng("O")},"<0")', "0.00x", "Total inflows / total outflows"),
        (17, "NPV10 (after the price)", f"=SUMPRODUCT({rng('O')},{rng('Q')})", "$#,##0", "Mid-month from Dec 2026"),
        (18, "Payout (months from closing)", f'=IF(MAX({rng("P")})<0,"never",COUNTIF({rng("P")},"<0"))', "0", "Months with cumulative net cash flow below zero"),
        (19, "Peak cumulative cash out", f"=-MIN({rng('P')})", "$#,##0", "Price + Valiant capex ahead of first sales, less Papagiorgio cash"),
        (20, "Undiscounted net cash flow", f"=SUM({rng('O')})", "$#,##0", ""),
        (22, "Max package price for the target IRR (at closing)", f"=SUMPRODUCT({rng('M')},{rng('R')})", "$#,##0",
         "Paying this in total gives exactly the target IRR on the package"),
        (23, "   Papagiorgio stand-alone max price", f"=SUMPRODUCT({rng('K')},{rng('R')})", "$#,##0", "Ties to its model (Summary C11, base deck)"),
        (24, "   Valiant stand-alone max premium ($)", f"=SUMPRODUCT({rng('L')},{rng('R')})", "$#,##0", ""),
        (25, "   Valiant stand-alone max premium (% of net capex)", "=C24/C9", "0.0%", "Ties to its model (Summary C56, base deck)"),
        (26, "Headroom: max package price - package price paid", "=C22-C11", "$#,##0", "Positive = the package clears the target IRR"),
    ]
    for r, lab, f, fmt, note in res:
        S.cell(r, 2, lab); c = S.cell(r, 3, f); c.number_format = fmt; S.cell(r, 4, note).alignment = W
    HL = PatternFill("solid", fgColor="E2EFDA")            # headline metrics: package IRR and MOIC
    for r in (15, 16):
        S.cell(r, 2).font = S.cell(r, 3).font = Font(bold=True, size=13); S.cell(r, 2).fill = S.cell(r, 3).fill = HL
        S.row_dimensions[r].height = 22
    S["C22"].font = Font(bold=True, size=12)
    # deck table (values from the runs)
    S["B28"] = "Max price for a 20% IRR by deck (values from combine.py runs)"; S["B28"].font = B; S["B28"].fill = HF
    for j, h in enumerate(["Deck", "Package ($)", "Papagiorgio ($)", "Valiant premium ($)", "Valiant premium (% net capex)", "Package IRR at the default prices"]):
        c = S.cell(29, 2 + j, h); c.font = B; c.alignment = Alignment(wrap_text=True)
    S.row_dimensions[29].height = 30
    base_price = pv(pap["Strip"], 0.2) + pv(val["Strip"], 0.2)
    for i, dk in enumerate(DECKS):
        r = 30 + i
        flows = [a + b for a, b in zip(pap[dk], val[dk])]
        flows[0] -= base_price
        irr = irr_annual(flows)
        vals = [DLAB[i], round(pv(pap[dk], .2) + pv(val[dk], .2)), round(pv(pap[dk], .2)), round(pv(val[dk], .2)),
                pv(val[dk], .2) / vS["C9"].value, irr]
        for j, v in enumerate(vals):
            c = S.cell(r, 2 + j, v); c.number_format = ["@", "$#,##0", "$#,##0", "$#,##0", "0.0%", "0.0%"][j]
    S["B35"] = ("Single-deal downsides on the $70/$3.25 flat deck (each deal's own model): Valiant fixed b 1.0 "
                f"{vS['C60'].value:.1%}, b -0.3 {vS['C61'].value:.1%}, +3 mo delay {vS['C62'].value:.1%}, type curve 80% {vS['C63'].value:.1%} "
                f"of net capex; Papagiorgio forecast x0.85 ${pS['C49'].value:,.0f}.")
    S["B35"].alignment = W; S.merge_cells("B35:H35"); S.row_dimensions[35].height = 32
    # annual cash flow
    S["B37"] = "Annual cash flow (deck above)"; S["B37"].font = B; S["B37"].fill = HF
    for j, h in enumerate(["Year (from Dec-26)", "Papagiorgio", "Valiant", "Package before price", "Price paid", "Package net", "Cumulative"]):
        c = S.cell(38, 2 + j, h); c.font = B
    for y in range(1, 16):
        r = 38 + y
        S.cell(r, 2, y)
        for j, col in enumerate("KLMNO"):
            S.cell(r, 3 + j, f"=SUMIF({rng('S')},$B{r},{rng(col)})").number_format = "#,##0"
        S.cell(r, 8, f"=G{r}" if y == 1 else f"=H{r - 1}+G{r}").number_format = "#,##0"
    r = 54
    S.cell(r, 2, "Total (all years)").font = B
    for j, col in enumerate("KLMNO"):
        S.cell(r, 3 + j, f"=SUM({rng(col)})").number_format = "#,##0"
    S["B56"] = "Checks"; S["B56"].font = B; S["B56"].fill = HF
    S["B57"] = "Papagiorgio stand-alone (base deck) ties to its model"
    S["C57"] = f'=IF(AND(C6=1,ABS(C23-{pS["C11"].value:.2f})>1),"CHECK","OK")'
    S["B58"] = "Valiant stand-alone premium (base deck) ties to its model"
    S["C58"] = f'=IF(AND(C6=1,ABS(C25-{vS["C56"].value:.6f})>0.001),"CHECK","OK")'
    S["B59"] = "Formula errors"; S["C59"] = f'=IF(SUMPRODUCT(--ISERROR(Monthly!$A${R0}:$S${R1}))=0,"OK","ERRORS")'
    S["B60"] = "All checks"; S["C60"] = '=IF(AND(C57="OK",C58="OK",C59="OK"),"All checks OK","CHECK")'; S["C60"].font = B

    # ---- Deals
    D["B2"] = "The two deals (detail in each model)"; D["B2"].font = T
    rows = [("", "Papagiorgio Thelma / Louise", "Valiant 2-13"),
            ("Model", os.path.basename(PAP), os.path.basename(VAL)),
            ("Operator / county", "SM Energy / Howard Co TX", "Double Eagle / Reagan Co TX"),
            ("Wells", "4 PDP, Wolfcamp A, ~21,100-21,300 ft, first production Apr-26",
             "7 DUCs: 3 Wolfcamp A, 2 B Upper (B1), 2 B Lower (B2), ~18,800-19,400 ft (amended laterals)"),
            ("Interest", "WI 0.305% / 0.382%; NRI 0.229% / 0.286% (75% lease NRI)", "WI 0.413-0.426%; NRI 75% of WI"),
            ("Capital", f"Unpaid capex ${pj['closing']['capex_owed']:,.0f} paid at closing (month 0)",
             f"Net capex ${vS['C9'].value:,.0f} (gross $65.4MM): 35% at closing, 65% at frac Mar-27 (split assumed)"),
            ("Revenue timing", "Owed from first production Apr-26 (in month 0), then the forecast", "First sales Jul-27"),
            ("Forecast", "Decline per well, b 1.0, matched to the offsets' P50 (60-month cumulative)",
             "Three zone type curves at 5 mi; gas b 1.0, Wolfcamp A gas x0.82 to the offsets' P50"),
            ("Max for 20% IRR, $70/$3.25 flat", f"${pS['C11'].value:,.0f}", f"{vS['C56'].value:.1%} of net capex (${vS['C56'].value * vS['C9'].value:,.0f})"),
            ("Notes", pj.get("notes", ""), vj.get("notes", ""))]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = D.cell(4 + i, 2 + j, v); c.alignment = W
            if i == 0 or j == 0:
                c.font = B
    D.column_dimensions["B"].width = 22; D.column_dimensions["C"].width = 60; D.column_dimensions["D"].width = 60
    D.row_dimensions[13].height = 140

    # ---- Offset Maps
    OM["B2"] = "Offset maps (each deal's Offset Map tab has the well tables)"; OM["B2"].font = T
    for k, (lab, p) in enumerate((("Papagiorgio (Howard Co)", os.path.join(DEALS, "papagiorgio", "offset_map.png")),
                                  ("Valiant 2-13 (Reagan Co)", os.path.join(DEALS, "valiant-2-13", "offset_map.png")))):
        if os.path.exists(p):
            OM.cell(4, 2 + k * 12, lab).font = B
            im = XLImage(p); im.width, im.height = int(im.width * 0.55), int(im.height * 0.55)
            OM.add_image(im, f"{L(2 + k * 12)}5")
    wb.save(OUT)
    recalc(OUT)
    v = openpyxl.load_workbook(OUT, data_only=True)["Summary"]
    print(f"wrote {OUT}: package max ${v['C22'].value:,.0f} (Papagiorgio ${v['C23'].value:,.0f} + Valiant ${v['C24'].value:,.0f}); "
          f"IRR at default prices {v['C15'].value:.1%}; payout {v['C18'].value} months; peak cash out ${v['C19'].value:,.0f}; {v['C60'].value}")
    rec = dict(evaluated=dt.date.today().isoformat(), deal="Platform 53883 package (Papagiorgio PDP + Valiant 2-13 DUCs)",
               type="Package (PDP + WI DUCs)", basin="Permian (TX)", operator="SM Energy / Double Eagle", model=os.path.basename(OUT),
               components=["papagiorgio", "valiant-2-13"], strip="flat 70.00 / 3.25", price_deck="$70 WTI / $3.25 HH flat (Davis 2026-12-06)",
               max_for_20pct_irr=v["C22"].value, papagiorgio_max=v["C23"].value, valiant_max_premium=v["C24"].value,
               valiant_max_premium_pct=v["C25"].value, payout_months=v["C18"].value, peak_cash_out=v["C19"].value)
    dj = os.path.join(H, "deal.json")
    old = json.load(open(dj)) if os.path.exists(dj) else {}
    rec.update({k: old.get(k, d) for k, d in (("decision", "Pending"), ("price_paid", None), ("closed", None), ("notes", ""))})
    json.dump(rec, open(dj, "w"), indent=1)


def irr_annual(flows):
    lo, hi = 0.0, 10.0                  # annual; below 0% the late P&A outflows make the NPV turn negative again
    f = lambda r: sum(c / (1 + r) ** (j / 12) for j, c in enumerate(flows))
    if f(lo) * f(hi) > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        if f(lo) * f(mid) <= 0:
            hi = mid
        else:
            lo = mid
    return mid


if __name__ == "__main__":
    main()
