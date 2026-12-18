"""Cobra State 53-46 package (Bunker Hill Oil's 40% WI / 30% NRI, Petro-Hunt, Loving Co TX): 4 PDP wells + 19 WIPs, combined.
The 19 WIPs run in two Non-Op models (the template holds 10 wells): ../cobra-state-53-46-bs (9 Bone Spring wells) and
../cobra-state-53-46-wc (10 Wolfcamp wells); the 4 producers in ../cobra-state-53-46-pdp. This script re-runs each model under
every deck with no price / premium (LibreOffice headless), takes the monthly net cash flows (PDP: Package R, operating cash flow;
Non-Op: Package N with the premium at 0, i.e. capex + operating cash flow) and writes "Cobra State 53-46 Package Model.xlsx":
one timeline from the Jan-2027 effective date, a price for each piece, live package IRR / MOIC / NPV10 / payout, the max package
price for the target IRR and a deck table (pattern: ../platform-53883/combine.py).  Run: cd toolkit && python3 ../deals/cobra-state-53-46/combine.py"""
import datetime as dt, json, os, shutil, subprocess, sys
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
PDP = os.path.join(DEALS, "cobra-state-53-46-pdp", "Cobra State 53-46 PDP Permian PDP Model.xlsx")
BS = os.path.join(DEALS, "cobra-state-53-46-bs", "Cobra State 53-46 Bone Spring Permian Non-Op Model.xlsx")
WC = os.path.join(DEALS, "cobra-state-53-46-wc", "Cobra State 53-46 Wolfcamp Permian Non-Op Model.xlsx")
DECKS = ["Strip", "$65/$3.00", "$75/$3.50", "$85/$4.00"]
DLAB = ["NYMEX strip Dec 17, 2026 (base)", "$65 / $3.00 flat", "$75 / $3.50 flat", "$85 / $4.00 flat"]
NM = 400
OUT = os.path.join(H, "Cobra State 53-46 Package Model.xlsx")
recalc = lambda f: subprocess.run([sys.executable, RECALC, f, "900"], check=True, capture_output=True)
pv = lambda fl, r: sum(c / (1 + r) ** (j / 12) for j, c in enumerate(fl))


def pdp_flows(deck):
    t = f"/tmp/cobra_pdp_{DECKS.index(deck)}.xlsx"; shutil.copy(PDP, t)
    wb = openpyxl.load_workbook(t); wb["Summary"]["C5"] = deck; wb["Inputs"]["C11"] = 0; wb.save(t); recalc(t)
    P = openpyxl.load_workbook(t, data_only=True)["Package"]
    return P.cell(6, 2).value, [float(P.cell(6 + j, 18).value or 0) for j in range(NM)]


def nonop_flows(path, deck, tag):
    t = f"/tmp/cobra_{tag}_{DECKS.index(deck)}.xlsx"; shutil.copy(path, t)
    wb = openpyxl.load_workbook(t); wb["Summary"]["C6"] = deck; wb["Summary"]["C7"] = 0; wb.save(t); recalc(t)
    w = openpyxl.load_workbook(t, data_only=True); P = w["Package"]
    return P.cell(6, 3).value, [float(P.cell(6 + j, 14).value or 0) for j in range(NM)], float(w["Summary"]["C9"].value)


def irr_annual(fl):
    f = lambda r: sum(c / (1 + r) ** (j / 12) for j, c in enumerate(fl))
    lo, hi = 0.0, 20.0
    if f(lo) * f(hi) > 0: return None
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (lo, mid) if f(lo) * f(mid) <= 0 else (mid, hi)
    return mid


def main():
    pdp, bs, wc = {}, {}, {}
    for dk in DECKS:
        d0, pdp[dk] = pdp_flows(dk); d1, bs[dk], ncb = nonop_flows(BS, dk, "bs"); d2, wc[dk], ncw = nonop_flows(WC, dk, "wc")
        assert d0 == d1 == d2, (d0, d1, d2)
        print(f"{dk:<10} PDP {pv(pdp[dk], .2):>12,.0f}  BS premium {pv(bs[dk], .2):>12,.0f}  WC premium {pv(wc[dk], .2):>12,.0f}")
    netcap = ncb + ncw
    pS = openpyxl.load_workbook(PDP, data_only=True)["Summary"]
    bS = openpyxl.load_workbook(BS, data_only=True)["Summary"]; wS = openpyxl.load_workbook(WC, data_only=True)["Summary"]
    p50 = json.load(open(os.path.join(DEALS, "cobra-state-53-46-pdp", "p50_case.json")))
    p50max = float(p50["Max price for a 20% IRR"])

    wb = openpyxl.Workbook(); S = wb.active; S.title = "Summary"
    M = wb.create_sheet("Monthly"); D = wb.create_sheet("Pieces"); OM = wb.create_sheet("Offset Maps")
    B, T, BL = Font(bold=True), Font(bold=True, size=14), Font(color="0000FF", bold=True)
    HF, IF = PatternFill("solid", fgColor="D9E1F2"), PatternFill("solid", fgColor="FFF2CC")
    W = Alignment(wrap_text=True, vertical="top")
    # ---- Monthly
    M["B2"] = "Package monthly cash flow (net to the 40% WI / 30% NRI), month 0 = Jan 2027 effective date"; M["B2"].font = T
    M["B3"] = ("PDP = PDP model Package R (operating cash flow); Bone Spring / Wolfcamp WIPs = Non-Op model Package N with the premium at 0 "
               "(capex + operating cash flow). Values from combine.py for each deck; the deck and prices on Summary drive columns S:Z.")
    M["B3"].alignment = W; M.merge_cells("B3:Z3"); M.row_dimensions[3].height = 40
    heads = (["Month", "Date"] + [f"PDP, {d}" for d in DECKS] + [f"BS WIPs, {d}" for d in DECKS] + [f"WC WIPs, {d}" for d in DECKS] +
             ["PDP (deck used)", "BS WIPs (deck used)", "WC WIPs (deck used)", "Package before price", "Price paid", "Package net cash flow",
              "Cumulative", "DF 10% (mid-month)", "DF target IRR", "Year"])
    for j, h in enumerate(heads):
        c = M.cell(5, 1 + j, h); c.font = B; c.fill = HF; c.alignment = Alignment(wrap_text=True, horizontal="center")
        M.column_dimensions[L(1 + j)].width = 12 if j > 1 else 8
    M.row_dimensions[5].height = 45
    R0, R1 = 6, 6 + NM - 1
    for j in range(NM):
        r = R0 + j; M.cell(r, 1, j); M.cell(r, 2, f"=EDATE(DATE(2027,1,1),A{r})").number_format = "mmm-yy"
        for i, dk in enumerate(DECKS):
            M.cell(r, 3 + i, round(pdp[dk][j], 2)); M.cell(r, 7 + i, round(bs[dk][j], 2)); M.cell(r, 11 + i, round(wc[dk][j], 2))
        M.cell(r, 15, f"=INDEX(C{r}:F{r},Summary!$C$6)"); M.cell(r, 16, f"=INDEX(G{r}:J{r},Summary!$C$6)")
        M.cell(r, 17, f"=INDEX(K{r}:N{r},Summary!$C$6)"); M.cell(r, 18, f"=O{r}+P{r}+Q{r}")
        M.cell(r, 19, "=-Summary!$C$12" if j == 0 else 0); M.cell(r, 20, f"=R{r}+S{r}")
        M.cell(r, 21, f"=T{r}" if j == 0 else f"=U{r - 1}+T{r}")
        M.cell(r, 22, f"=1/(1.1)^((A{r}+0.5)/12)"); M.cell(r, 23, f"=1/(1+Summary!$C$13)^(A{r}/12)"); M.cell(r, 24, f"=INT(A{r}/12)+1")
        for c in range(3, 22): M.cell(r, c).number_format = "#,##0"
        M.cell(r, 22).number_format = M.cell(r, 23).number_format = "0.0000"
    M.freeze_panes = "C6"
    rng = lambda c: f"Monthly!${c}${R0}:${c}${R1}"
    # ---- Summary
    S["B2"] = "Cobra State 53-46 unit (Petro-Hunt, Loving Co TX): Bunker Hill Oil's 40% WI / 30% NRI, 4 PDP + 19 WIPs, combined"; S["B2"].font = T
    S["B3"] = ("Sale via TenOaks Energy Advisors; VDR opens Dec 21, offers due Jan 28, 2027 (noon CST); effective date Jan 1, 2027 = month 0. "
               "PDP: 4 wells on since Apr-26 (1st BS, 2nd BS, Wolfcamp A, Wolfcamp B), own-history declines. WIPs: 10 DUCs + 9 to drill, "
               f"6 benches, one type curve per bench on its own offsets, $60MM gross / ${netcap / 1e6:.1f}MM net capex (per-well split assumed; "
               "no AFEs), first sales Jul-27. Base deck: NYMEX strip Dec 17, 2026. Each piece's model holds the detail; this file adds them "
               "month by month (combine.py).")
    S["B3"].alignment = W; S.merge_cells("B3:H3"); S.row_dimensions[3].height = 75
    S.column_dimensions["A"].width = 2; S.column_dimensions["B"].width = 54
    for c in "CDEFGH": S.column_dimensions[c].width = 16
    S["B5"] = "Inputs"; S["B5"].font = B; S["B5"].fill = HF
    inputs = [
        (6, "Price deck (1 strip, 2 $65/$3.00, 3 $75/$3.50, 4 $85/$4.00)", 1, "0", "Picks the deck columns on Monthly"),
        (7, "PDP price ($, at the effective date)", round(pv(pdp["Strip"], .2)), "$#,##0", "Default = its max for a 20% IRR on the strip (own-history fit)"),
        (8, "WIP premium, Bone Spring ($)", round(pv(bs["Strip"], .2)), "$#,##0", "Default = its max for a 20% IRR on the strip"),
        (9, "WIP premium, Wolfcamp ($)", round(pv(wc["Strip"], .2)), "$#,##0", "Default = its max for a 20% IRR on the strip"),
        (10, "WIP net capex ($, in the WIP cash flows)", round(netcap), "$#,##0", "40% of $60MM gross; paid on the assumed schedule"),
        (12, "Package price paid ($)", "=C7+C8+C9", "$#,##0", "What we bid for the 40% WI (PDP + WIPs); capex is on top"),
        (13, "Target IRR", 0.20, "0.0%", "Fund screen"),
    ]
    for r, lab, v, fmt, note in inputs:
        S.cell(r, 2, lab); c = S.cell(r, 3, v); c.number_format = fmt; S.cell(r, 4, note).alignment = W
        if not (isinstance(v, str) and v.startswith("=")): c.font = BL; c.fill = IF
    dv = DataValidation(type="list", formula1='"1,2,3,4"'); S.add_data_validation(dv); dv.add("C6")
    S["E6"] = '=CHOOSE(C6,"Strip","$65/$3.00","$75/$3.50","$85/$4.00")'; S["E6"].font = B
    S["B15"] = "Package results (deck and prices above)"; S["B15"].font = B; S["B15"].fill = HF
    res = [
        (16, "Package IRR", f'=IFERROR((1+IRR({rng("T")},0.01))^12-1,"n/a")', "0.0%", "Monthly cash flows, annualized"),
        (17, "MOIC", f'=SUMIF({rng("T")},">0")/-SUMIF({rng("T")},"<0")', "0.00x", "Total inflows / total outflows"),
        (18, "NPV10 (after the price)", f"=SUMPRODUCT({rng('T')},{rng('V')})", "$#,##0", "Mid-month from Jan 2027"),
        (19, "Payout (months from the effective date)", f'=IF(MAX({rng("U")})<0,"never",COUNTIF({rng("U")},"<0"))', "0", ""),
        (20, "Peak cumulative cash out", f"=-MIN({rng('U')})", "$#,##0", "Price + WIP capex ahead of first sales, less PDP cash"),
        (21, "Undiscounted net cash flow", f"=SUM({rng('T')})", "$#,##0", ""),
        (23, "Max package price for the target IRR", f"=SUMPRODUCT({rng('R')},{rng('W')})", "$#,##0", "Paying this in total gives exactly the target IRR"),
        (24, "   PDP stand-alone max price", f"=SUMPRODUCT({rng('O')},{rng('W')})", "$#,##0", "Ties to the PDP model (Summary C11, strip)"),
        (25, "   Bone Spring WIPs max premium", f"=SUMPRODUCT({rng('P')},{rng('W')})", "$#,##0", ""),
        (26, "   Wolfcamp WIPs max premium", f"=SUMPRODUCT({rng('Q')},{rng('W')})", "$#,##0", ""),
        (27, "   WIP max premium, % of net capex", "=(C25+C26)/C10", "0.0%", ""),
        (28, "Headroom: max package price - price paid", "=C23-C12", "$#,##0", "Positive = the package clears the target IRR"),
    ]
    for r, lab, f, fmt, note in res:
        S.cell(r, 2, lab); c = S.cell(r, 3, f); c.number_format = fmt; S.cell(r, 4, note).alignment = W
    for r in (16, 17, 23):
        S.cell(r, 2).font = S.cell(r, 3).font = Font(bold=True, size=13); S.cell(r, 2).fill = S.cell(r, 3).fill = PatternFill("solid", fgColor="E2EFDA")
    S["B30"] = "Max price for a 20% IRR by deck (values from combine.py runs)"; S["B30"].font = B; S["B30"].fill = HF
    for j, h in enumerate(["Deck", "Package ($)", "PDP ($)", "BS WIPs premium ($)", "WC WIPs premium ($)", "WIP premium (% net capex)"]):
        c = S.cell(31, 2 + j, h); c.font = B; c.alignment = Alignment(wrap_text=True)
    S.row_dimensions[31].height = 30
    deck_rows = []
    for i, dk in enumerate(DECKS):
        r = 32 + i; a, b_, c_ = pv(pdp[dk], .2), pv(bs[dk], .2), pv(wc[dk], .2); deck_rows.append((dk, a + b_ + c_, a, b_, c_))
        for j, v in enumerate([DLAB[i], round(a + b_ + c_), round(a), round(b_), round(c_), (b_ + c_) / netcap]):
            S.cell(r, 2 + j, v).number_format = ["@", "$#,##0", "$#,##0", "$#,##0", "$#,##0", "0.0%"][j]
    S["B37"] = ("Cases on the strip (each piece's own model): PDP offsets-P50 case (qa / Da / b fitted to the anchored offset P50, "
                f"p50_case.py) ${p50max:,.0f} vs ${pS['C11'].value:,.0f} on the own-history fit. WIP max premium (% of net capex): BS / WC fixed b 1.0 "
                f"{bS['C60'].value:.0%} / {wS['C60'].value:.0%}; +3 mo delay {bS['C62'].value:.0%} / {wS['C62'].value:.0%}; type curve 80% "
                f"{bS['C63'].value:.0%} / {wS['C63'].value:.0%}; 15% child haircut {bS['C64'].value:.0%} / {wS['C64'].value:.0%}; $65/$3.00 "
                f"{bS['C58'].value:.0%} / {wS['C58'].value:.0%}.")
    S["B37"].alignment = W; S.merge_cells("B37:H37"); S.row_dimensions[37].height = 60
    S["B39"] = "Annual cash flow (deck above)"; S["B39"].font = B; S["B39"].fill = HF
    for j, h in enumerate(["Year (from Jan-27)", "PDP", "BS WIPs", "WC WIPs", "Package before price", "Price paid", "Package net"]):
        S.cell(40, 2 + j, h).font = B
    for y in range(1, 16):
        r = 40 + y; S.cell(r, 2, y)
        for j, col in enumerate("OPQRST"):
            S.cell(r, 3 + j, f"=SUMIF({rng('X')},$B{r},{rng(col)})").number_format = "#,##0"
    S["B57"] = "Checks"; S["B57"].font = B; S["B57"].fill = HF
    S["B58"] = "PDP stand-alone (strip) ties to its model"; S["C58"] = f'=IF(AND(C6=1,ABS(C24-{pS["C11"].value:.2f})>1000),"CHECK","OK")'
    S["B59"] = "BS premium (strip) within 2% of its model (the model pays each well's premium in its drilling month, Feb-27 for wells to drill; the package pays it all at the effective date)"; S["C59"] = f'=IF(AND(C6=1,ABS(C25/({ncb}*{bS["C56"].value:.6f})-1)>0.02),"CHECK","OK")'
    S["B60"] = "WC premium (strip) within 2% of its model (same timing difference)"; S["C60"] = f'=IF(AND(C6=1,ABS(C26/({ncw}*{wS["C56"].value:.6f})-1)>0.02),"CHECK","OK")'
    S["B61"] = "Formula errors"; S["C61"] = f'=IF(SUMPRODUCT(--ISERROR(Monthly!$A${R0}:$X${R1}))=0,"OK","ERRORS")'
    S["B62"] = "All checks"; S["C62"] = '=IF(AND(C58="OK",C59="OK",C60="OK",C61="OK"),"All checks OK","CHECK")'; S["C62"].font = B
    # ---- Pieces
    D["B2"] = "The three pieces (detail in each model)"; D["B2"].font = T
    rows = [("", "PDP (4 wells)", "WIPs, Bone Spring (9)", "WIPs, Wolfcamp (10)"),
            ("Model", os.path.basename(PDP), os.path.basename(BS), os.path.basename(WC)),
            ("Wells", "B103HS (1st BS), B203HS (2nd BS), W104HA (WC A), W403HB (WC B); ~5,050-5,110 ft; first production Apr-26",
             "1st BS: B101HS, B102HC, B102HS, B101HC; 2nd BS: B201HS, B202HS, B200HS; 3rd BS: B301HC, B301HS",
             "WC A: W103HA, W101HA, W102HA; WC XY ('HS'): W102HS, W103HS, W101HS; WC B: W302HB, W402HB, W301HB, W401HB"),
            ("Interest", "40% WI / 30% NRI (75% lease NRI)", "40% WI / 30% NRI", "40% WI / 30% NRI"),
            ("Capital", "None (producing)", f"${ncb:,.0f} net (5 DUCs x $2.4MM, 4 to drill x $4.0MM gross; assumed)",
             f"${ncw:,.0f} net (5 DUCs x $2.4MM, 5 to drill x $4.0MM gross; assumed)"),
            ("Forecast", "Own-history hyperbolic per well (7 months; b from the offsets' median shape); offsets-P50 case alongside",
             "Zone curves: 1st BS (38 wells, 10 mi), 2nd BS (21), 3rd BS (17); fitted at 5,200 ft",
             "Zone curves: WC A (56 wells), WC XY (50), WC B (19); fitted at 5,200 ft"),
            ("Max for 20% IRR, strip", f"${pS['C11'].value:,.0f}", f"{bS['C56'].value:.0%} of net capex (${bS['C10'].value:,.0f})",
             f"{wS['C56'].value:.0%} of net capex (${wS['C10'].value:,.0f})")]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = D.cell(4 + i, 2 + j, v); c.alignment = W
            if i == 0 or j == 0: c.font = B
    D.column_dimensions["B"].width = 22
    for c in "CDE": D.column_dimensions[c].width = 48
    OM["B2"] = "Offset maps (each model's Offset Map tab has the well tables)"; OM["B2"].font = T
    for k, (lab, p) in enumerate((("Bone Spring offsets", os.path.join(DEALS, "cobra-state-53-46-bs", "offset_map.png")),
                                  ("Wolfcamp offsets", os.path.join(DEALS, "cobra-state-53-46-wc", "offset_map.png")))):
        if os.path.exists(p):
            OM.cell(4, 2 + k * 12, lab).font = B
            im = XLImage(p); im.width, im.height = int(im.width * 0.55), int(im.height * 0.55); OM.add_image(im, f"{L(2 + k * 12)}5")
    wb.save(OUT); recalc(OUT)
    v = openpyxl.load_workbook(OUT, data_only=True)["Summary"]
    print(f"wrote {OUT}: package max ${v['C23'].value:,.0f} (PDP ${v['C24'].value:,.0f} + BS ${v['C25'].value:,.0f} + WC ${v['C26'].value:,.0f}); "
          f"IRR at default prices {v['C16'].value:.1%}; MOIC {v['C17'].value:.2f}; payout {v['C19'].value} mo; peak cash out ${v['C20'].value:,.0f}; {v['C62'].value}")
    rec = dict(evaluated=dt.date.today().isoformat(), deal="Cobra State 53-46 package (Bunker Hill 40% WI: 4 PDP + 19 WIPs)",
               type="Package (PDP + WI WIPs)", basin="Permian (TX)", operator="PETRO-HUNT", model=os.path.basename(OUT),
               components=["cobra-state-53-46-pdp", "cobra-state-53-46-bs", "cobra-state-53-46-wc"], strip="2026-12-17", effective="2027-01",
               asking_price=0.0, max_for_20pct_irr=v["C23"].value, pdp_max=v["C24"].value, pdp_max_p50_case=p50max,
               wip_max_premium=v["C25"].value + v["C26"].value, wip_max_premium_pct=v["C27"].value, wip_net_capex=netcap,
               package_irr=v["C16"].value, moic=v["C17"].value, payout_months=v["C19"].value, peak_cash_out=v["C20"].value,
               deck_table=[dict(deck=a, package=b, pdp=c, bs=d, wc=e) for a, b, c, d, e in deck_rows])
    dj = os.path.join(H, "deal.json"); old = json.load(open(dj)) if os.path.exists(dj) else {}
    rec.update({k: old.get(k, d) for k, d in (("decision", "Pending"), ("price_paid", None), ("closed", None),
                ("notes", "Bids due Jan 28, 2027 (TenOaks). Component rows: cobra-state-53-46-pdp / -bs / -wc."))})
    json.dump(rec, open(dj, "w"), indent=1)


if __name__ == "__main__":
    main()
