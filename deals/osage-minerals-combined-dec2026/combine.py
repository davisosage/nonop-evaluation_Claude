"""Combined Osage minerals portfolio (Dec 2026): the Osage 2979 CO package (6 deals) + the OMEF III package (15 deals) in one monthly DCF.
    cd toolkit && python3 ../deals/omef3-minerals-dec2026/combine.py
Each deal keeps its own model. This script re-runs each model's Python engine (engine.py for the four Non-Op Minerals models,
pdp_engine.py for the two PDP models; both tie to their workbooks) with no purchase price, takes the monthly net cash flow from
month 0 = Jan 2027 (the effective date for every deal, Davis), and writes "Osage Combined Minerals Portfolio Model.xlsx":
Summary (a price per deal, live package IRR / MOIC / NPV10 / payout, max package price for a 20% IRR, deck table), Monthly
(combined DCF, formulas), Annual, Deals. Price deck: NYMEX strip 12/11/26 with WTI held at $70 from Dec-27 (Davis 12/14)."""
import datetime as dt, os, sys
import numpy as np, openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as L
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
sys.path.insert(0, os.path.join(os.path.dirname(DEALS), "toolkit"))
import engine as E, pdp_engine as PE
NM = 480
NONOP_A = [("Durdy", "durdy-magnolia-35", "Durdy Magnolia 35 DJ Non-Op Model.xlsx", "Oxy", "Magnolia 35", 5, "Permitted", "Oct-27"),
         ("Kacha", "kacha-mojack-ab27", "Kacha Mojack AB27 DJ Non-Op Model.xlsx", "Chevron", "Mojack AB27", 12, "DUCs", "Apr-27"),
         ("Beets & Padilla", "beets-padilla-windflower", "Beets Padilla Windflower South DJ Non-Op Model.xlsx", "Oxy", "Windflower South", 9, "Permits in process", "Jul-28"),
         ("Vera Sharlene", "vera-sharlene-cartwright", "Vera Sharlene Cartwright DJ Non-Op Model.xlsx", "Bison", "Cartwright 5-61 (24-1-5 to 10)", 6, "PDP (Jul-26), type curve", "Jul-26")]
PDP_A = [("Valin", "valin-clover-29", "Valin Clover 29 DJ PDP Model.xlsx", "Oxy", "Clover 29", 11, "PDP (not yet in pay)", "May-25"),
       ("Calleja", "calleja-whitney", "Calleja Whitney DJ PDP Model.xlsx", "Chevron", "Whitney 02N-16N", 15, "PDP (in pay)", "Nov-24")]
ORDER_A = ["Durdy", "Valin", "Kacha", "Calleja", "Vera Sharlene", "Beets & Padilla"]     # Davis's table order
NONOP_B = [("Huett (Parsnip)", "huett-parsnip", "Huett Parsnip DJ Non-Op Model.xlsx", "Oxy", "Parsnip Fed 20-1 to 20-11HZ", 11, "DUCs", "Jul-27"),
         ("Steinbock (Mountain View)", "steinbock-mountain-view", "Steinbock Mountain View DJ Non-Op Model.xlsx", "Chevron", "Mountain View 01N-24N", 24, "DUC / permitted", "Jul-27"),
         ("OMEF II (Ruh State)", "omef2-ruh-state", "OMEF II Ruh State DJ Non-Op Model.xlsx", "Verdad", "Ruh State 11-12-7", 8, "DUCs", "Oct-27"),
         ("OMEF II (Acacia)", "omef2-acacia", "OMEF II Acacia DJ Non-Op Model.xlsx", "Oxy", "Acacia 17-1 to 17-8HZ + 17-14HZ", 9, "Permitted + 1 PDP", "Jan-28"),
         ("Beckman Johnston (Blacktip)", "beckman-blacktip", "Beckman Johnston Blacktip DJ Non-Op Model.xlsx", "Bison", "Blacktip / Blacktip 4.0", 16, "Permits in process", "Jan-29")]
PDP_B = [("Nelson", "nelson-carson", "Nelson Carson DJ PDP Model.xlsx", "Oxy", "Nelson 35 / Carson 1", 12, "PDP", ""),
       ("Jeff Ford", "jeff-ford-benelli", "Jeff Ford Benelli DJ PDP Model.xlsx", "Bison", "Benelli 7-60", 7, "PDP", ""),
       ("Huett (Dittmer)", "huett-dittmer", "Huett Dittmer DJ PDP Model.xlsx", "Bison", "Dittmer", 14, "PDP", ""),
       ("Steinbock (legacy)", "steinbock-legacy", "Steinbock Legacy DJ PDP Model.xlsx", "Civitas / SM", "Schneider HD, Bernhardt 6G", 4, "PDP (Hansen, Bernhardt 24-1 P&A)", ""),
       ("OMEF II (Barracuda)", "omef2-barracuda", "OMEF II Barracuda DJ PDP Model.xlsx", "Bison", "Barracuda 7-62", 8, "PDP", ""),
       ("OMEF II (CU Downs Fed, WY)", "omef2-cu-downs", "OMEF II CU Downs Fed PRB PDP Model.xlsx", "Devon", "CU Downs Fed", 3, "PDP", ""),
       ("OMEF II (Gracie Fee, WY)", "omef2-gracie-fee", "OMEF II Gracie Fee PRB PDP Model.xlsx", "Anschutz", "Gracie Fee / Riley Fed", 5, "PDP", ""),
       ("Susan Rand", "susan-rand", "Susan Rand DJ PDP Model.xlsx", "Civitas / SM", "Whitetail, Will, Dutch Lake", 28, "PDP", ""),
       ("Thermo Lupton", "thermo-lupton", "Thermo Lupton DJ PDP Model.xlsx", "Oxy", "Thermo, Burge, Carter, Speak, Tedford, FL Greens", 24, "PDP", ""),
       ("Mueller Trust", "mueller-triggerfish", "Mueller Trust Triggerfish DJ PDP Model.xlsx", "Bison", "Triggerfish 7-63", 8, "PDP", "")]
ORDER_B = ["Nelson", "Jeff Ford", "Huett (Dittmer)", "Huett (Parsnip)", "Steinbock (legacy)", "Steinbock (Mountain View)", "OMEF II (Barracuda)",
         "OMEF II (Ruh State)", "OMEF II (Acacia)", "OMEF II (CU Downs Fed, WY)", "OMEF II (Gracie Fee, WY)", "Susan Rand",
         "Beckman Johnston (Blacktip)", "Thermo Lupton", "Mueller Trust"]     # Davis's table order
NONOP = NONOP_A + NONOP_B
PDP = PDP_A + PDP_B
ORDER = ORDER_A + ORDER_B
PKG = {**{x: "Osage 2979 CO" for x in ORDER_A}, **{x: "OMEF III" for x in ORDER_B}}
DECKS = ["Strip", "$65/$3.00", "$75/$3.50", "$85/$4.00"]
DLAB = ["Strip 12/11/26, WTI held at $70 (base)", "$65 / $3.00 flat", "$75 / $3.50 flat", "$85 / $4.00 flat"]


def nonop_flows(path, deck):
    M = E.load_model(path); p = dict(M["glob"], price=0.0, deck=deck)
    f = sum(E.well_cf(M["oil"], M["gas"], w, p, M["strip"], M["zones"]) for w in M["wells"])
    out = np.zeros(NM); out[:len(f)] = f
    return out, M


def pdp_flows(path, deck):
    inp, wells, prices, wb = PE.from_workbook(path)
    wti, hh = PE.price_path(inp, prices, deck)
    R = np.zeros(PE.NM)
    for w in wells: R += PE.well_cf(w, inp, wti, hh)[0]
    out = np.zeros(NM); out[:min(NM, len(R))] = R[:NM]
    return out, wb


def pv(f, r, mid=True):
    t = np.arange(len(f)); return float((f / (1 + r) ** (((t + 0.5) if mid else t) / 12)).sum())


def irr(cf):
    if cf.sum() <= 0: return None
    lo, hi = 0.0, 1.0; t = np.arange(len(cf)); g = lambda r: float((cf / (1 + r) ** t).sum())
    if g(hi) > 0: return None
    for _ in range(200):
        m = (lo + hi) / 2; lo, hi = (m, hi) if g(m) > 0 else (lo, m)
    return (1 + lo) ** 12 - 1


def main():
    flows, meta = {d: {} for d in ORDER}, {}
    for nm, d, f, op, unit, n, st, fp in NONOP + PDP:
        path = os.path.join(DEALS, d, f)
        for dk in DECKS:
            fl, obj = (nonop_flows if (nm, d, f, op, unit, n, st, fp) in NONOP else pdp_flows)(path, dk)
            flows[nm][dk] = fl
        S = openpyxl.load_workbook(path, data_only=True)["Summary"]
        ispdp = (nm, d, f, op, unit, n, st, fp) in PDP
        meta[nm] = dict(dir=d, file=f, op=op, unit=unit, wells=n, status=st, fp=fp, pdp=ispdp,
                        price=float(S["C11"].value if ispdp else S["C56"].value), checks=S["C45" if ispdp else "C77"].value)
    # tie-out: max price for 20% from the flows vs each model's own solve (strip)
    for nm in ORDER:
        f = flows[nm]["Strip"]
        own = meta[nm]["price"]
        mine = pv(f, 0.20, mid=False) if meta[nm]["pdp"] else E.max_price({"glob": None}, None, None) if False else None
        meta[nm]["max20"] = {dk: (pv(flows[nm][dk], 0.20, mid=False) if meta[nm]["pdp"] else bis(flows[nm][dk])) for dk in DECKS}
        print(f"{nm:<16} model max price {own:>10,.0f}   from flows {meta[nm]['max20']['Strip']:>10,.0f}   {meta[nm]['checks']}")
    write(flows, meta)


def bis(f):
    lo, hi = 0.0, max(1.0, f.sum())
    for _ in range(80):
        m = (lo + hi) / 2; c = f.copy(); c[0] -= m; r = irr(c)
        lo, hi = (m, hi) if (r is not None and r >= 0.20) else (lo, m)
    return lo


BLUE = Font(color="0000FF"); B = Font(bold=True); HDR = PatternFill("solid", fgColor="1F3864"); HF = Font(bold=True, color="FFFFFF")
YEL = PatternFill("solid", fgColor="FFF2CC"); thin = Side(style="thin", color="BFBFBF")


def hdr(ws, r, vals, c0=2):
    for k, v in enumerate(vals):
        x = ws.cell(r, c0 + k, v); x.fill = HDR; x.font = HF; x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def write(flows, meta):
    wb = openpyxl.Workbook(); S = wb.active; S.title = "Summary"
    Mo = wb.create_sheet("Monthly"); A = wb.create_sheet("Annual"); Dl = wb.create_sheet("Deals"); Dk = wb.create_sheet("Decks")
    n = len(ORDER); fc = 4           # Monthly: B month #, C date, D.. deal op CF, then total op CF, price, net CF, cum, DF10, DF20
    # ---------------- Monthly
    Mo["B2"] = "Combined monthly cash flow (DCF), net to the buyer, month 0 = Jan 2027 (effective date for every deal)"; Mo["B2"].font = Font(bold=True, size=13)
    Mo["B3"] = ("Deal columns: each model's net operating cash flow (royalty revenue less production taxes and the royalty's share of "
                "gas G&P) on the base deck, from its own engine (ties to its workbook). Purchase prices from Summary are paid in month 0.")
    cols = ["Month #", "Date"] + ORDER + ["Package op. CF", "Purchase price", "Net cash flow", "Cumulative", "DF 10% (mid-month)", "DF 20%"]
    hdr(Mo, 5, cols)
    tot_c = fc + n; pr_c, net_c, cum_c, d10_c, d20_c = tot_c + 1, tot_c + 2, tot_c + 3, tot_c + 4, tot_c + 5
    for j in range(NM):
        r = 6 + j; y, m = 2027 + j // 12, j % 12 + 1
        Mo.cell(r, 2, j); Mo.cell(r, 3, dt.datetime(y, m, 1)).number_format = "mmm-yy"
        for k, nm in enumerate(ORDER):
            Mo.cell(r, fc + k, round(float(flows[nm]["Strip"][j]), 4)).number_format = "#,##0.00"
        Mo.cell(r, tot_c, f"=SUM({L(fc)}{r}:{L(fc + n - 1)}{r})").number_format = "#,##0.00"
        Mo.cell(r, pr_c, "=-Summary!$D$13" if j == 0 else 0).number_format = "#,##0"
        Mo.cell(r, net_c, f"={L(tot_c)}{r}+{L(pr_c)}{r}").number_format = "#,##0.00"
        Mo.cell(r, cum_c, f"={L(net_c)}{r}" + (f"+{L(cum_c)}{r - 1}" if j else "")).number_format = "#,##0"
        Mo.cell(r, d10_c, f"=1/(1+Summary!$D$9)^(({L(2)}{r}+0.5)/12)").number_format = "0.0000"
        Mo.cell(r, d20_c, f"=1/1.2^({L(2)}{r}/12)").number_format = "0.0000"
    last = 6 + NM - 1
    rng = lambda c: f"Monthly!${L(c)}$6:${L(c)}${last}"
    for c in range(2, d20_c + 1): Mo.column_dimensions[L(c)].width = 13
    Mo.freeze_panes = "D6"
    # ---------------- Summary
    S["B2"] = "Osage Combined Minerals Portfolio (Dec 2026): Osage 2979 CO (6 deals) + OMEF III (15 deals), DJ Basin CO + Powder River WY"; S["B2"].font = Font(bold=True, size=14)
    S["B3"] = ("Effective date Jan 1, 2027 for every deal (Davis). Deck: NYMEX strip of Dec 11, 2026 (CME), WTI held at $70 from the month "
               "the strip reaches $70 (Dec-27 on), HH on the strip. No asking prices given: each deal's price defaults to its max price "
               "for a 20% IRR (blue cells; type a bid to test).")
    S["B3"].alignment = Alignment(wrap_text=True); S.merge_cells("B3:J3"); S.row_dimensions[3].height = 45
    S["B5"] = "Package"; S["B5"].font = B
    lines = [("Discount rate (NPV)", 0.10, "0%"), ("Target IRR", 0.20, "0%"), ("Package IRR (annualized, monthly)", f"=IFERROR((1+IRR({rng(net_c)},0.015))^12-1,\"n/a\")", "0.0%"),
             ("Package purchase price ($, sum of deals)", f"=SUM(D{17}:D{16 + n})", "$#,##0"), ("MOIC", f"=SUMIF({rng(net_c)},\">0\")/-SUMIF({rng(net_c)},\"<0\")", "0.00x"),
             ("NPV10 at the prices ($)", f"=SUMPRODUCT({rng(net_c)},{rng(d10_c)})", "$#,##0"), ("PV10 of operating cash flow, before price ($)", f"=SUMPRODUCT({rng(tot_c)},{rng(d10_c)})", "$#,##0"),
             ("Max package price for a 20% IRR ($)", f"=SUMPRODUCT({rng(tot_c)},{rng(d20_c)})", "$#,##0"),
             ("Payout (months from Jan-27)", f"=IFERROR(MATCH(TRUE,INDEX({rng(cum_c)}>=0,0),0)-1,\"Not reached\")", "0"),
             ("Undiscounted net cash ($)", f"=SUM({rng(net_c)})", "$#,##0")]
    order_rows = {}
    for k, (lab, v, fmt) in enumerate(lines):
        r = 8 + k if k < 2 else 8 + k
        S.cell(r, 2, lab); x = S.cell(r, 4, v); x.number_format = fmt
        if k < 2: x.font = BLUE
        order_rows[lab] = r
    # fix references: D9 = discount (row 8?) -> place explicitly
    S["B8"], S["D8"] = "Discount rate (NPV)", 0.10; S["B9"].value = None
    # rebuild cleanly with explicit rows
    for r in range(8, 20):
        for c in (2, 3, 4): S.cell(r, c).value = None
    rows = [(8, "Target IRR", 0.20, "0%"), (9, "Discount rate (NPV)", 0.10, "0%"),
            (10, "Package IRR (annualized from monthly)", f"=IFERROR((1+IRR({rng(net_c)},0.015))^12-1,\"n/a\")", "0.0%"),
            (11, "MOIC", f"=IFERROR(SUMIF({rng(net_c)},\">0\")/-SUMIF({rng(net_c)},\"<0\"),\"n/a\")", "0.00\"x\""),
            (12, "NPV10 at the prices ($)", f"=SUMPRODUCT({rng(net_c)},{rng(d10_c)})", "$#,##0"),
            (13, "Package purchase price ($, sum of the deal prices below)", f"=SUM(D18:D{17 + n})", "$#,##0"),
            (14, "Max package price for a 20% IRR ($)", f"=SUMPRODUCT({rng(tot_c)},{rng(d20_c)})", "$#,##0"),
            (15, "Payout (months from Jan-27)", f"=IFERROR(MATCH(TRUE,INDEX({rng(cum_c)}>=0,0),0)-1,\"Not reached\")", "0")]
    for r, lab, v, fmt in rows:
        S.cell(r, 2, lab); x = S.cell(r, 4, v); x.number_format = fmt
        if r in (8, 9): x.font = BLUE
    hdr(S, 17, ["Deal", "Operator / unit", "Price ($), blue = input", "Max price 20% IRR ($)", "PV10 op. CF ($)", "Deal IRR at price",
                "Undiscounted net op. CF ($)", "Status / first prod", "Model"])
    for k, nm in enumerate(ORDER):
        r = 18 + k; c = fc + k; mt = meta[nm]
        S.cell(r, 2, nm); S.cell(r, 3, f"[{PKG[nm]}] {mt['op']}, {mt['unit']} ({mt['wells']} wells)")
        x = S.cell(r, 4, round(mt["max20"]["Strip"])); x.font = BLUE; x.fill = YEL; x.number_format = "$#,##0"
        S.cell(r, 5, f"=SUMPRODUCT({rng(c)},{rng(d20_c)})").number_format = "$#,##0"
        S.cell(r, 6, f"=SUMPRODUCT({rng(c)},{rng(d10_c)})").number_format = "$#,##0"
        S.cell(r, 7, f"=IFERROR((1+IRR(Deals!{L(3 + k)}$6:{L(3 + k)}${last},0.015))^12-1,\"n/a\")").number_format = "0.0%"
        S.cell(r, 8, f"=SUM({rng(c)})").number_format = "$#,##0"
        S.cell(r, 9, mt['status'] + (f"; first prod {mt['fp']}" if mt['fp'] else "")); S.cell(r, 10, f"deals/{mt['dir']}/{mt['file']}")
    r = 18 + n; S.cell(r, 2, "Package").font = B
    for c, f in ((4, f"=SUM(D18:D{r - 1})"), (5, f"=D14"), (6, f"=SUM(F18:F{r - 1})"), (8, f"=SUM(H18:H{r - 1})")):
        x = S.cell(r, c, f); x.number_format = "$#,##0"; x.font = B
    S.cell(r, 7, "=D10").number_format = "0.0%"
    na = len(ORDER_A)
    for j, (lab, a, b) in enumerate((("  Osage 2979 CO subtotal", 18, 17 + na), ("  OMEF III subtotal", 18 + na, 17 + n))):
        rr = r + 1 + j; S.cell(rr, 2, lab).font = Font(italic=True)
        for c in (4, 5, 6, 8):
            x = S.cell(rr, c, f"=SUM({L(c)}{a}:{L(c)}{b})"); x.number_format = "$#,##0"; x.font = Font(italic=True)
    r += 2
    # deck table (values from the engines)
    r0 = r + 3; S.cell(r0 - 1, 2, "Max price for a 20% IRR by price deck ($, from each model's engine)").font = B
    hdr(S, r0, ["Deal"] + DLAB)
    for k, nm in enumerate(ORDER + ["Package"]):
        S.cell(r0 + 1 + k, 2, nm)
        for j, dk in enumerate(DECKS):
            v = sum(meta[x]["max20"][dk] for x in ORDER) if nm == "Package" else meta[nm]["max20"][dk]
            S.cell(r0 + 1 + k, 3 + j, round(v)).number_format = "$#,##0"
    S.cell(r0 + len(ORDER) + 3, 2, "Package max price on a deck = the sum of the deal max prices (each deal's cash flow cleared at 20% on its own).").font = Font(italic=True)
    notes = ["Notes",
             "- Combines the Osage 2979 CO minerals package (deals/osage-2979-co-minerals: Durdy, Valin, Kacha, Calleja, Vera Sharlene, Beets & Padilla) and the OMEF III minerals package (deals/omef3-minerals-dec2026: 15 deals). Each deal's cash flow comes from its own model's engine; nothing is re-forecast here.",
             "- Same basis for both: effective Jan 1, 2027 (month 0), NYMEX strip 12/11/26 with WTI held at $70 from Dec-27, HH strip; flat-deck columns use each model's own engine.",
             "- Osage 2979: Clover 29 (Valin) not yet in pay; Calleja's stub decimal implies ~2.4% royalty on 1.25 NMA in the 972.15-ac Whitney unit (Dec 14) - modelled at the stub decimal, possible underpayment is upside.",
             "- OMEF III: Parsnip DSU 1,280 ac assumed; Blacktip zones / positions assumed (one modern Bison curve, 4-mile wells 0.85x, first prod Jan-29); Triggerfish / Barracuda declines on modern long-history offsets (Dec 14 re-check); WY PDP only.",
             "- Package max price = sum of the deal max prices (each deal cleared at 20% on its own); the Summary IRR line is the IRR of the combined cash flow at the prices in column D."]
    for k, t in enumerate(notes):
        x = S.cell(r0 + len(ORDER) + 5 + k, 2, t); x.font = B if k == 0 else Font()
    S.column_dimensions["B"].width = 44; S.column_dimensions["C"].width = 38
    for c in "DEFGH": S.column_dimensions[c].width = 17
    S.column_dimensions["I"].width = 30; S.column_dimensions["J"].width = 60
    # ---------------- Deals (per-deal net CF incl. its own price, for the deal IRRs)
    Dl["B2"] = "Per-deal net cash flow at its Summary price (price paid in month 0)"; Dl["B2"].font = B
    hdr(Dl, 5, ["Month #"] + ORDER)
    for j in range(NM):
        r = 6 + j; Dl.cell(r, 2, j)
        for k in range(n):
            Dl.cell(r, 3 + k, f"=Monthly!{L(fc + k)}{r}" + (f"-Summary!$D${18 + k}" if j == 0 else "")).number_format = "#,##0.00"
    for c in range(2, 3 + n): Dl.column_dimensions[L(c)].width = 15
    # ---------------- Annual
    A["B2"] = "Annual net cash flow (calendar years, base deck)"; A["B2"].font = B
    hdr(A, 4, ["Year"] + ORDER + ["Package op. CF", "Purchase price", "Net cash flow", "Cumulative"])
    for yk in range(NM // 12):
        r = 5 + yk; y = 2027 + yk; A.cell(r, 2, y)
        a, b = 6 + 12 * yk, 6 + 12 * yk + 11
        for k in range(n + 3):
            c = fc + k if k < n else (tot_c, pr_c, net_c)[k - n]
            A.cell(r, 3 + k, f"=SUM(Monthly!{L(c)}{a}:{L(c)}{b})").number_format = "#,##0"
        A.cell(r, 3 + n + 3, f"={L(2 + n + 3)}{r}" + (f"+{L(3 + n + 3)}{r - 1}" if yk else "")).number_format = "#,##0"
    for c in range(2, 8 + n): A.column_dimensions[L(c)].width = 14
    # ---------------- Decks (strip deck used)
    Dk["B2"] = "Base deck: NYMEX strip of Dec 11, 2026 (CME settlements, read in Chrome 12/14), WTI held at $70 once it reaches $70; HH on the strip"
    Dk["B2"].font = B
    import strip as ST
    tr, sp = ST.read(os.path.join(os.path.dirname(DEALS), "prices", "deck_2026-12-11_wti70.csv")); price, ly, fl = ST.deck(sp, tr)
    tr0, sp0 = ST.read(os.path.join(os.path.dirname(DEALS), "prices", "strip_2026-12-11.csv"))
    hdr(Dk, 4, ["Month", "NYMEX WTI settle", "Deck WTI", "HH (strip)"])
    for j in range(72):
        m = f"{2027 + j // 12}-{j % 12 + 1:02d}"; r = 5 + j
        Dk.cell(r, 2, dt.datetime(2027 + j // 12, j % 12 + 1, 1)).number_format = "mmm-yy"
        Dk.cell(r, 3, sp0.get(m, (None,))[0]); Dk.cell(r, 4, price(m)[0]); Dk.cell(r, 5, price(m)[1])
    Dk.cell(78, 2, f"After Dec {ly}: held flat at WTI ${fl[0]:.2f} / HH ${fl[1]:.3f}")
    out = os.path.join(H, "Osage Combined Minerals Portfolio Model.xlsx"); wb.save(out); print("wrote", out)


if __name__ == "__main__":
    main()
