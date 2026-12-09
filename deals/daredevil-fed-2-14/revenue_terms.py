"""Realized pricing, deducts and LOE for the Daredevil Federal 1-4-2-14H (Slawson), from the seller's (Five Points Oil & Gas)
Slawson EnergyLink revenue statements (checks of Sep 15, Oct 15 and Nov 16, 2026: production Jul, Aug and Sep 2026) and JIBs
(Aug, Sep and Oct 2026 invoices), supplied by Davis 2026-12-08. The figures below were read from the statements and typed in by
hand (8/8 property values, as printed); prior-period reversal pairs (Dec-25, Jan-26, Feb-26 gas) net to zero and are left out.
Owner interests on the statements: NRI 0.00054377 and JIB WI 0.00072503 (0.072503%), which confirms the well-list interests as decimals.

Run: python3 revenue_terms.py   (prints the terms and the back-test; make_pdp_data.py imports TERMS / LOE_FIX / NOTES)
"""
# Benchmarks (EIA monthly WTI Cushing / Henry Hub spot, as in deals/papagiorgio PRIOR_PRICES)
BENCH = {"2026-07": (80.46, 2.89), "2026-08": (83.90, 2.78), "2026-09": (97.31, 2.95)}
NRI_STMT = 0.00054377
ONRR_INT = 0.00123068   # ONRR fee / adjustment lines are charged at this decimal, not the NRI

# (well, month): oil_bbl, oil_value, oil_tax, gas_mcf_sales, btu, gas_value, gas_tax, processing, onrr_8_8 (sum of ONRR lines)
STMT = {
    ("1H", "2026-07"): (13563.37, 1033229.04, 103322.89, 21450.58, 1.4919, 88055.60, 2025.71, 28966.10, 60.85 + 537.12 + 267.75 + 2363.33),
    ("2H", "2026-07"): (12582.89, 958538.14, 95853.81, 21594.66, 1.5282, 93875.89, 2133.32, 29216.44, 10.84 + 552.38 + 47.70 + 2430.50),
    ("3H", "2026-07"): (16989.01, 1294187.10, 129418.72, 26191.23, 1.5617, 123470.41, 2727.11, 35685.16, 47.88 + 693.32 + 210.67 + 3050.58),
    ("4H", "2026-07"): (17388.48, 1324617.89, 132461.79, 27639.13, 1.5730, 133042.56, 2933.55, 47928.81, 872.56 + 3839.25),
    ("1H", "2026-08"): (9512.69, 732631.23, 73263.11, 20369.17, 1.4919, 82835.46, 1942.60, 27445.72, 509.55 + 2242.01),
    ("2H", "2026-08"): (1467.29, 113005.10, 11300.50, 2814.93, 1.5295, 12120.91, 281.24, 3800.57, 71.92 + 316.47),
    ("3H", "2026-08"): (17266.42, 1329794.06, 132979.41, 27299.50, 1.5631, 127954.06, 2877.45, 37112.77, 19.07 + 722.51 + 83.90 + 3179.08),
    ("4H", "2026-08"): (16624.75, 1280375.07, 128037.50, 26597.21, 1.5746, 127237.26, 2858.96, 46042.12, 839.43 + 3693.47),
    ("1H", "2026-09"): (555.83, 52109.34, 5210.93, 0.0, 1.0, 0.0, 0.0, 250.00, 14.47 + 8.07 + 35.49),
    ("2H", "2026-09"): (572.85, 53704.97, 5370.49, 0.0, 1.0, 0.0, 0.0, 250.00, 14.47 + 15.70 + 69.07),
    ("3H", "2026-09"): (12738.80, 1194268.87, 119426.90, 19271.16, 1.5648, 106803.19, 2202.75, 26571.75, 4.18 + 549.62 + 18.39 + 2418.32),
    ("4H", "2026-09"): (14491.38, 1358574.12, 135857.42, 22366.66, 1.5761, 126368.07, 2613.49, 39151.87, 752.44 + 9.38 + 3310.76),
}
CHECKS = {"2026-09-15": 2393.94, "2026-10-15": 1800.75, "2026-11-16": 1380.39}   # check totals (owner net), for reference

# JIBs (8/8 gross LOE on the 'BPO INTEREST' cost centers, by invoice month): total LOE, salt water disposal (I771.510) and
# minor well workover / stimulation (I771.525). ACP cost centers (ESPs, cement squeezes, the 2H re-stimulation) are capital, kept out.
JIB = {  # well: [(invoice, total_loe, swd, workover)]
    "1H": [("2026-08", 119566.70, 6668.80 + 58796.24, 1365.00), ("2026-09", 229869.31, 4407.58 + 35.10, 8368.50 + 29420.50 + 89828.11),
           ("2026-10", 49740.74, 76.95 + 12146.19, -8368.50 - 535.00 + 252.00 + 2438.93)],
    "2H": [("2026-08", 102926.45, 6729.50 + 20391.51, 26547.63), ("2026-09", 87158.40, 1197.03 + 35.10, 7240.79 + 1410.00),
           ("2026-10", 98818.14, 430.65, 14730.00 - 1410.00 + 2438.93)],
    "3H": [("2026-08", 182923.29, 9384.39 + 119061.80, 0.0), ("2026-09", 164986.98, 9180.19 + 98429.60, 0.0),
           ("2026-10", 297863.52, 8228.25 + 132921.53, 0.0)],
    "4H": [("2026-08", 183078.88, 9217.02 + 119384.79, 0.0), ("2026-09", 163680.83, 9207.46 + 98429.60, 0.0),
           ("2026-10", 67538.56, 8228.25 + 93.00, 0.0)],
}
ONE_OFF = {"3H": 103077.12}
# Equipment rental (I771.526), by invoice Aug / Sep / Oct 2026: early-life rentals (flowback / ESP period), already falling in Oct.
# Davis 2026-12-08: drop them from the fixed LOE once they come off. Assumed to run RENTAL_MONTHS after the effective date
# (Dec-26 to Feb-27) at the Aug-Oct average, charged net in month 0 (CAPEX_OWED slot), then fixed LOE without rentals.
RENTAL = {"1H": [7468.56 + 17915.95, 496.25 + 25633.83, 7885.50], "2H": [7468.56 + 17915.95, 181.25 + 14415.63, 31326.75],
          "3H": [7468.56 + 33377.20, 181.25 + 40218.33, 0.08 + 23351.12], "4H": [7468.56 + 33377.20, 181.25 + 40218.33, 0.08 + 23351.12]}
RENTAL_MONTHS = 3
# 1H / 2H fixed LOE (without rentals) runs ~$45K vs ~$21K on the 3H / 4H: the excess is contract labor, trucking, repairs and
# IE&C tied to their Jul-Oct 2026 workovers (ESPs, 1H cement squeeze, 2H re-stimulation). Davis 2026-12-09: bring them down to the
# 3H / 4H level once that work winds down. The 1H was already down to ~$36K in Oct; the 2H (~$51K in Oct) is still flowing back
# from its re-frac. Assumed to step down with the rentals: the excess runs the same RENTAL_MONTHS (Dec-26 to Feb-27), net in month 0.
STEP_DOWN = ("1H", "2H")   # Oct-26 contract labor & supervision on the 3H (one invoice line), left out of the recurring fixed LOE
# SWD $/bbl by activity month (SWD line / Enverus water that month): 3H Aug 2.98, Sep 3.27, Oct 3.27; 4H Aug 3.22, Sep 3.27;
# 1H Aug 3.00 -> $3.20/bbl
SWD_PER_BBL = 3.20
APIS = {"1H": "3305310392", "2H": "3305310282", "3H": "3305310393", "4H": "3305310394"}
WH_GAS = {("1H", "2026-07"): 22683, ("2H", "2026-07"): 21783, ("3H", "2026-07"): 27158, ("4H", "2026-07"): 27792,
          ("1H", "2026-08"): 20499, ("2H", "2026-08"): 2829, ("3H", "2026-08"): 27827, ("4H", "2026-08"): 26751,
          ("3H", "2026-09"): 19473, ("4H", "2026-09"): 22521}   # Enverus wellhead gas, Mcf


def terms():
    o_vol = o_val = o_bench = o_tax = 0.0
    g_sales = g_wh = g_val = g_hh = g_tax = g_ded = 0.0
    for (w, m), (ov, oval, otax, gs, btu, gval, gtax, proc, onrr) in STMT.items():
        wti, hh = BENCH[m]
        o_vol += ov; o_val += oval; o_bench += ov * wti; o_tax += otax
        if gs > 0:
            g_sales += gs; g_wh += WH_GAS[(w, m)]; g_val += gval; g_hh += gs * hh; g_tax += gtax
            g_ded += proc + onrr * ONRR_INT / NRI_STMT      # ONRR lines restated at the NRI so they sit in the NRI-borne deduct
    odiff = (o_val - o_bench) / o_vol
    shrink = 1 - g_sales / g_wh
    gdiff = (g_val - g_hh) / g_sales                         # wet gas: liquids are in the gas price ($/sales Mcf vs HH)
    gp = g_ded / g_wh
    otr, gtr = o_tax / o_val, g_tax / g_val
    tax = (o_tax + g_tax) / (o_val + g_val)                  # one rate on all revenue (the engine taxes revenue at one rate)
    return dict(odiff=round(odiff, 2), ogath=0.0, gdiff=round(gdiff, 2), shrink=round(shrink, 4), ngly=0.0, nglp=0.0, gp=round(gp, 2),
                tax1=round(tax, 4), tax2=round(tax, 4), swd=SWD_PER_BBL, roy=1), dict(oil_tax=otr, gas_tax=gtr, oil_price=o_val / o_vol,
                                                                                        gas_price=g_val / g_sales, gas_btu=None)


def loe():
    out = {}
    for w, rows in JIB.items():
        tot = sum(r[1] for r in rows); swd = sum(r[2] for r in rows); wo = sum(r[3] for r in rows)
        rent = sum(RENTAL[w]) / len(rows)
        fixed = (tot - swd - wo - ONE_OFF.get(w, 0.0)) / len(rows)
        out[APIS[w]] = dict(total=tot / len(rows), swd=swd / len(rows), workover=wo / len(rows), fixed_with_rental=fixed, rental=rent,
                            fixed=fixed - rent)
    return out


TERMS, INFO = terms()
LOE = loe()
LEVEL = sum(v["fixed"] for a, v in LOE.items() if a not in {APIS[w] for w in STEP_DOWN}) / (len(APIS) - len(STEP_DOWN))
LOE_FIX = {a: round(LEVEL if a in {APIS[w] for w in STEP_DOWN} else v["fixed"], -2) for a, v in LOE.items()}   # long-run, no rentals
EXCESS = {a: (v["fixed"] - LEVEL if a in {APIS[w] for w in STEP_DOWN} else 0.0) for a, v in LOE.items()}
RENTAL_NET = lambda wi: {a: round((v["rental"] + EXCESS[a]) * RENTAL_MONTHS * wi, 2) for a, v in LOE.items()}   # rentals + 1H/2H excess, net, month 0

if __name__ == "__main__":
    print("terms", TERMS); print("info", {k: (round(v, 4) if v else v) for k, v in INFO.items()})
    for a, v in LOE.items():
        print(a, {k: round(x) for k, x in v.items()})
    # back-test: model net (statement volumes, benchmark prices, these terms) vs statement net, 8/8 at the NRI
    t = TERMS; st = md = 0.0
    for (w, m), (ov, oval, otax, gs, btu, gval, gtax, proc, onrr) in STMT.items():
        wti, hh = BENCH[m]
        st += oval - otax + gval - gtax - proc - onrr * ONRR_INT / NRI_STMT
        wh = WH_GAS.get((w, m), 0.0)
        md += (ov * (wti + t["odiff"]) + wh * (1 - t["shrink"]) * (hh + t["gdiff"])) * (1 - t["tax1"]) - wh * t["gp"]
    print(f"back-test 8/8 net: statements ${st:,.0f}, model ${md:,.0f} ({md / st - 1:+.2%})")
