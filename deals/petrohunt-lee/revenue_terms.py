"""Realized pricing, deducts and LOE for the Lee 158-94-15A-27-1HS (Petro-Hunt, API 33-061-05494), from OMEF III's own EnergyLink
revenue statements (checks 6516426 Sep 28, 6526185 Oct 26, 6531887 Nov 25, 2026; each ties to its Check Total) and JIBs
(202607-01060, 202608-00641, 202609-00692, 202610-00407). raw/statement_months.json = 8/8 property values by production month
(taxes and deducts restated from the owner amounts / NRI). Benchmarks: EIA monthly WTI Cushing / Henry Hub spot.
Interests on the statements: NRI 0.00133681; on the JIBs: WI 0.17361100%. Run: python3 revenue_terms.py"""
import json, os
H = os.path.dirname(os.path.abspath(__file__))
M = json.load(open(os.path.join(H, "raw", "statement_months.json")))
WTI = {"2025-10": 60.89, "2025-11": 60.06, "2025-12": 57.97, "2026-01": 60.04, "2026-02": 64.51, "2026-03": 91.38, "2026-04": 100.32,
       "2026-05": 102.13, "2026-06": 84.81, "2026-07": 80.46, "2026-08": 83.90, "2026-09": 97.31, "2026-10": 102.07}
HH = {"2026-06": 3.15, "2026-07": 2.89, "2026-08": 2.78, "2026-09": 2.95}
GM = list(HH)              # gas / NGL terms: Jun-Sep 2026, since the lift change (gas volumes doubled, sales share fell)
s = lambda k, ms: sum(M[m][k] for m in ms)
odiff = s("oval", WTI) / s("ov", WTI) - sum(M[m]["ov"] * WTI[m] for m in WTI) / s("ov", WTI)      # all 13 months
shrink = 1 - s("rv", GM) / s("wh", GM)
gdiff = s("rval", GM) / s("rv", GM) - sum(M[m]["rv"] * HH[m] for m in GM) / s("rv", GM)
ngly = s("nv", GM) / s("wh", GM) * 1000
nglp = s("nval", GM) / sum(M[m]["nv"] * WTI[m] for m in GM)
gp = (s("rd", GM) + s("nd", GM)) / s("wh", GM)
R = GM + ["2026-10"]
tax = (s("ot", R) + s("rt", GM) + s("ct", GM)) / (s("oval", R) + s("rval", GM) + s("nval", GM))

# JIB LOE, 8/8, by invoice (accounting month): total, SWD (7010-3700) + water pipelines (7010-3710), legal (7010-4000), chemicals
# (7010-3800), equipment rental (7010-1200)
JIB = {"2026-07": dict(total=211502.65, swd=13726.41, legal=147103.50, chem=9570.53, rent=5600.0 + 16800.0),
       "2026-08": dict(total=168613.48, swd=41179.23 + 59893.08, legal=0.0, chem=10629.36 + 13399.05, rent=6125.0 + 22925.0),
       "2026-09": dict(total=107540.88, swd=46031.92 + 15343.97, legal=0.0, chem=9434.56, rent=22400.0),
       "2026-10": dict(total=135963.45, swd=47119.60 + 15706.53, legal=0.0, chem=13838.01 + 9904.54, rent=6125.0 + 16800.0)}
j = lambda k: sum(v[k] for v in JIB.values())
OIL = {"2026-06": 11301, "2026-07": 19011, "2026-08": 17762, "2026-09": 16997, "2026-10": 15972}
WATER = {"2026-07": 26975, "2026-08": 28609, "2026-09": 26927, "2026-10": 27478}
SWD_PER_BBL = round((46031.92 + 15343.97 + 47119.60 + 15706.53) / (WATER["2026-09"] + WATER["2026-10"]), 2)   # Sep-Oct: SWD + pipeline
WOR = round(sum(WATER.values()) / sum(OIL[m] for m in WATER), 2)
CHEM_PER_BBL = round(j("chem") / sum(OIL.values()), 2)                     # chemicals billed for Jun-Oct activity
RENT = j("rent") / 4                                                       # still being billed in Oct 2026
FIXED = (j("total") - j("swd") - j("legal") - j("chem")) / 4               # incl. rental; legal ($147,103.50 in Jul) is one-off
LOE_FIX, LOE_NO_RENT = round(FIXED, -2), round(FIXED - RENT, -2)
RENTAL_MONTHS = 24        # ASSUMPTION: rentals run 24 more months from the effective date (no sign of them coming off yet in the Oct JIB), net in month 0
TERMS = dict(odiff=round(odiff, 2), ogath=0.0, gdiff=round(gdiff, 2), shrink=round(shrink, 3), ngly=round(ngly, 0), nglp=round(nglp, 3),
             gp=round(gp, 2), tax1=round(tax, 3), tax2=round(tax, 3), loe_mcf=0.0, loe_bbl=CHEM_PER_BBL, wor=WOR, swd=SWD_PER_BBL, roy=1)
OIL_TAX = s("ot", WTI) / s("oval", WTI); GAS_TAX = s("rt", GM) / s("rval", GM)
if __name__ == "__main__":
    print(TERMS, "| fixed LOE", LOE_FIX, "of which rental", round(RENT), "| without rental", LOE_NO_RENT, "| oil tax", round(OIL_TAX, 4), "gas tax", round(GAS_TAX, 4))
    print("JIB LOE / month ex legal", round((j("total") - j("legal")) / 4))
    st = md = 0.0; t = TERMS
    for m in GM:                                                           # back-test Jun-Sep, net of taxes and deducts, 8/8
        x = M[m]; a = x["oval"] - x["ot"] + x["rval"] + x["nval"] - x["rt"] - x["ct"] - x["rd"] - x["nd"]
        b = (x["ov"] * (WTI[m] + t["odiff"]) + x["wh"] * (1 - t["shrink"]) * (HH[m] + t["gdiff"]) + x["wh"] / 1000 * t["ngly"] * WTI[m] * t["nglp"]) * (1 - t["tax1"]) - x["wh"] * t["gp"]
        st += a; md += b; print(m, round(a), round(b), f"{b / a - 1:+.1%}")
    print(f"back-test Jun-Sep: statements {st:,.0f}, model {md:,.0f} ({md / st - 1:+.1%})")
    a = sum(M[m]["oval"] for m in WTI); b = sum(M[m]["ov"] * (WTI[m] + t["odiff"]) for m in WTI); print(f"oil, 13 months {b / a - 1:+.1%}")
