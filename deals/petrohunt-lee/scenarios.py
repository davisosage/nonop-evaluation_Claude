"""Decline cases and sensitivities on the model's engine (Dec 15, 2026 strip). Run from toolkit/; writes scenarios.json."""
import json, os, sys, copy, openpyxl, numpy as np
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit")); sys.path.insert(0, H)
import write_pdp as W, pdp_fit as F, pdp_engine as E, strip, revenue_terms as RT
dd = F.load(H); fit = json.load(open(H + "/pdp_fit.json")); C = json.load(open(H + "/cases.json")); S = "3306105494"
wb = openpyxl.load_workbook(W.TEMPLATE); strip.apply_wb(wb, path=os.path.join(W.ROOT, dd.PRICE_DECK))
setup = dict(basin=dd.DEAL["basin"], eff=W.d(dd.DEAL["effective"]), price=0.0, dtype=dd.DEAL["deal_type"])
def go(case="base", inp_=None, loe=None, dwti=0.0, deck="Strip", rent=RT.RENTAL_MONTHS):
    ov = {S: {k: v for k, v in C[case].items() if k[1] == "_"}} if case != "own" else {}
    inp, wells, pr = W.engine_inputs(wb, dd, fit, setup, {**dd.INPUTS, **(inp_ or {})}, ov, {S: loe or RT.LOE_NO_RENT}, {}, {})
    wells[0]["close"] = -RT.RENT * rent * dd.SUBJECT[S][6]
    pr = dict(pr, wti=[x + dwti for x in pr["wti"]])
    r = E.run(inp, wells, pr, deck); wti, hh = E.price_path(inp, pr, deck); net, on, o, g = E.well_cf(wells[0], inp, wti, hh)
    P = inp; nri, wi = dd.SUBJECT[S][7], dd.SUBJECT[S][6]
    rev = nri * (o * (wti + P["odiff"]) + g * (1 - P["shrink"]) * (hh + P["gdiff"]) + g / 1000 * P["ngly"] * wti * P["nglp"]) * on
    lo = wi * (wells[0]["loe"] + o * (P["loe_bbl"] + P["wor"] * P["swd"])) * on
    return dict(max20=round(r["max_price"]), pv10=round(r["pv10"]), pv0=round(float(net.sum())), ntm=round(float(net[:12].sum())), net_oil=round(r["net_oil"]), net_gas=round(r["net_gas"]),
                life_yr=round(float(on.sum()) / 12, 1), loe_pct36=round(float(lo[:36].sum() / rev[:36].sum()), 3), first_m=round(float(net[0])), oil_jan=round(float(o[0])), gas_jan=round(float(g[0])))
R = {"Base (matches the offsets' P50, oil and gas)": go(), "Downside: declines like the post-jump analogs": go("lift"), "Low (offset median recovery/ft by month 37)": go("low"), "Own-history fit (not used)": go("own"),
     "Base, rentals end at closing": go(rent=0), "Base, rentals never end": go(loe=RT.LOE_FIX, rent=0), "Base, basin default costs/prices": go(inp_={k: float(wb["Basins"].cell(W.T.BASIN_ROW[k], 4).value) for k in W.T.BASIN_ROW}, loe=12000, rent=0),
     "Base, WTI +$2.26": go(dwti=2.26), "Base, WTI -$10": go(dwti=-10), "Base, WTI +$10": go(dwti=10), "Base, oil diff -$4.50": go(inp_=dict(odiff=-4.5)),
     "Base, gas earns nothing, no G&P": go(inp_=dict(shrink=1.0, ngly=0, gp=0)), **{f"Base, flat {k}": go(deck=k) for k in E.FLAT}}
json.dump(R, open(H + "/scenarios.json", "w"), indent=1)
for k, v in R.items(): print(f"{k:48s}", v)
