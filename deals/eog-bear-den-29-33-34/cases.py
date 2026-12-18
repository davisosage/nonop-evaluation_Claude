"""Bear Den 29/33/34 cases on the engine (strip Dec 17, 2026): base, no haircut, Bear Den-matched curves, Williston default
terms, and LOE share of net revenue over the first 36 producing months. Writes cases.json."""
import json, os, sys, copy
import numpy as np
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit"))
import engine as E
M = E.load_model(os.path.join(H, "Bear Den 29-33-34 Williston Non-Op Model.xlsx"))
o, g, Z = M["oil"], M["gas"], M["zones"]
chk = json.load(open(os.path.join(H, "eog_check.json")))
bd = [r for r in chk if r["well"].startswith("Bear Den") and "60-2019H" not in r["well"]]   # 60 out (Davis 12/18/26)
bo = sum(r["oil"] for r in bd) / sum(r["tc_oil"] for r in bd); bg = sum(r["gas"] for r in bd) / sum(r["tc_gas"] for r in bd)
bo_a = np.mean([r["oil_adj_vs_tc"] for r in bd]); bg_a = np.mean([r["gas_adj_vs_tc"] for r in bd])
def zs(fo, fg):
    return {k: (v[0] * fo, v[1] * fg) for k, v in Z.items()}, o * fo, g * fg
def case(name, fo=1.0, fg=1.0, **over):
    zz, oo, gg = zs(fo, fg)
    r = E.run(M, oo, gg, zones=zz, **dict(over, premium=0.0))
    mp = E.max_premium(M, oo, gg, zones=zz, **over) if False else None
    lo, hi = E.PREM_LO, E.PREM_HI
    for _ in range(60):
        mid = (lo + hi) / 2; x = E.run(M, oo, gg, zones=zz, **dict(over, premium=mid))["irr"]
        lo, hi = (mid, hi) if (x is not None and x >= 0.20) else (lo, mid)
    net = sum(w["wi"] * (w["drill"] + w["compl"] + w["fac"]) for w in M["wells"])
    return dict(case=name, oil_f=round(fo, 3), gas_f=round(fg, 3), irr0=r["irr"], moic0=r["moic"], npv10_0=r["npv10"], payout0=r["payout"],
                max_prem=lo, max_prem_usd=lo * net)
WD = dict(oil_diff=-3.5, oil_gath=1.5, gas_diff=-1.0, shrink=0.40, ngl_yield=110, ngl_pct=0.35, gp=1.9, tax1=0.096, tax2=0.096,
          loe_fixed=12000, loe_mcf=0.25, loe_bbl=4.0, wor=2.4, swd=2.6)
C = [case("Base: 5 mi curves, haircuts 29 10% / 33 10% / 34 7.5%, EOG statements + JIBs, lift capex 5.2%"),
     case("No child haircut", haircut=0.0),
     case(f"Bear Den-matched, days-adjusted (oil {bo_a:.0%}, gas {bg_a:.0%}), no haircut", bo_a, bg_a, haircut=0.0),
     case(f"Bear Den-matched, as reported (oil {bo:.0%}, gas {bg:.0%}), no haircut", bo, bg, haircut=0.0),
     case("Base curves, Williston default price / cost terms", **WD),
     case("Base, $65 / $3.00 flat", deck="$65/$3.00"),
     case("Base, $75 / $3.50 flat", deck="$75/$3.50"),
     case("Base, no post-completion lift capex", overrun=0.0),
     case("Base, WI pays 100% of deducts (C58 = 0)", roy_deducts=0)]
# LOE share, first 36 producing months, base
p = dict(M["glob"]); rev = loe = ded = tax = 0.0
for w in M["wells"]:
    oc, gc = (Z[w["zone"]] if w.get("zone") else (o, g))
    oc, gc = E.scaled(oc, w["lat"], p)[0], E.scaled(gc, w["lat"], p)[0]
    for D in range(1, 37):
        m = w["first_m"] + D - 1; k = (1 - w["haircut"])
        oil, gas = oc[D - 1] * k, gc[D - 1] * k; wti, hh = M["strip"][0][m], M["strip"][1][m]
        r8 = oil * (wti + p["oil_diff"]) + gas * (1 - p["shrink"]) * (hh + p["gas_diff"]) + gas / 1000 * p["ngl_yield"] * wti * p["ngl_pct"]
        nri = w["wi"] * w["lease_nri"]
        rev += nri * r8; tax += nri * r8 * p["tax1"]; ded += w["wi"] * (w["lease_nri"] if p["roy_deducts"] == 1 else 1.0) * (gas * p["gp"] + oil * p["oil_gath"])
        loe += w["wi"] * (p["loe_fixed"] + gas * p["loe_mcf"] + oil * p["loe_bbl"] + oil * p["wor"] * p["swd"])
L = dict(net_revenue=rev, loe=loe, deducts=ded, tax=tax, loe_pct=loe / rev, loe_ded_pct=(loe + ded) / rev, all_pct=(loe + ded + tax) / rev)
json.dump(dict(cases=C, loe36=L, bear_den=dict(oil=bo, gas=bg, oil_adj=bo_a, gas_adj=bg_a)), open(os.path.join(H, "cases.json"), "w"), indent=1)
for c in C:
    print(f"{c['case'][:75]:75s} IRR@0 {c['irr0'] if c['irr0'] is None else round(c['irr0'],3)}  max prem {c['max_prem']:7.1%} ${c['max_prem_usd']:10,.0f}")
print({k: round(v, 3) for k, v in L.items()})
