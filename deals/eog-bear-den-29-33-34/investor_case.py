"""Investor one-pager numbers (Davis, Dec 18 2026): 115% of the type curve, 40% promote on net AFE, closing Jan-27, drilling
Feb-27, frac Apr-27, first production Jul-27, Dec 17, 2026 strip with WTI held at $70. Project IRR, MOIC, payout and cash
yield by calendar year 2027-2031 (operating cash / total capital). Also the same terms at 100% of the curve. Writes investor_case.json."""
import json, os, sys
import numpy as np
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit"))
import engine as E
M = E.load_model(os.path.join(H, "Bear Den 29-33-34 Investor Case 115pct TC 40pct Promote.xlsx"))
def run(mult):
    p = dict(M["glob"], tc_mult=mult, premium=0.40)
    cf = sum(E.well_cf(M["oil"], M["gas"], w, p, M["strip"], M["zones"]) for w in M["wells"])
    r = E.run(M, M["oil"], M["gas"], tc_mult=mult, premium=0.40)
    first = min(w["first_m"] for w in M["wells"])
    netafe = sum(w["wi"] * (w["drill"] + w["compl"] + w["fac"]) for w in M["wells"])
    prem = 0.40 * netafe
    cf = cf.copy(); cf[M["glob"]["close_m"]] -= prem if abs(cf[:first].sum() + netafe * (1 + p["overrun"]) + prem) > 1 else 0
    invest = -cf[:first].sum(); op = cf.copy(); op[:first] = 0
    yrs = {str(2027 + y): float(op[12 * y:12 * (y + 1)].sum()) for y in range(5)}
    return dict(tc_mult=mult, irr=r["irr"], moic=r["moic"], npv10=r["npv10"], payout=r["payout"], net_cash=float(cf.sum()),
                net_afe=netafe, promote=prem, invest=invest, op_cash_by_year=yrs,
                yield_by_year={k: v / invest for k, v in yrs.items()},
                cum_by_year={str(2027 + y): float(op[:12 * (y + 1)].sum() / invest) for y in range(5)})
out = dict(investor=run(1.15), base_curve=run(1.0))
json.dump(out, open(os.path.join(H, "investor_case.json"), "w"), indent=1)
for k, r in out.items():
    print(k, f"IRR {r['irr']:.1%} MOIC {r['moic']:.2f} NPV10 ${r['npv10']:,.0f} payout {r['payout']} net cash ${r['net_cash']:,.0f} invest ${r['invest']:,.0f} (AFE ${r['net_afe']:,.0f} + promote ${r['promote']:,.0f})")
    print('   yield', {y: f"{v:.1%}" for y, v in r['yield_by_year'].items()}, ' cum', {y: f"{v:.2f}x" for y, v in r['cum_by_year'].items()})
