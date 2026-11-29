"""Papagiorgio closing adjustments (2026-11-29).

Deal terms (Davis, 2026-11-29): the buyer pays all of the unpaid capex and receives all production revenue from first
production (Apr 2026). The workbook values the wells from the Dec 2026 valuation (closing) month on; this script adds:
  + net revenue Apr-Nov 2026 (actual Enverus volumes Apr-Aug, forecast Sep-Nov) at realized prices, received at closing
  - unpaid net capex from the seller's well list, paid at closing
so max cash to the seller at closing for a 20% IRR = workbook max price + accrued net revenue - unpaid capex.

Realized prices: EIA monthly spot averages via FRED (MCOILWTICO, MHHNGSP), Apr-Oct 2026; Nov 2026 = the model strip.
Run from toolkit/:  python3 ../deals/papagiorgio/closing_adjustments.py "<model>.xlsx"
"""
import json, os, sys
import numpy as np
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "toolkit"))
import pdp_engine as E

H = os.path.dirname(os.path.abspath(__file__))
WTI = {"2026-04": 100.32, "2026-05": 102.13, "2026-06": 84.81, "2026-07": 80.46, "2026-08": 83.90, "2026-09": 97.31, "2026-10": 102.07}
HH = {"2026-04": 2.77, "2026-05": 2.94, "2026-06": 3.15, "2026-07": 2.89, "2026-08": 2.78, "2026-09": 2.95, "2026-10": 2.99}
UNPAID_CAPEX = {"4222742718": 45722, "4222742729": 45722, "4222742742": 57267, "4222742743": 57267}
FIRST = "2026-04"


def accrued(inp, wells, prices):
    """net cash flow Apr 2026 .. the month before the valuation month, undiscounted"""
    n = E.ym_diff(FIRST, inp["eff"])
    i2 = dict(inp, eff=FIRST)
    w2 = [dict(w, k0=w["k0"] - n) for w in wells]
    months = [f"2026-{m:02d}" for m in range(4, 4 + n)]
    pr = dict(start=FIRST, wti=[WTI.get(m) for m in months], hh=[HH.get(m) for m in months])
    s = E.ym_diff(prices["start"], months[0])
    for j, m in enumerate(months):           # months without a realized price: model strip
        if pr["wti"][j] is None:
            pr["wti"][j] = prices["wti"][max(0, E.ym_diff(prices["start"], m))]
            pr["hh"][j] = prices["hh"][max(0, E.ym_diff(prices["start"], m))]
    pr["wti"] += prices["wti"]; pr["hh"] += prices["hh"]
    wti, hh = E.price_path(i2, pr, "Strip")
    tot = np.zeros(E.NM); per = []
    for w in w2:
        net, on, o, g = E.well_cf(w, i2, wti, hh)
        tot += net; per.append(float(net[:n].sum()))
    return float(tot[:n].sum()), per, months


def main(model):
    inp, wells, prices, wb = E.from_workbook(model)
    fit = json.load(open(os.path.join(H, "pdp_fit.json")))
    out = {}
    for case in ("base", "as_fitted"):
        ws = [dict(w) for w in wells]
        if case == "as_fitted":                  # pdp_fit.py's own b and Da on both streams
            for w, f in zip(ws, fit["wells"]):
                for s, key in (("o", "oil"), ("g", "gas")):
                    w[s + "_da"], w[s + "_b"] = f[key]["anchor"]["Da"], f[key]["b"]
        r = E.run(inp, ws, prices, deck="Strip")
        acc, per, months = accrued(inp, ws, prices)
        capex = float(sum(UNPAID_CAPEX.values()))
        out[case] = dict(max_price_at_valuation=r["max_price"], pv10=r["pv10"], accrued_net_revenue=acc, accrued_by_well=per,
                         unpaid_capex=capex, max_cash_to_seller=r["max_price"] + acc - capex, accrued_months=f"{months[0]}..{months[-1]}")
    json.dump(out, open(os.path.join(H, "closing_adjustments.json"), "w"), indent=1)
    for k, v in out.items():
        print(f"{k:<14} max price (Dec-26 valuation) {v['max_price_at_valuation']:>10,.0f}  + accrued {v['accrued_net_revenue']:>9,.0f}"
              f"  - unpaid capex {v['unpaid_capex']:>9,.0f}  = max cash to seller {v['max_cash_to_seller']:>10,.0f}")
    return out


if __name__ == "__main__":
    main(sys.argv[1])
