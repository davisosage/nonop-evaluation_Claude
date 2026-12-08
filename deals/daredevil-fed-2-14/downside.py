"""Offset-matched case for Daredevil Federal 2-14: every stream forecast above its offsets is re-declined from its actual anchor
(same b) so its cumulative over the full overlap equals the offsets' anchored P50. The 2-2-14H has no offset check (its last
three months are shut-in months), so its streams take the other three wells' average forecast / P50 ratio.
The model itself carries the offset-matched case as OVERRIDES (make_pdp_data.py reads downside.json).
Run from toolkit/: python3 ../deals/daredevil-fed-2-14/downside.py"""
import json, os, sys, numpy as np, openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "toolkit"))
import write_pdp as W, pdp_fit as F, pdp_engine as E
from scipy.optimize import brentq
D = os.path.dirname(os.path.abspath(__file__))
dd = F.load(D); fit = json.load(open(D + "/pdp_fit.json"))
wb = openpyxl.load_workbook(W.TEMPLATE)
setup = dict(basin=dd.DEAL["basin"], eff=W.d(dd.DEAL["effective"]), price=0.0, dtype=dd.DEAL["deal_type"])
inp, wells, prices = W.engine_inputs(wb, dd, fit, setup, getattr(dd, "INPUTS", {}), {}, getattr(dd, "LOE", {}), getattr(dd, "WELL_BASIN", {}), {})
base = E.run(inp, wells, prices, "Strip")


def resolve(qa, b, k, target):
    g = lambda x: F.mh(k, qa, x, b).sum() - target
    if g(0.001) <= 0:
        return qa * target / F.mh(k, qa, 0.001, b).sum(), 0.001
    return qa, brentq(g, 0.001, 50)


down = [dict(w) for w in wells]; changed = []; ratios = {"o": [], "g": []}; out = {}
for i, (w, f) in enumerate(zip(wells, fit["wells"])):
    for s, key in (("o", "oil"), ("g", "gas")):
        ov = f[key]["offsets"]; n = ov["covered_months"]
        if n < 12:
            continue
        k = np.arange(1, n + 1) / 12; p50 = sum(ov["p50"][:n])
        r = F.mh(k, w[s + "_q"], w[s + "_da"], w[s + "_b"]).sum() / p50
        ratios[s].append((r, n))
        if r <= 1:
            continue
        q, Dn = resolve(f[key]["anchor"]["q_actual"], w[s + "_b"], k, p50)
        down[i][s + "_q"], down[i][s + "_da"] = q, Dn
        changed.append((f["name"], key, round(r, 2), n, round(Dn, 3)))
for i, (w, f) in enumerate(zip(wells, fit["wells"])):       # wells without an offset check: the others' average ratio
    for s, key in (("o", "oil"), ("g", "gas")):
        if f[key]["offsets"]["covered_months"] >= 12 or not ratios[s]:
            continue
        r = float(np.mean([x for x, _ in ratios[s]])); n = int(round(np.mean([m for _, m in ratios[s]])))
        if r <= 1:
            continue
        k = np.arange(1, n + 1) / 12
        target = F.mh(k, w[s + "_q"], w[s + "_da"], w[s + "_b"]).sum() / r
        q, Dn = resolve(f[key]["anchor"]["q_actual"], w[s + "_b"], k, target)
        down[i][s + "_q"], down[i][s + "_da"] = q, Dn
        changed.append((f["name"], key, round(r, 2), n, round(Dn, 3), "avg ratio"))
dn = E.run(inp, down, prices, "Strip")
print(f"base max {base['max_price']:,.0f} pv10 {base['pv10']:,.0f} | offset-matched max {dn['max_price']:,.0f} pv10 {dn['pv10']:,.0f} "
      f"({dn['max_price'] / base['max_price'] - 1:+.1%})")
for c in changed:
    print("  ", c)
res = dict(base=base["max_price"], base_pv10=base["pv10"], down=dn["max_price"], down_pv10=dn["pv10"], changed=changed,
           overrides={f["api"]: {"o_q": round(d["o_q"], 1), "o_da": round(d["o_da"], 4), "g_q": round(d["g_q"], 1), "g_da": round(d["g_da"], 4)}
                      for d, f in zip(down, fit["wells"])})
for k in ("net_oil", "net_gas", "oil_net", "gas_net", "ntm", "npv10"):
    if k in dn:
        res["down_" + k] = dn[k]; res["base_" + k] = base[k]
json.dump(res, open(D + "/downside.json", "w"), indent=1)
print({k: v for k, v in res.items() if k.startswith(("down_", "base_"))})
