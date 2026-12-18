"""Downside (offset-matched) for Bear Den 60/61/62: every stream forecast above its offsets is re-declined from its actual anchor along the offsets'
anchored P50 shape (Da and b fitted to the P50 in log space), level set so the full-overlap cumulative equals the P50's. Run from toolkit/: python ../deals/bear-den-ccei/downside.py"""
import json, os, sys, numpy as np, openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "toolkit"))
import write_pdp as W, pdp_fit as F, pdp_engine as E
from scipy.optimize import brentq
D = "../deals/bear-den-ccei"
dd = F.load(D); fit = json.load(open(D + "/pdp_fit.json"))
wb = openpyxl.load_workbook(W.TEMPLATE)
setup = dict(basin=dd.DEAL["basin"], eff=W.d(dd.DEAL["effective"]), price=0.0, dtype=dd.DEAL["deal_type"])
inp, wells, prices = W.engine_inputs(wb, dd, fit, setup, getattr(dd, "INPUTS", {}), {}, getattr(dd, "LOE", {}),   # fitted case: ignore OVERRIDES
    getattr(dd, "WELL_BASIN", {}), {})
base = E.run(inp, wells, prices, "Strip")
down = []; changed = []; OVR_OUT = {}
for w, f in zip(wells, fit["wells"]):
    w = dict(w)
    for s, key in (("o", "oil"), ("g", "gas")):
        ov = f[key]["offsets"]; n = ov["covered_months"]
        if n < 12 or w["mult"] == 0: continue
        q, Da, b = w[s + "_q"], w[s + "_da"], w[s + "_b"]
        p50 = sum(ov["p50"][:n]); k = np.arange(1, n + 1) / 12
        r = F.mh(k, q, Da, b).sum() / p50
        if r <= 1: continue
        # re-decline from the actual anchor along the offsets' P50 shape: Da and b fitted (log space) to the anchored P50 over the overlap
        from scipy.optimize import least_squares as LS
        qa = f[key]["anchor"]["q_actual"]; y = np.log(np.maximum(np.asarray(ov["p50"][:n], float), 1))
        res = LS(lambda x: np.log(np.maximum(F.mh(k, qa, x[0], x[1]), 1e-9)) - y, [max(Da, 0.3), 1.0], bounds=([0.01, 0.01], [20, 2.0]))
        Dn, b = res.x; w[s + "_b"] = b
        sc = p50 / F.mh(k, qa, Dn, b).sum(); qa *= sc                          # level so the overlap cumulative equals the P50's
        w[s + "_q"], w[s + "_da"] = qa, Dn
        OVR_OUT.setdefault(f["api"], {}).update({s + "_q": round(float(qa), 1), s + "_da": round(float(Dn), 4), s + "_b": round(float(b), 3)})
        changed.append((f["name"], key, round(float(r), 2), n, round(float(Dn), 3), round(float(b), 2), round(float(sc), 3)))
    down.append(w)
dn = E.run(inp, down, prices, "Strip")
print(f"base max {base['max_price']:,.0f} pv10 {base['pv10']:,.0f} | downside max {dn['max_price']:,.0f} pv10 {dn['pv10']:,.0f} "
      f"({dn['max_price']/base['max_price']-1:+.1%}); streams changed {changed}")
for k in ("oil_net", "gas_net", "net_oil", "net_gas"):
    if k in dn: print(k, base[k], dn[k])
json.dump(dict(base=base["max_price"], base_pv10=base["pv10"], down=dn["max_price"], down_pv10=dn["pv10"], changed=changed), open(D + "/downside.json", "w"), indent=1)

# forward economics of the owned position (no purchase): monthly net cash flow, NTM, reserves, both cases
wti, hh = E.price_path(inp, prices, "Strip")
def monthly(ws):
    R = np.zeros(E.NM); per = []
    for w in ws:
        net = E.well_cf(w, inp, wti, hh)[0]; R += net; per.append(net)
    return R, per
out = {}
for nm, ws, r in (("fit", wells, base), ("offset-matched", down, dn)):
    R, per = monthly(ws)
    out[nm] = dict(pv10=r["pv10"], cash=float(R.sum()), ntm=float(R[:12].sum()), m24=float(R[:24].sum()), net_oil=r["net_oil"], net_gas=r["net_gas"],
                   well_pv10=r["well_pv10"], well_cash=[float(x.sum()) for x in per], annual=[float(R[12*y:12*y+12].sum()) for y in range(10)],
                   life_m=int(np.nonzero(R)[0].max() + 1) if R.any() else 0)
    print(f"{nm:15s} PV10 {r['pv10']:>11,.0f}  undiscounted {R.sum():>11,.0f}  NTM {R[:12].sum():>10,.0f}  next 24 {R[:24].sum():>10,.0f}  "
          f"net oil {r['net_oil']/1000:6.1f} MBO  net gas {r['net_gas']/1000:6.1f} MMcf  wells PV10 {[round(x) for x in r['well_pv10']]}")
    print("   annual", [round(x) for x in out[nm]["annual"]], "life", out[nm]["life_m"])
json.dump(OVR_OUT, open(D + "/offset_matched.json", "w"), indent=1)
json.dump(dict(changed=changed, **out), open(D + "/downside.json", "w"), indent=1, default=float)
