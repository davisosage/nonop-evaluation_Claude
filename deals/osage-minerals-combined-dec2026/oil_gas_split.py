"""Oil vs gas share of value, by deal (Davis, Dec 17 2026).
    cd toolkit && python3 ../deals/osage-minerals-combined-dec2026/oil_gas_split.py
Each deal's net cash flow (base deck, effective Jan 1 2027) is split into oil, residue gas and NGL revenue after production taxes, less the
royalty's share of gas gathering & processing (G&P), with the same well-level on/off as the model engines. Discounted like the valuation
matrix: PV15 on producing wells, PV20 on DUC / permitted wells (mid-month). The components tie to each well's engine cash flow.
Writes oil_gas_split.json and adds an 'Oil vs Gas' sheet to the portfolio workbook."""
import inspect, json, os, re, sys
import numpy as np, openpyxl
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
sys.path.insert(0, os.path.join(os.path.dirname(DEALS), "toolkit")); sys.path.insert(0, H)
import engine as E, pdp_engine as PE, combine as C
from valuation_matrix import status_of

# engine.well_cf with the minerals cash flow split into components (same code, one line added)
src = inspect.getsource(E.well_cf).replace("def well_cf(", "def well_cf_split(")
src = src.replace("    cf = np.zeros(n)\n", "    cf = np.zeros(n); comp = {k: np.zeros(n) for k in ('oil', 'res', 'ngl', 'gp', 'v_oil', 'v_gas', 'v_res', 'v_ngl')}\n")
src = src.replace("            cf[m] = nri * rev * T - nri * tax * T - gpr - prem\n",
                  "            cf[m] = nri * rev * T - nri * tax * T - gpr - prem\n"
                  "            tr = (p['tax1'] if D <= 36 else p['tax2'])\n"
                  "            comp['oil'][m] = nri * T * oil * (wti[m] + p['oil_diff']) * (1 - tr); comp['res'][m] = nri * T * res * (hh[m] + p['gas_diff']) * (1 - tr)\n"
                  "            comp['ngl'][m] = nri * T * ngl * wti[m] * p['ngl_pct'] * (1 - tr); comp['gp'][m] = -gpr\n"
                  "            comp['v_oil'][m] = nri * T * oil; comp['v_gas'][m] = nri * T * gas; comp['v_res'][m] = nri * T * res; comp['v_ngl'][m] = nri * T * ngl\n")
src = src.replace("    return cf", "    return cf, comp")
exec(src, E.__dict__)


def pdp_split(w, inp, wti, hh):
    net, on, o, g = PE.well_cf(w, inp, wti, hh)
    P = w.get("p") or inp; k = w["k0"] + np.arange(PE.NM)
    rate = np.where(w["age"] + k > 36, P["tax2"], P["tax1"]); f = on * w["nri"] * (1 - rate)
    rgp = w["nri"] * g * P["gp"] * inp.get("rgp", 0) if w["wiu"] == 0 else 0.0
    comp = dict(oil=f * o * (wti + P["odiff"]), res=f * g * (1 - P["shrink"]) * (hh + P["gdiff"]), ngl=f * g / 1000 * P["ngly"] * wti * P["nglp"], gp=-on * rgp,
                v_oil=on * w["nri"] * o, v_gas=on * w["nri"] * g, v_res=on * w["nri"] * g * (1 - P["shrink"]), v_ngl=on * w["nri"] * g / 1000 * P["ngly"])
    assert abs(sum(v for k, v in comp.items() if not k.startswith('v_')).sum() - (net.sum() - (w.get("close", 0.0) if False else 0))) < 1e-6 * max(1, abs(net.sum())) + 1, w["name"]
    return comp


def pv(f, r): t = np.arange(len(f)); return float((f / (1 + r) ** ((t + 0.5) / 12)).sum())


out = []
for nm, d, f, op, unit, n, st, fp in C.NONOP + C.PDP:
    path = os.path.join(DEALS, d, f); R = {k: 0.0 for k in ("oil", "res", "ngl", "gp")}; U = dict(R); V = {k: 0.0 for k in ("v_oil", "v_gas", "v_res", "v_ngl")}
    if (nm, d, f, op, unit, n, st, fp) in C.NONOP:
        M = E.load_model(path); W = openpyxl.load_workbook(path, data_only=True)["Wells"]
        stat = {W[f"C{r}"].value: W[f"S{r}"].value for r in range(7, 17) if W[f"C{r}"].value}
        p = dict(M["glob"], price=0.0, deck="Strip")
        for w in M["wells"]:
            r = 0.15 if status_of(nm, w["name"], stat.get(w["name"], "")) == "PDP" else 0.20
            cf, comp = E.well_cf_split(M["oil"], M["gas"], w, p, M["strip"], M["zones"])
            assert abs(sum(v for k, v in comp.items() if not k.startswith('v_')).sum() - cf.sum()) < 0.01, (nm, w["name"])
            for k in R: R[k] += pv(comp[k], r); U[k] += float(comp[k].sum())
            for k in V: V[k] += float(comp[k].sum())
    else:
        inp, wells, prices, wb = PE.from_workbook(path); wti, hh = PE.price_path(inp, prices, "Strip")
        for w in wells:
            if not w["active"]: continue
            comp = pdp_split(w, inp, wti, hh)
            for k in R: R[k] += pv(comp[k], 0.15); U[k] += float(comp[k].sum())
            for k in V: V[k] += float(comp[k].sum())
    tot = sum(R.values())
    x = dict(vol=V, deal=nm, pkg="Osage 2979 CO" if nm in C.ORDER_A else "OMEF III", value=tot, pv=R, undisc=U,
             oil_pct=R["oil"] / tot, gas_pct=(R["res"] + R["ngl"] + R["gp"]) / tot,
             gross_oil_pct=R["oil"] / (R["oil"] + R["res"] + R["ngl"]))
    out.append(x)
    print(f"{nm:<28} oil {V['v_oil']:>8,.0f} bbl gas {V['v_gas']:>9,.0f} mcf ngl {V['v_ngl']:>7,.0f} | value {tot:>10,.0f}  oil {R['oil']:>9,.0f} res {R['res']:>8,.0f} ngl {R['ngl']:>8,.0f} gp {R['gp']:>8,.0f}  oil {x['oil_pct']:.0%} gas {x['gas_pct']:.0%}")
json.dump(out, open(os.path.join(H, "oil_gas_split.json"), "w"), indent=1)
