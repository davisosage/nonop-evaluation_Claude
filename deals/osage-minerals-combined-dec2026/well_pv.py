"""PV15 (and PV20) by well, combined Osage minerals portfolio (Davis, Dec 17 2026). Base deck, effective Jan 1 2027, mid-month.
Non-Op rows that carry 2-3 wells (template holds 10 rows) are split evenly across their wells (same NRI each, average lateral).
    cd toolkit && python3 ../deals/osage-minerals-combined-dec2026/well_pv.py"""
import csv, json, os, sys
import numpy as np, openpyxl
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
sys.path.insert(0, os.path.join(os.path.dirname(DEALS), "toolkit")); sys.path.insert(0, H)
import engine as E, pdp_engine as PE, combine as C
from valuation_matrix import status_of
pv = lambda f, r: float((f / (1 + r) ** ((np.arange(len(f)) + 0.5) / 12)).sum())
APIS = {(r["Deal"], r["Well"]): r["API10"] for r in csv.DictReader(open(os.path.join(H, "Osage Minerals Portfolio Well APIs.csv")))}
rows = []
for nm, d, f, op, unit, n, st, fp in C.NONOP + C.PDP:
    path = os.path.join(DEALS, d, f)
    if (nm, d, f, op, unit, n, st, fp) in C.NONOP:
        M = E.load_model(path); W = openpyxl.load_workbook(path, data_only=True)["Wells"]
        info = {W[f"C{r}"].value: W[f"S{r}"].value for r in range(7, 17) if W[f"C{r}"].value}
        p = dict(M["glob"], price=0.0, deck="Strip")
        for w in M["wells"]:
            cf = E.well_cf(M["oil"], M["gas"], w, p, M["strip"], M["zones"]); names = w["name"].split(" + ")
            s = status_of(nm, w["name"], info.get(w["name"], "") or "")
            for x in names:
                x = x.replace(" (assumed)", "")
                rows.append(dict(deal=nm, well=x, api=APIS.get((nm, x), ""), status=s, nri=w["mnri"] / len(names),
                                 pv15=pv(cf, .15) / len(names), pv20=pv(cf, .20) / len(names), shared=len(names) > 1))
    else:
        inp, wells, prices, wb = PE.from_workbook(path); wti, hh = PE.price_path(inp, prices, "Strip")
        W = openpyxl.load_workbook(path, data_only=True)["Wells"]
        for w, r in zip(wells, range(7, 7 + len(wells))):
            if not w["active"]: continue
            cf = PE.well_cf(w, inp, wti, hh)[0]; x = W[f"C{r}"].value
            rows.append(dict(deal=nm, well=x, api=APIS.get((nm, x), ""), status="PDP", nri=w["nri"], pv15=pv(cf, .15), pv20=pv(cf, .20), shared=False))
json.dump(rows, open(os.path.join(H, "well_pv.json"), "w"), indent=1)
print(len(rows), round(sum(r["pv15"] for r in rows)), round(sum(r["pv15"] if r["status"] == "PDP" else r["pv20"] for r in rows)))
