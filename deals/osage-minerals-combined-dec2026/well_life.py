"""First production and economic life by well, combined Osage minerals portfolio (Davis, Dec 17 2026).
    cd toolkit && python3 ../deals/osage-minerals-combined-dec2026/well_life.py
First production: Enverus first month of production for producing wells; the model's first-sales date for DUC / permitted wells.
Shut-in: the first month the model turns the well off - PDP template: 8/8 lease operating cash flow (lease NRI x revenue after tax,
less G&P and LOE: $/month fixed + $/bbl + $/Mcf, Inputs) goes negative; Non-Op template: same test after month 24. Base deck.
Writes well_life.json and a 'Well Life' sheet in the portfolio workbook."""
import json, os, re, sys, csv
import numpy as np, openpyxl
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
sys.path.insert(0, os.path.join(os.path.dirname(DEALS), "toolkit")); sys.path.insert(0, H)
import importlib.util
import engine as E, pdp_engine as PE, combine as C
from valuation_matrix import status_of
import oil_gas_split  # noqa: patches E.well_cf_split (runs the split; cheap enough)

APIS = {(r["Deal"], r["Well"]): r["API10"] for r in csv.DictReader(open(os.path.join(H, "Osage Minerals Portfolio Well APIs.csv")))}
def ym(i): y, m = divmod(2027 * 12 + i, 12); return f"{y}-{m + 1:02d}"   # month index 0 = Jan-2027
def mod(p, n):
    s = importlib.util.spec_from_file_location(n, p); m = importlib.util.module_from_spec(s); s.loader.exec_module(m); return m

rows = []
for nm, d, f, op, unit, n, st, fp in C.NONOP + C.PDP:
    path = os.path.join(DEALS, d, f)
    if (nm, d, f, op, unit, n, st, fp) in C.NONOP:
        M = E.load_model(path); W = openpyxl.load_workbook(path, data_only=True)["Wells"]
        info = {W[f"C{r}"].value: (W[f"S{r}"].value, W[f"P{r}"].value) for r in range(7, 17) if W[f"C{r}"].value}
        p = dict(M["glob"], price=0.0, deck="Strip")
        for w in M["wells"]:
            s, fs = info.get(w["name"], ("", None))
            stat = status_of(nm, w["name"], s or "")
            cf, comp = E.well_cf_split(M["oil"], M["gas"], w, p, M["strip"], M["zones"])
            on = (comp["v_oil"] + comp["v_gas"]) > 0
            last = int(np.where(on)[0].max()) if on.any() else None
            names = w["name"].split(" + "); k = len(names)
            first = fs.strftime("%Y-%m") if hasattr(fs, "strftime") else str(fs)[:7]
            for nmw in names:
                rows.append(dict(deal=nm, well=nmw.replace(" (assumed)", ""), api=APIS.get((nm, nmw.replace(" (assumed)", "")), ""), status=stat, first=first,
                                 last_oil_bopd=None, last_gas_mcfd=None, shut=ym(last + 1) if last is not None and last + 1 < len(cf) else None,
                                 life_yrs=(last + 1) / 12 if last is not None else 0, template="Non-Op"))
    else:
        inp, wells, prices, wb = PE.from_workbook(path); wti, hh = PE.price_path(inp, prices, "Strip")
        dd = mod(os.path.join(DEALS, d, "pdp_data.py"), "pd")
        Ws = openpyxl.load_workbook(path, data_only=True)["Wells"]
        meta = [(Ws[f"C{r}"].value, str(Ws[f"D{r}"].value or "")) for r in range(7, 7 + len(wells))]
        for w, (wname, wapi) in zip(wells, meta):
            if not w["active"]: continue
            w["name"], w["api"] = wname, wapi
            net, on, o, g = PE.well_cf(w, inp, wti, hh)
            idx = np.where(on > 0)[0]; last = int(idx.max()) if len(idx) else -1
            sub = dd.SUBJECT.get(str(w.get("api", ""))) or next((v for a, v in dd.SUBJECT.items() if v[0] == w["name"]), None)
            api = wapi if wapi in dd.SUBJECT else next((a for a, v in dd.SUBJECT.items() if v[0] == w["name"]), "")
            rows.append(dict(deal=nm, well=w["name"], api=f"{api[:2]}-{api[2:5]}-{api[5:]}" if api else "", status="PDP", first=sub[2] if sub else "",
                             last_oil_bopd=sub[3][-1] / 30.4 if sub else None, last_gas_mcfd=sub[4][-1] / 30.4 if sub else None,
                             shut=ym(last + 1) if last + 1 < inp["life_m"] else None, life_yrs=(last + 1) / 12, template="PDP",
                             loe=w["loe"]))
json.dump(rows, open(os.path.join(H, "well_life.json"), "w"), indent=1, default=str)
soon = [r for r in rows if r["life_yrs"] <= 5]
print(len(rows), "wells;", len(soon), "shut in within 5 years")
for r in sorted(soon, key=lambda r: r["life_yrs"]):
    print(f"  {r['deal']:<26} {r['well']:<28} first {r['first']} last oil {r['last_oil_bopd'] or 0:6.1f} bopd gas {r['last_gas_mcfd'] or 0:7.1f} mcfd  shut {r['shut']}  life {r['life_yrs']:.1f} yrs")
