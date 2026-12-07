"""Basin pricing calibration from owner revenue statements (EnergyLink PDFs; text in statements*/ parsed by parse_statements.py).

Sets: statements/ (OMEF III: Oxy, Bison IV, Anschutz, Petro-Hunt; production Jul-Sep 2026; volumes from the OMEF III PDP data)
and statements_williston/ (Kraken, ConocoPhillips, Iron Oil; production Jun 2025-Feb 2026; volumes in williston_volumes.py)
and statements_permian/ (XTO Madison-Hamill WI, volumes from deals/madison-hamill; Diamondback Interstate 8-32 royalty (Fund I),
statement volumes are tract-allocated so only its price terms are used: price_terms()).
For every well and production month with Enverus volumes, owner amounts are put in the templates' terms (EIA monthly
WTI Cushing / Henry Hub spot as benchmarks):
  oil (incl. lease condensate): odiff = realized price - WTI; ogath = oil deducts $/bbl; oil tax % of gross
  residue gas: shrink = 1 - residue Mcf / wellhead Mcf (Enverus 8/8 x the statement decimal); gdiff = residue $/Mcf - HH
  NGL (plant products, plant condensate, NGL; gallons / 42): ngly = bbl per MMcf wellhead; nglp = $/bbl / WTI
  gp = gas + NGL deducts $/Mcf wellhead; tax = all taxes / all gross value
Gas-side months are those whose residue (or wet gas) volume is >= 50% of the wellhead gas (a month paid in pieces would
overstate shrink). Results are volume-weighted by operator / contract and by basin. Writes calibration.json.
"""
import json, os, re, importlib.util
import pandas as pd, numpy as np
H = os.path.dirname(os.path.abspath(__file__))
WTI = {"2025-06": 68.17, "2025-07": 68.39, "2025-08": 64.86, "2025-09": 63.96, "2025-10": 60.89, "2025-11": 60.06, "2025-12": 57.97,
       "2026-01": 60.04, "2026-02": 64.51, "2026-03": 91.38, "2026-04": 100.32, "2026-05": 102.13, "2026-06": 84.81,
       "2026-07": 80.46, "2026-08": 83.90, "2026-09": 97.31}                     # EIA Cushing WTI spot, monthly
HH = {"2025-06": 3.02, "2025-07": 3.20, "2025-08": 2.91, "2025-09": 2.97, "2025-10": 3.19, "2025-11": 3.79, "2025-12": 4.26,
      "2026-01": 7.72, "2026-02": 3.62, "2026-03": 3.04, "2026-04": 2.77, "2026-05": 2.94, "2026-06": 3.15,
      "2026-07": 2.89, "2026-08": 2.78, "2026-09": 2.95}                        # EIA Henry Hub spot, monthly
OIL = {"OIL", "CONDENSATE"}; GAS = {"GAS", "RESIDUE GAS", "RESIDUE"}; NGL = {"LIQUID PRODUCTS", "PLANT PRODUCTS", "PLANT CONDENSATE", "NATURAL GAS LIQUIDS", "PRODUCTS", "NGL"}
istax = lambda lab: "TAX" in str(lab).upper() or str(lab).upper() in ("SEV", "FW")
norm = lambda x: re.sub(r"[^A-Z0-9]", "", re.sub(r"\s+(NFCC|NBRR|CODL|NBFHC|CD-FH|CLCDFH|CD-CL)$", "", x.upper()))


def operator_of(path):
    t = open(path).read()[:4000]
    for k, v in (("ANADARKO", "Oxy (Anadarko)"), ("BISON", "Bison IV"), ("ANSCHUTZ", "Anschutz"), ("PETRO-HUNT", "Petro-Hunt"),
                 ("KRAKEN", "Kraken"), ("CONOCOPHILLIPS", "ConocoPhillips"), ("BURLINGTON", "ConocoPhillips"), ("IRON OIL", "Iron Oil"), ("XTO ENERGY", "XTO"), ("DIAMONDBACK", "Diamondback")):
        if k in t:
            return v
    return "?"


def wells_from_sets():
    """{normalized name: (api, basin, {month: (oil, gas)})}"""
    s = importlib.util.spec_from_file_location("p", os.path.join(H, "..", "deals", "omef3-portfolio-jan2027", "pdp_data.py"))
    p = importlib.util.module_from_spec(s); s.loader.exec_module(p)
    out = {}
    for a, v in p.SUBJECT.items():
        ms = pd.period_range(v[2], periods=len(v[4]), freq="M").strftime("%Y-%m")
        out[norm(v[0])] = (a, p.WELL_BASIN.get(a, "DJ (CO)"), {m: (o, g) for m, o, g in zip(ms, v[3], v[4])}, v[7])
    s = importlib.util.spec_from_file_location("m", os.path.join(H, "..", "deals", "madison-hamill", "pdp_data.py"))
    m = importlib.util.module_from_spec(s); s.loader.exec_module(m)
    for a, v in m.SUBJECT.items():                                   # XTO Madison-Hamill 36A-36D (Permian WI, NRI checked on the stubs)
        ms = pd.period_range(v[2], periods=len(v[4]), freq="M").strftime("%Y-%m")
        out[norm(v[0])] = (a, "Permian (TX)", {mo: (o, g) for mo, o, g in zip(ms, v[3], v[4])}, v[7])
    import williston_volumes as WV
    for n, a in WV.API.items():
        out[norm(n)] = (a, WV.BASIN[n], WV.V[a], None)
    return out


def load_lines():
    frames = []
    for d, jf in (("statements", "lines.json"), ("statements_williston", "lines_williston.json"), ("statements_permian", "lines_permian.json")):
        L = pd.DataFrame(json.load(open(os.path.join(H, jf))))
        ops = {}
        for f in os.listdir(os.path.join(H, d)):
            if f.endswith(".txt"):
                c = re.search(r"_([A-Z]?\d{5,12})_(\d{4}-\d\d)", f).group(1)
                ops[c] = operator_of(os.path.join(H, d, f))
        L["operator"] = L.check.map(ops); L["set"] = d
        if d == "statements":       # OMEF III checks Jul-Nov 2026: calibrate on Jul-Sep 2026 production (earlier months are catch-up)
            L = L[L.month.isin(["2026-07", "2026-08", "2026-09"])]
        frames.append(L)
    return pd.concat(frames, ignore_index=True)


def per_well(L, W):
    rows = []
    for well, g in L[L.month.isin(list(WTI))].groupby("well"):
        k = norm(well)
        if k not in W:
            continue
        api, basin, vol, nri_list = W[k]
        main_all = g[g.kind == "main"]
        months = sorted(set(main_all[main_all.value != 0].month) & set(vol))
        if not months:
            continue
        def dec(mo, prods):          # owner decimal: the listed NRI (checked against the statements) or, for wells not on a list,
            if nri_list is not None:  # the positive interest lines in the latest statement that pays the month
                return nri_list
            m = main_all[(main_all.month == mo) & main_all["product"].isin(prods) & (main_all.value > 0)]
            if m.empty:
                return 0.0
            m = m[m.stmt == m.stmt.max()]
            return m.drop_duplicates(["label", "oi", "vol"]).oi.sum()
        def owner_vol(mo, prods):
            m = main_all[(main_all.month == mo) & main_all["product"].isin(prods)]
            return (m.oi * m.vol).sum()
        # months paid in full within these statements (net owner oil >= 50% of decimal x Enverus oil; gas-only wells use gas)
        months = [mo for mo in months if (owner_vol(mo, OIL) >= 0.5 * dec(mo, OIL) * vol[mo][0] > 0) or
                  (vol[mo][0] == 0 and owner_vol(mo, GAS) > 0)]
        if not months:
            continue
        def part(prods, mons):
            gg = g[g.month.isin(mons)]
            m = gg[(gg.kind == "main") & gg["product"].isin(prods)]; d = gg[(gg.kind == "ded") & gg["product"].isin(prods)]
            v = (m.oi * m.vol).sum()
            w = lambda idx: sum(idx[mo] * (m[m.month == mo].oi * m[m.month == mo].vol).sum() for mo in mons) / v if v else np.nan
            tx = d.label.map(istax).astype(bool)
            return dict(vol=v, gross=m.owner_value.sum(), ded=-d.owner_value[~tx].sum(), tax=-d.owner_value[tx].sum(), wti=w(WTI), hh=w(HH),
                        btu=m.btu.dropna().mean())
        o = part(OIL, months)
        gmon = [mo for mo in months if (lambda m: (m.oi * m.vol).sum())(main_all[(main_all.month == mo) & main_all["product"].isin(GAS)])
                >= 0.5 * dec(mo, GAS | OIL) * vol[mo][1] and vol[mo][1] > 0]
        r, n = part(GAS, gmon), part(NGL, gmon)
        n["vol"] /= 42
        gw = sum(dec(mo, GAS | OIL) * vol[mo][1] for mo in gmon); ow = sum(dec(mo, OIL) * vol[mo][0] for mo in months)
        contract = "wet gas (liquids in the gas price)" if (n["vol"] == 0 and (r["btu"] or 0) > 1.2) else "residue + NGL"
        rows.append(dict(well=well, api=api, basin=basin, operator=main_all.operator.iloc[0], contract=contract, months=",".join(months),
                         gas_months=",".join(gmon), oil_vol=o["vol"], oil_gross=o["gross"], oil_ded=o["ded"], oil_tax=o["tax"], oil_wti=o["wti"],
                         oil_vol_enverus=ow, res_vol=r["vol"], res_gross=r["gross"], res_ded=r["ded"], res_tax=r["tax"], res_hh=r["hh"],
                         ngl_vol=n["vol"], ngl_gross=n["gross"], ngl_ded=n["ded"], ngl_tax=n["tax"], ngl_wti=n["wti"], gas_wh=gw))
    return pd.DataFrame(rows)


def metrics(x):
    s = x.sum(numeric_only=True)
    wavg = lambda col, wcol: (x[col] * x[wcol]).sum() / s[wcol] if s[wcol] else np.nan
    gross = s.oil_gross + s.res_gross + s.ngl_gross
    return pd.Series(dict(
        wells=len(x), odiff=s.oil_gross / s.oil_vol - wavg("oil_wti", "oil_vol") if s.oil_vol else np.nan,
        ogath=s.oil_ded / s.oil_vol if s.oil_vol else np.nan, oil_tax=s.oil_tax / s.oil_gross if s.oil_gross else np.nan,
        oil_vs_enverus=s.oil_vol / s.oil_vol_enverus if s.oil_vol_enverus else np.nan,
        shrink=1 - s.res_vol / s.gas_wh if s.gas_wh else np.nan, gdiff=s.res_gross / s.res_vol - wavg("res_hh", "res_vol") if s.res_vol else np.nan,
        ngly=s.ngl_vol / s.gas_wh * 1000 if s.gas_wh else np.nan, nglp=(s.ngl_gross / s.ngl_vol) / wavg("ngl_wti", "ngl_vol") if s.ngl_vol else np.nan,
        gp=(s.res_ded + s.ngl_ded) / s.gas_wh if s.gas_wh else np.nan,
        gp_pct=(s.res_ded + s.ngl_ded) / (s.res_gross + s.ngl_gross) if (s.res_gross + s.ngl_gross) else np.nan,
        tax=(s.oil_tax + s.res_tax + s.ngl_tax) / gross if gross else np.nan, owner_gross=gross))


def price_terms(L, operator):
    """Price-only terms where statement volumes cannot be tied to Enverus (tract-allocated units): oil differential to WTI and
    taxes, NGL price as % of WTI and NGL deducts per bbl at 8/8 property values, and the share of deducts the owner bore."""
    x = L[(L.operator == operator) & L.month.isin(list(WTI))]
    m = x[x.kind == "main"]; d = x[x.kind == "ded"]
    out = dict(operator=operator, months=",".join(sorted(set(m.month))))
    for name, prods in (("oil", OIL), ("ngl", NGL), ("gas", GAS)):
        mm = m[m["product"].isin(prods) & (m.vol > 0)]
        if mm.empty:
            continue
        dd = d[d["product"].isin(prods) & d.month.isin(set(mm.month))]
        tx = dd.label.map(istax).astype(bool)
        vol = mm.vol.sum() / (42 if name == "ngl" else 1)
        bench = (mm.month.map(WTI if name != "gas" else HH) * mm.vol).sum() / mm.vol.sum()
        out[name] = dict(vol_8_8=vol, price=mm.value.sum() / vol, bench=bench,
                         diff=mm.value.sum() / vol - bench, pct_bench=mm.value.sum() / vol / bench,
                         ded_per_unit_8_8=-dd.value[~tx].fillna(0).sum() / vol, ded_pct_8_8=-dd.value[~tx].fillna(0).sum() / mm.value.sum(),
                         owner_ded=-dd.owner_value[~tx].sum(), owner_tax_pct=-dd.owner_value[tx].sum() / mm.owner_value.sum())
    return out


if __name__ == "__main__":
    D = per_well(load_lines(), wells_from_sets())
    by_op = D.groupby(["basin", "operator", "contract"]).apply(metrics, include_groups=False)
    resid = D[D.contract == "residue + NGL"]
    by_basin = resid.groupby("basin").apply(metrics, include_groups=False)
    pd.set_option("display.width", 250); pd.set_option("display.max_columns", 30)
    print(by_op.round(3).to_string()); print("\nresidue + NGL contracts by basin:"); print(by_basin.round(3).to_string())
    L = load_lines()
    PO = [price_terms(L, "Diamondback")]
    print("\nprice-only terms:"); print(json.dumps(PO, indent=1, default=float))
    json.dump(dict(wells=D.to_dict("records"), by_operator=by_op.reset_index().to_dict("records"), price_only=PO,
                   by_basin_residue=by_basin.reset_index().to_dict("records"), wti=WTI, hh=HH),
              open(os.path.join(H, "calibration.json"), "w"), indent=1, default=float)
