"""Realized pricing terms for the OMEF III wells paid on the revenue statements Davis supplied (Dec 2026), applied per well in the
PDP model (Wells p_* columns, run_write_pdp.py). Source: calibration/calibration.json (calibration/calibrate.py over the parsed
EnergyLink statements, every check ties to its Check Total; Oxy Jul-Sep 2026 production, Bison IV / Anschutz / Petro-Hunt the fully
paid months on the Sep-Nov 2026 checks; benchmarks EIA monthly WTI Cushing and Henry Hub spot).

Each statement group's terms are taken as one set (operator x gas contract), not well by well, so a single odd month on one well
does not move its forecast:
  Oxy wet gas (Nelson, Burge Fed, FL Greens Fed, Speak Fed; 23 wells): gas sold wet, liquids in the gas price, processing fee per Mcf.
  Oxy residue + NGL (Carson, Carter, Tedford, Thermo; 13 wells).
  Bison IV residue + NGL (Barracuda, Benelli, Dittmer, Triggerfish, Whitetail Fed; 44 wells).
  Anschutz residue + NGL (Gracie Fee, PRB; 5 wells).   Petro-Hunt (Lee 158-94-15A-27-1HS, Williston; 1 well, gas from one month).

How the statement terms map onto the PDP engine (pdp_engine.well_cf), royalty wells with Inputs C43 = 1 (royalty bears gas G&P):
  odiff  = oil differential to WTI less any oil transport charged to the royalty (the engine charges royalties no oil gathering)
  shrink = 1 - residue / wellhead gas;  gdiff = residue price - HH;  ngly = NGL bbl per wellhead MMcf;  nglp = NGL price / WTI
  gp     = gas + NGL deducts per wellhead Mcf (borne by the royalty through C43)
  tax    = one rate on all revenue: the oil and gas / NGL statement rates blended by each group's revenue mix.
"""
import json
import os

import numpy as np

_CAL = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "calibration", "calibration.json")
CAL = json.load(open(_CAL))

GROUP_NAMES = {("Oxy (Anadarko)", "wet gas (liquids in the gas price)"): "Oxy wet gas",
               ("Oxy (Anadarko)", "residue + NGL"): "Oxy residue + NGL",
               ("Bison IV", "residue + NGL"): "Bison IV residue + NGL",
               ("Anschutz", "residue + NGL"): "Anschutz residue + NGL",
               ("Petro-Hunt", "residue + NGL"): "Petro-Hunt residue + NGL"}


def _blend_tax(wells, g):
    """Revenue-weighted tax: oil rate and gas / NGL rate, each well's streams per paid month."""
    o = sum(w["oil_gross"] / max(1, len(w["months"].split(","))) for w in wells)
    gn = sum((w["res_gross"] + w["ngl_gross"]) / max(1, len(w["gas_months"].split(","))) for w in wells if w["gas_months"])
    return (g["oil_tax"] * o + g["tax"] * gn) / (o + gn)


def group_terms():
    out = {}
    for g in CAL["by_operator"]:
        key = (g["operator"], g["contract"])
        if key not in GROUP_NAMES:
            continue
        ws = [w for w in CAL["wells"] if (w["operator"], w["contract"]) == key]
        t = _blend_tax(ws, g)
        ngly = 0.0 if not g["ngly"] or np.isnan(g["ngly"]) else g["ngly"]
        nglp = 0.30 if g["nglp"] is None or np.isnan(g["nglp"]) else g["nglp"]
        out[GROUP_NAMES[key]] = dict(odiff=round(g["odiff"] - (g["ogath"] or 0.0), 2), gdiff=round(g["gdiff"], 2), shrink=round(g["shrink"], 4),
                                     ngly=round(ngly, 1), nglp=round(nglp, 3), gp=round(g["gp"], 2), tax1=round(t, 4), tax2=round(t, 4))
    return out


TERMS = group_terms()
REALIZED, WELL_GROUP = {}, {}
for w in CAL["wells"]:
    gname = GROUP_NAMES.get((w["operator"], w["contract"]))
    if gname:
        api = w["api"][-10:]
        REALIZED[api] = TERMS[gname]
        WELL_GROUP[api] = (w["well"], gname)


def backtest():
    """Model net vs statement net per group (statement volumes, each month's benchmark prices)."""
    rows = []
    for gname, t in TERMS.items():
        stmt = mod = 0.0
        for w in CAL["wells"]:
            if WELL_GROUP.get(w["api"][-10:], (None, None))[1] != gname:
                continue
            no, ng = max(1, len(w["months"].split(","))), max(1, len(w["gas_months"].split(","))) if w["gas_months"] else 0
            stmt += (w["oil_gross"] - w["oil_ded"] - w["oil_tax"]) / no
            mod += w["oil_vol"] / no * (w["oil_wti"] + t["odiff"]) * (1 - t["tax1"])
            if ng:
                stmt += (w["res_gross"] - w["res_ded"] - w["res_tax"] + w["ngl_gross"] - w["ngl_ded"] - w["ngl_tax"]) / ng
                g = w["gas_wh"] / ng
                wti = w["ngl_wti"] if w["ngl_wti"] and not np.isnan(w["ngl_wti"]) else w["oil_wti"]
                mod += g * ((1 - t["shrink"]) * (w["res_hh"] + t["gdiff"]) + t["ngly"] / 1000 * wti * t["nglp"]) * (1 - t["tax1"]) - g * t["gp"]
        rows.append((gname, stmt, mod))
    return rows


if __name__ == "__main__":
    for k, v in TERMS.items():
        print(f"{k:28s} {v}")
    for g, s, m in backtest():
        print(f"back-test {g:28s} statements ${s:>10,.0f}/mo  model ${m:>10,.0f}/mo  {m / s - 1:+.1%}")
