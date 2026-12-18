"""Why the Bear Den 60/61/62 (EOG, first production Oct 2025) look like near-payout wells while the 29/33/34 model pays out in
~20 months: rebuilds each well's 8/8 cash at 100% WI from first production through Oct 2026 (Enverus volumes; EOG realized
terms and JIB LOE / lift capex) at the prices they actually sold into, then the same volumes on the Dec 17, 2026 strip from
Jul 2027 (the deal wells' first-production month), and the model's own curve on both decks. D&C cost for the 60/61/62 is NOT
in the data: assumed at the new Bear Den AFE ($9.67MM for ~9,500 ft) scaled by lateral for D&C (facility $2.24MM flat)."""
import csv, json, os, sys
import numpy as np
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit")); sys.path.insert(0, os.path.join(H, "..", "..", "calibration"))
import engine as E
from calibrate import WTI, HH
BD = os.path.join(H, "..", "bear-den-ccei")
T = json.load(open(os.path.join(BD, "eog_terms.json"))); J = json.load(open(os.path.join(BD, "jib_terms.json")))
WTI = dict(WTI, **{"2026-10": 101.72 - T["odiff"]}); HH = dict(HH, **{"2026-10": 1.53 - T["gdiff"]})   # Oct 2026 from the Dec statement
prod = {}
for r in csv.DictReader(open(os.path.join(BD, "raw", "prod_subject.csv"))):
    prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (float(r["LiquidsProd_BBL"]), float(r["GasProd_MCF"]), float(r["WaterProd_BBL"] or 0))
W = {"3305310456": ("Bear Den 60-2019H", 9086, 0.814571, 357095), "3305310455": ("Bear Den 61-2008H", 14492, 0.814571, 418020),
     "3305310454": ("Bear Den 62-2016H", 9511, 0.816700, 339072 + 370178)}
FAC, DC_PER_FT = 2239750, (9669602.06 - 2239750) / 9523     # D&C per ft from the new AFEs (avg permit lateral)
strip = [(r["month"], float(r["wti"]), float(r["hh"])) for r in csv.DictReader(l for l in open(os.path.join(H, "..", "..", "prices", "strip_2026-12-17.csv")) if not l.startswith("#"))]
S0 = [s for s in strip if s[0] >= "2027-07"]
def cash(o, g, w, lnri, wti, hh, comp_from=None):
    out = []
    for i in range(len(o)):
        rev = o[i] * (wti[i] + T["odiff"]) + g[i] * (1 - T["shrink"]) * (hh[i] + T["gdiff"]) + g[i] / 1000 * T["ngly"] * wti[i] * T["nglp"]
        ded = o[i] * 6.48 + g[i] * T["gp"]
        loe = J["fixed_per_well_month"] + w[i] * J["swd_per_bbl"] + (g[i] * J["compression_per_mcf"] if comp_from is None or i >= comp_from else 0)
        out.append(lnri * rev * (1 - T["tax_blend"]) - lnri * ded - loe)
    return np.array(out)
rows = []
for a, (nm, lat, lnri, lift) in W.items():
    ms = sorted(m for m in prod[a] if m >= "2025-10" and m <= "2026-10")
    o = [prod[a][m][0] for m in ms]; g = [prod[a][m][1] for m in ms]; w = [prod[a][m][2] for m in ms]
    capex = (9669602.06 - FAC) / 9523 * lat + FAC + lift
    act = cash(o, g, w, lnri, [WTI[m] for m in ms], [HH[m] for m in ms], comp_from=ms.index("2026-09"))
    stp = cash(o, g, w, lnri, [s[1] for s in S0[:len(ms)]], [s[2] for s in S0[:len(ms)]])
    rows.append(dict(well=nm, months=len(ms), cum_oil=sum(o), avg_wti=float(np.mean([WTI[m] for m in ms])),
                     cash_actual=float(act.sum()), cash_on_strip=float(stp.sum()), capex_assumed=capex,
                     pct_paid_actual=float(act.sum() / capex), pct_paid_strip=float(stp.sum() / capex)))
# model wells: curve with haircut, 13 months, on the strip and on the Oct25-Oct26 actual price path
M = E.load_model(os.path.join(H, "Bear Den 29-33-34 Williston Non-Op Model.xlsx"))
ms13 = [f"{2025 + (9 + i) // 12}-{(9 + i) % 12 + 1:02d}" for i in range(13)]
for wl in M["wells"]:
    oc, gc = (M["zones"][wl["zone"]] if wl.get("zone") else (M["oil"], M["gas"]))
    oc, gc = E.scaled(oc, wl["lat"], M["glob"])[0][:13] * (1 - wl["haircut"]), E.scaled(gc, wl["lat"], M["glob"])[0][:13] * (1 - wl["haircut"])
    w = oc * J["wor"]
    capex = (wl["drill"] + wl["compl"] + wl["fac"]) * (1 + M["glob"]["overrun"])
    stp = cash(oc, gc, w, wl["lease_nri"], [s[1] for s in S0[:13]], [s[2] for s in S0[:13]])
    act = cash(oc, gc, w, wl["lease_nri"], [WTI[m] for m in ms13], [HH[m] for m in ms13])
    rows.append(dict(well="Model " + wl["name"].title(), months=13, cum_oil=float(oc.sum()), avg_wti=float(np.mean([s[1] for s in S0[:13]])),
                     cash_actual=float(act.sum()), cash_on_strip=float(stp.sum()), capex_assumed=capex,
                     pct_paid_actual=float(act.sum() / capex), pct_paid_strip=float(stp.sum() / capex)))
json.dump(rows, open(os.path.join(H, "bear_den_payout.json"), "w"), indent=1)
print(f"{'well':28s} mo  cum oil  | 8/8 cash @ 2026 prices | @ Dec-17 strip (Jul-27 on) | capex (assumed for 60-62)")
for r in rows:
    print(f"{r['well'][:28]:28s} {r['months']:2d} {r['cum_oil']/1e3:6.0f}k | ${r['cash_actual']/1e6:5.2f}MM = {r['pct_paid_actual']:4.0%} | "
          f"${r['cash_on_strip']/1e6:5.2f}MM = {r['pct_paid_strip']:4.0%} | ${r['capex_assumed']/1e6:5.2f}MM")
print("avg WTI Oct25-Oct26", round(np.mean([WTI[m] for m in ms13]), 2), "| strip Jul27-Jul28", round(np.mean([s[1] for s in S0[:13]]), 2))
