"""LOE and post-completion capital for the Bear Den 60-2019H / 61-2008H / 62-2016H from EOG's JIBs (op months Aug-Nov 2026,
jib_lines.csv from jib_parse.py; every package ties to its Report Total) against Enverus production Jul-Oct 2026 (one-month lag).
Writes jib_terms.json. Davis supplied the JIBs Dec 18, 2026."""
import csv, collections, json, os
H = os.path.dirname(os.path.abspath(__file__))
R = list(csv.DictReader(open(os.path.join(H, "jib_lines.csv"))))
prod = {}
for r in csv.DictReader(open(os.path.join(H, "raw", "prod_subject.csv"))):
    prod[(r["API_UWI_Unformatted"], r["ProducingMonth"][:7])] = (float(r["LiquidsProd_BBL"]), float(r["GasProd_MCF"]), float(r["WaterProd_BBL"] or 0))
A = ["3305310456", "3305310455", "3305310454"]; PM = ["2026-07", "2026-08", "2026-09", "2026-10"]
oil = sum(prod[(a, m)][0] for a in A for m in PM); gas = sum(prod[(a, m)][1] for a in A for m in PM); wat = sum(prod[(a, m)][2] for a in A for m in PM)
loe = [r for r in R if r["afe_type"] == "LOE"]
tot = sum(float(r["gross"]) for r in loe)
swd = sum(float(r["gross"]) for r in loe if r["desc"] == "SALT WATER DISPOSAL & HAULING")
comp = sum(float(r["gross"]) for r in loe if r["desc"] == "COMPRESSION EXPENSE")
wm = 12  # 3 wells x 4 op months
cap = collections.defaultdict(float)
for r in R:
    if r["afe_type"] != "LOE":
        cap[(r["well"].rstrip(",").title(), r["afe_type"])] += float(r["gross"])
lift = sum(v for (w, t), v in cap.items() if t in ("R2G", "E2G", "ERP", "R2E", "MSC"))
T = dict(loe_total_gross=tot, well_months=wm, loe_per_well_month=tot / wm, swd_per_bbl=swd / wat, wor=wat / oil,
         compression_per_mcf=comp / gas, fixed_per_well_month=(tot - swd - comp) / wm,
         oil_bbl=oil, gas_mcf=gas, water_bbl=wat,
         post_completion_capex={f"{w} {t}": round(v) for (w, t), v in sorted(cap.items())},
         lift_capex_per_well=lift / 3,
         note=("R2G / E2G = gas-lift conversions (60, 61, 62), ERP = ESP replacement (62), ~11-12 months after first production "
               "(Oct 2025); FAC = facility AFE. Compression started on the Oct 2026 JIB (after the gas-lift conversions): "
               "$/Mcf is the Oct-Nov charges over Jul-Oct gas."))
json.dump(T, open(os.path.join(H, "jib_terms.json"), "w"), indent=1)
for k, v in T.items(): print(k, v if not isinstance(v, float) else round(v, 3))
