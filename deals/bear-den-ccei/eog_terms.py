"""Realized terms for the EOG Bear Den wells (60-2019H, 61-2008H, 62-2016H; Corps Capital, owner 492754) from the EnergyLink
revenue statements Davis supplied (checks May-Dec 2026, every check ties to its Check Amount). Parsed with
calibration/parse_statements.py (EOG product headers added). Terms use the fully paid production months Jul-Sep 2026 (the EIA
benchmarks in calibration/calibrate.py stop at Sep 2026), volume-weighted over the three wells, 8/8 basis:
  odiff  realized crude + field condensate $/bbl - WTI;  ogath oil deducts (transport, gathering, compression) $/bbl
  shrink 1 - residue Mcf / Enverus wellhead Mcf;  gdiff residue $/Mcf - HH
  ngly   NGL bbl per wellhead MMcf;  nglp NGL $/bbl / WTI;  gp gas + NGL deducts per wellhead Mcf;  tax by stream."""
import csv, glob, io, json, os, sys
H = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(H, "..", "..", "calibration"))
import parse_statements as P
from calibrate import WTI, HH
P.PRODUCTS |= {"CRUDE OIL", "RESIDUE GAS FROM AN OIL WELL"}
API = {"BEAR DEN 60-2019H": "3305310456", "BEAR DEN 61-2008H": "3305310455", "BEAR DEN 62-2016H": "3305310454"}
MONTHS = ["2026-07", "2026-08", "2026-09"]
rows = []
for f in sorted(glob.glob(os.path.join(H, "revenue_statements", "*.txt"))):
    rows += P.parse(f)
chk = {}
for r in rows:
    chk[r["check"]] = chk.get(r["check"], 0) + r["owner_value"]
# Enverus 8/8 wellhead gas and liquids
prod = {}
for r in csv.DictReader(open(os.path.join(H, "raw", "prod_subject.csv"))):
    prod[(r["API_UWI_Unformatted"], r["ProducingMonth"][:7])] = (float(r["LiquidsProd_BBL"]), float(r["GasProd_MCF"]))
OIL, GAS, NGL = {"CRUDE OIL", "CONDENSATE"}, {"RESIDUE GAS FROM AN OIL WELL"}, {"NATURAL GAS LIQUIDS"}
acc = dict(oil_vol=0, oil_val=0, wti_val=0, oil_ded=0, oil_tax=0, res_vol=0, res_val=0, hh_val=0, ngl_vol=0, ngl_val=0, ngl_wti=0,
           gas_ded=0, gas_tax=0, wh_gas=0, wh_oil=0)
for r in rows:
    if r["month"] not in MONTHS or r["well"] not in API:
        continue
    k = r["product"]; v8 = r["value"]
    if r["kind"] == "main":
        if k in OIL:
            acc["oil_vol"] += r["vol"]; acc["oil_val"] += v8; acc["wti_val"] += r["vol"] * WTI[r["month"]]
        elif k in GAS:
            acc["res_vol"] += r["vol"]; acc["res_val"] += v8; acc["hh_val"] += r["vol"] * HH[r["month"]]
        elif k in NGL:
            acc["ngl_vol"] += r["vol"]; acc["ngl_val"] += v8; acc["ngl_wti"] += r["vol"] * WTI[r["month"]]
    else:
        # deduction lines with a zero 8/8 value carry the owner amount only: gross it up with the decimal
        amt = v8 if v8 != 0 else (r["owner_value"] / r["oi"] if r["oi"] else 0)
        tax = "TAX" in r["label"].upper()
        if k in OIL:
            acc["oil_tax" if tax else "oil_ded"] += -amt
        else:
            acc["gas_tax" if tax else "gas_ded"] += -amt
for a in API.values():
    for m in MONTHS:
        acc["wh_oil"] += prod[(a, m)][0]; acc["wh_gas"] += prod[(a, m)][1]
T = dict(
    oil_price=acc["oil_val"] / acc["oil_vol"], wti=acc["wti_val"] / acc["oil_vol"],
    odiff=(acc["oil_val"] - acc["wti_val"]) / acc["oil_vol"], ogath=acc["oil_ded"] / acc["oil_vol"],
    oil_tax=acc["oil_tax"] / acc["oil_val"],
    shrink=1 - acc["res_vol"] / acc["wh_gas"], res_price=acc["res_val"] / acc["res_vol"],
    gdiff=(acc["res_val"] - acc["hh_val"]) / acc["res_vol"],
    ngly=acc["ngl_vol"] / acc["wh_gas"] * 1000, nglp=acc["ngl_val"] / acc["ngl_wti"],
    gp=acc["gas_ded"] / acc["wh_gas"], gas_tax=acc["gas_tax"] / (acc["res_val"] + acc["ngl_val"]),
    oil_vs_enverus=acc["oil_vol"] / acc["wh_oil"])
T["tax_blend"] = (acc["oil_tax"] + acc["gas_tax"]) / (acc["oil_val"] + acc["res_val"] + acc["ngl_val"])
if __name__ == "__main__":
    print("checks:", {k: round(v, 2) for k, v in chk.items()})
    for k, v in T.items():
        print(f"{k:16s} {v:10.4f}")
    json.dump(T, open(os.path.join(H, "eog_terms.json"), "w"), indent=1)
