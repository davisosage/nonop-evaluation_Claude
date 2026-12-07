"""OMEF III portfolio valuation (Davis, Dec 7, 2026): remaining value of every asset on the OMEF III list, by Deal Name.

Effective date 1/1/2027, flat $70 WTI / $3.25 HH. Producing wells: the PDP model in this folder (OMEF III Portfolio PDP
Model.xlsx: hyperbolic fit per well on its own Enverus history, pdp_engine cash flows). DUC / 3PUD wells: the type curves in
tc/<group> (toolkit build_tc.py on Enverus offsets), moved to each well's permit lateral on the lateral rule (lateral.py),
first production Jan 2028 (DUC; Davis: producing 12/31/2027) and Jan 2029 (3PUD; producing 12/31/2028), priced and costed
with the same per-basin parameters and formulas as the PDP engine (royalty: NRI x revenue after production taxes, no
deducts or LOE; WI: also its share of deducts, LOE, capex and P&A). Economic limit: the first month 8/8 operating cash flow
(80% lease NRI) is not positive. Writes portfolio.json (consumed by build_workbook.py).
"""
import json, os, sys
import numpy as np, pandas as pd
H = os.path.dirname(os.path.abspath(__file__)); TK = os.path.join(H, "..", "..", "toolkit"); sys.path.insert(0, TK)
import pdp_engine as E, lateral as LAT

MODEL = os.path.join(H, "OMEF III Portfolio PDP Model.xlsx")
inp, wells, prices, _ = E.from_workbook(MODEL)
fit = json.load(open(os.path.join(H, "pdp_fit.json")))
NM = E.NM; J = np.arange(NM)
BASE = (70.0, 3.25)
lst = pd.read_excel(os.path.join(H, "raw", "OMEFIII_Assets_12.7.2026.xlsx"), dtype={"API": str})
lst["k"] = lst.API.fillna("").str.strip().str.zfill(14).str[:10]
sys.path.insert(0, H); from portfolio_config import EXCLUDE_LEASES
lst = lst[~lst.LEASE.isin(EXCLUDE_LEASES)]
row = {r.k: r for _, r in lst.iterrows() if r.k != "0000000000"}

# ---------- producing wells: monthly net cash flow per well from the PDP engine
import pdp_fit as F
from scipy.optimize import brentq
def downside_wells():
    """Davis's PDP downside (deals/pdp-package-jan2027/downside.py): every stream forecast above its offsets' anchored P50
    over the full overlap is re-declined from its actual anchor so its cumulative over that overlap equals the P50."""
    out, changed = [], []
    for w, f in zip(wells, fit["wells"]):
        w = dict(w)
        for s_, key in (("o", "oil"), ("g", "gas")):
            ov = f[key]["offsets"]; n = ov["covered_months"]
            if n < 12 or w["mult"] == 0: continue
            q, Da, b = w[s_ + "_q"], w[s_ + "_da"], w[s_ + "_b"]
            p50 = sum(ov["p50"][:n]); k = np.arange(1, n + 1) / 12
            r = F.mh(k, q, Da, b).sum() / p50
            if r <= 1: continue
            qa = f[key]["anchor"]["q_actual"]
            g = lambda x: F.mh(k, qa, x, b).sum() - p50
            if g(0.001) <= 0: qa = qa * p50 / F.mh(k, qa, 0.001, b).sum(); Dn = 0.001
            else: Dn = brentq(g, 0.001, 50)
            w[s_ + "_q"], w[s_ + "_da"] = qa, Dn
            changed.append((f["name"], key, round(r, 2)))
        out.append(w)
    return out, changed
DOWN, DOWN_CHANGED = downside_wells()

def pdp_cf(price=BASE, mult=1.0, down=False):
    wti, hh = np.full(NM, price[0]), np.full(NM, price[1])
    out = {}
    for w, f in zip(DOWN if down else wells, fit["wells"]):
        net, on, o, g = E.well_cf(w, inp, wti, hh, mult)
        out[f["api"]] = dict(net=net, oil=o * on * w["nri"], gas=g * on * w["nri"])
    return out

import openpyxl, build_pdp_template as T
def basin_params(name):
    """The model's per-basin values used (Inputs G:L, basin defaults after any overrides) for wells with no statement terms."""
    ws = openpyxl.load_workbook(MODEL, data_only=True)["Inputs"]
    col = next(c for c in range(7, 7 + T.NB) if ws.cell(22, c).value == name)
    return {k: float(ws.cell(int(T.I[k][1:]), col).value) for k in T.BASIN_ROW}
P_DJ, P_PRB = basin_params("DJ (CO)"), basin_params("Powder River (WY)")
RGP = float(inp.get("rgp") or 0)                                # royalty bears gas G&P (Inputs C43)

# ---------- type curves (10,000 ft basis, 360 months)
def load_tc(group, zone=None):
    d = os.path.join(H, "tc", group)
    if zone is None:
        a = np.loadtxt(os.path.join(d, "tc_curves.csv"), delimiter=",", skiprows=1); return a[:, 1], a[:, 2]
    a = np.loadtxt(os.path.join(d, "tc_zone_curves.csv"), delimiter=",", skiprows=1); return a[:, 2 * zone - 1], a[:, 2 * zone]
TC = {("mountain-view", None): load_tc("mountain-view"), ("ruh-state", None): load_tc("ruh-state"),
      ("acacia", 1): load_tc("acacia", 1), ("acacia", 2): load_tc("acacia", 2), ("sluice", None): load_tc("sluice"),
      ("torch-feds", 1): load_tc("torch-feds", 1), ("torch-feds", 2): load_tc("torch-feds", 2)}
CAPEX = {"MOWRY": 14_130_540, "NIOBRARA": 12_000_000}   # gross D&C; Mowry = Anschutz Overtime Fed MH AFE (Nov 2026); Niobrara assumed

# Enverus permit headers (2026-12-07): api10 -> (interval, lateral ft)
HDR = json.load(open(os.path.join(H, "raw", "undeveloped_headers.json")))

THIN = {"PARKMAN": "No type curve: 3 Parkman wells with 12+ months within 20 mi (15.8-18.9 mi, one TA); rule needs 6",
        "SHANNON": "No type curve: 1 Shannon well with 12+ months within 20 mi (14.3 mi, 2019); rule needs 6",
        "SUSSEX": "No type curve: no Sussex well with 12+ months within 20 mi (3 Ballard wells at 19-20 mi, first production 2026)",
        "MUDDY": "No type curve: no Muddy horizontal within 20 mi"}

def tc_for(api, lease):
    z, lat = HDR[api]
    if lease == "MOUNTAIN VIEW": return ("mountain-view", None)
    if lease.startswith("RUH STATE"): return ("ruh-state", None)
    if lease == "ACACIA": return ("acacia", 2 if z == "CODELL" else 1)
    if lease == "SLUICE": return ("sluice", None)
    if lease in ("TORCH FEDS", "RILEY FED"):
        return {"MOWRY": ("torch-feds", 1), "NIOBRARA B": ("torch-feds", 2)}.get(z)
    return None

def undeveloped(spec, price=BASE, delay=0, risk=None):
    """spec: dict(api, cat, lease, nri, wi, lat, curve, basin) -> monthly net, net oil, net gas"""
    o10, g10 = TC[spec["curve"]]
    o = LAT.scale_curve(o10, LAT.BASIS, spec["lat"])[0]; g = LAT.scale_curve(g10, LAT.BASIS, spec["lat"])[0]
    if "start" in spec:                                              # producing, not yet in Enverus (Riley Fed 15 MH): curve from its age
        start = spec["start"]
    else:
        start = (12 if spec["cat"] == "2DUC" else 24) + delay       # month index of first production (Jan 2027 = 0)
    P = P_DJ if spec["basin"] == "DJ" else P_PRB
    k0 = max(0, -start); s0 = max(0, start)
    n = max(0, min(len(o) - k0, NM - s0))
    oo = np.zeros(NM); gg = np.zeros(NM); oo[s0:s0 + n] = o[k0:k0 + n]; gg[s0:s0 + n] = g[k0:k0 + n]
    age = J - start + 1
    rate = np.where(age > 36, P["tax2"], P["tax1"])
    wti, hh = price
    rev = (oo * (wti + P["odiff"]) + gg * (1 - P["shrink"]) * (hh + P["gdiff"]) + gg / 1000 * P["ngly"] * wti * P["nglp"]) * (1 - rate)
    ded = gg * P["gp"] + oo * P["ogath"]
    loe = np.where(age >= 1, P["loe_fix"], 0) + gg * P["loe_mcf"] + oo * (P["loe_bbl"] + P["wor"] * P["swd"])
    op8 = 0.80 * rev - ded - loe
    on = np.zeros(NM)
    for j in range(s0, NM):
        if op8[j] > 0 and (j == s0 or on[j - 1] == 1): on[j] = 1
        else: break
    on[J >= inp["life_m"]] = 0
    rgp = RGP * spec["nri"] * gg * P["gp"] if spec["wi"] == 0 else 0.0   # royalty share of gas G&P, as pdp_engine
    net = on * (spec["nri"] * rev - spec["wi"] * (ded + loe) - rgp)
    if spec["wi"] > 0:
        net[max(0, start - 3)] -= spec["wi"] * spec["capex"]             # D&C 3 months before first production
        end = int(on.sum()) + s0
        if end < NM: net[end] -= spec["wi"] * P["pa"]
    f = 1.0 if risk is None else risk.get(spec["cat"], 1.0)
    return dict(net=net * f, oil=oo * on * spec["nri"] * f, gas=gg * on * spec["nri"] * f)

# Riley Fed 4776-15-22-15 MH (listed 1PDP, no API): producing on the Anschutz statements (Aug 2026 13,749 bbl, Sep 12,778 bbl gross,
# owner decimal 0.00004058) but not in Enverus yet. Aug / Sep match curve months 3 / 4, so first production Jun 2026 (Jan 2027 =
# producing month 8), on the Torch Feds Mowry curve at the lateral of its sister RILEY FED 4776-15-22-16 MH (49-005-79267, 9,567 ft, completed). Key = the 15W
# pending permit API so the asset keeps one row.
RILEY_API, RILEY_LAT, RILEY_START = "4900579263", 9567, -7
SPECS, ZERO = [], []
for _, r in lst.iterrows():
    cat = r.RES_CAT
    if cat == "1PDP" and r.LEASE != "RILEY FED": continue
    api = RILEY_API if r.LEASE == "RILEY FED" else r.k
    nri = 0 if pd.isna(r.APO_NRI) else r.APO_NRI / 100
    wi = r.APO_WI / 100
    if r.LEASE == "TORCH FEDS": nri = wi * 0.80                      # Davis 12/7: NRI = 0.04% x 80% lease NRI
    curve = tc_for(api, r.LEASE) if api in HDR else None
    base = dict(api=api, deal=r.DEAL_NAME, project=r.PROJECT, lease=r.LEASE, well=r.WELL_NO, op=r.OPERATOR, cat=cat, list_cat=r.RES_CAT,
                wi=wi, nri=nri, nri_list=None if pd.isna(r.APO_NRI) else r.APO_NRI)
    reason = None
    if nri <= 0: reason = "No NRI on the list (blank)" if pd.isna(r.APO_NRI) else "NRI 0 on the list"
    elif curve is None: reason = THIN[HDR[api][0]]
    if reason:
        ZERO.append(dict(base, reason=reason, zone=HDR.get(api, ['', 0])[0], lat=HDR.get(api, ['', 0])[1])); continue
    z, lat = HDR[api]
    if r.LEASE == "ACACIA" and lat > 15000: lat = 10500                  # 17-1HZ permit lateral 21,792 ft exceeds its MD; siblings ~10,500
    if r.LEASE == "RILEY FED": z, lat = "MOWRY", RILEY_LAT
    SPECS.append(dict(base, zone=z, lat=lat, curve=curve, **({"start": RILEY_START} if r.LEASE == "RILEY FED" else {}), basin="DJ" if api.startswith("05") else "PRB",
                      capex=CAPEX.get("MOWRY" if z == "MOWRY" else "NIOBRARA", 0)))

def disc(net, r):
    return float((net / (1 + r) ** ((J + 0.5) / 12)).sum())

def run(price=BASE, mult=1.0, delay=0, risk=None, down=False):
    """per-asset monthly cash flows {key: dict(net, oil, gas, deal, cat)}"""
    out = {}
    for api, v in pdp_cf(price, mult, down).items():
        r = row[api]; out[api] = dict(v, deal=r.DEAL_NAME, cat="1PDP")
    for s in SPECS:
        out[s["api"]] = dict(undeveloped(s, price, delay, risk), deal=s["deal"], cat=s["cat"])
    return out

if __name__ == "__main__":
    RATES = [0, 0.08, 0.10, 0.12, 0.15, 0.20]
    base = run()
    assets = []
    for k, v in base.items():
        assets.append(dict(key=k, deal=v["deal"], cat=v["cat"], **{f"pv{int(r*100)}": disc(v["net"], r) for r in RATES},
                           net_oil=float(v["oil"].sum()), net_gas=float(v["gas"].sum()),
                           cf12=float(v["net"][:12].sum()), boed0=float((v["oil"][0] + v["gas"][0] / 6) / 31)))
    sens = {}
    for name, kw in [("$60 / $2.75", dict(price=(60, 2.75))), ("$65 / $3.00", dict(price=(65, 3.0))), ("$70 / $3.25 (base)", {}),
                     ("$75 / $3.50", dict(price=(75, 3.5))), ("$80 / $3.75", dict(price=(80, 3.75))),
                     ("PDP forecast -15%", dict(mult=0.85)), ("PDP forecast +15%", dict(mult=1.15)),
                     ("PDP downside: above-offset streams matched to offsets' P50", dict(down=True)),
                     ("DUC / 3PUD 6 months later", dict(delay=6)), ("DUC / 3PUD 12 months later", dict(delay=12)),
                     ("3PUD risked 50%", dict(risk={"3PUD": 0.5})), ("DUC 75% / 3PUD 50%", dict(risk={"2DUC": 0.75, "3PUD": 0.5})),
                     ("No DUC / 3PUD value (PDP only)", dict(risk={"2DUC": 0.0, "3PUD": 0.0}))]:
        res = run(**kw)
        by = {}
        for k, v in res.items():
            d = by.setdefault(v["deal"], np.zeros(NM)); d += v["net"]
        sens[name] = {deal: {f"pv{int(r*100)}": disc(n, r) for r in RATES} for deal, n in by.items()}
    grid = {}
    for p in [(60, 2.75), (65, 3.0), (70, 3.25), (75, 3.5), (80, 3.75)]:
        res = run(price=p); tot = sum(v["net"] for v in res.values())
        grid[f"${p[0]} / ${p[1]:.2f}"] = {f"pv{int(r*100)}": disc(tot, r) for r in RATES}
    json.dump(dict(assets=assets, specs=[{k: v for k, v in s.items() if k != "curve"} | {"curve": f"{s['curve'][0]}" + (f" zone {s['curve'][1]}" if s['curve'][1] else "")} for s in SPECS],
                   zero=ZERO, down_changed=DOWN_CHANGED, sens=sens, grid=grid), open(os.path.join(H, "portfolio.json"), "w"), indent=1, default=float)
    df = pd.DataFrame(assets)
    print(df.groupby(["deal", "cat"])[["pv10"]].sum().round(0).to_string())
    print("TOTAL PV10", round(df.pv10.sum()), " PV0", round(df.pv0.sum()))
    for k, v in grid.items(): print(k, {a: round(b) for a, b in v.items()})
