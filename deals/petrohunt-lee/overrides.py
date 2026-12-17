"""Forecast for the Lee 1HS: three decline cases (writes overrides.json for make_pdp_data.py, and cases.json).
Why not the own-history fit: oil rose from 11,301 bbl (Jun-26, 23 days) to 19,011 (Jul-26) with ~$279K of controllable equipment billed
for Jun-26 activity (reads as an artificial-lift change; confirm with Petro-Hunt). One hyperbola through that jump gives Da 7%, R2 ~0.
BASE  "lift-aligned": Middle Bakken wells in the 5-mile pull whose daily rate jumped 30%+ after month 3 (10 wells besides the Lee, 9 of them
      Petro-Hunt), aligned on the jump month; median daily rate from month 5 after the jump relative to months 2-4, times the Lee's Aug-Oct
      average. Da and b are both solved so the forecast's 12- and 24-month volumes equal it, starting from the actual Oct-26 month.
HIGH  toolkit standard: offsets aligned on age and scaled to the Lee's last three months (P50, 24 months), b from the offsets' shape.
LOW   cumulative oil per 10,000 ft at month 37 equals the offsets' median (b as in the base).
Gas: same cases; it carries almost no value (net of deducts). Run from toolkit/: python3 ../deals/petrohunt-lee/overrides.py"""
import json, os, sys, numpy as np
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit"))
import csv, io, glob, pdp_fit as F
from scipy.optimize import brentq, least_squares
d = F.load(H); fit = json.load(open(H + "/pdp_fit.json"))["wells"][0]; S = "3306105494"
rd = lambda f: csv.DictReader(io.StringIO(open(f).read().split("\n", 1)[1]))
hdr = {r["API_UWI"].replace("-", "")[:10]: r for r in rd(H + "/raw/offsets_5mi.txt")}; prod = {}
for f in sorted(glob.glob(H + "/raw/prod_*.txt")):
    for r in rd(f):
        if r.get("ProducingMonth"):
            prod.setdefault(r["API_UWI_Unformatted"][:10], {})[r["ProducingMonth"][:7]] = tuple(float(r[k] or 0) for k in ("LiquidsProd_BBL", "GasProd_MCF", "ProducingDays"))
cum = lambda q, D, b, n: float(F.mh(np.arange(1, n + 1) / 12, q, D, b).sum())
analogs = []
for a, r in hdr.items():
    if a == S or a not in prod or r["ENVInterval"] != "MIDDLE BAKKEN" or r["FirstProdDate"] < "2017": continue
    p = [v for _, v in sorted(prod[a].items())]
    rate = lambda k: np.array([v[k] / v[2] if v[2] >= 15 else np.nan for v in p])
    o, g = rate(0), rate(1)
    for i in range(3, min(18, len(o) - 1)):
        pre = o[max(0, i - 4):i - 1]
        if np.isfinite(o[i]) and np.isfinite(pre).any() and o[i] > 1.3 * np.nanmean(pre) and o[i] >= np.nanmax(o[i:i + 3]):
            if len(o) - i >= 5: analogs.append((r["WellName"], r["ENVOperator"], i + 1, o[i:], g[i:]))
            break
def lift_cum(col, level, n):
    T = np.array([np.r_[x[col][4:] / np.nanmean(x[col][1:4]), np.full(n, np.nan)][:n] for x in analogs])
    return float(np.nansum(np.nanmedian(T, axis=0)) * level), np.isfinite(T).sum(axis=0).tolist(), np.nanmedian(T, axis=0).round(3).tolist()
out = {}; v = d.SUBJECT[S]; lat10 = v[1] / 1e4
for s, col, vol, key in (("o", 3, v[3], "oil"), ("g", 4, v[4], "gas")):
    q = float(vol[-1]); lv = float(np.mean(vol[-3:])); p50 = fit[key]["offsets"]["p50"]
    c12, n_, _ = lift_cum(col, lv, 12); c24, n24, med = lift_cum(col, lv, 24)
    r = least_squares(lambda x: [np.log(cum(q, np.exp(x[0]), x[1], 12) / c12), np.log(cum(q, np.exp(x[0]), x[1], 24) / c24)], [0.1, 0.8], bounds=([-3, 0.01], [3, 2.0]))
    Db, bb = float(np.exp(r.x[0])), float(r.x[1])
    series = [(np.array(x[col], float), F.good_months(np.array(x[col], float), d.DAYS[a], x[2])) for a, x in d.OFFSETS.items()]
    bo = F.offset_b(series, 0); t = sum(p50[:24]); bh = bo if bo > 0.05 else bb
    Dh = brentq(lambda x: cum(q, x, bh, 24) - t, 0.01, 50)
    c37 = [sum(x[col][:37]) / x[1] * 1e4 for x in d.OFFSETS.values() if len(x[3]) >= 37]
    tl = float(np.median(c37)) * lat10 - sum(vol); Dl = brentq(lambda x: cum(q, x, bb, 24) - tl, 0.01, 200)
    for nm, D, b in (("base", Db, bb), ("high", Dh, bh), ("low", Dl, bb)):
        c = out.setdefault(nm, {}); c.update({s + "_q": round(q, 1), s + "_da": round(D, 4), s + "_b": round(b, 4)})
        c[key] = dict(c12=round(cum(q, D, b, 12)), c24=round(cum(q, D, b, 24)), **{f"cum10k_m{13 + n}": round((sum(vol) + cum(q, D, b, n)) / lat10) for n in (24, 48, 93)})
    out[key + "_targets"] = dict(lift12=round(c12), lift24=round(c24), counts=n24, median=med, age24=round(t), low24=round(tl), offsets_at_37=len(c37))
out["analogs"] = [(a, o, m, np.round(x / x[0], 2).tolist()[:14]) for a, o, m, x, _ in analogs]
json.dump(out, open(H + "/cases.json", "w"), indent=1)
json.dump({S: {k: x for k, x in out["base"].items() if k[1] == "_" }}, open(H + "/overrides.json", "w"))
for nm in ("base", "high", "low"): print(nm, out[nm])
for k in ("oil_targets", "gas_targets"): print(k, {x: y for x, y in out[k].items() if x not in ("counts", "median")}, out[k]["counts"][::4])
print(len(analogs), "analogs:", [(a, m) for a, _, m, _, _ in analogs])
