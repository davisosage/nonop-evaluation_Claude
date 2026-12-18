"""Offset outlier screen (Davis, Dec 18 2026: disregard the very low performers). Each Middle Bakken / 1st Three Forks offset inside
5 mi (2019+ shown, so the wells the 2021 cutoff removed are visible) ranked on oil months 2-13 per 10,000 ft (linear per foot;
month 1 skipped as a partial month), as reported and producing-days adjusted, against its zone's 2021+ median. Writes outliers.json."""
import calendar, csv, io, json, os, statistics, glob
H = os.path.dirname(os.path.abspath(__file__)); R = os.path.join(H, "raw")
def rd(f): return list(csv.DictReader(io.StringIO(open(f).read().split("\n", 1)[1])))
hdr = {r["API_UWI"].replace("-", ""): r for r in rd(os.path.join(R, "offsets_5mi.txt"))}
prod = {}
for f in sorted(glob.glob(os.path.join(R, "prod_*.csv"))):
    for r in rd(f):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), float(r["ProducingDays"] or 0))
Z = {"MIDDLE BAKKEN": "Middle Bakken", "1ST THREE FORKS": "Three Forks"}
out = []
for a, r in hdr.items():
    if r["ENVInterval"] not in Z or not ("2019-01" <= r["FirstProdDate"][:7] <= "2025-10") or float(r["LateralLength_FT"] or 0) < 5000 or a not in prod:
        continue
    p = prod[a]; ms = sorted(m for m in p if p[m][0] > 0); first = ms[0]
    y, mo = int(first[:4]), int(first[5:]); seq = []
    for i in range(13):
        k = f"{y + (mo - 1 + i) // 12:04d}-{(mo - 1 + i) % 12 + 1:02d}"; seq.append((k, *p.get(k, (0, 0, 0))))
    k10 = 10000 / float(r["LateralLength_FT"])
    rep = sum(s[1] for s in seq[1:]) * k10
    adj = sum(s[1] * (calendar.monthrange(int(s[0][:4]), int(s[0][5:]))[1] / s[3] if s[3] >= 10 else 1) for s in seq[1:]) * k10
    low = sum(1 for s in seq[1:] if s[3] < 20)
    out.append(dict(api=a, well=r["WellName"], op=r["ENVOperator"].title(), zone=Z[r["ENVInterval"]], first=r["FirstProdDate"][:7],
                    lat=int(float(r["LateralLength_FT"])), lbft=round(float(r["ProppantIntensity_LBSPerFT"] or 0)), dist=float(r["DistanceMi"]),
                    m2_13=rep, m2_13_adj=adj, lowday=low, post2021=r["FirstProdDate"][:7] >= "2021-01"))
for z in ("Middle Bakken", "Three Forks"):
    med = statistics.median(x["m2_13_adj"] for x in out if x["zone"] == z and x["post2021"])
    for x in out:
        if x["zone"] == z: x["vs_median"] = x["m2_13_adj"] / med; x["zone_median"] = med
json.dump(out, open(os.path.join(H, "outliers.json"), "w"), indent=1)
if __name__ == "__main__":
    for z in ("Middle Bakken", "Three Forks"):
        xs = sorted((x for x in out if x["zone"] == z), key=lambda x: x["vs_median"])
        print(f"== {z}: 2021+ median {xs[0]['zone_median']/1e3:.0f} MBO per 10k (months 2-13, days-adjusted)")
        for x in xs[:14] + [None] + xs[-6:]:
            if x is None: print("   ..."); continue
            print(f"  {'' if x['post2021'] else 'pre-21 '}{x['well'][:27]:27s} {x['op'][:7]:7s} {x['first']} {x['lat']:6d} {x['lbft']:5d}lb/ft {x['dist']:.1f}mi "
                  f"{x['m2_13']/1e3:5.0f}k adj {x['m2_13_adj']/1e3:5.0f}k = {x['vs_median']:4.0%}  lowday {x['lowday']}")
