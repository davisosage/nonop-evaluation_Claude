"""Builds deal_data.py for the three undeveloped (Minerals, Non-Op template) deals of the Osage 2979 CO package.
    python3 make_nonop.py <deal_dir> <config key>
Offsets: Enverus offset_wells from the DSU centroid (lateral midpoint distance), Niobrara A/B/C + Codell horizontals,
first production 2020-01 to 2025-09 (12+ months by the 2026-09 last reported month), lateral >= 5,000 ft, proppant
>= 1,100 lb/ft (modern DJ completions). Zone radius rule: 5 mi; under 6 wells -> 10 mi; under 15 -> 10-mile comparison."""
import os, sys, math
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import hdr, load_prod
LAST_MONTH = "2026-09"
ZN = {"CODELL": "Codell", "NIOBRARA A": "Niobrara A", "NIOBRARA B": "Niobrara B", "NIOBRARA C": "Niobrara C"}
CFG = {
 "magnolia": dict(hfile="magnolia_10mi.json", centroid=(40.009, -104.630), model_lateral=15000,
    desc="Oxy Magnolia 35 (Sec 35-T1N-R65W pad), 5 permitted ~3-mile E-W laterals in a 960-ac DSU"),
 "mojack": dict(hfile="mojack_10mi.json", centroid=(40.545, -104.528), model_lateral=None,
    desc="Chevron Mojack AB27 pad, 12 DUCs, ~10,200 ft E-W laterals in a 1,280-ac DSU (Sec 27 area, T7N-R64W)"),
 "cartwright": dict(hfile="cartwright_12mi.json", centroid=(40.415, -104.156), model_lateral=15000,
    desc="Bison Cartwright 5-61 24-1-5 to 24-1-10, 6 producing ~3-mile N-S Niobrara B / C laterals (first production Jul-26)"),
 "windflower": dict(hfile="windflower_10mi.json", centroid=(40.616, -104.630), model_lateral=15000,
    desc="Oxy Windflower South, 9 wells permits in process, 3-mile E-W laterals, Secs 34-36-T8N-R65W (1,920-ac DSU)"),
}
def ok(r):
    return ("2020-01" <= r["FirstProdDate"][:7] <= "2025-09" and float(r["LateralLength_FT"] or 0) >= 5000
            and float(r["ProppantIntensity_LBSPerFT"] or 0) >= 1100)
def series(p, log, a):
    m = sorted(k for k in p if k <= LAST_MONTH)
    while m and p[m[0]][0] + p[m[0]][1] <= 0: m.pop(0)
    o = [p[k][0] for k in m]; g = [p[k][1] for k in m]; d = [p[k][2] or 0 for k in m]
    keep = [True] * len(o)
    for i in range(1, len(o) - 1):
        j = i - 1
        while j > 0 and not keep[j]: j -= 1
        if o[i] <= 0.35 * max(o[j], 1) and g[i] <= 0.35 * max(g[j], 1):
            keep[i] = False; log.append(f"{a} {m[i]}: shut-in month removed")
    k = [i for i in range(len(o)) if keep[i]]
    return m[0], [round(o[i]) for i in k], [round(g[i]) for i in k], [d[i] for i in k]
def build(deal_dir, key, subject, extra_py=""):
    c = CFG[key]; H = hdr(c["hfile"]); prod = load_prod(); log = []
    for s in subject: H.pop(s, None)
    WELLS, DAYS = {}, {}
    cand = {z: [] for z in ZN.values()}
    for a, r in sorted(H.items(), key=lambda kv: float(kv[1]["DistanceMi"])):
        zn = ZN.get(r["ENVInterval"])
        if zn and ok(r) and a in prod: cand[zn].append((float(r["DistanceMi"]), a))
    zones, notes = {}, {}
    want = {v[1] for v in subject.values()}
    for zn, L in cand.items():
        if zn not in want: continue
        five = [a for d, a in L if d <= 5]
        rad = 5
        for R in (5, 10):
            if len([a for d, a in L if d <= R]) >= 6: rad = R; break
        else: rad = 10
        fit = [a for d, a in L if d <= rad]
        n24 = sum(1 for a in fit if len([k for k in prod[a] if k <= LAST_MONTH]) >= 24)
        ten = [a for d, a in L if d <= 10] if (len(fit) < 15 or n24 < 3) else []   # 10-mi comparison / b source
        zones[zn] = dict(radius=f"{rad} mi", note=("" if rad == 5 else f"only {len(five)} screened wells inside 5 mi; widened to {rad} mi"),
                         fit=fit, fit_10mi=ten)
    for zn, z in zones.items():
        for a in set(z["fit"] + z["fit_10mi"]):
            r = H[a]; first, o, g, dd = series(prod[a], log, a)
            WELLS[a] = (r["WellName"], float(r["LateralLength_FT"]), first, o, g, r["ENVInterval"], float(r["DistanceMi"]), r["ENVOperator"],
                        round(float(r["ProppantIntensity_LBSPerFT"] or 0)))
            DAYS[a] = dd
    order = sorted(zones, key=lambda z: -len(zones[z]["fit"]))
    excluded = []
    for a, r in H.items():
        if float(r["DistanceMi"]) > 5 or ZN.get(r["ENVInterval"]) is None or a in WELLS: continue
        L = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0); fp = r["FirstProdDate"][:7]
        why = (f"lateral {L:,.0f} ft" if L < 5000 else f"first prod {fp} (pre-2020)" if fp < "2020-01"
               else f"first prod {fp} (under 12 months)" if fp > "2025-09" else f"proppant {pp:,.0f} lb/ft (legacy design)" if pp < 1100 else "no production")
        excluded.append((a, r["WellName"], ZN[r["ENVInterval"]], why))
    _c = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
    MAP = dict(centroid=c["centroid"], radius_mi=5, subject=subject,
               offsets={a: (*_c(H[a]), H[a]["ENVOperator"]) for a in WELLS},
               excluded={e[0]: (e[1], e[2], e[3], *_c(H[e[0]])) for e in excluded[:150]})
    L = [f'"""Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-12-14 (Enverus connector, production dataset).',
         f"{c['desc']}. DSU centroid {c['centroid']}. Offsets: Niobrara A/B/C and Codell horizontals, lateral midpoint within",
         "5 mi (10 mi where a zone has under 6), first production 2020-01 to 2025-09, lateral >= 5,000 ft, proppant >= 1,100 lb/ft.",
         'Built by ../osage-2979-co-minerals/make_nonop.py."""',
         "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator, proppant_lb_ft)", "WELLS = {"]
    L += [f'"{a}": {w!r},' for a, w in WELLS.items()]
    L += ["}", f'LAST_MONTH = "{LAST_MONTH}"', "ENV_EUR = {}",
          "ZONES = {" + ", ".join(f'"{zn}": {zones[zn]!r}' for zn in order) + "}",
          f"FIT_SET = ZONES[{order[0]!r}]['fit']", "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
    if c["model_lateral"]:
        L += [f"MODEL_LATERAL = {c['model_lateral']}   # 3-mile deal wells: curve fitted at 15,000 ft (Davis, Dec 2026)", "DIRECT_BAND = 2500"]
    L += ["MAP = " + repr(MAP), extra_py]
    open(os.path.join(deal_dir, "deal_data.py"), "w").write("\n".join(L) + "\n")
    open(os.path.join(deal_dir, "make_deal_data.log"), "w").write("\n".join(log) + "\n")
    for zn in order:
        z = zones[zn]; n24 = sum(1 for a in z["fit"] if len(WELLS[a][3]) >= 24)
        nl = sum(1 for a in z["fit"] if WELLS[a][1] > 12500)
        print(f"  {zn}: {len(z['fit'])} wells at {z['radius']} ({n24} with 24+ mo, {nl} over 12,500 ft); 10-mi comp {len(z['fit_10mi'])}")
    print(" ", len(WELLS), "wells;", len(excluded), "excluded inside 5 mi;", len(log), "shut-in months removed")
