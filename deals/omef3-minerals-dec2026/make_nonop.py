"""Builds deal_data.py for the undeveloped (Minerals, Non-Op template) deals of the OMEF III minerals package (Dec 2026).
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
 "parsnip": dict(hfile="areaB_dittmer_7mi.json", centroid=(40.026, -104.829), model_lateral=None,
    desc="Oxy Parsnip Fed 20-1 to 20-11HZ, 11 DUCs, ~10,900-12,600 ft W laterals (Niobrara B / C, Codell)"),
 "mountainview": dict(hfile="areaC_mtnview_8mi.json", centroid=(40.333, -104.890), model_lateral=None,
    desc="Chevron Mountain View 01N-24N, 24 wells (12 DUC / drilling, 12 permitted), 10,800-16,900 ft laterals (Niobrara A / B / C)"),
 "ruh": dict(fp_from="2017-01", hfile="areaD_ruh_14mi.json", centroid=(40.503, -104.262), model_lateral=None,
    desc="Verdad Ruh State 11-12-7 1HC-8HB, 8 DUCs, ~9,600 ft E laterals (Niobrara A / B / C)"),
 "acacia": dict(hfile="areaF_acacia_10mi.json", centroid=(40.115, -104.463), model_lateral=None,
    desc="Oxy Acacia 17-1 to 17-8HZ (permitted) + 17-14HZ (producing Jun-25), ~10,300-10,600 ft S laterals"),
 "blacktip": dict(fp_from="2017-01", hfile="areaD_ruh_14mi.json", centroid=(40.565, -104.400), model_lateral=15000,
    desc="Bison Blacktip / Blacktip 4.0, 16 wells (permits in process), 8 x 15,000 ft + 8 x 20,000 ft, T7N-R63W Secs 1, 2, 11, 12, 13, 14, 24",
    # Dec 14 re-check: one modern-design curve for every Blacktip well instead of separate Nio B / Nio C curves (the B fit set was
    # mostly 2017 SM 7,400 ft wells, the C set mostly 2025 Bison wells, so the split was vintage, not zone). Fit set = Bison's 2025
    # wells around the unit (Triggerfish 7-63, Barracuda 7-62, Whitetail Fed 7-62: 12-13 months, Nio A / B / C) for the early level,
    # plus the only long-history modern wells in the area for b: Chevron Wells Ranch AE29 (Aug-19, 86 months) and Bison Whitetail A-4-9 (Nov-18).
    fit_apis=["0512352768", "0512352765", "0512352764", "0512352766", "0512352763", "0512352761", "0512352767", "0512352762",
              "0512352800", "0512352801", "0512352802", "0512352803", "0512352804", "0512352805", "0512352806", "0512352807",
              "0512352657", "0512352658", "0512352659", "0512352660", "0512352661", "0512352662",
              "0512338643", "0512338648", "0512348166", "0512338651", "0512348162", "0512346836"], zone_name="Niobrara"),
}
FP_FROM = "2020-01"
def ok(r):
    return (FP_FROM <= r["FirstProdDate"][:7] <= "2025-09" and float(r["LateralLength_FT"] or 0) >= 5000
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
    global FP_FROM
    c = CFG[key]; H = hdr(c["hfile"]); prod = load_prod(); log = []
    FP_FROM = c.get("fp_from", "2020-01")
    for s in subject: H.pop(s, None)
    WELLS, DAYS = {}, {}
    cand = {z: [] for z in ZN.values()}
    for a, r in sorted(H.items(), key=lambda kv: float(kv[1]["DistanceMi"])):
        zn = ZN.get(r["ENVInterval"])
        if zn and ok(r) and a in prod: cand[zn].append((float(r["DistanceMi"]), a))
    zones, notes = {}, {}
    want = {v[1] for v in subject.values()}
    if c.get("fit_apis"):
        from common import dist, mid
        fa = [a for a in c["fit_apis"] if a in H and a in prod]
        for a in fa: H[a]["DistanceMi"] = str(round(dist(c["centroid"][0], c["centroid"][1], *mid(H[a])), 2))
        zones[c["zone_name"]] = dict(radius="7 mi (hand-picked modern-design set)",
            note="One modern-design curve for all zones (Dec 14 re-check): Bison 2025 Triggerfish / Barracuda / Whitetail Fed + Chevron Wells Ranch AE29 (2019) + Bison Whitetail A-4-9 (2018)",
            fit=fa, fit_10mi=[])
        cand = {}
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
         'Built by ../omef3-minerals-dec2026/make_nonop.py."""',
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
