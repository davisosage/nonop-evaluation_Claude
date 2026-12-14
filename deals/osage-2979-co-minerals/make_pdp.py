"""Builds pdp_data.py for the three producing (PDP template) deals of the Osage 2979 CO minerals package.
    python3 make_pdp.py <key>
Royalty interests (Minerals): WI 0, NRI from Davis's table or the attached check stubs. Effective date Jan 1, 2027 (Davis):
the forecast restarts at the last month Enverus reports for every subject well (2026-09) and cash flow starts Jan-27.
Offsets: Niobrara A/B/C + Codell horizontals within 5 mi (lateral midpoint to the unit centroid) with more history than the
subject wells, lateral >= 5,000 ft, first production 2020+ (Cartwright: 2019+), nearest 40."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import hdr, all_hdr, load_prod, SEL
DEALS = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ZG = {"NIOBRARA A": "Niobrara", "NIOBRARA B": "Niobrara", "NIOBRARA C": "Niobrara", "CODELL": "Codell"}
CFG = {
 "clover": dict(dir="valin-clover-29", hfile="clover_5mi.json", subj=SEL["clover_subj"], off=SEL["clover_off"],
   nri=0.02755 / 1600 * 0.125, lease=0.875, centroid=(40.110, -104.936), op="OCCIDENTAL",
   name="Valin - Oxy Clover 29 (12 wells, 11 producing; 1,600-ac DSU: 2N-67W Sec 29 W2 + Sec 30, 2N-68W Sec 25)",
   src="Davis's table: 0.02755 NMA / 1,600 ac x 12.5% (DSU legal from Davis 12/14); not yet in pay"),
 "whitney": dict(dir="calleja-whitney", hfile="whitney_5mi.json", subj=SEL["whitney_subj"], off=SEL["whitney_off"],
   nri=0.00003134, lease=0.8125, centroid=(40.442, -104.749), op="CHEVRON",
   name="Calleja - Chevron Whitney 02N-16N (16 wells, 15 producing; 01N P&A)",
   src="Chevron check stubs (Sep-Nov 2026 checks E000119872 / E000126699 / E000133819): RI 0.00003134 on WHITNEY 02N-16N; table: 1.25 NMA"),
 "cartwright": dict(dir="vera-sharlene-cartwright", hfile="cartwright_12mi.json", subj=SEL["cart_subj"], off=SEL["cart_off"],
   nri=0.00007423, lease=0.8125, centroid=(40.415, -104.156), op="BISON",
   name="Vera Sharlene - Bison Cartwright 5-61 24-1-5 to 24-1-10 (6 wells in pay)",
   src="Bison IV check stubs (checks 220083 / 221983 / 223955, Sep-Nov 2026): RI 0.00007423 on Cartwright 5-61 24-1-5 to 24-1-10; table: 0.7125 NMA"),
}
LAST = "2026-09"
def series(p, last):
    ms = sorted(m for m in p if m <= last)
    first = min(m for m in ms if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0, 0, 0, 0)); o.append(round(v[0])); g.append(round(v[1])); d.append(v[2] or 0)
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d
def main(key):
    c = CFG[key]; H = all_hdr(); H.update(hdr(c["hfile"])); prod = load_prod()
    subj = [a for a in c["subj"] if a in prod and any(v[0] + v[1] > 0 for v in prod[a].values())]
    skipped = [a for a in c["subj"] if a not in subj]
    first_sub = min(series(prod[a], LAST)[0] for a in subj)
    L = [f'"""{c["name"]}. Interest: {c["src"]}. Enverus pulls 2026-12-14 (production through {LAST}).',
         f'Offsets: Niobrara / Codell horizontals within 5 mi of {c["centroid"]}, older than the subject wells. Built by ../osage-2979-co-minerals/make_pdp.py.',
         f'Subject wells with no production (left out): {skipped or "none"}."""',
         f'DEAL = dict(name={c["name"].split(" (")[0]!r}, basin="DJ (CO)", deal_type="Minerals", effective="2027-01", asking_price=0, operator={c["op"]!r})',
         'PRICE_DECK = "prices/deck_2026-12-11_wti70.csv"   # NYMEX strip 12/11/26, WTI held at $70 from Dec-27 (Davis 12/14)',
         f'LAST_MONTH = "{LAST}"', 'ZONE_GROUPS = {"NIOBRARA A": "Niobrara", "NIOBRARA B": "Niobrara", "NIOBRARA C": "Niobrara", "CODELL": "Codell"}',
         "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, wi, nri, lease_nri)", "SUBJECT = {"]
    DAYS = {}
    for a in subj:
        r = H[a]; f, o, g, d = series(prod[a], LAST); DAYS[a] = d
        L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{f}", {o}, {g}, {r["ENVInterval"]!r}, 0.0, {c["nri"]!r}, {c["lease"]}),')
    L += ["}", "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi)", "OFFSETS = {"]
    used = []
    for a in c["off"]:
        if a not in prod or a not in H: continue
        r = H[a]
        if r["FirstProdDate"][:7] >= first_sub: continue
        f, o, g, d = series(prod[a], max(prod[a])); DAYS[a] = d; used.append(a)
        L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{f}", {o}, {g}, {r["ENVInterval"]!r}, {float(r["DistanceMi"])}),')
    L += ["}", "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
    _c = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
    MAP = dict(centroid=c["centroid"], radius_mi=5, subject={a: (H[a]["WellName"], H[a]["ENVInterval"].title(), *_c(H[a])) for a in subj},
               offsets={a: (*_c(H[a]), H[a]["ENVOperator"]) for a in used}, excluded={})
    L += ["MAP = " + repr(MAP)]
    open(os.path.join(DEALS, c["dir"], "pdp_data.py"), "w").write("\n".join(L) + "\n")
    print(key, len(subj), "subject;", len(used), "offsets; skipped", skipped, "NRI", c["nri"])
if __name__ == "__main__":
    for k in sys.argv[1:]: main(k)
