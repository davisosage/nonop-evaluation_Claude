"""Builds pdp_data.py for the producing (PDP template) deals of the OMEF III minerals package.   python3 make_pdp.py [slug ...]
Royalty / ORRI interests (Minerals): WI 0; NRI = stub decimal where a Dec-2026 statement shows one, else the OMEF III property
file's APO_NRI (in percent). Effective date Jan 1, 2027 (Davis); production through 2026-09 (Enverus). P&A wells left out."""
import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import hdr, all_hdr, load_prod, AREAS
from deals_cfg import PDP, STUB_OVERRIDE
DEALS = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
H = os.path.dirname(os.path.abspath(__file__))
LAST = "2026-09"
# Modern long-history offsets for the young Bison wells north of Greeley (7N-62/63W): the default pick (nearest 25, 2014+) was
# mostly 2014 Crow Creek / Wells Ranch ~4,000 ft wells, whose shape pinned b at 0.01-0.17 on Triggerfish and Barracuda (Dec 14 re-check).
# Area D has only these 6 wells from 2018-24 with >= 7,000 ft laterals and >= 1,100 lb/ft: Chevron Wells Ranch AE29 (Aug-19, 10.6-10.9k ft,
# 86 months) and Bison Whitetail A-4-9 (Nov-18, 9.5k ft, 95 months).
MODERN_D = ["0512338643", "0512338648", "0512348166", "0512338651", "0512348162", "0512346836"]
OFFSET_OVERRIDE = {"mueller-triggerfish": MODERN_D, "omef2-barracuda": MODERN_D, "susan-rand": [a for a in MODERN_D if a != "0512346836"]}
BISON = {"odiff": -2.89, "ogath": 0, "gp": 2.44, "tax1": 0.0493, "tax2": 0.0493}
OXY = {"odiff": -2.82, "ogath": 0}
INPUTS = {"jeff-ford-benelli": BISON, "huett-dittmer": BISON, "omef2-barracuda": BISON, "mueller-triggerfish": BISON,
          "nelson-carson": OXY, "thermo-lupton": OXY,
          "omef2-gracie-fee": {"odiff": -3.64, "ogath": 0, "tax1": 0.112, "tax2": 0.112}}
INOTE = {"BISON": "Bison IV stubs to OMEF III (Benelli 7-60, Sep-26): oil -$2.89 net of $1.27/bbl gathering + transport; gas gathering $2.44/Mcf to the royalty; taxes 4.93%.",
         "OXY": "Oxy (Anadarko) stubs Sep-26: oil $94.49 vs WTI $97.31 (-$2.82); transport not charged to the royalty.",
         "WY": "Anschutz stub (Riley Fed, Sep-26): oil $93.67 vs WTI $97.31 (-$3.64); WY taxes ~11.2% (AV 5.6%, severance 5.4%, conservation)."}
ZG = {"NIOBRARA A": "Niobrara", "NIOBRARA B": "Niobrara", "NIOBRARA C": "Niobrara", "NIOBRARA": "Niobrara", "CODELL": "Codell",
      "MOWRY": "Mowry", "TEAPOT": "Teapot"}
def series(p, last):
    ms = sorted(m for m in p if m <= last)
    first = min(m for m in ms if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0, 0, 0, 0)); o.append(round(v[0])); g.append(round(v[1])); d.append(v[2] or 0)
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d
def main(slug):
    nm, area, cen, leases = PDP[slug]
    rows = json.load(open(os.path.join(H, "raw", "props_rows.json"))); HD = all_hdr(); A = hdr(AREAS[area]); prod = load_prod()
    S = json.load(open(os.path.join(H, "raw", "selection.json")))[slug]
    wy = area in ("WG", "WC")
    L, DAYS, MAPS, skipped = [], {}, {}, []
    rmap = {r["api10"]: r for r in rows if r["api10"]}
    if slug == "omef2-gracie-fee":    # Riley Fed has no API in the file: find it by name in the Enverus pull
        for a, r in A.items():
            if r["WellName"].startswith("RILEY FED 4776-15-22-15"):
                rmap[a] = dict(LEASE="RILEY FED", WELL_NO="4776-15-22-15 MH", APO_NRI=0.004058, LANDING_ZONE="MOWRY", LATERAL=r["LateralLength_FT"], api10=a)
                S["subject"].append(a)
    subj = []
    for a in S["subject"]:
        r = rmap.get(a, {}); h = HD.get(a) or A.get(a)
        if a not in prod or (h and "P & A" in h.get("ENVWellStatus", "")):
            skipped.append(f'{r.get("LEASE")} {r.get("WELL_NO")}'); continue
        recent = [m for m in prod[a] if m >= "2025-10" and prod[a][m][0] + prod[a][m][1] > 0]
        if not recent: skipped.append(f'{r.get("LEASE")} {r.get("WELL_NO")} (no production since Oct-25)'); continue
        lease, wn = r.get("LEASE", ""), str(r.get("WELL_NO", ""))
        nri = STUB_OVERRIDE.get(f"{lease}|{wn}", STUB_OVERRIDE.get(lease, (r.get("APO_NRI") or 0) / 100))
        zone = (h or {}).get("ENVInterval") or (r.get("LANDING_ZONE") or "NIOBRARA").upper()
        if zone not in ZG: zone = "NIOBRARA"
        lat = float((h or {}).get("LateralLength_FT") or r.get("LATERAL") or 5000)
        f, o, g, d = series(prod[a], LAST); DAYS[a] = d
        L.append(f'"{a}": ({(lease + " " + wn)!r}, {lat}, "{f}", {o}, {g}, {zone!r}, 0.0, {nri!r}, 0.8),'); subj.append(a)
        if h: MAPS[a] = (lease + " " + wn, zone.title(), float(h["Latitude"]), float(h["Longitude"]), float(h["Latitude_BH"] or h["Latitude"]), float(h["Longitude_BH"] or h["Longitude"]))
    first_sub = min(L_[L_.index('"20') + 1:L_.index('"20') + 8] for L_ in L)
    out = [f'"""{nm}: {len(subj)} producing wells. Interests: stub decimals (Dec-2026 statements) where shown, else the OMEF III property file.',
           f'Enverus production through {LAST} (pulled 2026-12-14). Left out: {skipped or "none"}. Built by ../omef3-minerals-dec2026/make_pdp.py."""',
           f'DEAL = dict(name={nm!r}, basin={"Powder River (WY)" if wy else "DJ (CO)"!r}, deal_type="Minerals", effective="2027-01", asking_price=0, operator="")',
           'PRICE_DECK = "prices/deck_2026-12-11_wti70.csv"   # NYMEX strip 12/11/26, WTI held at $70 from Dec-27 (Davis 12/14)',
           f'LAST_MONTH = "{LAST}"', f"ZONE_GROUPS = {ZG!r}", "SUBJECT = {"] + L + ["}", "OFFSETS = {"]
    used = []
    last_sub = max(L_[L_.index('"20') + 1:L_.index('"20') + 8] for L_ in L)
    for a in OFFSET_OVERRIDE.get(slug, S["offsets"]):
        r = A.get(a) or HD.get(a)
        if not r or a not in prod or r["FirstProdDate"][:7] >= (last_sub if slug in OFFSET_OVERRIDE else first_sub): continue
        f, o, g, d = series(prod[a], max(prod[a])); DAYS[a] = d; used.append(a)
        out.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"] or 5000)}, "{f}", {o}, {g}, {r["ENVInterval"]!r}, {float(r["DistanceMi"])}),')
    out += ["}", "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
    if slug in INPUTS:
        tag = "BISON" if INPUTS[slug] is BISON else "OXY" if INPUTS[slug] is OXY else "WY"
        out += [f"# {INOTE[tag]}", f"INPUTS = {INPUTS[slug]!r}"]
    MAP = dict(centroid=cen, radius_mi=5, subject={a: MAPS[a] for a in subj if a in MAPS},
               offsets={a: (float(A[a]["Latitude"]), float(A[a]["Longitude"]), float(A[a]["Latitude_BH"] or A[a]["Latitude"]), float(A[a]["Longitude_BH"] or A[a]["Longitude"]), A[a]["ENVOperator"]) for a in used if a in A}, excluded={})
    out += ["MAP = " + repr(MAP)]
    os.makedirs(os.path.join(DEALS, slug), exist_ok=True)
    open(os.path.join(DEALS, slug, "pdp_data.py"), "w").write("\n".join(out) + "\n")
    print(f"{slug}: {len(subj)} subject, {len(used)} offsets; skipped {skipped}")
if __name__ == "__main__":
    for k in (sys.argv[1:] or PDP): main(k)
