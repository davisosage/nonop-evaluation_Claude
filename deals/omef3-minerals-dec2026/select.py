"""Offset / fit-set selection for every deal; writes raw/selection.json."""
import json, sys
sys.path.insert(0, ".")
from common import *
from deals_cfg import *
ZN = {"NIOBRARA A": "Niobrara A", "NIOBRARA B": "Niobrara B", "NIOBRARA C": "Niobrara C", "CODELL": "Codell", "NIOBRARA": "Niobrara",
      "MOWRY": "Mowry", "TEAPOT": "Teapot", "PARKMAN": "Parkman", "SUSSEX": "Sussex"}
rows = json.load(open("raw/props_rows.json"))
HD = all_hdr()
def dd(r, cen): return dist(cen[0], cen[1], *mid(r))
S = {}
for slug, (nm, area, cen, leases) in PDP.items():
    subj = [r["api10"] for r in rows if r["LEASE"] in leases and r["api10"] and r["RES_CAT"] in ("1PDP", "9PDSI")]
    H = hdr(AREAS[area]); fp = min((HD[a]["FirstProdDate"][:7] for a in subj if a in HD and HD[a]["FirstProdDate"]), default="2026-01")
    groups = {"Teapot"} if area == "WC" else ({"Niobrara A", "Niobrara B", "Niobrara C", "Niobrara", "Mowry"} if area == "WG" else {"Niobrara A", "Niobrara B", "Niobrara C", "Codell"})
    c = [(dd(r, cen), a) for a, r in H.items() if a not in subj and ZN.get(r["ENVInterval"]) in groups and r["FirstProdDate"]
         and "2014-01" <= r["FirstProdDate"][:7] < min(fp, "2024-10") and float(r["LateralLength_FT"] or 0) >= 4000]
    c.sort(); S[slug] = dict(subject=subj, offsets=[a for d, a in c[:25] if d <= 8])
for slug, (nm, area, cen, leases) in NONOP.items():
    if not area: continue
    H = hdr(AREAS[area]); fit = []
    for a, r in H.items():
        if ZN.get(r["ENVInterval"]) in ("Niobrara A", "Niobrara B", "Niobrara C", "Codell") and r["FirstProdDate"] and \
           "2020-01" <= r["FirstProdDate"][:7] <= "2025-09" and float(r["LateralLength_FT"] or 0) >= 5000 and float(r["ProppantIntensity_LBSPerFT"] or 0) >= 1100:
            d = dd(r, cen)
            if d <= 10: fit.append((d, a))
    fit.sort(); S[slug] = dict(fit10=[a for d, a in fit], fit5=[a for d, a in fit if d <= 5])
json.dump(S, open("raw/selection.json", "w"))
for k, v in S.items(): print(k, {kk: len(vv) for kk, vv in v.items()})
