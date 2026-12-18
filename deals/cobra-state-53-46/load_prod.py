"""Merges the Enverus production pulls in raw/prod_*.txt (production dataset; gross 8/8 liquids, gas, water, ProducingDays)."""
import csv, glob, io, os
H = os.path.dirname(os.path.abspath(__file__))
def load():
    P = {}
    for f in sorted(glob.glob(os.path.join(H, "raw", "prod_*.txt"))):
        for r in csv.DictReader(io.StringIO(open(f).read().split("\n", 1)[1])):
            if not r.get("ProducingMonth"): continue
            P.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
                float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), float(r["WaterProd_BBL"] or 0), int(float(r["ProducingDays"] or 0)))
    return P
def series(p):
    last = max(p); first = min(m for m in p if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); out = []
    while f"{y:04d}-{mo:02d}" <= last:
        out.append(p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0.0, 0))); mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, out
