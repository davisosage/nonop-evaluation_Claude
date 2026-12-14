"""Shared loaders for the Osage 2979 Colorado minerals package (Dec 2026). Raw Enverus pulls (2026-12-14) in raw/."""
import json, glob, csv, io, os
H = os.path.dirname(os.path.abspath(__file__))
def hdr(name):
    t = json.load(open(os.path.join(H, "raw", name)))[0]["text"]
    t = "\n".join(l for l in t.split("\n")[1:] if not l.startswith("[trunc"))
    return {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(t))}
def all_hdr():
    out = {}
    for n in ("magnolia_10mi.json", "clover_5mi.json", "mojack_10mi.json", "whitney_5mi.json", "windflower_10mi.json", "cartwright_12mi.json"):
        for a, r in hdr(n).items(): out.setdefault(a, r)
    return out
def load_prod():
    prod = {}
    for f in sorted(glob.glob(os.path.join(H, "raw", "prod_*.json"))):
        t = json.load(open(f))[0]["text"]
        t = "\n".join(l for l in t.split("\n")[1:] if not l.startswith("["))
        for r in csv.DictReader(io.StringIO(t)):
            if not r.get("ProducingMonth"): continue
            prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
                float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0),
                int(float(r["ProducingDays"] or 0)) if r["ProducingDays"] else None, float(r.get("WaterProd_BBL") or 0))
    return prod
SEL = json.load(open(os.path.join(H, "raw", "selection.json")))
