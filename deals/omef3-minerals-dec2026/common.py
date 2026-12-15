"""Shared loaders for the OMEF III CO/WY minerals package (Dec 2026). Raw Enverus pulls 2026-12-14 in raw/."""
import json, glob, csv, io, os, math
H = os.path.dirname(os.path.abspath(__file__))
def _rows(path):
    t = json.load(open(path))[0]["text"]
    return "\n".join(l for l in t.split("\n")[1:] if not l.startswith("["))
def hdr(name):
    return {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(_rows(os.path.join(H, "raw", name))))}
AREAS = {"A": "areaA_clover_5mi.json", "B": "areaB_dittmer_7mi.json", "C": "areaC_mtnview_8mi.json", "D": "areaD_ruh_14mi.json",
         "E": "areaE_benelli_12mi.json", "F": "areaF_acacia_10mi.json", "WG": "wy_gracie_15mi.json", "WC": "wy_cudowns_20mi.json"}
def all_hdr():
    out = {}
    for f in AREAS.values():
        for a, r in hdr(f).items(): out.setdefault(a, r)
    return out
def load_prod():
    prod = {}
    for f in sorted(glob.glob(os.path.join(H, "raw", "*prod_*.json"))):
        for r in csv.DictReader(io.StringIO(_rows(f))):
            if not r.get("ProducingMonth"): continue
            prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
                float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0),
                int(float(r["ProducingDays"])) if r.get("ProducingDays") else None, float(r.get("WaterProd_BBL") or 0))
    return prod
def dist(lat1, lon1, lat2, lon2):
    return math.hypot((lat1 - lat2) * 69.0, (lon1 - lon2) * 69.0 * math.cos(math.radians(lat1)))
def mid(r):
    return ((float(r["Latitude"]) + float(r["Latitude_BH"] or r["Latitude"])) / 2, (float(r["Longitude"]) + float(r["Longitude_BH"] or r["Longitude"])) / 2)
