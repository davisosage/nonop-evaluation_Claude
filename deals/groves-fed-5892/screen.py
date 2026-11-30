"""Comp screen for Groves Fed 5892 31-33 2B-6BX (Chord / Oasis, Middle Bakken, Mountrail Co ND).
Input raw/offsets_15mi_raw.json (Enverus offset_wells, 15 mi of the DSU centroid, MB/UB/LB, first prod 2018+).
Screen (Williston standard, as AJ 30-31-6-7 / PK 29-32): Middle Bakken, first production 2023-01..2025-09 (12+ months by
2026-09), lateral >= 9,000 ft, proppant >= 900 lb/ft (blank proppant kept), TF-named wells out, old DUCs (spud before 2022) out."""
import csv, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "offsets_15mi_raw.json")))[0]["text"].split("\n", 1)[1]
rows = [r for r in csv.DictReader(io.StringIO(t)) if r.get("DistanceMi")]
hdr = {r["API_UWI"].replace("-", ""): r for r in rows}
fit5, fit10, check, excl = [], [], [], []
for a, r in hdr.items():
    d = float(r["DistanceMi"]); nm = r["WellName"]; fp = r["FirstProdDate"][:7]
    if d > 10: continue
    lat = float(r["LateralLength_FT"] or 0); pp = float(r["ProppantIntensity_LBSPerFT"] or 0)
    why = None
    if r["ENVInterval"] != "MIDDLE BAKKEN": why = r["ENVInterval"].title()
    elif "TF" in nm.split()[-1].replace("HF", ""): why = "TF-named"
    elif fp < "2023-01": why = f"first production {fp} (pre-2023)"
    elif r["SpudDate"][:4] < "2022": why = f"spud {r['SpudDate'][:4]}, completed {r['CompletionDate'][:4]} (old DUC)"
    elif fp > "2025-09":
        if d <= 5: check.append(a)
        why = f"first production {fp} (<12 months)"
    elif lat < 9000: why = f"lateral {lat:,.0f} ft"
    elif pp and pp < 900: why = f"{pp:,.0f} lb/ft"
    if why:
        if d <= 5: excl.append((a, nm, why))
        continue
    (fit5 if d <= 5 else fit10).append(a)
fit10 = fit5 + fit10
json.dump(dict(fit5=fit5, fit10=fit10, check=check, excluded=excl), open(os.path.join(H, "raw", "selection.json"), "w"), indent=1)
json.dump({a: hdr[a] for a in set(fit10) | set(check) | {e[0] for e in excl}}, open(os.path.join(H, "raw", "offsets_hdr.json"), "w"))
for a in fit5: print("FIT5", hdr[a]["WellName"], hdr[a]["ENVOperator"], hdr[a]["FirstProdDate"][:7], hdr[a]["LateralLength_FT"], hdr[a]["DistanceMi"])
print(len(fit5), "fit5;", len(fit10), "fit10;", len(check), "check")
for e in excl: print("EXCL", e)
for a in check: print("CHECK", hdr[a]["WellName"], hdr[a]["FirstProdDate"][:7], hdr[a]["LateralLength_FT"], hdr[a]["DistanceMi"])
