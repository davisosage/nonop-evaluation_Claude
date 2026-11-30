"""Builds deal_data.py for the Tetris DSU (Prairie Operating Co., 42 planned Niobrara / Codell wells, T8N R65W & R66W, Weld Co CO).
Raw Enverus pulls in raw/ (2026-11-30, Enverus connector): offsets_10mi_raw.json (offset_wells, 10 mi of the centroid, first prod
2018+, truncated by the connector at 9.1 mi), selection.json / offsets_hdr.json (screen.py), prod_*.json (production dataset:
liquids, gas, ProducingDays; last reported month 2026-09)."""
import csv, glob, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
sel = json.load(open(os.path.join(H, "raw", "selection.json")))
hdr = json.load(open(os.path.join(H, "raw", "offsets_hdr.json")))
prod = {}
for f in glob.glob(os.path.join(H, "raw", "prod_*.json")):
    t = json.load(open(f))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"] or 0)))


def series(a):
    p = prod[a]; last = max(p)
    first = min(m for m in p if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0))
        o.append(round(v[0])); g.append(round(v[1])); d.append(v[2])
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d


ex = "; ".join(f"{n} ({w})" for a, n, z, w in sel["excluded"])
L = ["# Enverus monthly production (gross 8/8) and ProducingDays, pulled 2026-11-30 via the Enverus connector (production dataset).",
     "# Tetris DSU (Prairie Operating Co.; ECMC Docket 261000253; 42 planned Niobrara / Codell wells from the Mega Man and Pac-Man pads,",
     "# T8N R65W Secs 8, 17-20, 29, 32 and T8N R66W Secs 13, 24, Weld Co CO). DSU centroid = mean of the 42 planned lateral midpoints",
     "# (Lat40 development drawing on the PLSS grid): 40.6533, -104.7075.",
     "# Offsets: horizontal, Enverus NIOBRARA A / B / C (zone Niobrara) or CODELL (zone Codell), lateral midpoint within 5 mi, lateral",
     "# >= 5,000 ft, first production 2020-01 to 2025-10 (12+ months by 2026-09), proppant >= 1,100 lb/ft (modern design).",
     "# Exception (Davis 2026-11-30): Prairie's Simpson 36 pad (first production Dec-25, 10 months) is included.",
     "# Excluded inside 5 mi: " + ex + ".",
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator, proppant_lb_ft)", "WELLS = {"]
DAYS = {}; last = []
for a in sorted(set(sel["ten"]["Codell"]) | set(sel["ten"]["Niobrara"]) & set(prod)):
    if a not in prod: continue
    r = hdr[a]; first, o, g, d = series(a); DAYS[a] = d; last.append(max(prod[a]))
    L.append(f'"{a}": ({r["WellName"]!r}, {float(r["LateralLength_FT"])}, "{first}", {o}, {g}, {r["ENVInterval"]!r}, '
             f'{float(r["DistanceMi"])}, {r["ENVOperator"]!r}, {round(float(r["ProppantIntensity_LBSPerFT"]))}),')
nio, cod = sel["zones"]["Niobrara"], sel["zones"]["Codell"]
WEIGHTED = {a for a in set(nio) | set(sel["ten"]["Codell"]) if a in hdr and (
    (hdr[a]["WellName"].startswith("RUSCH") and "W4" in hdr[a]["WellName"]) or hdr[a]["WellName"].startswith("SIMPSON 36-"))}
c10 = [a for a in sel["ten"]["Codell"] if a in prod]
L += ["}", 'LAST_MONTH = "2026-09"', "",
      "ENV_EUR = {}   # Enverus EUR fields return blank on this subscription; guardrail off", "",
      "# Zones: the filing gives Niobrara vs Codell only (Mega Man 21 Niobrara / 7 Codell, Pac-Man 8 / 6), no bench split, so the",
      "# Niobrara curve is fitted on all three benches (A / B / C) together. Zone 1 = Niobrara (29 of the 42 wells) = TypeCurve tab.",
      f"# Niobrara: {len(nio)} wells inside 5 mi. Codell: {len(cod)} wells inside 5 mi (LOW CONFIDENCE), so the 10-mile Codell set",
      f"# ({len(c10)} wells, rows to 9.1 mi) is the comparison curve.",
      "ZONES = {",
      f'  "Niobrara": dict(radius="5 mi", note="Niobrara A / B / C combined (no bench split in the filing)", fit={nio}, fit_10mi=[]),',
      f'  "Codell": dict(radius="5 mi", note="", fit={cod}, fit_10mi={c10}),',
      "}", "",
      "# Weights in the monthly mean (Davis 2026-11-30: put more weight on Prairie's newest design). The Rusch W-series pad",
      "# (first production Sep-25) and the Simpson 36 pad (Dec-25) count as two wells each; every other offset counts as one.",
      "# They are 10-13 months old, so the weight moves the early months and the level of the curve; b still comes from the",
      "# 24+ month wells.",
      "WEIGHTS = {" + ", ".join(f'"{a}": 2.0' for a in sorted(WEIGHTED)) + "}", "",
      "# Enverus ProducingDays by month (production dataset); build_tc.py scales a partial first month",
      "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}"]
open(os.path.join(H, "deal_data.py"), "w").write("\n".join(L) + "\n")

# ---- Offset Map: planned laterals laid on the PLSS grid from the Lat40 drawing (no permits in Enverus yet).
# Grid from Enverus offsets (Polaris 8-66-34, Superior 8-67-21-23, Simpson 36): R65W / R66W line -104.717, Secs 17/18 line -104.698,
# 17/16 line -104.679; T8N rows: 40.6835 (6/7), 40.669 (12/13), 40.6545 (18/19), 40.640 (24/25), 40.6255 (30/31), 40.611 (T7N).
from wells_layout import LAYOUT       # noqa: E402  (same module fill_model.py uses)
cc = lambda r: (float(r["Latitude"]), float(r["Longitude"]), float(r["Latitude_BH"]), float(r["Longitude_BH"]))
raw = {r["API_UWI"].replace("-", ""): r for r in csv.DictReader(io.StringIO(
    json.load(open(os.path.join(H, "raw", "offsets_10mi_raw.json")))[0]["text"].split("\n", 1)[1])) if r.get("DistanceMi")}
SUBJ = {w["id"]: (w["name"], w["zone"], *w["ep"], *w["bhl"]) for w in LAYOUT}   # entry point -> BHL (the lateral itself)
MAP = dict(centroid=(40.6533, -104.7075), radius_mi=5, subject=SUBJ,
           offsets={a: (*cc(hdr[a]), hdr[a]["ENVOperator"]) for a in set(sel["zones"]["Niobrara"]) | set(sel["ten"]["Codell"])},
           excluded={a: (n, z, w, *cc(raw[a])) for a, n, z, w in sel["excluded"]})
with open(os.path.join(H, "deal_data.py"), "a") as fh:
    fh.write("\n# Coordinates for the Offset Map tab: planned Tetris laterals (drawing on the PLSS grid), fit wells, screened-out wells\n")
    fh.write("MAP = " + repr(MAP) + "\n")
print({"Niobrara": len(nio), "Codell": len(cod), "Codell 10mi": len(c10)}, "LAST", max(last))
