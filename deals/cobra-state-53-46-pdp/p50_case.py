"""Offsets-P50 case for the 4 Cobra State PDP wells (2026-12-18). With 7 months of history each well's own fit takes b from the
offsets' median shape and a steep early Da (134-265%); the forecast then runs 30% (oil) / 42% (gas) below what the anchored
offsets did over the next 24 months. This case fits qa, Da and b to each well's anchored offset P50 (pdp_fit.json, weighted by
wells reporting, full overlap) and writes OVERRIDES for a copy of the model in /tmp, so the base model stays on the own-history fit.
Run from toolkit/: python3 ../deals/cobra-state-53-46-pdp/p50_case.py"""
import json, os, shutil, subprocess, sys, numpy as np
from scipy.optimize import least_squares
H = os.path.dirname(os.path.abspath(__file__)); T = os.path.join(H, "..", "..", "toolkit"); sys.path.insert(0, T)
import pdp_fit as F
fit = json.load(open(os.path.join(H, "pdp_fit.json")))["wells"]
OV = {}
for w in fit:
    o = {}
    for s, k in (("o", "oil"), ("g", "gas")):
        p = np.array(w[k]["offsets"]["p50"], float); n = np.array(w[k]["offsets"]["n"], float)
        m = np.isfinite(p) & (n >= 3) & (p > 0); t = (np.arange(len(p)) + 1)[m] / 12; y = p[m]; wt = np.sqrt(n[m])
        q0 = w[k]["anchor"]["last3"]
        r = least_squares(lambda x: wt * (np.log(F.mh(t, x[0], x[1], x[2])) - np.log(y)), [q0, 1.0, 1.0],
                          bounds=([q0 * 0.3, 0.01, 0.01], [q0 * 3, 8.0, 2.0]))
        o[f"{s}_q"], o[f"{s}_da"], o[f"{s}_b"] = round(float(r.x[0]), 1), round(float(r.x[1]), 4), round(float(r.x[2]), 3)
    OV[w["api"]] = o; print(w["name"], o)
json.dump(OV, open(os.path.join(H, "p50_overrides.json"), "w"), indent=1)
tmp = "/tmp/cobra-pdp-p50"; shutil.rmtree(tmp, ignore_errors=True); shutil.copytree(H, tmp)
open(os.path.join(tmp, "pdp_data.py"), "a").write("\nOVERRIDES = " + repr(OV) + "\n")
M = os.path.join(tmp, "p50.xlsx")
subprocess.run([sys.executable, "write_pdp.py", tmp, M], cwd=T, check=True)
subprocess.run([sys.executable, "/mnt/skills/public/xlsx/scripts/recalc.py", M, "900"], check=True, capture_output=True)
import openpyxl
S = openpyxl.load_workbook(M, data_only=True)["Summary"]
res = {S.cell(r, 2).value: S.cell(r, 3).value for r in (11, 12, 19, 20, 22, 25, 28, 34, 35, 36, 37)}
for k, v in res.items(): print(f"{k:<55} {v}")
json.dump({str(k): v for k, v in res.items()}, open(os.path.join(H, "p50_case.json"), "w"), indent=1, default=str)
