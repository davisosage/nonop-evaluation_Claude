"""Chart of every DUC / 3PUD type curve against its offsets' monthly mean (per 10,000 ft basis; Mountain View fitted at 15,000 ft)."""
import json, os, numpy as np, matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
H = os.path.dirname(os.path.abspath(__file__))
sets = []
for g in ["mountain-view", "ruh-state", "sluice"]:
    s = json.load(open(f"{H}/tc/{g}/tc_summary.json")); c = np.loadtxt(f"{H}/tc/{g}/tc_curves.csv", delimiter=",", skiprows=1)
    sets.append((g, s["mean_oil"], s["mean_gas"], c[:, 1], c[:, 2], s["lateral"].get("model_lateral", 10000)))
for g in ["acacia", "torch-feds"]:
    z = json.load(open(f"{H}/tc/{g}/tc_zones.json"))["zones"]; c = np.loadtxt(f"{H}/tc/{g}/tc_zone_curves.csv", delimiter=",", skiprows=1)
    for q in z: sets.append((f"{g} {q['name']}", q["mean_oil"], q["mean_gas"], c[:, 2 * q["zone"] - 1], c[:, 2 * q["zone"]], 10000))
fig, ax = plt.subplots(len(sets), 2, figsize=(12, 3 * len(sets)))
for i, (n, mo, mg, co, cg, ml) in enumerate(sets):
    k = ml / 10000
    for j, (m, cc, lab) in enumerate(((mo, co, "oil bbl/mo"), (mg, cg, "gas Mcf/mo"))):
        a = ax[i, j]; t = np.arange(1, len(m) + 1)
        a.semilogy(t, np.array(m) / k, "o", ms=3, color="purple", label="offset mean (per 10k ft)")
        a.semilogy(np.arange(1, 121), cc[:120], "-", color="darkorange", label="type curve (10k ft)")
        a.set_title(f"{n}: {lab}", fontsize=9); a.legend(fontsize=7)
plt.tight_layout(); plt.savefig(f"{H}/tc_check.png", dpi=70)
