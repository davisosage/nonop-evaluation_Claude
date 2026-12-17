"""Replaces pdp_3306105494.png (own-history fit) with the decline cases actually used. Run after pdp_fit.py, before run_write_pdp.py."""
import json, os, sys, numpy as np, matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit")); import pdp_fit as F
f = json.load(open(H + "/pdp_fit.json"))["wells"][0]; C = json.load(open(H + "/cases.json"))
fig, ax = plt.subplots(1, 2, figsize=(13, 4.4))
for a, key, s, u in ((ax[0], "oil", "o", "bbl/month"), (ax[1], "gas", "g", "Mcf/month")):
    h = np.array(f[key]["history"]); A = len(h); k = np.arange(1, 94)
    ov = f[key]["offsets"]; n = 93
    a.fill_between(A + np.arange(1, n + 1), ov["p25"][:n], ov["p75"][:n], color="#9E9E9E", alpha=.2, lw=0, label="Offsets P25-P75, aligned on age")
    a.plot(A + np.arange(1, n + 1), ov["p50"][:n], color="#757575", lw=1, ls=":", label="Offsets P50, aligned on age")
    for nm, c, ls, lw in (("base", "#E65100", "-", 2.4), ("lift", "#1565C0", "--", 1.4), ("low", "#6A1B9A", "--", 1.4)):
        x = C[nm]; a.plot(A + k, F.mh(k / 12, x[s + "_q"], x[s + "_da"], x[s + "_b"]), color=c, ls=ls, lw=lw, label={"base": "Base: fitted to offsets' P50", "lift": "Downside: post-jump analogs", "low": "Low: median recovery per foot"}[nm])
    a.scatter(np.arange(1, A + 1), h, s=20, color="#212121", zorder=5, label="Actual (Enverus, through Oct 2026)")
    a.axvline(9.5, color="#BDBDBD", lw=1); a.text(9.2, 0.04, "lift change", rotation=90, ha="right", va="bottom", fontsize=8, color="#616161", transform=a.get_xaxis_transform())
    a.set_yscale("log"); a.set_xlabel("Months on production"); a.set_ylabel(u + ", gross"); a.set_title(key.title()); a.grid(alpha=.25, which="both")
ax[0].legend(fontsize=7.5, loc="upper right"); fig.suptitle("LEE 158-94-15A-27-1HS: history and forecast cases", fontsize=11); fig.tight_layout(); fig.savefig(H + "/pdp_3306105494.png", dpi=110)
