"""Figures for the Bear Den 29/33/34 investor one-pager: (1) Davis's map (Dec 18, 2026) marked with the offered wells and the
Bear Den 60/61/62 (positions from Enverus SHL/BHL, scaled to the map's section grid: Sec 31 SE corner at the rig, 1 mi = ~93 px);
(2) Middle Bakken type curve vs the 17 offsets (normalized to 10,000 ft), with the 115% investor case."""
import csv, json, os, sys
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
H = os.path.dirname(os.path.abspath(__file__)); D = os.path.dirname(H); sys.path.insert(0, D)
import deal_data as dd
F = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"; FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
ORANGE, BLUE = (244, 114, 48), (37, 125, 224)
# ---- map
S = 2
im = Image.open(sys.argv[1]).convert("RGB"); im = im.resize((im.width * S, im.height * S), Image.LANCZOS)
ov = Image.new("RGBA", im.size, (0, 0, 0, 0)); d = ImageDraw.Draw(ov)
X0, Y0, PPM = 337, 318, 93.0                      # rig = Bear Den 3130 pad (SE/4 SE/4 Sec 31); px per mile
LAT0, LON0 = 47.7625, -102.7520
def px(lat, lon):
    return ((X0 + (lon - LON0) / 0.02155 * PPM) * S, (Y0 - (lat - LAT0) * 69.05 * PPM) * S)
def line(pts, col, w):
    d.line([px(*p) for p in pts], fill=col + (255,), width=w * S, joint="curve")
for a, (nm, z, la, lo, lab, lob) in dd.MAP["subject"].items():
    line([(la, lo), (lab, lob)], ORANGE, 4)
BD = [[(47.7904, -102.7301), (47.7913, -102.7687)],                       # 60-2019H (Enverus SHL -> BHL)
      [(47.7907, -102.7300), (47.8180, -102.7280)],                       # 62-2016H
      [(47.7905, -102.7300), (47.8291, -102.7478)]]                       # 61-2008H (northern leg)
for p in BD: line(p, BLUE, 4)
for c, col in ((px(47.7625, -102.7520), ORANGE), (px(47.7905, -102.7300), BLUE)):
    r = 9 * S; d.ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], fill=col + (255,), outline=(255, 255, 255, 255), width=2 * S)
f = ImageFont.truetype(F, 13 * S); fs = ImageFont.truetype(FR, 11 * S)
def tag(xy, t1, t2, col):
    x, y = xy; w = max(d.textlength(t1, font=f), d.textlength(t2, font=fs)) + 16 * S
    d.rounded_rectangle([x, y, x + w, y + 40 * S], radius=6 * S, fill=(255, 255, 255, 235), outline=col + (255,), width=2 * S)
    d.text((x + 8 * S, y + 4 * S), t1, font=f, fill=col + (255,)); d.text((x + 8 * S, y + 22 * S), t2, font=fs, fill=(40, 40, 40, 255))
tag((372 * S, 236 * S), "Bear Den 29 / 33 / 34", "This offering (EOG, rig on location)", ORANGE)
tag((452 * S, 60 * S), "Bear Den 60 / 61 / 62", "Investors already own (EOG, 2025)", BLUE)
im = Image.alpha_composite(im.convert("RGBA"), ov).convert("RGB"); im.save(os.path.join(H, "map_marked.png"))
# ---- type curve vs offsets (Middle Bakken)
T = json.load(open(os.path.join(D, "tc_offsets.json")))
fit = dd.ZONES["Middle Bakken"]["fit"]
base = np.array([float(r["base_oil"]) for r in csv.DictReader(open(os.path.join(D, "tc_curves.csv")))])
N = 36; m = np.arange(1, N + 1)
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9})
fig, ax = plt.subplots(figsize=(6.4, 3.4), dpi=220)
P = []
for a in fit:
    s = np.array(T[a][0][:N], float); ax.plot(np.arange(1, len(s) + 1), s, color="#c9c9c9", lw=0.8, zorder=1)
for i in range(N):
    v = [T[a][0][i] for a in fit if len(T[a][0]) > i]
    if len(v) >= len(fit) / 2: P.append((i + 1, np.median(v)))
ax.scatter([p[0] for p in P], [p[1] for p in P], s=22, color="#333333", zorder=3, label=f"Offset median (P50), {len(fit)} wells")
ax.plot(m, base[:N], color="#257de0", lw=2, zorder=4, label="Type curve (100%)")
ax.plot(m, base[:N] * 1.15, color="#f47230", lw=2, ls="--", zorder=4, label="Investor case (115%)")
ax.set_yscale("log"); ax.set_xlim(0.5, N + 0.5); ax.set_ylim(1500, 80000)
ax.set_xlabel("Months on production"); ax.set_ylabel("Oil, bbl/month per 10,000 ft")
ax.set_yticks([2000, 5000, 10000, 20000, 50000]); ax.yaxis.set_minor_formatter(matplotlib.ticker.NullFormatter())
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v/1000:g}k"))
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.grid(axis="y", color="#eeeeee", lw=0.8); ax.tick_params(colors="#555555")
ax.legend(frameon=False, loc="upper right", fontsize=8)
ax.text(0.01, 0.02, "Grey: each offset well. Middle Bakken, 2021-2025 completions within 5 mi; median shown while half or more report.",
        transform=ax.transAxes, fontsize=6.5, color="#666666")
fig.tight_layout(); fig.savefig(os.path.join(H, "type_curve.png")); print("ok", len(P))
