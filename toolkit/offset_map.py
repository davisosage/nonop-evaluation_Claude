"""Offset Map tab (Non-Op and PDP templates): a plan-view map of the deal wells and every candidate offset, and a table of
the wells used to build the type curve (or the forecast check) with their distance to the deal.

Deal data (deal_data.py / pdp_data.py), optional:
    MAP = dict(
        centroid=(lat, lon),                         # DSU centroid = mean of the deal wells' lateral midpoints
        radius_mi=5,                                 # comp radius drawn as a ring (zones with a wider radius get their own ring)
        subject={api: (name, zone, shl_lat, shl_lon, bhl_lat, bhl_lon)},              # the wells we are investing in
        offsets={api: (shl_lat, shl_lon, bhl_lat, bhl_lon, operator)},                # every well in the fit sets
        excluded={api: (name, zone, reason, shl_lat, shl_lon, bhl_lat, bhl_lon)},     # screened out (grey on the map)
    )
Distances: lateral midpoint (mean of surface and bottom hole) to the centroid, and to the nearest deal well's lateral
midpoint, great-circle miles. Without MAP the tab says so and lists the fit wells with the distance the deal data carries.
"""
import math
import os

import numpy as np

MI_PER_DEG = 69.0


def nice(op):
    """Operator name in title case, short all-caps words kept (SM Energy, APA Corp, SOGC LLC)."""
    return " ".join(w if (len(w) <= 4 and w.isupper() and w not in ("CORP", "EAST", "WEST")) else w.title() for w in str(op or "").split())


def midpoint(c):
    return ((c[0] + c[2]) / 2.0, (c[1] + c[3]) / 2.0)


def miles(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 3958.8 * 2 * math.asin(math.sqrt(h))


def rows(MAP, fit):
    """fit: list of dicts (api, name, zone, set, first, lateral, operator, distance) for the wells used. Returns table rows
    with distance to the centroid and to the nearest deal well."""
    out = []
    subj = (MAP or {}).get("subject", {})
    sm = {a: midpoint(v[2:6]) for a, v in subj.items()}
    cen = (MAP or {}).get("centroid")
    for w in fit:
        c = (MAP or {}).get("offsets", {}).get(w["api"])
        r = dict(w)
        if c and cen:
            mp = midpoint(c[:4])
            r["dist_centroid"] = miles(mp, cen)
            if sm:
                zl = f"{w.get('zone') or ''} {w.get('set') or ''}".lower()
                same = [a for a in sm if str(subj[a][1]).lower() and str(subj[a][1]).lower() in zl]
                near = min(same or list(sm), key=lambda a: miles(mp, sm[a]))
                r["nearest"], r["dist_nearest"] = subj[near][0], miles(mp, sm[near])
            if not r.get("operator") and len(c) > 4:
                r["operator"] = c[4]
        else:
            r["dist_centroid"] = w.get("distance")
        out.append(r)
    return out


def draw(MAP, table, png, title, zone_radius=None):
    """Plan view in miles east / north of the centroid."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    cen = MAP["centroid"]
    k = math.cos(math.radians(cen[0]))
    xy = lambda la, lo: ((lo - cen[1]) * MI_PER_DEG * k, (la - cen[0]) * MI_PER_DEG)
    fig, ax = plt.subplots(figsize=(11, 9.5), dpi=110)
    zones = []
    for r in table:
        if r["set"] not in zones:
            zones.append(r["set"])
    cmap = ["#1f77b4", "#2ca02c", "#9467bd", "#ff7f0e", "#17becf", "#8c564b"]
    col = {z: cmap[i % len(cmap)] for i, z in enumerate(zones)}
    for a, v in (MAP.get("excluded") or {}).items():
        (x1, y1), (x2, y2) = xy(v[3], v[4]), xy(v[5], v[6])
        ax.plot([x1, x2], [y1, y2], color="#bbbbbb", lw=0.9, ls="--", zorder=1)
    for r in table:
        c = MAP["offsets"].get(r["api"])
        if not c:
            continue
        (x1, y1), (x2, y2) = xy(c[0], c[1]), xy(c[2], c[3])
        ax.plot([x1, x2], [y1, y2], color=col[r["set"]], lw=1.3, alpha=0.85, zorder=2)
        ax.plot((x1 + x2) / 2, (y1 + y2) / 2, "o", color=col[r["set"]], ms=3, zorder=3)
    subj = sorted(MAP["subject"].items(), key=lambda kv: xy(kv[1][4], kv[1][5])[0])
    many = len(subj) > 3
    for i, (a, v) in enumerate(subj):
        (x1, y1), (x2, y2) = xy(v[2], v[3]), xy(v[4], v[5])
        ax.plot([x1, x2], [y1, y2], color="#d62728", lw=2.4, zorder=5, solid_capstyle="round")
        if len(subj) > 12:          # large units (e.g. Tetris, 42 wells): labels would stack off the chart
            continue
        lab = v[0].split()[-1] if many else v[0]
        ax.annotate(lab, (x2, y2), fontsize=7, color="#d62728", xytext=(4 + (i % 2) * 2, -10 - 9 * i if many else -8),
                    textcoords="offset points", zorder=6,
                    arrowprops=dict(arrowstyle="-", color="#d62728", lw=0.4) if many else None)
    ax.plot(0, 0, "*", color="black", ms=14, zorder=7)
    rings = sorted(set([float(MAP.get("radius_mi", 5))] + [float(x) for x in (zone_radius or [])]))
    th = np.linspace(0, 2 * np.pi, 361)
    for rr in rings:
        ax.plot(rr * np.cos(th), rr * np.sin(th), color="black", lw=1, ls=":", zorder=4)
        ax.text(rr * 0.71, rr * 0.71, f"{rr:g} mi", fontsize=9, zorder=8)
    h = [plt.Line2D([], [], color="#d62728", lw=2.4, label=f"Deal wells ({len(MAP['subject'])})")]
    h += [plt.Line2D([], [], color=col[z], lw=1.5, marker="o", ms=3,
                     label=f"{z} ({sum(1 for r in table if r['set'] == z)} wells)") for z in zones]
    if MAP.get("excluded"):
        h.append(plt.Line2D([], [], color="#bbbbbb", lw=1, ls="--", label=f"Screened out ({len(MAP['excluded'])})"))
    h.append(plt.Line2D([], [], color="black", marker="*", ls="", ms=12, label="DSU centroid"))
    ax.legend(handles=h, loc="upper left", fontsize=8, framealpha=0.9)
    lim = max(rings) * 1.08
    ax.set_xlim(-lim, lim); ax.set_ylim(-lim, lim); ax.set_aspect("equal")
    ax.set_xlabel("Miles east of the centroid"); ax.set_ylabel("Miles north of the centroid")
    ax.grid(alpha=0.25)
    ax.set_title(title, fontsize=11)
    fig.tight_layout(); fig.savefig(png); plt.close(fig)
    return png


def write_sheet(wb, title, note, table, MAP=None, png=None, zone_radius=None, sheet="Offset Map"):
    """Fill the Offset Map tab: title, notes, map image, zone summary, well table."""
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb[sheet] if sheet in wb.sheetnames else wb.create_sheet(sheet)
    for mr in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(mr))
    for row in ws.iter_rows():
        for c in row:
            c.value = None
    ws._images = []
    B, T = Font(bold=True), Font(bold=True, size=14)
    HF = PatternFill("solid", fgColor="D9E1F2")
    ws["B2"] = title; ws["B2"].font = T
    ws["B3"] = note; ws["B3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B3:L3"); ws.row_dimensions[3].height = 48
    r0 = 5
    if MAP and MAP.get("centroid") and png:
        draw(MAP, table, png, title, zone_radius)
        im = XLImage(png); im.width, im.height = int(im.width * 0.62), int(im.height * 0.62)
        ws.add_image(im, "B5")
        r0 = 5 + int(im.height / 20) + 2
    elif not MAP:
        ws["B5"] = "No well coordinates in the deal data (add MAP to deal_data.py / pdp_data.py to draw the map)."
        r0 = 7
    # zone summary
    ws.cell(r0, 2, "Fit set").font = B
    for j, h in enumerate(["Wells", "Nearest to centroid (mi)", "Median (mi)", "Farthest (mi)", "Median to nearest same-zone deal well (mi)",
                           "Operators"]):
        c = ws.cell(r0, 3 + j, h); c.font = B; c.fill = HF; c.alignment = Alignment(wrap_text=True)
    ws.cell(r0, 2).fill = HF
    sets = []
    for r in table:
        if r["set"] not in sets:
            sets.append(r["set"])
    rr = r0 + 1
    for s in sets:
        t = [r for r in table if r["set"] == s]
        d = [r["dist_centroid"] for r in t if r.get("dist_centroid") is not None]
        dn = [r["dist_nearest"] for r in t if r.get("dist_nearest") is not None]
        ops = {}
        for r in t:
            if r.get("operator"):
                ops[nice(r["operator"])] = ops.get(nice(r["operator"]), 0) + 1
        vals = [s, len(t), round(min(d), 2) if d else None, round(float(np.median(d)), 2) if d else None, round(max(d), 2) if d else None,
                round(float(np.median(dn)), 2) if dn else None, ", ".join(f"{k} {v}" for k, v in sorted(ops.items(), key=lambda x: -x[1]))]
        for j, v in enumerate(vals):
            ws.cell(rr, 2 + j, v)
        rr += 1
    # well table
    rt = rr + 1
    heads = ["Fit set", "Well", "API", "Operator", "Zone / interval", "First production", "Lateral (ft)", "Distance to centroid (mi)",
             "Nearest deal well (same zone)", "Distance to nearest deal well (mi)"]
    for j, h in enumerate(heads):
        c = ws.cell(rt, 2 + j, h); c.font = B; c.fill = HF; c.alignment = Alignment(wrap_text=True)
    ws.row_dimensions[rt].height = 30
    for i, r in enumerate(sorted(table, key=lambda r: (sets.index(r["set"]), r.get("dist_centroid") or 0))):
        vals = [r["set"], r["name"], r["api"], nice(r.get("operator")), r.get("zone"), r.get("first"),
                round(r["lateral"]) if r.get("lateral") else None,
                round(r["dist_centroid"], 2) if r.get("dist_centroid") is not None else None,
                r.get("nearest"), round(r["dist_nearest"], 2) if r.get("dist_nearest") is not None else None]
        for j, v in enumerate(vals):
            ws.cell(rt + 1 + i, 2 + j, v)
    if MAP and MAP.get("excluded"):
        rx = rt + len(table) + 3
        ws.cell(rx, 2, "Screened out (grey on the map)").font = B
        for j, h in enumerate(["Well", "API", "Zone / interval", "Reason", "Distance to centroid (mi)"]):
            c = ws.cell(rx + 1, 2 + j, h); c.font = B; c.fill = HF
        for i, (a, v) in enumerate(sorted(MAP["excluded"].items(), key=lambda kv: kv[1][0])):
            d = miles(midpoint(v[3:7]), MAP["centroid"]) if MAP.get("centroid") else None
            for j, x in enumerate([v[0], a, v[1], v[2], round(d, 2) if d is not None else None]):
                ws.cell(rx + 2 + i, 2 + j, x)
    for col, w in zip("ABCDEFGHIJK", [2, 18, 32, 13, 22, 18, 11, 10, 12, 30, 13]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = None
    return ws
