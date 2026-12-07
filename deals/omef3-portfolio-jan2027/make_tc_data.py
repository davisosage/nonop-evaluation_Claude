"""Writes tc/<group>/deal_data.py for the DUC / 3PUD type curves of the OMEF III portfolio (Dec 7, 2026).

Offsets: raw/dj_offset_sets.json and raw/other_offset_sets.json (Enverus offset_wells headers, transcribed / screened
2026-12-07); production: raw/offset_prod.json (Enverus production dataset, liquids, gas, ProducingDays; through 2026-09).
Screen: same zone group (DJ Niobrara A/B/C together; Codell; PRB Turner; Mowry; Niobrara), horizontal, lateral >= 5,000 ft,
first production 2019-01 to 2025-09 (12+ months), lateral midpoint within 5 mi of the group's centroid (10 mi where fewer
than 6 wells qualify at 5 mi: Acacia Codell, Torch Mowry and Niobrara).
"""
import json, os
H = os.path.dirname(os.path.abspath(__file__)); R = os.path.join(H, "raw")
dj = json.load(open(os.path.join(R, "dj_offset_sets.json"))); ot = json.load(open(os.path.join(R, "other_offset_sets.json")))
P = json.load(open(os.path.join(R, "offset_prod.json")))
LAST = "2026-09"

def months(a, b):
    y, m = int(a[:4]), int(a[5:7]); out = []
    while f"{y:04d}-{m:02d}" <= b:
        out.append(f"{y:04d}-{m:02d}"); m += 1
        if m > 12: y, m = y + 1, 1
    return out

def wells_block(sets):
    W, D = {}, {}
    for s in sets:
        for a, (name, zone, lat, first, dist) in s.items():
            p = P[a]; ms = sorted(p)
            f0 = min(m for m in ms if p[m][0] > 0 or p[m][1] > 0)
            ml = months(f0, LAST)
            W[a] = (name, int(lat), f0, [round(p.get(m, (0, 0, 0))[0]) for m in ml], [round(p.get(m, (0, 0, 0))[1]) for m in ml], zone, dist, "")
            D[a] = [p.get(m, (0, 0, 0))[2] for m in ml]
    return W, D

def write(group, header, sets, extra):
    d = os.path.join(H, "tc", group); os.makedirs(d, exist_ok=True)
    W, D = wells_block(sets)
    with open(os.path.join(d, "deal_data.py"), "w") as f:
        f.write(f'# {header}\n# Enverus monthly production (gross 8/8) and ProducingDays through {LAST}, pulled 2026-12-07. Built by ../../make_tc_data.py\n')
        f.write("# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi, operator)\nWELLS = {\n")
        for a, v in W.items():
            f.write(f'"{a}": {v!r},\n')
        f.write("}\n")
        f.write(f"DAYS = {json.dumps(D)}\n")
        f.write(f'LAST_MONTH = "{LAST}"\nENV_EUR = {{}}\n')
        f.write(extra)

write("mountain-view", "Mountain View (Chevron, Weld CO) Niobrara A/B/C: 5 mi of the DSU centroid 40.336, -104.880; deal laterals 10,800-16,900 ft",
      [dj["mountainview"]], f'FIT_SET = {sorted(dj["mountainview"])!r}\nMODEL_LATERAL = 15000\nDIRECT_BAND = 2500\n')
write("ruh-state", "Ruh State 11-12-7 (Verdad, Weld CO) Niobrara A/B/C: 5 mi of 40.503, -104.262; deal laterals ~9,600 ft",
      [dj["ruh"]], f'FIT_SET = {sorted(dj["ruh"])!r}\n')
niob = {a: v for a, v in dj["acacia"].items() if v[1] != "CODELL"}
write("acacia", "Acacia (Oxy, Weld CO): Niobrara B/C (5 wells) and Codell (3 wells); centroid 40.1145, -104.465; laterals ~10,300-10,600 ft",
      [niob, ot["acacia_codell_10mi"]],
      "ZONES = {\n"
      f' "Niobrara": dict(fit={sorted(niob)!r}, fit_10mi=[], radius="5 mi", note=""),\n'
      f' "Codell": dict(fit={sorted(ot["acacia_codell_10mi"])!r}, fit_10mi=[], radius="10 mi", note="2 Codell wells within 5 mi; widened to 10 mi"),\n'
      "}\n")
write("sluice", "Sluice 4570-2734 (Campbell WY) Turner: 5 mi of 43.840, -105.248; deal laterals ~10,000 ft",
      [ot["sluice"]], f'FIT_SET = {sorted(ot["sluice"])!r}\n')
write("torch-feds", "Torch Feds 4877-23-26 (Anschutz, Johnson WY): Mowry and Niobrara; centroid 44.111, -106.081; laterals ~9,300-9,650 ft",
      [ot["torch_mowry"], ot["torch_niobrara"]],
      "ZONES = {\n"
      f' "Mowry": dict(fit={sorted(ot["torch_mowry"])!r}, fit_10mi=[], radius="10 mi", note="no Mowry well with 12+ months within 5 mi"),\n'
      f' "Niobrara": dict(fit={sorted(ot["torch_niobrara"])!r}, fit_10mi=[], radius="10 mi", note="no Niobrara well with 12+ months within 5 mi"),\n'
      "}\n")
print("ok")
