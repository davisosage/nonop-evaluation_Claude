"""Planned Tetris laterals (42) laid out from the Lat40 development drawing (May 11, 2026) and the ECMC application.
Assumptions (Osage Manka; no permits or well-level schedule in the filing): which wells are Niobrara vs Codell inside each pad /
direction, and which wells fall in drilling occupation 1 vs 2 (filing: Occ 1 drilled Q2-27, completed Q3-27, first production
Q4-27; Occ 2 drilled Q2-28, completed Q3-28). Pac-Man north legs are put in Occ 1 and south legs in Occ 2.
Laterals: Mega Man 2-mile N-S across Secs 13/24 (R66W) and 18/19 (R65W), 150 ft setbacks N and S: 10,260 ft.
Pac-Man north legs from the Sec 17/20 line to Sec 8 (150 ft north setback): 10,410 ft; south legs from the 17/20 line through
Secs 20, 29, 32: 15,690 ft."""
L_N, L_S = 40.669, 40.640                     # Mega Man block N / S (Secs 13-18 / 24-19)
SET = 150 / 364000                            # 150 ft in degrees of latitude
LAYOUT = []
mm_zone = ["Niobrara", "Niobrara", "Niobrara", "Codell"] * 7            # 21 Niobrara / 7 Codell, interleaved
mm_occ = {"Niobrara": iter([1] * 10 + [2] * 11), "Codell": iter([1] * 4 + [2] * 3)}
for i in range(28):
    lon = -104.7355 + i * (0.0370 / 27)
    z = mm_zone[i]
    LAYOUT.append(dict(id=f"MM{i + 1:02d}", name=f"Tetris Mega Man {i + 1:02d} ({z})", zone=z, pad="Mega Man", leg="N-S",
                       occ=next(mm_occ[z]), lat_ft=10260, shl=(40.6672, -104.7118), bhl=(L_S + SET, lon), ep=(L_N - SET, lon)))
pm_zone = ["Niobrara", "Codell", "Niobrara", "Codell", "Niobrara", "Codell", "Niobrara"]   # 4 Niobrara / 3 Codell per leg
for leg, occ, lat_ft, bh in (("North", 1, 10410, 40.6835 - SET), ("South", 2, 15690, 40.611 + SET)):
    for i in range(7):
        lon = -104.6970 + i * (0.0170 / 6)
        z = pm_zone[i]
        LAYOUT.append(dict(id=f"PM{leg[0]}{i + 1}", name=f"Tetris Pac-Man {leg} {i + 1} ({z})", zone=z, pad="Pac-Man", leg=leg,
                           occ=occ, lat_ft=lat_ft, shl=(40.6527, -104.6866), bhl=(bh, lon), ep=(40.6545, lon)))
