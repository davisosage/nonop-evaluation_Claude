"""Beets & Padilla - Oxy Windflower South (9 wells, permits in process; 3-mile E-W laterals across Secs 34, 35, 36-T8N-R65W,
1,920-ac DSU; Davis 2026-12-14). Not in Enverus yet: well names, zones and spacing are ASSUMED (2 Niobrara A, 2 Niobrara B,
3 Niobrara C, 2 Codell, evenly spaced N-S across the 1-mile-wide DSU)."""
import os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "osage-2979-co-minerals"))
from make_nonop import build
Z = ["Niobrara A", "Codell", "Niobrara B", "Niobrara C", "Niobrara A", "Niobrara C", "Codell", "Niobrara B", "Niobrara C"]
S = {f"WFS{k + 1}": (f"WINDFLOWER SOUTH {k + 1} (assumed)", z, 40.6105 + k * 0.0016, -104.6575, 40.6105 + k * 0.0016, -104.6025)
     for k, z in enumerate(Z)}
build(H, "windflower", S)
