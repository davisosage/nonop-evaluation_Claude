"""Durdy - Oxy Magnolia 35 (5 permitted wells, Sec 35-T1N-R65W pad, 960-ac DSU). Laterals: permit MD - TVD - 800 ft (Enverus
permit lateral fields are partial for these new permits); ~3-mile E-W laterals assumed."""
import os, sys
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "osage-2979-co-minerals"))
from make_nonop import build
S = {"0512353474": ("MAGNOLIA 35-1HZ", "Niobrara C", 40.009571, -104.630402, 40.00836, -104.65906),
     "0512353475": ("MAGNOLIA 35-2HZ", "Niobrara A", 40.00953, -104.630402, 40.008351, -104.65744),
     "0512353476": ("MAGNOLIA 35-3HZ", "Niobrara B", 40.009489, -104.630403, 40.008321, -104.6025),
     "0512353477": ("MAGNOLIA 35-4HZ", "Niobrara C", 40.009448, -104.630403, 40.008335, -104.6022),
     "0512353478": ("MAGNOLIA 35-5HZ", "Codell", 40.009407, -104.630403, 40.008323, -104.6593)}
build(H, "magnolia", S)
