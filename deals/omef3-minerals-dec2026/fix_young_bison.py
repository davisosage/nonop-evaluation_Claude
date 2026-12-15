"""Dec 14 re-check overrides for the young Bison wells (Triggerfish 7-63, Barracuda 7-62; 12-13 months on, 2026-09 last month).
pdp_fit took b from offsets' shape; with the default offsets (2014 ~4,000 ft wells) b fell to 0.01-0.17 and the forecasts ran at ~1/2 of
nearby modern wells. The re-check offsets are the only long-history modern-design wells in the area (Chevron Wells Ranch AE29, Aug-19,
10.6-10.9k ft, 86 months; Bison Whitetail A-4-9, Nov-18). Their median from month 12 to 85 fits oil Da 182% / b 1.42 and gas
Da 107% / b 1.21. Each well keeps its own rate (anchor = 0.95 x its last-3-month average, centred on month 12) and takes that decline.
Oil EUR comes out ~360k (Triggerfish) / ~410k (Barracuda) bbl per 10,000 ft, against ~380-400k for the Chevron 2019 wells.
    python3 fix_young_bison.py mueller-triggerfish omef2-barracuda      (after make_pdp.py and pdp_fit.py)"""
import importlib.util, os, sys
D = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for d in sys.argv[1:]:
    p = os.path.join(D, d, "pdp_data.py"); src = open(p).read().split("\n# Dec 14 re-check")[0]
    s = importlib.util.spec_from_file_location("m", p); m = importlib.util.module_from_spec(s); s.loader.exec_module(m)
    ov = {a: {"o_q": round(0.95 * sum(v[3][-3:]) / 3), "o_da": 1.82, "o_b": 1.42, "g_q": round(0.95 * sum(v[4][-3:]) / 3), "g_da": 1.07, "g_b": 1.21}
          for a, v in m.SUBJECT.items()}
    open(p, "w").write(src.rstrip("\n") + "\n\n# Dec 14 re-check: decline from the modern offsets' median (month 12-85: oil Da 1.82 / b 1.42, gas Da 1.07 / b 1.21),\n"
                       "# anchored on each well's own last 3 months (x 0.95). See ../omef3-minerals-dec2026/fix_young_bison.py.\n"
                       f"OVERRIDES = {ov!r}\n")
    print(d, len(ov), "wells")
