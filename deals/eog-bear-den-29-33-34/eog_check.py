"""Bear Den / EOG check (Davis, Dec 18 2026: pay close attention to the newer Bear Den producers). Compares each recent EOG
Middle Bakken / Three Forks well near the DSU with the zone type curve moved to the well's own lateral (lateral rule):
cumulative oil and gas at the well's last reported month, both as reported and producing-days adjusted (each month scaled to
a full calendar month, for the 2025-26 offset-frac / downtime months). Writes eog_check.json."""
import csv, json, os, sys, calendar, importlib.util
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit"))
import lateral as LAT
s = importlib.util.spec_from_file_location("dd", os.path.join(H, "deal_data.py")); dd = importlib.util.module_from_spec(s); s.loader.exec_module(dd)
C = {k: [] for k in ("z1_oil", "z1_gas", "z2_oil", "z2_gas")}
for r in csv.DictReader(open(os.path.join(H, "tc_zone_curves.csv"))):
    for k in C: C[k].append(float(r[k]))
CHECK = {"3305310456": "Bear Den 60-2019H", "3305310455": "Bear Den 61-2008H", "3305310454": "Bear Den 62-2016H",
         "3305310636": "Mandaree 138-0706H", "3305310638": "Mandaree 35-0706H", "3305310639": "Mandaree 139-0706H",
         "3305310710": "Mandaree 34-0706HX", "3305310451": "Mandaree 50-2008H", "3305310453": "Mandaree 49-2008H",
         "3305310214": "Mandaree 0916-02H", "3305310215": "Mandaree 0916-03H", "3305310217": "Mandaree 0916-05H",
         "3305310013": "Mandaree 120-1015H", "3305310015": "Mandaree 21-1015H", "3305309880": "Mandaree 48-1015H",
         "3305309879": "Mandaree 148-0916H", "3305310012": "Mandaree 146-1016H", "3305310014": "Mandaree 119-1015H",
         "3305310216": "Mandaree 0916-04H", "3305310452": "Mandaree 149-2008H",
         "3305309669": "Bear Chase North 3MBH (Vitesse)", "3305309670": "Bear Chase North 2TFH (Vitesse)"}
out = []
for a, nm in CHECK.items():
    if a not in dd.WELLS: continue   # screened out of the fit (e.g. low performers)
    w = dd.WELLS[a]; lat, first, o, g, zone = w[1], w[2], w[3], w[4], w[5]
    d = dd.DAYS[a]; z = "z1" if zone == "Middle Bakken" else "z2"
    # drop the partial last month if under half the month before (as build_tc does)
    n = len(o)
    while n > 1 and o[n - 1] < 0.5 * o[n - 2] and d[n - 1] < 20: n -= 1
    y, m = int(first[:4]), int(first[5:])
    adj_o = adj_g = 0.0
    for i in range(n):
        cal = calendar.monthrange(y + (m - 1 + i) // 12, (m - 1 + i) % 12 + 1)[1]
        f = cal / d[i] if d[i] >= 5 else (0 if i else 1)       # months under 5 days: counted as zero then re-added from the curve below
        adj_o += o[i] * min(f, 3); adj_g += g[i] * min(f, 3)
    co = LAT.scale_curve(C[z + "_oil"], 10000, lat)[0] if isinstance(LAT.scale_curve(C[z + "_oil"], 10000, lat), tuple) else LAT.scale_curve(C[z + "_oil"], 10000, lat)
    cg = LAT.scale_curve(C[z + "_gas"], 10000, lat)[0] if isinstance(LAT.scale_curve(C[z + "_gas"], 10000, lat), tuple) else LAT.scale_curve(C[z + "_gas"], 10000, lat)
    to, tg = sum(co[:n]), sum(cg[:n])
    out.append(dict(api=a, well=nm, zone=zone, lateral=lat, first=first, months=n, lowday_months=sum(1 for x in d[:n] if x < 20),
                    oil=sum(o[:n]), tc_oil=to, oil_vs_tc=sum(o[:n]) / to, oil_adj_vs_tc=adj_o / to,
                    gas=sum(g[:n]), tc_gas=tg, gas_vs_tc=sum(g[:n]) / tg, gas_adj_vs_tc=adj_g / tg))
json.dump(out, open(os.path.join(H, "eog_check.json"), "w"), indent=1)
for r in out:
    print(f"{r['well'][:32]:32s} {r['zone'][:6]} {r['lateral']:7.0f} {r['first']} n{r['months']:3d} low{r['lowday_months']} "
          f"oil {r['oil']/1e3:6.0f}k vs TC {r['tc_oil']/1e3:6.0f}k = {r['oil_vs_tc']:5.0%} (days-adj {r['oil_adj_vs_tc']:5.0%})  "
          f"gas {r['gas_vs_tc']:5.0%} ({r['gas_adj_vs_tc']:5.0%})")
