"""Parent-well check (Davis, Dec 2026): every horizontal producer (no first-production cutoff, Enverus offset_wells 5.5 mi
from the DSU centroid, raw/parents_hdr.json) whose lateral comes within ~0.5 mi of a deal well's path. Paths are straight
SHL->BHL (deal wells: Enverus permits / EOG plats). Distance = closest approach between the two segments; 'beside' = feet of
the deal lateral that lies within 0.5 mi of the parent lateral."""
import csv, io, json, os, math
H = os.path.dirname(os.path.abspath(__file__))
t = json.load(open(os.path.join(H, "raw", "parents_hdr.json")))[0]["text"].split("\n", 1)[1]
rows = list(csv.DictReader(io.StringIO(t)))
DEAL = {  # name: (zone, shl_lat, shl_lon, bhl_lat, bhl_lon)
 "Ross 114-0616H": ("Three Forks", 48.3713816, -102.5613027, 48.3276732, -102.5098292),
 "Ross 56-0616H": ("Middle Bakken", 48.3714423, -102.5614872, 48.3276762, -102.5142475),
 "Cottonwood 101-3321H": ("Three Forks", 48.3715636, -102.5618560, 48.4156378, -102.5762046),
 "Cottonwood 14-3321H": ("Middle Bakken", 48.3716243, -102.5620405, 48.4156408, -102.5794159),
 "Cottonwood 16-3321H": ("Middle Bakken", 48.3715030, -102.5616716, 48.4156348, -102.5730344)}
LAT0 = 48.376
def xy(lat, lon): return ((lon + 102.556) * 364000 * math.cos(math.radians(LAT0)) / 1.0, (lat - LAT0) * 364000)
def pseg(p, a, b):
    ax, ay = a; bx, by = b; px, py = p; dx, dy = bx - ax, by - ay; L = dx * dx + dy * dy
    u = 0 if L == 0 else max(0, min(1, ((px - ax) * dx + (py - ay) * dy) / L))
    return math.hypot(px - ax - u * dx, py - ay - u * dy)
out = []
for r in rows:
    if not r["Latitude_BH"]: continue
    a = xy(float(r["Latitude"]), float(r["Longitude"])); b = xy(float(r["Latitude_BH"]), float(r["Longitude_BH"]))
    for n, (z, la, lo, lb, lob) in DEAL.items():
        A, B = xy(la, lo), xy(lb, lob)
        pts = [(A[0] + (B[0] - A[0]) * i / 200, A[1] + (B[1] - A[1]) * i / 200) for i in range(201)]
        ds = [pseg(p, a, b) for p in pts]; seglen = math.hypot(B[0] - A[0], B[1] - A[1]) / 200
        dmin = min(min(ds), pseg(a, A, B), pseg(b, A, B))
        beside = sum(seglen for d in ds if d <= 2640)
        if dmin <= 2640 and beside >= 1000:
            out.append(dict(api=r["API_UWI"].replace("-", ""), parent=r["WellName"], op=r["ENVOperator"], interval=r["ENVInterval"],
                            fp=r["FirstProdDate"][:7], lat=round(float(r["LateralLength_FT"] or 0)), lbft=round(float(r["ProppantIntensity_LBSPerFT"] or 0)),
                            status=r["ENVWellStatus"], deal=n, deal_zone=z, dmin_ft=round(dmin), beside_ft=round(beside)))
json.dump(out, open(os.path.join(H, "raw", "parents.json"), "w"), indent=1)
for n in DEAL:
    print("\n==", n, DEAL[n][0])
    for o in sorted([o for o in out if o["deal"] == n], key=lambda o: o["dmin_ft"]):
        print(f'  {o["parent"][:30]:30s} {o["op"][:6]:6s} {o["interval"][:15]:15s} {o["fp"]} lat {o["lat"]:>6} {o["lbft"]:>5}lb/ft {o["status"][:9]:9s} d {o["dmin_ft"]:>5} ft beside {o["beside_ft"]:>6}')
