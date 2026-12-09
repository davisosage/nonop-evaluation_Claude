"""Builds pdp_data.py for the Raymond W. Thomas royalty (Critter Creek 1280-acre unit, Secs 10 & 15-T11N-R63W, Weld Co CO;
Bison Operating). Raw Enverus pulls in raw/ (2026-12-09 via the Enverus connector): prod_subject.json, prod_off1.json,
prod_off2.json (production dataset: LiquidsProd_BBL, GasProd_MCF, ProducingDays). Well headers below are copied from the
Enverus offset_wells pulls of 2026-12-09 (1.6 mi, no interval filter, from 2000; and 5 mi, Niobrara A-C / Codell / Fort Hays,
from 2014), centroid of the unit wells' lateral midpoints (40.9297, -104.4195).

Interest (Davis, 2026-12-09; schedule RaymondThomasSchedule12.9.26.xlsx + check stubs): 40 net mineral acres in the NE4 of
Sec 15, 12.5% royalty, OGL to Red River Resources (HBP). Unit decimal = 40 / 1280 x 12.5% = 0.00390625, which is the RI
decimal on his Bison IV stub (Critter Creek 15-5708B / 15-5807B / 15-5807D). Davis: use that decimal on every unit well.
Lease NRI for the 8/8 economic limit: 80% (assumption)."""
import csv, glob, io, json, os
H = os.path.dirname(os.path.abspath(__file__))
DEC = 0.00390625
LEASE_NRI = 0.80
# api: (well, interval, first prod, lateral, lat, lat_bh, lon, lon_bh, lb/ft, distance to centroid mi)
SUBJ = {
    "0512342508": ("CRITTER CREEK 512-1510H", "CODELL", "2017-08", 10072, 40.915956, 40.9433127, -104.415711, -104.4176406, 1842, 0.147),
    "0512346993": ("CRITTER CREEK 15-5708B", "NIOBRARA B", "2019-02", 10030, 40.915955, 40.9434971, -104.414785, -104.4110169, 1424, 0.344),
    "0512342510": ("CRITTER CREEK 15-5807D", "CODELL", "2019-02", 10069, 40.915955, 40.9434945, -104.414844, -104.4126838, 1484, 0.299),
    "0512342509": ("CRITTER CREEK 15-5807B", "NIOBRARA B", "2019-02", 10133, 40.915953, 40.9434855, -104.414899, -104.4143199, 1451, 0.255),
    "0512344709": ("CRITTER CREEK 15-5906B", "NIOBRARA B", "2019-02", 10044, 40.915953, 40.9434795, -104.414954, -104.4159853, 1462, 0.210),
    "0512347302": ("CRITTER CREEK 15-6104BE", "NIOBRARA B", "2019-04", 10076, 40.916245, 40.9434724, -104.424215, -104.4193222, 1507, 0.119),
    "0512347895": ("CRITTER CREEK 15-6104XBW", "NIOBRARA B", "2019-04", 10046, 40.916246, 40.9434622, -104.42416, -104.421055, 1514, 0.163),
    "0512347304": ("CRITTER CREEK 15-6203D", "CODELL", "2019-04", 10146, 40.916245, 40.9434564, -104.424326, -104.4225661, 983, 0.206),
    "0512347303": ("CRITTER CREEK 15-6302B", "NIOBRARA B", "2019-04", 10060, 40.916244, 40.9434492, -104.424378, -104.4241872, 1514, 0.250),
    "0512347299": ("CRITTER CREEK 15-6302D", "CODELL", "2019-04", 10103, 40.91624, 40.9434397, -104.424433, -104.4257979, 1000, 0.293),
    # Enverus header lateral 5,487 ft / MD 13,257 ft (BH 40.9309, mid Sec 10); a second survey runs to 40.9434 (10,059 ft).
    "0512347301": ("CRITTER CREEK 15-6401B", "NIOBRARA B", "2019-04", 5487, 40.916242, 40.930898, -104.424487, -104.4271853, None, 0.537),
}
OFFH = {
    "0512346845": ("CRITTER CREEK 260-1411H", "NIOBRARA B", "2018-10", 10001, 40.916276, 40.9434989, -104.406884, -104.4066785, 1478, 0.664),
    "0512346848": ("CRITTER CREEK 540-1411H", "NIOBRARA B", "2018-10", 10072, 40.916274, 40.9435038, -104.40683, -104.404813, 1502, 0.714),
    "0512346842": ("CRITTER CREEK 250-1411H", "CODELL", "2018-10", 9920, 40.916273, 40.9434929, -104.406776, -104.4029802, 1485, 0.763),
    "0512346853": ("CRITTER CREEK 240-1411H", "NIOBRARA A", "2018-10", 10038, 40.916273, 40.9434867, -104.40672, -104.4010562, 1435, 0.815),
    "0512346703": ("CRITTER CREEK 530-1411H", "NIOBRARA A", "2018-09", 10019, 40.916148, 40.9434861, -104.397218, -104.3992871, 1492, 1.109),
    "0512346702": ("CRITTER CREEK 230-1411H", "CODELL", "2018-09", 10151, 40.916149, 40.9434839, -104.397128, -104.3974938, None, 1.158),
    "0512346704": ("CRITTER CREEK 510-1411H", "NIOBRARA B", "2018-09", 10094, 40.916148, 40.9434727, -104.396947, -104.3937121, 1516, 1.262),
    "0512346700": ("CRITTER CREEK 210-1411H", "CODELL", "2018-09", 9987, 40.916149, 40.9434694, -104.396856, -104.391945, 1533, 1.336),
    "0512342507": ("CRITTER CREEK 562-1527H", "CODELL", "2017-08", 9985, 40.915953, 40.8870449, -104.415803, -104.4171455, 1838, 1.955),
    "0512344711": ("CRITTER CREEK 278-1527H", "NIOBRARA B", "2017-08", 10210, 40.915953, 40.8870573, -104.415619, -104.4152239, 1615, 1.960),
    "0512342583": ("FOX CREEK 501-3403H", "CODELL", "2017-01", 9121, 40.971872, 40.9455227, -104.412219, -104.4126728, 1609, 2.037),
    "0512344763": ("CRITTER CREEK 247-2412H", "NIOBRARA B", "2018-06", 10045, 40.914719, 40.943381, -104.375197, -104.3752936, 1427, 2.311),
    "0512342525": ("CRITTER CREEK 576-2412H", "CODELL", "2018-06", 10066, 40.9147289, 40.9433844, -104.3750268, -104.3743114, 1500, 2.341),
    "0512344765": ("CRITTER CREEK 248-2412H", "NIOBRARA B", "2018-06", 8472, 40.91472, 40.9393425, -104.374833, -104.3730615, 1402, 2.385),
    "0512342263": ("MEADER 4", "CODELL", "2015-12", 10032, 40.945032, 40.9720765, -104.457025, -104.463901, 1025, 2.923),
    "0512344849": ("CRITTER CREEK 295-2425H", "NIOBRARA A", "2018-05", 10068, 40.914719, 40.8872011, -104.375286, -104.3750258, 1520, 3.050),
    "0512342530": ("CRITTER CREEK 575-2425H", "CODELL", "2018-05", 9992, 40.91472612, 40.8872237, -104.3751157, -104.3740034, 1503, 3.073),
    "0512344851": ("CRITTER CREEK 296-2425H", "NIOBRARA B", "2018-05", 9869, 40.914721, 40.8872176, -104.374925, -104.3727789, 1526, 3.102),
    "0512341613": ("FOX CREEK 505-2501H", "CODELL", "2017-05", 10020.6, 40.974731, 40.9450355, -104.373833, -104.3739295, 1814, 3.165),
    "0512344935": ("CRITTER CREEK 202-1807H", "NIOBRARA B", "2018-07", 10091, 40.915603, 40.9432832, -104.482344, -104.4817697, 1502, 3.266),
    "0512342368": ("CRITTER CREEK 537-1807H", "CODELL", "2018-07", 10171, 40.915606, 40.9432909, -104.482433, -104.4828078, 1467, 3.295),
    "0512344933": ("CRITTER CREEK 201-1807H", "NIOBRARA B", "2018-07", 10003, 40.915606, 40.9432861, -104.482525, -104.4840162, 1473, 3.329),
    "0512342582": ("FOX CREEK 222-3422H", "NIOBRARA B", "2017-03", 9223, 40.972283, 41.0000888, -104.412583, -104.4187836, 1457, 3.908),
    "0512341612": ("FOX CREEK 504-2524H", "CODELL", "2017-03", 9278, 40.974371, 41.0005503, -104.3732, -104.3726437, 1565, 4.673),
}
EXCL = {   # api: (well, interval, reason, lat, lon, lat_bh, lon_bh)
    "0512347300": ("CRITTER CREEK 15-6104BW", "NIOBRARA B", "unit well, P&A, no production reported", 40.916244, -104.42427, 40.9434625, -104.4209142),
    "0512348029": ("CRITTER CREEK 14-6401B", "NIOBRARA B", "Secs 11/14 unit; first prod 2019-02 (same age as the subject wells)", 40.915953, -104.41468, 40.9435032, -104.4083579),
    "0512346701": ("CRITTER CREEK 220-1411H", "NIOBRARA B", "Enverus proppant 55 lb/ft (suspect completion record)", 40.916149, -104.397037, 40.9434688, -104.3957479),
    "0512331181": ("CRITTER CREEK 9-15H", "NIOBRARA B", "2010 1-mile Sec 15 well (old 640 spacing), inactive; not in the 1280 unit", 40.916642, -104.411869, 40.9278816, -104.424361),
    "0512331275": ("CRITTER CREEK 5-10H", "NIOBRARA B", "2010 1-mile Sec 10 well (old 640 spacing), ~no production since 2018; not in the 1280 unit", 40.93105, -104.41185, 40.9423572, -104.4260644),
    "0512347305": ("CRITTER CREEK 16-5708B (and the Sec 16/9 and 17/8 2019 pads)", "NIOBRARA B", "first prod 2019-06 to 2019-09 (younger than the subject wells)", 40.916293, -104.431989, 40.9434331, -104.4297361),
}
prod = {}
for f in glob.glob(os.path.join(H, "raw", "prod_*.json")):
    t = json.load(open(f))[0]["text"].split("\n", 1)[1]
    for r in csv.DictReader(io.StringIO(t)):
        prod.setdefault(r["API_UWI_Unformatted"], {})[r["ProducingMonth"][:7]] = (
            float(r["LiquidsProd_BBL"] or 0), float(r["GasProd_MCF"] or 0), int(float(r["ProducingDays"])) if r["ProducingDays"] else None)
LAST = min(max(prod[a]) for a in SUBJ)


def series(a, last):
    p = prod[a]
    months = sorted(m for m in p if m <= last)
    first = min(m for m in months if p[m][0] + p[m][1] > 0)
    y, mo = int(first[:4]), int(first[5:7]); o, g, d = [], [], []
    while f"{y:04d}-{mo:02d}" <= last:
        v = p.get(f"{y:04d}-{mo:02d}", (0.0, 0.0, 0))
        o.append(round(v[0])); g.append(round(v[1])); d.append(v[2] if v[2] is not None else 0)
        mo += 1
        if mo > 12: y, mo = y + 1, 1
    return first, o, g, d


miss = [a for a in list(SUBJ) + list(OFFH) if a not in prod]
L = ['"""Raymond W. Thomas royalty, Critter Creek 1280-acre unit (Secs 10 & 15-T11N-R63W, Weld Co CO; Bison Operating).',
     f"Generated by make_pdp_data.py (Enverus, pulled 2026-12-09; production through {LAST}, the last month every unit well reports).",
     "Royalty decimal 0.00390625 (40 NMA / 1280 x 12.5%) on every unit well, WI 0. Lease NRI 80% for the 8/8 economic limit.",
     "Offsets: Niobrara A-C / Codell, lateral midpoint within 5 mi of the unit centroid (40.9297, -104.4195), first production",
     "2015-12 to 2018-10 (older than the unit wells), lateral >= 5,000 ft, ~1,000+ lb/ft. Excluded: " +
     "; ".join(f"{v[0]} ({v[2]})" for v in EXCL.values()) + f". Missing from the production pull: {miss or 'none'}." + '"""',
     'DEAL = dict(name="Raymond Thomas Critter Creek 10-15 Royalty PDP", basin="DJ (CO)", deal_type="Working interest", effective="2026-12",',
     '            asking_price=0, operator="BISON OPERATING (BISON OIL & GAS IV)")',
     f'LAST_MONTH = "{LAST}"',
     "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, wi, nri, lease_nri)", "SUBJECT = {"]
DAYS = {}
for a, h in SUBJ.items():
    first, o, g, d = series(a, LAST); DAYS[a] = d
    L.append(f'"{a}": ({h[0]!r}, {float(h[3])}, "{first}", {o}, {g}, {h[1]!r}, 0.0, {DEC}, {LEASE_NRI}),')
L += ["}", "# api: (well, lateral_ft, first_month, oil_bbl[], gas_mcf[], zone, distance_mi)", "OFFSETS = {"]
for a, h in OFFH.items():
    if a not in prod: continue
    first, o, g, d = series(a, max(prod[a])); DAYS[a] = d
    L.append(f'"{a}": ({h[0]!r}, {float(h[3])}, "{first}", {o}, {g}, {h[1]!r}, {h[9]}),')
L += ["}", "DAYS = {" + ", ".join(f'"{a}": {d}' for a, d in DAYS.items()) + "}",
      "ZONE_GROUPS = {'NIOBRARA A': 'NIOBRARA', 'NIOBRARA B': 'NIOBRARA', 'NIOBRARA C': 'NIOBRARA', 'CODELL': 'CODELL', 'FORT HAYS': 'CODELL'}",
      "# Realized terms from Raymond Thomas's Bison IV stub (check 09/29/25, Jul-25 sales; Critter Creek 15-5708B / 15-5807B): oil $65.09",
      "# (WTI -$2.2, same as the -$2.25 on Fund III's Bison IV statements), residue 60% of Enverus wellhead gas on both wells (shrink 40%),",
      "# NGL 88 bbl per wellhead MMcf at $0.58/gal (36% of WTI), taxes 4.15% of gross (ADV + conservation + severance), and no",
      "# deductions: the royalty is paid on gross value (cost-free), so Inputs C43 = 0. Gas differential to HH: Fund III Bison IV",
      "# statements (-$0.27; one month of his stub is not enough).",
      "INPUTS = {'odiff': -2.25, 'gdiff': -0.27, 'shrink': 0.40, 'ngly': 88.0, 'nglp': 0.36, 'tax1': 0.0415, 'tax2': 0.0415, 'rgp': 0}"]
L += ["# 15-6302D oil: its history has a 2024-25 slump (shut-in / allocation, ~100 bbl/mo) and a recovery to ~250 bbl/mo from",
      "# Feb-26, which the fit reads as b 0.01 and a 66%/yr decline. Override to the unit's other Codell wells' decline at their",
      "# anchors (15-6203D 11.6% / b 1.16, 15-5807D 12.0% / b 1.08): Da 12%, b 1.1; qa stays fitted (~225 bbl/mo).",
      "OVERRIDES = {'0512347299': {'o_da': 0.12, 'o_b': 1.1}}"]
MAP = dict(centroid=(40.9297, -104.4195), radius_mi=5,
           subject={a: (h[0], h[1], h[4], h[6], h[5], h[7]) for a, h in SUBJ.items()},
           offsets={a: (h[4], h[6], h[5], h[7], "BISON OPERATING LLC") for a, h in OFFH.items()},
           excluded=EXCL)
L.append("# Davis, 2026-12-09: price the deal at $65/bbl WTI and $3.00/MMBtu HH flat, less the check-stub differentials above.")
L.append("PRICE_FLAT = (65.0, 3.0)")
L.append("MAP = " + repr(MAP))
open(os.path.join(H, "pdp_data.py"), "w").write("\n".join(L) + "\n")
print("last month", LAST, "| missing", miss)
