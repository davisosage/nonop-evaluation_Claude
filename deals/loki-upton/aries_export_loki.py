"""ARIES / Access Property and Product tables for the Loki A/B/C non-op deal (undrilled wells), same layout as the PDP
exports (deals/antelope-butte-wrc/aries). AC_PRODUCT carries the model's monthly gross 8/8 forecast (CF W1..W10, producing
months only) because the wells have no history; WATER = oil x the model's water-oil ratio (Inputs C55).
    python3 aries_export_loki.py
"""
import csv, calendar, os, openpyxl
from datetime import date
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
MODEL = "Loki Permian Non-Op Model.xlsx"
# Enverus find_wells 2026-11-22: SHL / BHL, spud (blank = permitted, not spud)
HDR = {"4246143832": (31.3631349, -102.1208664, 31.3125273, -102.107473, None),
       "4246143833": (31.3631649, -102.1207434, 31.3127603, -102.106451, date(2026, 11, 15)),
       "4246143835": (31.3631199, -102.1209285, 31.3125273, -102.107473, date(2026, 11, 3)),
       "4246143836": (31.3631499, -102.1208054, 31.3127603, -102.106451, None),
       "4246143837": (31.3631799, -102.1206824, 31.3129153, -102.1057699, None),
       "4246143838": (31.3631949, -102.1206204, 31.3132253, -102.1044079, None),
       "4246143839": (31.3632099, -102.1205584, 31.3132253, -102.1044079, date(2026, 10, 30)),
       "4246143840": (31.35987, -102.1135332, 31.3136913, -102.1023658, None),
       "4246143841": (31.359855, -102.1135942, 31.3136913, -102.1023658, None),
       "4246143842": (31.35984, -102.1136563, 31.3136913, -102.1023658, None)}
RES = {"Middle Spraberry": "MIDDLE SPRABERRY", "Jo Mill": "JO MILL", "Dean": "DEAN", "Wolfcamp B": "WOLFCAMP B", "Wolfcamp C": "WOLFCAMP C"}

wb = openpyxl.load_workbook(os.path.join(HERE, MODEL), data_only=True)
W, I = wb["Wells"], wb["Inputs"]
eff = I["C37"].value.date(); wor = float(I["C55"].value); basin = I["C19"].value
prop, prod = [], []
for k in range(10):
    r = 7 + k
    name = W[f"C{r}"].value
    if not name:
        continue
    api = W[f"D{r}"].value.replace("-", "")[:10]
    lat, lon, latb, lonb, spud = HDR[api]
    zone = W[f"X{r}"].value
    prop.append(dict(PROPNUM=api, LEASE=name.rsplit(" ", 1)[0], WELL_NAME=name, API_14=api.ljust(14, "0"), API_10=api,
                     OPERATOR="SM ENERGY", COUNTY="UPTON", STATE="TX", RESERVOIR=RES[zone], MAJOR="OIL", RSV_CAT="3PUD",
                     BASIN=basin, LATITUDE=lat, LONGITUDE=lon, LATITUDE_BH=latb, LONGITUDE_BH=lonb,
                     SPUD_DATE=spud, COMPLETION_DATE=W[f"O{r}"].value.date(), FIRST_PROD=W[f"P{r}"].value.date(),
                     LATERAL_LENGTH_FT=float(W[f"E{r}"].value), MD_FT=None, TVD_FT=None, PROPPANT_LB_FT=None, EFF_DATE=eff,
                     WI_PCT=round(W[f"F{r}"].value * 100, 6), NRI_PCT=round(W[f"H{r}"].value * 100, 8),
                     LEASE_NRI_PCT=round(W[f"G{r}"].value * 100, 4), DEAL="Loki A/B/C 10-well DSU (non-op WI)",
                     SELLER="Legacy Income Fund I, LLC", LOT="53822", MODEL=MODEL))
    cf = wb[f"CF W{k + 1}"]
    for rr in range(6, 406):
        if cf[f"T{rr}"].value == 1:
            d = cf[f"C{rr}"].value.date(); o = float(cf[f"G{rr}"].value or 0); g = float(cf[f"H{rr}"].value or 0)
            prod.append(dict(PROPNUM=api, P_DATE=d, OIL=round(o, 1), GAS=round(g, 1), WATER=round(o * wor, 1),
                             DAYS_ON=calendar.monthrange(d.year, d.month)[1]))

out = os.path.join(HERE, "Loki A-B-C ARIES Property and Product.xlsx")
ob = openpyxl.Workbook(); ob.remove(ob.active)
os.makedirs(os.path.join(HERE, "aries"), exist_ok=True)
for nm, rows in (("AC_PROPERTY", prop), ("AC_PRODUCT", prod)):
    ws = ob.create_sheet(nm); cols = list(rows[0]); ws.append(cols)
    for row in rows:
        ws.append([row[c] for c in cols])
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE5F0")
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = max(10, min(40, len(c) + 2))
        if c in ("P_DATE", "FIRST_PROD", "EFF_DATE", "SPUD_DATE", "COMPLETION_DATE"):
            for x in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                x[0].number_format = "mm/dd/yyyy"
        if c == "PROPNUM":
            for x in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                x[0].number_format = "@"
    ws.freeze_panes = "A2"
    with open(os.path.join(HERE, "aries", nm + ".csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols); w.writeheader()
        for row in rows:
            w.writerow({k: (v.strftime("%m/%d/%Y") if isinstance(v, date) else ("" if v is None else v)) for k, v in row.items()})
rd = ob.create_sheet("README", 0)
for line in [f"Loki A/B/C (SM Energy, Upton Co TX): ARIES / Access Property and Product tables (model {MODEL}, effective {eff:%m/%d/%Y})", "",
             "Access: External Data > New Data Source > From File > Excel, pick a sheet, 'First Row Contains Column Headings', append to the",
             "matching table. One sheet = one table. PROPNUM is text (API-10). Same layout as the Daredevil / Antelope Butte imports.", "",
             "AC_PROPERTY  one row per well. Wells are undrilled (RSV_CAT 3PUD). Spud = Enverus (blank = permitted, not spud); completion and",
             "             first production are the model's assumed dates. Lateral = seller well list. Interests in percent (WI 0.092482%).",
             "AC_PRODUCT   FORECAST, not history: the model's monthly gross 8/8 oil (bbl), wellhead gas (Mcf) and water (bbl, oil x WOR "
             f"{wor:g}) from first production to each well's economic limit. Includes the model's 15% child haircut. DAYS_ON = calendar days."]:
    rd.append([line])
rd.column_dimensions["A"].width = 140
ob.save(out)
print(out, len(prop), "wells", len(prod), "product rows")
for p in prop:
    s = [x for x in prod if x["PROPNUM"] == p["PROPNUM"]]
    print(p["WELL_NAME"], p["RESERVOIR"], s[0]["P_DATE"], s[-1]["P_DATE"], len(s), round(sum(x["OIL"] for x in s) / 1000), "MBO", round(sum(x["GAS"] for x in s) / 1000), "MMcf")
