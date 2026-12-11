"""Adds a 'PDP + New Wells' tab to the Mendez Minerals new-well model: the 3 producing Codell wells (PDP model, all 12.088 NMA)
plus the 6 Prairie wells (this model, 6.044 NMA in the 960-ac unit), one monthly cash flow, one max price for a 20% IRR.
Run from toolkit/ after both models are built and recalculated:
    python3 ../deals/mendez-minerals/combine.py
Values are written as numbers from the two engines (engine.py / pdp_engine.py), both of which tie to their workbooks; re-run
this after any change to either model."""
import datetime as dt
import os
import sys

import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "toolkit"))
import engine as E          # noqa: E402
import pdp_engine as PE     # noqa: E402

NEW = os.path.join(HERE, "Mendez Minerals Sec 18 DJ Non-Op Model.xlsx")
PDP = os.path.join(HERE, "..", "mendez-minerals-pdp", "Mendez Minerals Sec 18 DJ PDP Model.xlsx")
TIRR = 0.20

# ---- new wells (Non-Op engine), monthly from Dec-26, price excluded
M = E.load_model(NEW)
C = np.loadtxt(os.path.join(HERE, "tc_curves.csv"), delimiter=",", skiprows=1)
p = dict(M["glob"], price=0.0, price_mult=1.0)
new_cf = [E.well_cf(C[:, 1], C[:, 2], w, p, M["strip"], M["zones"]) for w in M["wells"]]
new_vol = []
for w in M["wells"]:            # net volumes per well (same rule as well_cf, without the economic test: royalty wells)
    oil_tc, gas_tc = M["zones"][w["zone"]] if w.get("zone") else (C[:, 1], C[:, 2])
    o, g = E.scaled(oil_tc, w["lat"], p)[0], E.scaled(gas_tc, w["lat"], p)[0]
    k = p["tc_mult"] * w["tc_factor"] * (1 - w["haircut"])
    life = min(p["life"], len(o))
    new_vol.append((o[:life].sum() * k * w["mnri"], g[:life].sum() * k * w["mnri"]))

# ---- producing wells (PDP engine), monthly from Dec-26 (effective month), price excluded
inp, wells, prices, wbp = PE.from_workbook(PDP)
wti, hh = PE.price_path(inp, prices, "Strip")
import build_pdp_template as T
names = [wbp["Wells"].cell(T.W0 + i, T.WC["name"]).value for i in range(len(wells))]
pdp_cf, pdp_vol, pdp_names = [], [], []
for w, nm in zip(wells, names):
    if not w["active"]:
        continue
    net, on, o, g = PE.well_cf(w, inp, wti, hh)
    pdp_cf.append(net); pdp_vol.append(((o * on).sum() * w["nri"], (g * on).sum() * w["nri"])); pdp_names.append((nm, w["nri"]))

n = 480
pad = lambda a: np.r_[a[:n], np.zeros(max(0, n - len(a)))]
NEWm, PDPm = pad(sum(new_cf)), pad(sum(pdp_cf))
TOT = NEWm + PDPm
j = np.arange(n)
mp = lambda cf: float((cf / (1 + TIRR) ** (j / 12)).sum())                      # max price: month 0 undiscounted (IRR basis)
pv10 = lambda cf: float((cf / 1.10 ** ((j + 0.5) / 12)).sum())                   # mid-month PV10 (both templates)
irr = lambda cf: E.irr_m(cf)
mp_new, mp_pdp, mp_tot = mp(NEWm), mp(PDPm), mp(TOT)
cf_tot = TOT.copy(); cf_tot[0] -= mp_tot
payout = next((m for m in range(1, n) if cf_tot[:m + 1].sum() >= 0), None)

# ---- write the tab
wb = openpyxl.load_workbook(NEW)
if "PDP + New Wells" in wb.sheetnames:
    del wb["PDP + New Wells"]
ws = wb.create_sheet("PDP + New Wells", 1)
B, H = Font(bold=True), Font(bold=True, size=14)
GREY = PatternFill("solid", fgColor="EDEDED")
ws["B2"] = "Mendez Minerals: whole package (3 producing wells + 6 new Prairie wells)"; ws["B2"].font = H
ws["B3"] = ("12.088 NMA x 18.75% royalty. Producing Codell wells carry all 12.088 NMA (Prairie LE 18-031HC / 18-039HC on 1,280 ac, "
            "Anderson 18-3-11HC on 640 ac; forecasts in Mendez Minerals Sec 18 DJ PDP Model.xlsx). The 6 Prairie wells carry the "
            "6.044 NMA inside the 960-ac unit (Order 407-3529), 0.118047% NRI each (this workbook). One monthly cash flow from "
            f"Dec-26 (closing), NYMEX strip Dec 9, 2026. Values from engine.py / pdp_engine.py, written by combine.py on "
            f"{dt.date.today():%b %d, %Y}; re-run it after changing either model.")
ws["B3"].alignment = Alignment(wrap_text=True, vertical="top"); ws.merge_cells("B3:I3"); ws.row_dimensions[3].height = 75

hdr = ["", "Producing (PDP)", "New wells", "Total"]
for c, h in enumerate(hdr):
    ws.cell(5, 2 + c, h).font = B; ws.cell(5, 2 + c).fill = GREY
rows = [
    ("Max purchase price for a 20% IRR ($)", mp_pdp, mp_new, mp_tot, "$#,##0"),
    ("PV10 ($, before the price)", pv10(PDPm), pv10(NEWm), pv10(TOT), "$#,##0"),
    ("Undiscounted net cash flow ($)", PDPm.sum(), NEWm.sum(), TOT.sum(), "$#,##0"),
    ("Net oil (bbl)", sum(v[0] for v in pdp_vol), sum(v[0] for v in new_vol), None, "#,##0"),
    ("Net gas (Mcf, wellhead)", sum(v[1] for v in pdp_vol), sum(v[1] for v in new_vol), None, "#,##0"),
    ("Next-12-month net cash flow ($)", PDPm[:12].sum(), NEWm[:12].sum(), TOT[:12].sum(), "$#,##0"),
    ("Max price per NMA (12.088) ($)", mp_pdp / 12.088, mp_new / 12.088, mp_tot / 12.088, "$#,##0"),
    ("Max price per NRA (12.088 x 18.75% / 12.5% = 18.132) ($)", mp_pdp / 18.132, mp_new / 18.132, mp_tot / 18.132, "$#,##0"),
]
for i, (lab, a, b, c, fmt) in enumerate(rows):
    r = 6 + i
    ws.cell(r, 2, lab)
    for k, v in enumerate((a, b, c if c is not None else (a + b))):
        ws.cell(r, 3 + k, float(v)).number_format = fmt
ws.cell(14, 2, "At the total max price: IRR / MOIC / payout (months from closing)")
ws.cell(14, 5, irr(cf_tot)).number_format = "0.0%"
ws.cell(14, 6, float(cf_tot[cf_tot > 0].sum() / -cf_tot[cf_tot < 0].sum())).number_format = '0.00"x"'
ws.cell(14, 7, payout)

# per-well table
r = 17
ws.cell(r, 2, "By well").font = B
for c, h in enumerate(["Well", "Type", "Zone", "NRI", "Haircut", "Net oil (bbl)", "Net gas (Mcf)", "PV10 ($)",
                       "Max price, 20% IRR ($)"]):
    ws.cell(r + 1, 2 + c, h).font = B; ws.cell(r + 1, 2 + c).fill = GREY
r += 2
for (nm, nri), cf, (vo, vg) in zip(pdp_names, pdp_cf, pdp_vol):
    vals = [nm, "Producing", "Codell", nri, 0.0, vo, vg, pv10(pad(cf)), mp(pad(cf))]
    for c, v in enumerate(vals):
        ws.cell(r, 2 + c, v)
    r += 1
for w, cf, (vo, vg) in zip(M["wells"], new_cf, new_vol):
    vals = [w["name"], "New (Prairie)", w.get("zone") or "Codell", w["mnri"], w["haircut"], vo, vg, pv10(pad(cf)), mp(pad(cf))]
    for c, v in enumerate(vals):
        ws.cell(r, 2 + c, v)
    r += 1
for rr in range(19, r):
    ws.cell(rr, 5).number_format = "0.0000%"; ws.cell(rr, 6).number_format = "0%"
    for c in (7, 8):
        ws.cell(rr, c).number_format = "#,##0"
    for c in (9, 10):
        ws.cell(rr, c).number_format = "$#,##0"
ws.cell(r, 2, "Total").font = B
for c in (7, 8, 9, 10):
    ws.cell(r, c, f"=SUM({openpyxl.utils.get_column_letter(c)}19:{openpyxl.utils.get_column_letter(c)}{r - 1})").font = B
    ws.cell(r, c).number_format = "$#,##0" if c >= 9 else "#,##0"

# annual cash flow
r += 3
ws.cell(r, 2, "Annual net cash flow ($, before the price; year 1 = Dec-26 to Nov-27)").font = B
r += 1
for c, h in enumerate(["Year", "Producing", "New wells", "Total"]):
    ws.cell(r, 2 + c, h).font = B; ws.cell(r, 2 + c).fill = GREY
for y in range(30):
    r += 1
    s = slice(12 * y, 12 * y + 12)
    ws.cell(r, 2, y + 1)
    for k, v in enumerate((PDPm[s].sum(), NEWm[s].sum(), TOT[s].sum())):
        ws.cell(r, 3 + k, float(v)).number_format = "$#,##0"

ws.column_dimensions["B"].width = 52
for col in "CDEFGHIJ":
    ws.column_dimensions[col].width = 16
wb.save(NEW)
print(f"PDP max {mp_pdp:,.0f} | new {mp_new:,.0f} | total {mp_tot:,.0f} | PV10 total {pv10(TOT):,.0f} | IRR at total {irr(cf_tot):.4f} | payout {payout}")
