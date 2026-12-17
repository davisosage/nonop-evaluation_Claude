"""write_pdp.py plus a 'Cases & Support' tab (decline cases, statement and JIB calibration, neighbours). Run from toolkit/ after
make_pdp_data.py, pdp_fit.py and scenarios.py: python3 ../deals/petrohunt-lee/run_write_pdp.py"""
import json, os, sys, openpyxl
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(H, "..", "..", "toolkit")); sys.path.insert(0, H)
import write_pdp as W, revenue_terms as RT
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.workbook import Workbook
OUT = os.path.join(H, "Petro-Hunt Lee 15A-27-1HS Williston PDP Model.xlsx")
def tab(wb):
    R = json.load(open(H + "/scenarios.json")); C = json.load(open(H + "/cases.json")); M = json.load(open(H + "/raw/statement_months.json"))
    ws = wb.create_sheet("Cases & Support", 1); ws.sheet_view.showGridLines = False
    B, HD, FILL, WR = Font(bold=True), Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864"), Alignment(wrap_text=True, vertical="top")
    r = 2
    def title(t): nonlocal r; ws.cell(r, 2, t).font = Font(bold=True, size=12); r += 1
    def head(h):
        nonlocal r
        for i, x in enumerate(h): c = ws.cell(r, 2 + i, x); c.font = HD; c.fill = FILL; c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        r += 1
    def row(v, f=()):
        nonlocal r
        for i, x in enumerate(v):
            c = ws.cell(r, 2 + i, x)
            if i and i <= len(f) and f[i - 1] and isinstance(x, (int, float)): c.number_format = f[i - 1]
        r += 1
    def note(t): nonlocal r; ws.cell(r, 2, t).alignment = WR; ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13); ws.row_dimensions[r].height = 15 * (len(t) // 150 + 1); r += 1
    title("Decline cases and sensitivities (net to 0.173611% WI / 0.133681% NRI; CME strip Dec 15, 2026; effective Jan 1, 2027)")
    note("Static values from toolkit/pdp_engine.py (scenarios.py). The live model on the other tabs is the Base case.")
    head(["Case", "Max price, 20% IRR", "PV10", "PV0", "Next-12-month net cash, after month-0 rental", "Net oil (bbl)", "Net wellhead gas (Mcf)", "Economic life (yr)", "LOE % of net revenue, 36 mo"])
    for k, v in R.items(): row([k, v["max20"], v["pv10"], v["pv0"], v["ntm"], v["net_oil"], v["net_gas"], v["life_yr"], v["loe_pct36"]], ["$#,##0"] * 4 + ["#,##0"] * 2 + ["0.0", "0.0%"])
    r += 1; title("Gross oil forecast by case, (15,972 bbl in Oct 2026)")
    head(["Case", "Nominal decline Da (1/yr)", "b", "Next 12 mo (bbl)", "Next 24 mo (bbl)", "Cum/10,000 ft, month 37", "Cum/10,000 ft, month 61", "Cum/10,000 ft, month 106"])
    for n, k in (("Base: fitted to the offsets' P50", "base"), ("Downside: aligned on the lift jump", "lift"), ("Low: offset median recovery by month 37", "low")):
        o = C[k]["oil"]; row([n, C[k]["o_da"], C[k]["o_b"], o["c12"], o["c24"], o["cum10k_m37"], o["cum10k_m61"], o["cum10k_m106"]], ["0.00", "0.00"] + ["#,##0"] * 5)
    import numpy as np, pdp_fit as F
    d = F.load(H)
    for q in (50, 75, 90): row([f"Offsets P{q} (wells at that age: 39 / 15 / 5)", None, None, None, None] + [float(np.percentile([sum(v[3][:n]) / v[1] * 1e4 for v in d.OFFSETS.values() if len(v[3]) >= n], q)) for n in (37, 61, 106)], [None] * 4 + ["#,##0"] * 3)
    for key in ("oil", "gas"):
        x = C[key + "_targets"]["base_vs_p50"]; note(f"Base {key} vs the offsets' P50, cumulative: " + ", ".join(f"{h} months {v:.1%}" for h, v in x.items()) + ".")
    note("Base: 62 Middle Bakken offsets within 5 miles, aligned on age and scaled to the Lee's Aug-Oct 2026 average; q, Da and b fitted to their P50 over 93 months (Davis, Dec 16, 2026). Offsets reporting fall from 60 in month 1 to 34 at month 24, 9 at month 60 and 5 at month 93.")
    note("Downside: wells in the 5-mile Middle Bakken pull whose daily oil rate jumped 30%+ after month 3, aligned on the jump. 10 analogs, only 3 of them with more than about 10 months of history after the jump, so year 2 rests on 3 wells.")
    r += 1; title("Analogs: daily oil rate after the jump (jump month = 1.00)")
    head(["Well", "Operator", "Jump month"] + [f"+{i}" for i in range(0, 9)])
    lee = [613.3, 573.0, 566.6, 515.2]; row(["LEE 158-94-15A-27-1HS (subject)", "PETRO-HUNT", 10] + [round(x / lee[0], 2) for x in lee], [None, "0"] + ["0.00"] * 9)
    for a, o, m, x in C["analogs"]: row([a, o, m] + [None if y is None or y != y else y for y in x[:9]], [None, "0"] + ["0.00"] * 9)
    r += 1; title("Realized terms by production month (OMEF III statements, 8/8; taxes and deducts from owner amounts / NRI)")
    head(["Month", "Oil sold (bbl)", "Oil price", "EIA WTI", "Differential", "Wellhead gas, Enverus (Mcf)", "Residue sold (Mcf)", "Residue sold %", "NGL + condensate (bbl)", "Gas + NGL revenue", "Gas + NGL deducts and tax", "Gas + NGL net"])
    for m, x in M.items():
        gv, gd = x["rval"] + x["nval"], x["rt"] + x["rd"] + x["nd"] + x["ct"]; p = x["oval"] / x["ov"]
        paid = x["rv"] > 0
        row([m, x["ov"], p, RT.WTI[m], p - RT.WTI[m], x["wh"]] + ([x["rv"], x["rv"] / x["wh"], x["nv"], gv, gd, gv - gd] if paid else ["not paid yet"]), ["#,##0", "$0.00", "$0.00", "$0.00", "#,##0", "#,##0", "0%", "#,##0"] + ["$#,##0"] * 3)
    r += 1; title("JIB operating cost (8/8, by invoice month)")
    head(["Invoice month", "Total LOE", "Water disposal + pipeline", "Legal (one-off)", "Chemicals", "Equipment rental", "Other fixed"])
    for m, x in RT.JIB.items(): row([m, x["total"], x["swd"], x["legal"], x["chem"], x["rent"], x["total"] - x["swd"] - x["legal"] - x["chem"] - x["rent"]], ["$#,##0"] * 6)
    note(f"Model: fixed ${RT.LOE_NO_RENT:,.0f}/month, chemicals ${RT.CHEM_PER_BBL}/bbl oil, water ${RT.SWD_PER_BBL}/bbl at {RT.WOR} bbl water per bbl oil. Rental ${RT.RENT:,.0f}/month is assumed to run {RT.RENTAL_MONTHS} more months and is charged net (${RT.RENT * RT.RENTAL_MONTHS * 0.00173611:,.0f}) in month 0, in the Wells 'capex owed' column. No capital is owed in the model; AFE 118753 billed $122.27 (Jul) and $489.69 (Aug), nothing in Sep-Oct.")
    ws.column_dimensions["A"].width = 2; ws.column_dimensions["B"].width = 46
    for c in "CDEFGHIJKLM": ws.column_dimensions[c].width = 15
_save = Workbook.save
def save(self, fn):
    if "Cases & Support" not in self.sheetnames: tab(self)
    return _save(self, fn)
Workbook.save = save
W.main(H, OUT)
