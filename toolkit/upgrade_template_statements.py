"""One-time upgrade of Non-Op Evaluation Template.xlsx (Dec 7, 2026): basin defaults calibrated on owner revenue statements
(calibration/calibrate.py, calibration.json) and royalty / mineral interests bearing gas and NGL deducts.

Statements (EnergyLink): Oxy, Bison IV, Anschutz, Petro-Hunt to OMEF III (Jul-Sep 2026 production) and Kraken, ConocoPhillips,
Iron Oil to OMEF II (Jun 2025-Feb 2026), every check tied to its total, volumes checked against Enverus.

  * Basins: DJ (CO) moved to the residue + NGL contract averages (Bison IV 44 wells, Oxy 13 wells); Williston (ND) moved to the
    Kraken (11), ConocoPhillips (2) and Petro-Hunt (1) results; Powder River (WY) gas diff, NGL price and G&P to Anschutz (5).
  * Basins: new column I "DJ wet gas (CO)" for Oxy's legacy Wattenberg wet-gas sales (Nelson, Burge, Speak, FL Greens): no
    shrink or NGL stream, gas priced on the wellhead Mcf at HH +$0.36, a 25% processing fee ($0.81/Mcf), taxes blended to 6.7%
    (oil 12.8%, gas 0%). Notes move from I to J; the Inputs lookups read Basins D:I; the C19 dropdown gains the basin.
  * Inputs C61: "Minerals: royalty bears gas G&P (1 = yes)", default 1. Minerals deals (Inputs C18) then pay their NRI share of the
    gas gathering and processing (Inputs C47 x wellhead gas), as the statements show (Bison 53%, Oxy 25-36%, Anschutz 15%,
    Kraken 38% of gas + NGL value). Oil gathering stays with the WI. CF W1:W10 column W carries it; engine.py reads C61.
Recalculate afterwards and confirm Summary shows "All checks OK" on the example the template carries.

    python3 upgrade_template_statements.py "../Non-Op Evaluation Template.xlsx"
"""
import re
import sys
from copy import copy

import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

NEW = "DJ wet gas (CO)"
BASINS = ["Williston (ND)", "DJ (CO)", "Permian (TX)", "Powder River (WY)", "Anadarko / Midcon (OK)", NEW]
COL = {"Williston (ND)": 4, "DJ (CO)": 5, "Powder River (WY)": 7}
# row: {basin: value}; rows 5 odiff, 6 ogath, 7 gdiff, 8 shrink, 9 ngly, 10 nglp, 11 gp
UPDATE = {
    5: {"DJ (CO)": -2.00, "Williston (ND)": -3.50},
    6: {"Williston (ND)": 1.50},
    7: {"DJ (CO)": -0.35, "Williston (ND)": -1.00, "Powder River (WY)": -0.50},
    8: {"DJ (CO)": 0.22, "Williston (ND)": 0.40},
    9: {"DJ (CO)": 105, "Williston (ND)": 110},
    10: {"DJ (CO)": 0.31, "Williston (ND)": 0.35, "Powder River (WY)": 0.40},
    11: {"DJ (CO)": 2.15, "Williston (ND)": 1.90, "Powder River (WY)": 0.90},
}
NOTES = {
    5: "Statements Dec 2026: DJ Bison -1.68, Oxy -2.39 -> -2.00. Williston Kraken -5.09 (prices net of transport), ConocoPhillips -2.61 "
       "(+$4.13 transport), Petro-Hunt -5.86 -> -3.50 with $1.50 gathering. PRB Anschutz -2.87 (kept -3.00). DJ wet gas: Oxy -2.38",
    6: "Williston cut to $1.50 with the differential widened (statements show -$4.5 to -$6.7 all-in for WI oil). Royalty statements "
       "carry little or no oil transport (Oxy and Anschutz none, Bison $0.57/bbl), so the models charge it to the WI only",
    7: "Statements Dec 2026 (residue $/Mcf vs HH): DJ Bison -0.27, Oxy -0.52 -> -0.35; Williston Kraken -0.87, Petro-Hunt -1.88 -> -1.00; "
       "PRB Anschutz -0.49 -> -0.50. DJ wet gas: Oxy wet gas +$0.36 on the wellhead Mcf (liquids in the price)",
    8: "Statements: residue / Enverus wellhead gas. DJ Bison 24%, Oxy 17% -> 22%; Williston Kraken 41%, Petro-Hunt 50% (flaring + plant) "
       "-> 40%; PRB Anschutz 20%. DJ wet gas 0% (sold at the wellhead volume)",
    9: "Statements (plant products + plant condensate per MMcf wellhead): DJ Bison 104, Oxy 110 -> 105; Williston Kraken 106, Petro-Hunt "
       "163 -> 110; PRB Anschutz 94. DJ wet gas 0 (in the gas price)",
    10: "Statements: DJ Bison 30%, Oxy 34% -> 31%; Williston Kraken 50% (at 2025's $60 WTI), Petro-Hunt 18% -> 35%; PRB Anschutz 44% -> 40%",
    11: "Statements (gas + NGL deducts per wellhead Mcf, also charged to royalty owners): DJ Bison $2.38, Oxy $1.89 -> $2.15; Williston "
        "Kraken $1.90, Petro-Hunt $2.36 -> $1.90; PRB Anschutz $0.88 -> $0.90; DJ wet gas: Oxy 25% processing fee, $0.81. "
        "Minerals / royalty models charge it at the NRI when Inputs C61 = 1",
    12: "Statements: DJ 5-8% of gross (Bison 5%: ad valorem credit on young wells; Oxy NPRI oil 12.8%) - 8% kept; Williston 9.2-10%; "
        "PRB 11.8-12.3%. DJ wet gas: blended 6.7% (oil 12.8%, gas 0%; right at today's ~52% oil revenue mix)",
}
WET = {5: -2.38, 6: 1.50, 7: 0.36, 8: 0.0, 9: 0, 10: 0.31, 11: 0.81, 12: 0.067, 13: 0.067}   # rows 14-19 copy DJ

f = sys.argv[1] if len(sys.argv) > 1 else "../Non-Op Evaluation Template.xlsx"
wb = openpyxl.load_workbook(f)
B, I = wb["Basins"], wb["Inputs"]
if B["I4"].value == NEW:
    raise SystemExit("already upgraded")
assert B["I4"].value == "Notes" and B["H4"].value == "Anadarko / Midcon (OK)", "unexpected Basins layout"

# values in the existing columns
for r, upd in UPDATE.items():
    for bn, v in upd.items():
        B.cell(r, COL[bn]).value = v
# move Notes I -> J, new basin column I styled like H
merged = [str(m) for m in B.merged_cells.ranges if m.max_col == 9]
for m in merged:
    B.unmerge_cells(m)
for r in range(4, B.max_row + 1):
    i_, j_ = B.cell(r, 9), B.cell(r, 10)
    j_.value = i_.value
    if i_.has_style:
        j_._style = copy(i_._style)
    h = B.cell(r, 8)
    i_.value = None
    i_._style = copy(h._style)
B.column_dimensions["J"].width = B.column_dimensions["I"].width or 90
B.column_dimensions["I"].width = 18
B["I4"] = NEW
for r in range(5, 20):
    B.cell(r, 9).value = WET.get(r, B.cell(r, 5).value)
    B.cell(r, 9).number_format = B.cell(r, 5).number_format
for r, note in NOTES.items():
    old = B.cell(r, 10).value
    B.cell(r, 10).value = f"{old}. {note}" if old else note
for m in merged:
    B.merge_cells(m.replace("I", "J"))
B["B3"] = (B["B3"].value or "") + (" Dec 2026: DJ, Williston and Powder River calibrated on owner revenue statements (calibration/ in the repo); "
                                     "DJ wet gas (CO) added for Oxy legacy wet-gas contracts.")

# Inputs lookups: D:H -> D:I
n = 0
for r in range(36, 60):
    c = I.cell(r, 3)
    if isinstance(c.value, str) and "Basins!" in c.value:
        c.value = re.sub(r"(Basins!\$D\$\d+:\$)H(\$\d+)", r"\1I\2", c.value)
        n += 1
assert n == 15, n
I.data_validations.dataValidation = [dv for dv in I.data_validations.dataValidation if "C19" not in str(dv.sqref)]
dv = DataValidation(type="list", formula1=f'"{",".join(BASINS)}"', allow_blank=False)
dv.add("C19")
I.add_data_validation(dv)
I["D19"] = ("Defaults live on the Basins tab (Williston, DJ, Permian, Powder River, Anadarko / Midcon, DJ wet gas); type a number in "
            "column E next to any value to override it for this deal. DJ wet gas = Oxy legacy wet-gas sales (no NGL stream)")

# Inputs C61: minerals / royalty bear gas G&P
for col in (2, 3, 4):
    I.cell(61, col)._style = copy(I.cell(58, col)._style)
I["B61"] = "Minerals: royalty bears gas G&P (1 = yes, 0 = no)"
I["C61"] = 1
I["D61"] = ("Minerals deals pay their NRI share of gas gathering / processing (C47 x wellhead gas), as owner statements show "
            "(Bison 53%, Kraken 38%, Oxy 25-36%, Anschutz 15% of gas + NGL value). 0 = cost-free royalty. Oil gathering stays with the WI")

# CF W1:W10 column W: minerals now carry the royalty share of gas G&P
pat = re.compile(r'^=IF\(Inputs!\$C\$18="Minerals",0,Wells!\$F\$(\d+)\*IF\(Inputs!\$C\$58=1,Wells!\$G\$\1,1\)\*Q(\d+)\*T\2\)$')
k = 0
for t in range(1, 11):
    ws = wb[f"CF W{t}"]
    for r in range(6, ws.max_row + 1):
        c = ws.cell(r, 23)
        if isinstance(c.value, str):
            m = pat.match(c.value)
            if m:
                wr, rr = m.group(1), m.group(2)
                c.value = (f'=IF(Inputs!$C$18="Minerals",IF(Inputs!$C$61=1,Wells!$U${wr}*H{rr}*Inputs!$C$47*T{rr},0),'
                           f'Wells!$F${wr}*IF(Inputs!$C$58=1,Wells!$G${wr},1)*Q{rr}*T{rr})')
                k += 1
assert k >= 3000, k
wb.save(f)
print("upgraded:", f, "| lookups:", n, "| CF deduct cells:", k)
