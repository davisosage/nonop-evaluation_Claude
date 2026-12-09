"""Adds the 'PV Table' tab (PV0-PV50, total and $/NMA, Davis's colour bands) to the model after write_pdp.py. Usage: python3 add_pv_table.py <model.xlsx>"""
import sys, openpyxl
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
NMA = 40
f = sys.argv[1]; wb = openpyxl.load_workbook(f)
if "PV Table" in wb.sheetnames: del wb["PV Table"]
ws = wb.create_sheet("PV Table", 1)
ws["B2"] = "Raymond W. Thomas royalty, Critter Creek 10-15 unit: value by discount rate"; ws["B2"].font = Font(bold=True, size=12)
ws["B3"] = ('=TEXT(Inputs!C10,"m/d/yyyy")&" effective date | operating cash flow net to the 0.00390625 RI | $65/bbl WTI and $3.00/MMBtu HH flat, '
            'less check-stub differentials (oil -$2.25, residue -$0.27, 40% shrink, NGL 88 bbl/MMcf at 36% of WTI, 4.15% taxes, no deducts) | NMA:"')
ws["E3"] = NMA; ws["E3"].font = Font(color="0000FF")
thin = Side(style="thin", color="000000"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
for j, h in enumerate(["PV Rate", "Total Value ($)", "Total Value ($/NMA)"]):
    c = ws.cell(5, 2 + j, h); c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9"); c.border = B
    c.alignment = Alignment(horizontal="center")
red, yel, grn = (PatternFill("solid", fgColor=x) for x in ("FF0000", "FFD966", "92D050"))
R, A = "Package!$R$6:$R$485", "Package!$A$6:$A$485"
for i, rate in enumerate([0, 10, 15, 20, 25, 30, 35, 40, 50]):
    r = 6 + i
    ws.cell(r, 2, f"PV{rate}")
    ws.cell(r, 3, f"=SUM({R})" if rate == 0 else f"=SUMPRODUCT({R}/(1+{rate / 100})^(({A}+0.5)/12))")
    ws.cell(r, 4, f"=C{r}/$E$3")
    for c in range(2, 5):
        x = ws.cell(r, c); x.fill = red if rate <= 20 else yel if rate == 25 else grn; x.border = B
        if c > 2: x.number_format = '"$"#,##0'
ws["B16"] = "Mid-month discounting from the effective date, as Summary C12:C14. Colours as Davis's example: PV0-PV20 red, PV25 yellow, PV30+ green."
ws["B16"].font = Font(italic=True, size=9, color="595959")
ws.column_dimensions["A"].width = 2; ws.column_dimensions["B"].width = 12
for c in "CD": ws.column_dimensions[c].width = 22
wb.save(f)
