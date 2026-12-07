"""One-time template upgrade (Dec 7, 2026): Permian (TX) basin defaults from revenue statements (calibration/statements_permian:
XTO Madison-Hamill 36A-36D WI, Martin Co., production May-Sep 2026; Diamondback Interstate 8-32 royalty, Midland Co., Sep-Dec 2025;
calibration/calibrate.py). LOE rows are left as they were (see calibration/jib_loe.py for the XTO JIB comparison).

Usage (from toolkit/): python3 upgrade_template_permian.py "../Non-Op Evaluation Template.xlsx"
Then recalculate, rebuild the Sun 5899 example (write_model.py), rebuild the PDP template (build_pdp_template.py copies the Basins tab)
and the PDP example, and confirm "All checks OK" and "engine ties".
"""
import sys
import openpyxl

COL = 6                      # Basins column F = Permian (TX)
NOTE = 10                    # Basins column J = notes
NEW = {5: 0.25, 6: 0.0, 7: -1.00, 8: 0.37, 9: 125, 10: 0.30, 11: 1.50, 12: 0.065, 13: 0.065}
NOTES = {
    5: " Permian statements (Dec 2026): Diamondback Midland royalty WTI +$0.14 to +$0.63 (avg +$0.29, Sep-Dec 2025); XTO Martin Co. WI "
       "-$1.70 to +$5.91 by month on lagged (trade-month) pricing, -$0.50 over Jul-Sep 2026 -> +$0.25.",
    6: " Permian statements: no oil deducts on either operator, at 8/8 or owner level -> $0.",
    7: " Permian statements: XTO residue HH -$0.95 (Waha; Jun 2026 residue priced negative), and transport / treating take ~83% of residue value.",
    8: " Permian statements: XTO residue 63% of Enverus wellhead gas -> 37% shrink.",
    9: " Permian statements: XTO 127 bbl/MMcf wellhead.",
    10: " Permian statements: XTO 28%, Diamondback 34% of WTI (gross of fees) -> 30%.",
    11: " Permian statements: XTO gas + NGL deducts $1.54/Mcf wellhead (35% of gas + NGL value); Diamondback NGL fees $5.51/bbl NGL at 8/8 "
        "(27% of NGL value). Diamondback's Midland royalty bore none of them (cost-free royalty): set Inputs C61 / PDP C43 to 0 for such leases.",
    12: " Permian statements: TX severance 4.6% oil, 7.5% gas / NGL (blended 4.6-4.7% on these wells); ad valorem (~2%) is not on the stubs -> 6.5%.",
    13: " Permian: as months 1-36.",
}

path = sys.argv[1]
wb = openpyxl.load_workbook(path)
B = wb["Basins"]
assert B.cell(4, COL).value == "Permian (TX)", B.cell(4, COL).value
for r, v in NEW.items():
    B.cell(r, COL).value = v
    B.cell(r, NOTE).value = (B.cell(r, NOTE).value or "") + NOTES[r]
wb.save(path)
print("Permian defaults updated:", {B.cell(r, 2).value: v for r, v in NEW.items()})
