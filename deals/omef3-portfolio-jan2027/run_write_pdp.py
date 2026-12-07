"""Runs toolkit/write_pdp.py on a deal copy of the PDP template whose Prices strip is Davis's flat deck ($70 WTI / $3.25 HH,
every month), so the model's "Strip" case is the flat deck. Usage (from toolkit/): python3 ../deals/omef3-portfolio-jan2027/run_write_pdp.py"""
import os, sys, openpyxl, openpyxl.styles
H = os.path.dirname(os.path.abspath(__file__)); TK = os.path.join(H, "..", "..", "toolkit"); sys.path.insert(0, TK)
OIL, GAS = 70.0, 3.25
tpl = os.path.join(H, "PDP Template flat 70-3.25.xlsx")
wb = openpyxl.load_workbook(os.path.join(TK, "..", "PDP Evaluation Template.xlsx"))
P = wb["Prices"]
for r in range(6, 606):
    P.cell(r, 3).value = OIL; P.cell(r, 4).value = GAS
P["B3"] = (f"Davis's flat deck for the OMEF III portfolio evaluation (Dec 7, 2026): WTI ${OIL:.2f}/bbl and HH ${GAS:.2f}/MMBtu every month, "
           "loaded into the strip columns so the 'Strip' case on Summary is the flat deck. Flat decks on the Summary dropdown still work.")
wb["Summary"]["D5"] = f"Strip = Davis's flat deck (${OIL:.2f} WTI / ${GAS:.2f} HH every month, Prices tab); flat decks hold WTI / HH flat"
wb.save(tpl)
import write_pdp, openpyxl.workbook.workbook as OW
sys.path.insert(0, H); from revenue_terms import REALIZED, WELL_GROUP   # realized terms by statement group
import build_pdp_template as T
from openpyxl.comments import Comment
_ei = write_pdp.engine_inputs
def _engine_inputs(*a, **k):                                         # engine: realized terms replace the basin defaults
    inp, wells, prices = _ei(*a, **k)
    for w, f in zip(wells, a[2]["wells"]):
        if f["api"] in REALIZED: w["p"].update(REALIZED[f["api"]])
    return inp, wells, prices
write_pdp.engine_inputs = _engine_inputs
_save = OW.Workbook.save
def _save_with_terms(self, filename):                                 # workbook: same values in the Wells p_* columns
    if "Wells" in self.sheetnames and str(filename).endswith("PDP Model.xlsx"):
        W = self["Wells"]
        for r in range(T.W0, W.max_row + 1):
            api = str(W.cell(r, T.WC["api"]).value or "")[:10]
            if api in REALIZED:
                for k, v in REALIZED[api].items():
                    c = W.cell(r, T.WC["p_" + k]); c.value = v; c.font = openpyxl.styles.Font(name="Arial", color="0000FF")
                c = W.cell(r, T.WC["p_odiff"]); c.comment = Comment(f"Realized terms, {WELL_GROUP[api][1]} revenue statements Jul-Nov 2026 (revenue_terms.py)", "Claude")
    return _save(self, filename)
OW.Workbook.save = _save_with_terms
write_pdp.TEMPLATE = tpl
write_pdp.main(H, os.path.join(H, "OMEF III Portfolio PDP Model.xlsx"))
os.remove(tpl)
