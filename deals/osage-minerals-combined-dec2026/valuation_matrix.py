"""Valuation matrix for the combined Osage minerals portfolio (Davis, Dec 15 2026).
    cd toolkit && python3 ../deals/osage-minerals-combined-dec2026/valuation_matrix.py
Per deal: operator, county, state, well count by status, PV0 / PV10 / PV15 / PV20 (base deck, effective Jan 1 2027, mid-month,
annual rates) and the selected value: PV15 on producing wells + PV20 on DUC and permitted wells (mixed deals split well by well).
Second table: producing deals at 36 x projected Dec-2026 net revenue (owner revenue after production taxes and the royalty's
gas G&P, i.e. what the check pays; Dec-26 volumes from each model's forecast, priced on the Jan-27 strip).
Writes valuation_matrix.json; add_sheets() puts both tables into the portfolio workbook."""
import json, os, re, sys, importlib.util
import numpy as np, openpyxl
H = os.path.dirname(os.path.abspath(__file__)); DEALS = os.path.dirname(H)
sys.path.insert(0, os.path.join(os.path.dirname(DEALS), "toolkit")); sys.path.insert(0, H)
import engine as E, pdp_engine as PE
import combine as C

CTY = json.load(open("/tmp/county.json")) if os.path.exists("/tmp/county.json") else {}
FALLBACK = {"Beets & Padilla": ("WELD", "CO"), "Beckman Johnston (Blacktip)": ("WELD", "CO"), "Durdy": ("WELD", "CO")}
OP_FIX = {"Steinbock (legacy)": "Chevron", "Susan Rand": "SM / Bison"}   # operators per the Enverus headers / OMEF III property file
DUC_DEALS = {"Kacha", "Huett (Parsnip)", "OMEF II (Ruh State)"}


def pv(f, r): t = np.arange(len(f)); return float((f / (1 + r) ** ((t + 0.5) / 12)).sum())


def pvs(f): return {k: pv(f, k / 100) if k else float(f.sum()) for k in (0, 10, 15, 20)}


def mod(path, name):
    s = importlib.util.spec_from_file_location(name, path); m = importlib.util.module_from_spec(s); s.loader.exec_module(m); return m


def status_of(nm, wname, stext):
    if stext and stext.startswith("Producing"): return "PDP"
    if nm in DUC_DEALS: return "DUC"
    if nm == "Steinbock (Mountain View)":
        return "DUC" if max(int(x) for x in re.findall(r"VIEW (\d+)N", wname)) <= 11 else "Permit"
    return "Permit"


def county(nm, apis):
    for a in apis:
        if a in CTY: return CTY[a][0].title(), CTY[a][1]
    return tuple(x.title() if len(x) > 2 else x for x in FALLBACK.get(nm, ("WELD", "CO")))


rows = []
SHEETS_ONLY = "--sheets-only" in sys.argv
for nm, d, f, op, unit, n, st, fp in ([] if SHEETS_ONLY else C.NONOP + C.PDP):
    path = os.path.join(DEALS, d, f); R = dict(deal=nm, dir=d, operator=OP_FIX.get(nm, op), unit=unit, counts={"PDP": 0, "DUC": 0, "Permit": 0})
    flows = {"PDP": np.zeros(C.NM), "DUC": np.zeros(C.NM), "Permit": np.zeros(C.NM)}; dec = 0.0; apis = []
    if (nm, d, f, op, unit, n, st, fp) in C.NONOP:
        M = E.load_model(path); W = openpyxl.load_workbook(path, data_only=True)["Wells"]
        stat = {W[f"C{r}"].value: W[f"S{r}"].value for r in range(7, 17) if W[f"C{r}"].value}
        p = dict(M["glob"], price=0.0, deck="Strip")
        for w in M["wells"]:
            s = status_of(nm, w["name"], stat.get(w["name"], ""))
            k = len(w["name"].split(" + "))
            R["counts"][s] += k
            cf = E.well_cf(M["oil"], M["gas"], w, p, M["strip"], M["zones"]); flows[s][:len(cf)] += cf
            if s == "PDP": dec += float(E.well_cf(M["oil"], M["gas"], w, dict(p, delay=1), M["strip"], M["zones"])[0])
            if w.get("api"): apis.append(str(w["api"]))
        try:
            dd = mod(os.path.join(DEALS, d, "deal_data.py"), "dd"); apis += list(getattr(dd, "MAP", {}).get("subject", {}).keys())
        except Exception: pass
    else:
        inp, wells, prices, wb = PE.from_workbook(path)
        wti, hh = PE.price_path(inp, prices, "Strip")
        for w in wells:
            if not w["active"]: continue
            R["counts"]["PDP"] += 1
            cf = PE.well_cf(w, inp, wti, hh)[0]; flows["PDP"][:min(C.NM, len(cf))] += cf[:C.NM]
            w2 = dict(w, k0=w["k0"] - 1, close=0.0); dec += float(PE.well_cf(w2, inp, wti, hh)[0][0])
        apis += list(mod(os.path.join(DEALS, d, "pdp_data.py"), "pd").SUBJECT.keys())
    R["county"], R["state"] = county(nm, apis)
    tot = sum(flows.values())
    R["pv"] = pvs(tot)
    R["pv_by"] = {s: pvs(flows[s]) for s in flows}
    R["selected"] = R["pv_by"]["PDP"][15] + R["pv_by"]["DUC"][20] + R["pv_by"]["Permit"][20]
    R["dec26_net"] = dec; R["max20"] = None
    rows.append(R)
    print(f"{nm:<28} {R['counts']} PV0 {R['pv'][0]:>10,.0f} PV15 {R['pv'][15]:>9,.0f} PV20 {R['pv'][20]:>9,.0f} sel {R['selected']:>9,.0f} dec {dec:>8,.2f} {R['county']} {R['state']}")
if SHEETS_ONLY:
    rows = json.load(open(os.path.join(H, "valuation_matrix.json")))
    for x in rows:
        x["operator"] = OP_FIX.get(x["deal"], x["operator"])
        for k in ("pv",): x[k] = {int(a): b for a, b in x[k].items()}
        x["pv_by"] = {s_: {int(a): b for a, b in v.items()} for s_, v in x["pv_by"].items()}
else:
    json.dump(rows, open(os.path.join(H, "valuation_matrix.json"), "w"), indent=1, default=float)


def add_sheets(rows, path):
    from openpyxl.styles import Font, PatternFill, Alignment
    B = Font(bold=True); HF = Font(bold=True, color="FFFFFF"); HDR = PatternFill("solid", fgColor="1F3864"); BLUE = Font(color="0000FF")
    wb = openpyxl.load_workbook(path)
    for s in ("Valuation Matrix", "PDP 36x Dec-26"):
        if s in wb.sheetnames: del wb[s]
    V = wb.create_sheet("Valuation Matrix", 1)
    V["B2"] = "Valuation matrix by deal: base deck (NYMEX strip 12/11/26, WTI held at $70 from Dec-27), effective Jan 1, 2027, mid-month discounting"; V["B2"].font = Font(bold=True, size=13)
    V["B3"] = ("Selected value = PV15 on producing wells + PV20 on DUC and permitted wells (Davis, Dec 15). Mixed deals are split well by well "
               "(Acacia: 17-14HZ producing + 8 permits; Mountain View: 11 DUC / drilling + 13 permitted). Values from each deal's own model engine, no purchase price.")
    V["B3"].alignment = Alignment(wrap_text=True); V.merge_cells("B3:R3"); V.row_dimensions[3].height = 32
    h = ["Package", "Deal", "Operator", "County", "State", "PDP wells", "DUC wells", "Permitted wells", "Total wells", "Status",
         "PV0 ($)", "PV10 ($)", "PV15 ($)", "PV20 ($)", "PV15 producing ($)", "PV20 DUC + permit ($)", "Selected value ($)"]
    for j, t in enumerate(h):
        c = V.cell(5, 2 + j, t); c.font = HF; c.fill = HDR; c.alignment = Alignment(wrap_text=True, horizontal="center")
    A = set(C.ORDER_A); r = 6
    order = [x for x in C.ORDER]; byname = {x["deal"]: x for x in rows}
    for nm in order:
        x = byname[nm]; k = x["counts"]
        st = " + ".join(f"{k[s]} {s if s != 'Permit' else 'permitted'}" for s in ("PDP", "DUC", "Permit") if k[s])
        vals = ["Osage 2979 CO" if nm in A else "OMEF III", nm, x["operator"], x["county"], x["state"], k["PDP"], k["DUC"], k["Permit"],
                f"=SUM(G{r}:I{r})", st, x["pv"][0], x["pv"][10], x["pv"][15], x["pv"][20], x["pv_by"]["PDP"][15],
                x["pv_by"]["DUC"][20] + x["pv_by"]["Permit"][20], f"=P{r}+Q{r}"]
        for j, v in enumerate(vals):
            c = V.cell(r, 2 + j, round(v, 2) if isinstance(v, float) else v)
            if j >= 10: c.number_format = "$#,##0"
        r += 1
    last = r - 1
    for lab, cond in (("Osage 2979 CO subtotal", "Osage 2979 CO"), ("OMEF III subtotal", "OMEF III"), ("Portfolio total", None)):
        V.cell(r, 3, lab).font = B
        for j in list(range(5, 8)) + list(range(10, 17)):
            col = openpyxl.utils.get_column_letter(2 + j)
            f = f"=SUMIF($B$6:$B${last},\"{cond}\",{col}6:{col}{last})" if cond else f"=SUM({col}6:{col}{last})"
            c = V.cell(r, 2 + j, f); c.font = B
            if j >= 10: c.number_format = "$#,##0"
        r += 1
    for col, wdt in zip("BCDEFGHIJKLMNOPQR", (14, 28, 14, 10, 6, 8, 8, 10, 8, 26, 12, 12, 12, 12, 14, 14, 14)):
        V.column_dimensions[col].width = wdt
    V.freeze_panes = "D6"
    # ---- 36x table
    P = wb.create_sheet("PDP 36x Dec-26", 2)
    P["B2"] = "Producing deals at 36 x projected December 2026 net revenue"; P["B2"].font = Font(bold=True, size=13)
    P["B3"] = ("Net revenue = owner revenue after production taxes and the royalty's share of gas G&P (what the check pays). Dec-26 volumes from each "
               "model's decline forecast (one month before the Jan-27 effective date), priced on the Jan-27 strip (WTI $77.20). Producing wells only: "
               "Acacia = 17-14HZ alone. Multiple in C4 is an input.")
    P["B3"].alignment = Alignment(wrap_text=True); P.merge_cells("B3:K3"); P.row_dimensions[3].height = 45
    P["B4"] = "Multiple (months)"; P["C4"] = 36; P["C4"].font = BLUE
    h = ["Package", "Deal", "Operator", "County", "State", "Producing wells", "Dec-26 net revenue ($/month)", "Value at multiple ($)",
         "PV15 producing ($)", "Multiple value / PV15"]
    for j, t in enumerate(h):
        c = P.cell(6, 2 + j, t); c.font = HF; c.fill = HDR; c.alignment = Alignment(wrap_text=True, horizontal="center")
    r = 7
    for nm in order:
        x = byname[nm]
        if not x["counts"]["PDP"]: continue
        vals = ["Osage 2979 CO" if nm in A else "OMEF III", nm + (" (17-14HZ only)" if nm == "OMEF II (Acacia)" else ""), x["operator"], x["county"], x["state"],
                x["counts"]["PDP"], round(x["dec26_net"], 2), f"=$C$4*H{r}", round(x["pv_by"]["PDP"][15], 2), f"=IFERROR(I{r}/J{r},\"n/a\")"]
        for j, v in enumerate(vals):
            c = P.cell(r, 2 + j, v)
            if j in (6, 7, 8): c.number_format = "$#,##0" if j else "$#,##0.00"
            if j == 6: c.number_format = "$#,##0.00"
            if j == 9: c.number_format = "0.00\"x\""
        r += 1
    last = r - 1
    for lab, cond in (("Osage 2979 CO subtotal", "Osage 2979 CO"), ("OMEF III subtotal", "OMEF III"), ("Total", None)):
        P.cell(r, 3, lab).font = B
        for col in "GHIJ":
            f = f"=SUMIF($B$7:$B${last},\"{cond}\",{col}7:{col}{last})" if cond else f"=SUM({col}7:{col}{last})"
            c = P[f"{col}{r}"]; c.value = f; c.font = B; c.number_format = "$#,##0.00" if col == "H" else "$#,##0"
        P[f"K{r}"] = f"=IFERROR(I{r}/J{r},\"n/a\")"; P[f"K{r}"].number_format = "0.00\"x\""; P[f"K{r}"].font = B
        r += 1
    for col, wdt in zip("BCDEFGHIJK", (14, 34, 14, 10, 6, 10, 16, 16, 16, 14)):
        P.column_dimensions[col].width = wdt
    wb.save(path)


if __name__ == "__main__":
    add_sheets(rows, os.path.join(H, "Osage Combined Minerals Portfolio Model.xlsx"))
    print("sheets added")
