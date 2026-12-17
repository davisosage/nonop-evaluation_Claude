"""ARIES / Access export for a PDP deal: one workbook whose sheets are Access-importable tables (row 1 = field names, one table
per sheet) laid out like the ARIES project tables, plus the same tables as CSV files.

    python3 aries_export.py ../deals/<slug> "<model.xlsx>" [out.xlsx]

Sheets / tables
  AC_PROPERTY   one row per well: PROPNUM (API-10), names, location, spud / completion / first-production dates,
                lateral length, MD / TVD, proppant, interests, deal fields
  AC_PRODUCT    monthly history (gross 8/8): PROPNUM, P_DATE, OIL, GAS, WATER, DAYS_ON
  AC_ECONOMIC   ARIES economic lines: PROPNUM, SECTION, SEQUENCE, QUALIFIER, KEYWORD, EXPRESSION
                (2 production forecast, 4 pricing, 5 taxes, 6 expenses, 7 ownership)
  PRICE_DECK    the CME strip used in the model (monthly WTI, HH), to load as an ARIES price sidefile
  FORECAST_MO   the model's monthly gross forecast to each well's economic limit, to check the ARIES decline lines against
  ECON_TERMS    every term per well in plain columns (for a custom Access table)
  README        what each table is and what to check on the first import

Forecast lines reproduce the engine's modified hyperbolic: the segment starts mid effective month (so ARIES's integrated
month-1 volume matches the model's month-1 volume), hyperbolic at the fitted b to the switch time, then exponential at the
7% effective terminal decline. Declines are written as secant-effective annual percentages (ARIES default); if the database
is set to tangent-effective, convert Di before loading.
"""
import csv, json, math, os, sys
from datetime import date
import numpy as np, openpyxl
from openpyxl.styles import Font, PatternFill
import write_pdp as W, pdp_fit as F, pdp_engine as E, build_pdp_template as T

QUAL = "OM_PDP"            # ARIES qualifier for every economic line
YEARS = 50                 # forecast span written to ARIES (ARIES applies its own economic limit)


def ym(s):
    return date(int(s[:4]), int(s[5:7]), 1)


def dt(s):
    return date(int(s[:4]), int(s[5:7]), int(s[8:10])) if s else None


def ym_add(s, n):
    y, m = int(s[:4]), int(s[5:7]) - 1 + n
    return f"{y + m // 12:04d}-{m % 12 + 1:02d}"


def segs(q, da, b, dm, k0, unit, kw):
    """ARIES forecast lines from the engine decline (rate q at the anchor, nominal da, b), starting mid month k0"""
    t0 = (k0 - 0.5) / 12
    b = max(b, 0.001)
    tsw = 0.0 if da <= dm else (da / dm - 1) / (b * da)
    dme = 1 - math.exp(-dm)
    out = []
    if t0 < tsw and tsw - t0 >= YEARS:                        # never reaches the terminal decline in the span (e.g. b at the floor)
        qs = q * (1 + b * da * t0) ** (-1 / b)
        dn = da / (1 + b * da * t0)
        de = 1 - (1 + b * dn) ** (-1 / b)
        return [(kw, f"{qs:.1f} X {unit} {YEARS} YRS B/{b:.4f} {de * 100:.2f}")]
    if t0 < tsw:
        qs = q * (1 + b * da * t0) ** (-1 / b)
        dn = da / (1 + b * da * t0)
        de = 1 - (1 + b * dn) ** (-1 / b)
        dur = tsw - t0
        out.append((kw, f"{qs:.1f} X {unit} {dur:.2f} YRS B/{b:.4f} {de * 100:.2f}"))
        out.append(('"', f"X X {unit} {YEARS - dur:.2f} YRS EXP {dme * 100:.2f}"))
    else:
        qs = float(E.forecast(q, da, b, dm, np.array([t0 * 12]))[0])
        out.append((kw, f"{qs:.1f} X {unit} {YEARS} YRS EXP {dme * 100:.2f}"))
    return out


def main(deal_dir, model, out=None):
    dd = F.load(deal_dir); fit = json.load(open(os.path.join(deal_dir, "pdp_fit.json")))
    AR = getattr(dd, "ARIES", {}); hist = getattr(dd, "HISTORY", None)
    wb = openpyxl.load_workbook(W.TEMPLATE)
    if getattr(dd, "PRICE_FLAT", None) or getattr(dd, "PRICE_DECK", None):   # same deck as write_pdp.py, not the template's strip
        import strip
        strip.apply_wb(wb, flat=dd.PRICE_FLAT) if getattr(dd, "PRICE_FLAT", None) else strip.apply_wb(wb, path=os.path.join(W.ROOT, dd.PRICE_DECK))
    setup = dict(basin=dd.DEAL["basin"], eff=W.d(dd.DEAL["effective"]), price=0.0, dtype=dd.DEAL["deal_type"])
    inp, wells, prices = W.engine_inputs(wb, dd, fit, setup, getattr(dd, "INPUTS", {}), getattr(dd, "OVERRIDES", {}),
                                         getattr(dd, "LOE", {}), getattr(dd, "WELL_BASIN", {}), {})
    m = openpyxl.load_workbook(model, data_only=True); WS = m["Wells"]; S = m["Summary"]
    life = {}
    for r in range(getattr(T, "W0", 7), WS.max_row + 1):
        api = WS.cell(r, T.WC["api"]).value if "api" in T.WC else None
        if api:
            life[str(api)] = WS.cell(r, T.WC["life"]).value
    eff = dd.DEAL["effective"]; dm = inp["dm"]
    apis = list(dd.SUBJECT)
    P = (getattr(dd, "INPUTS", {}) or {})
    strip = [(ym_add(prices["start"], i), prices["wti"][i], prices["hh"][i]) for i in range(len(prices["wti"])) if prices["wti"][i] is not None]
    strip_date = json.load(open(os.path.join(deal_dir, "deal.json"))).get("strip", "")
    if not strip_date:                                         # the model's Prices note names the strip file
        import re
        note = " ".join(str(c.value) for row in m["Prices"].iter_rows(min_row=1, max_row=4) for c in row if c.value)
        mt = re.search(r"strip_(\d{4}-\d{2}-\d{2})", note)
        strip_date = mt.group(1) if mt else ""
    deck = f"CME{strip_date.replace('-', '')[2:]}" if strip_date else "CMESTRIP"

    prop, prod, econ, fmo, terms = [], [], [], [], []
    for w, api in zip(wells, apis):
        name, lat_ft, first, oil, gas, zone, wi, nri, lnri = dd.SUBJECT[api][:9]
        h = (AR.get("headers") or {}).get(api, {})
        pn = api[:10]
        prop.append(dict(PROPNUM=pn, LEASE=name, WELL_NAME=name, API_14=api.ljust(14, "0"), API_10=api[:10],
                         OPERATOR=dd.DEAL.get("operator", ""), COUNTY=AR.get("county", ""), STATE=AR.get("state", ""),
                         RESERVOIR=AR.get("reservoir", zone), MAJOR="OIL", RSV_CAT="1PDP", BASIN=dd.DEAL["basin"],
                         LATITUDE=h.get("lat"), LONGITUDE=h.get("lon"), LATITUDE_BH=h.get("lat_bh"), LONGITUDE_BH=h.get("lon_bh"),
                         SPUD_DATE=dt(h.get("spud")), COMPLETION_DATE=dt(h.get("completion")), FIRST_PROD=ym(first),
                         LATERAL_LENGTH_FT=lat_ft, MD_FT=h.get("md_ft"), TVD_FT=h.get("tvd_ft"), PROPPANT_LB_FT=h.get("lbs_ft"),
                         EFF_DATE=ym(eff),
                         WI_PCT=round(wi * 100, 6), NRI_PCT=round(nri * 100, 6), LEASE_NRI_PCT=round(lnri * 100, 4),
                         DEAL=dd.DEAL["name"], SELLER=AR.get("seller", ""), LOT=AR.get("lot", ""), MODEL=os.path.basename(model)))
        rows = hist.get(api) if hist else None
        if rows:
            for mo, o, g, wt, dys in rows:
                prod.append(dict(PROPNUM=pn, P_DATE=ym(mo), OIL=o, GAS=g, WATER=wt, DAYS_ON=dys))
        else:
            dys = (getattr(dd, "DAYS", {}) or {}).get(api, [])
            for i, (o, g) in enumerate(zip(oil, gas)):
                prod.append(dict(PROPNUM=pn, P_DATE=ym(ym_add(first, i)), OIL=o, GAS=g, WATER=None, DAYS_ON=dys[i] if i < len(dys) else None))

        # Section 2: production forecast (gross 8/8, from the effective month)
        lines = [(2, "START", eff[5:7] + "/" + eff[:4])]
        lines += [(2, k, x) for k, x in segs(w["o_q"], w["o_da"], w["o_b"], dm, w["k0"], "B/M", "OIL")]
        lines += [(2, k, x) for k, x in segs(w["g_q"], w["g_da"], w["g_b"], dm, w["k0"], "M/M", "GAS")]
        p = w.get("p") or {}
        lines.append((2, "WTR/OIL", f"{p.get('wor', 0):.2f} X B/B TO LIFE"))
        # Section 4: pricing. Gas net price per WELLHEAD Mcf = (HH + gdiff) x (1 - shrink) - G&P, written as HH + adjustment
        hh_mid = float(np.mean([s[2] for s in strip[:60]]))
        g_adj = (hh_mid + p.get("gdiff", 0)) * (1 - p.get("shrink", 0)) - p.get("gp", 0) - hh_mid
        o_adj = p.get("odiff", 0) - p.get("ogath", 0)
        lines += [(4, "PRI/OIL", f"S/{deck}WTI"), (4, "PRI/GAS", f"S/{deck}HH"),
                  (4, "PAJ/OIL", f"{o_adj:.2f} X $/B TO LIFE"), (4, "PAJ/GAS", f"{g_adj:.2f} X $/M TO LIFE")]
        # Section 5: taxes (severance by product where the deal has them, else the model's blended rate)
        ot, gt = AR.get("oil_tax", p.get("tax1", 0)), AR.get("gas_tax", p.get("tax1", 0))
        lines += [(5, "STX/OIL", f"{ot * 100:.2f} X % TO LIFE"), (5, "STX/GAS", f"{gt * 100:.2f} X % TO LIFE")]
        # Section 6: expenses (8/8): fixed $/well/month with the early step, water disposal, P&A
        n_early, early = (AR.get("loe_early") or {}).get(api, (0, None))
        if n_early and early:
            lines += [(6, "OPC/T", f"{early:.0f} X $/M {n_early} MOS"), (6, '"', f"{w['loe']:.0f} X $/M TO LIFE")]
        else:
            lines.append((6, "OPC/T", f"{w['loe']:.0f} X $/M TO LIFE"))
        lines.append((6, "OPC/WTR", f"{p.get('swd', 0):.2f} X $/B TO LIFE"))
        lines.append((6, "ABAN", f"{p.get('pa', 0) / 1000:.1f} X M$G TO LIFE"))
        # Section 7: ownership (percent)
        lines += [(7, "WI", f"{wi * 100:.6f}"), (7, "NRI", f"{nri * 100:.6f}")]
        for i, (sec, kw, x) in enumerate(lines):
            econ.append(dict(PROPNUM=pn, SECTION=sec, SEQUENCE=(i + 1) * 10, QUALIFIER=QUAL, KEYWORD=kw, EXPRESSION=x))

        L = int(life.get(api) or 0) or 600
        j = np.arange(L); kk = np.maximum(w["k0"] + j, 1)
        fo = E.forecast(w["o_q"], w["o_da"], w["o_b"], dm, kk); fg = E.forecast(w["g_q"], w["g_da"], w["g_b"], dm, kk)
        for i in range(L):
            fmo.append(dict(PROPNUM=pn, P_DATE=ym(ym_add(eff, i)), OIL=round(float(fo[i]), 1), GAS=round(float(fg[i]), 1),
                            WATER=round(float(fo[i]) * p.get("wor", 0), 1)))
        terms.append(dict(PROPNUM=pn, WELL_NAME=name, EFF_DATE=ym(eff), ANCHOR_MONTHS_TO_EFF=w["k0"],
                          OIL_QI_ANCHOR_BBL_MO=round(w["o_q"], 1), OIL_DI_NOMINAL=round(w["o_da"], 4), OIL_B=round(w["o_b"], 4),
                          GAS_QI_ANCHOR_MCF_MO=round(w["g_q"], 1), GAS_DI_NOMINAL=round(w["g_da"], 4), GAS_B=round(w["g_b"], 4),
                          DMIN_EFFECTIVE=round(1 - math.exp(-dm), 4), ECON_LIFE_MONTHS=life.get(api),
                          OIL_DIFF_WTI=p.get("odiff"), OIL_GATHERING=p.get("ogath"), GAS_DIFF_HH_SALES_MCF=p.get("gdiff"),
                          GAS_SHRINK=p.get("shrink"), GAS_GP_PER_WELLHEAD_MCF=p.get("gp"), NGL_YIELD=p.get("ngly"),
                          OIL_SEV_TAX=ot, GAS_SEV_TAX=gt, MODEL_BLENDED_TAX=p.get("tax1"),
                          FIXED_LOE_EARLY=early, FIXED_LOE_EARLY_MONTHS=n_early, FIXED_LOE_LONG_RUN=w["loe"],
                          WOR=p.get("wor"), SWD_PER_BBL=p.get("swd"), PA_8_8=p.get("pa"),
                          WI_DEC=wi, NRI_DEC=nri, LEASE_NRI=lnri, ROYALTY_BEARS_DEDUCTS=(P.get("roy", 0))))
    price = [dict(SIDEFILE=deck, P_DATE=ym(mo), WTI=wt, HH=hh) for mo, wt, hh in strip]

    tables = [("AC_PROPERTY", prop), ("AC_PRODUCT", prod), ("AC_ECONOMIC", econ), ("PRICE_DECK", price),
              ("FORECAST_MO", fmo), ("ECON_TERMS", terms)]
    out = out or os.path.join(deal_dir, f"{dd.DEAL['name']} ARIES Import.xlsx")
    ob = openpyxl.Workbook(); ob.remove(ob.active)
    for nm, rows in tables:
        ws = ob.create_sheet(nm); cols = list(rows[0])
        ws.append(cols)
        for r in rows:
            ws.append([r[c] for c in cols])
        for c in ws[1]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDE5F0")
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = max(10, min(40, len(c) + 2))
            if c in ("P_DATE", "FIRST_PROD", "EFF_DATE", "SPUD_DATE", "COMPLETION_DATE"):
                for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    row[0].number_format = "mm/dd/yyyy"
        ws.freeze_panes = "A2"
        cd = os.path.join(deal_dir, "aries")
        os.makedirs(cd, exist_ok=True)
        with open(os.path.join(cd, nm + ".csv"), "w", newline="") as f:
            wr = csv.DictWriter(f, fieldnames=cols); wr.writeheader()
            for r in rows:
                wr.writerow({k: (v.strftime("%m/%d/%Y") if isinstance(v, date) else v) for k, v in r.items()})
    rd = ob.create_sheet("README", 0)
    notes = [
        f"{dd.DEAL['name']}: ARIES / Access import tables (effective {eff}, strip {strip_date}, model {os.path.basename(model)})",
        "",
        "Access: External Data > New Data Source > From File > Excel, pick a sheet, 'First Row Contains Column Headings', and append to",
        "the matching table (or import as a new table). One sheet = one table. Dates are real dates; PROPNUM is text (API-10).",
        "",
        "AC_PROPERTY  well master (PROPNUM = API-10): spud, completion and first-production dates, lateral length, MD / TVD. Add or rename fields to match your AC_PROPERTY layout before appending.",
        "AC_PRODUCT   monthly history, gross 8/8 (Enverus), oil bbl, gas Mcf (wellhead), water bbl, producing days.",
        f"AC_ECONOMIC  ARIES economic lines, qualifier {QUAL}. Sections: 2 production, 4 pricing, 5 taxes, 6 expenses, 7 ownership.",
        "             Renumber SECTION if your project uses a different section layout.",
        f"PRICE_DECK   the CME strip in the model: load as price sidefiles {deck}WTI ($/bbl) and {deck}HH ($/MMBtu, used as $/Mcf);",
        "             the model holds the last strip year flat after December of the trade year + 4.",
        "FORECAST_MO  the model's monthly gross forecast to each well's economic limit: run ARIES and compare to check the lines.",
        "ECON_TERMS   every term per well in plain columns (decline parameters at the anchor, prices, costs, interests).",
        "",
        "Forecast lines: modified hyperbolic. OIL qi X B/M <years> YRS B/<b> <Di%>, then \" X X B/M <years> YRS EXP 7.00.",
        "  qi is the rate mid-way through the effective month, Di is secant-effective annual (ARIES default). If the database uses",
        "  tangent-effective declines, convert before loading: Dte = 1 - exp(-Dnom) with Dnom in ECON_TERMS (nominal at the anchor).",
        "  Gas whose fitted b sits at the 0.01 floor stays hyperbolic (B/0.0100) and never reaches the 7% terminal in 50 years.",
        "Pricing: PRI/OIL and PRI/GAS point at the strip sidefiles; PAJ/OIL is the realized oil differential; PAJ/GAS folds the wet-gas",
        "  premium, shrink and G&P into one $/Mcf adjustment on WELLHEAD gas (net = (HH + diff) x (1 - shrink) - G&P), so no separate",
        "  shrink or deduct lines are needed. It is exact at the 5-year average strip HH and within a cent or two across the deck.",
        "Taxes: severance by product from the operator's statements (the model uses one blended rate on all revenue).",
        "Expenses: OPC/T fixed $/well/month 8/8 with the early step (rentals / workover-period costs) then the long-run level; OPC/WTR",
        "  water disposal $/bbl on the WTR/OIL ratio stream; ABAN is P&A in M$ 8/8.",
        "Ownership: WI and NRI in percent (ARIES convention).",
        "",
        "Check on the first import: keyword spellings and units against your ARIES keyword table (e.g. OPC/WTR, ABAN, WTR/OIL), the",
        "section numbers, and that ARIES's month-1 oil and gas match FORECAST_MO.",
    ]
    for n in notes:
        rd.append([n])
    rd.column_dimensions["A"].width = 130
    rd["A1"].font = Font(bold=True, size=12)
    ob.save(out)
    print(f"wrote {out}: {len(prop)} wells, {len(prod)} history rows, {len(econ)} economic lines, {len(fmo)} forecast months; CSVs in {cd}")
    return out


if __name__ == "__main__":
    main(*sys.argv[1:])
