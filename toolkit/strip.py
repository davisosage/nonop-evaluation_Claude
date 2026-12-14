"""Loads a NYMEX strip (prices/strip_<trade date>.csv) into a model's Prices tab.

Usage: python3 strip.py <model.xlsx> [prices/strip_YYYY-MM-DD.csv]     (default: the newest file in prices/)
Works on the Non-Op template / models (Prices rows = months from the valuation date, Inputs C37) and the PDP template /
models (Prices rows by calendar month). Recalculate afterwards, then run write_model.py / write_pdp.py as usual.

Getting the strip (each evaluation, the day it is requested): open the CME Group settlements pages in Chrome
  https://www.cmegroup.com/markets/energy/crude-oil/light-sweet-crude.settlements.html
  https://www.cmegroup.com/markets/energy/natural-gas/natural-gas.settlements.html
click LOAD ALL, read the SETTLE column for every contract month, and save prices/strip_<trade date>.csv as
"month,wti,hh" (YYYY-MM). The trade date is the latest settlement shown (the prior business day before the close).

Deck convention (kept from the original template): the strip month by month through December of the trade year + 4, then
held flat at that last calendar year's average. Months before the first listed contract (the current month) use the first
contract.
"""
import csv, datetime as dt, glob, os, re, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


LABEL = {}          # deck files (prices/deck_<trade date>_<name>.csv) carry a "# DECK: <label>" line used in the notes


def read(path):
    LABEL.clear()
    for ln in open(path):
        if ln.startswith("# DECK:"):
            LABEL["deck"] = ln[7:].strip()
    rows = [r for r in csv.reader(open(path)) if r and not r[0].startswith("#")]
    hdr = [h.strip().lower() for h in rows[0]]
    out = {}
    for r in rows[1:]:
        v = dict(zip(hdr, r))
        if v.get("wti") and v.get("hh"):
            out[v["month"][:7]] = (float(v["wti"]), float(v["hh"]))
    trade = re.search(r"\d{4}-\d{2}-\d{2}", os.path.basename(path)).group(0)
    return trade, out


def latest():
    fs = sorted(glob.glob(os.path.join(ROOT, "prices", "strip_*.csv")))
    if not fs:
        raise SystemExit("no prices/strip_*.csv: save the CME settlements first (see this file's docstring)")
    return fs[-1]


def ym(d):
    return f"{d.year:04d}-{d.month:02d}"


def add(m, k):
    y, mo = int(m[:4]), int(m[5:7]) - 1 + k
    return f"{y + mo // 12:04d}-{mo % 12 + 1:02d}"


def deck(strip, trade):
    """month -> (wti, hh) function: strip through Dec of trade year + 4, then flat at that year's average."""
    last_y = int(trade[:4]) + 4
    first = min(strip)
    yr = [strip[m] for m in strip if m.startswith(f"{last_y}-")]
    if len(yr) < 12:
        raise SystemExit(f"strip does not cover all of {last_y}")
    flat = (sum(x[0] for x in yr) / 12, sum(x[1] for x in yr) / 12)

    def price(m):
        if m < first:
            return strip[first]
        if int(m[:4]) > last_y:
            return flat
        return strip[m]
    return price, last_y, flat


def note(trade, last_y, flat):
    d = dt.date.fromisoformat(trade)
    if LABEL.get("deck"):
        return LABEL["deck"] + f" Held flat after Dec {last_y} (WTI ${flat[0]:.2f}, HH ${flat[1]:.3f}). Flat decks follow the Summary dropdown."
    return (f"NYMEX settlement strip, {d.strftime('%b')} {d.day}, {d.year} (CME Group; prices/strip_{trade}.csv), month by month "
            f"through Dec {last_y}, then held flat at the {last_y} average (WTI ${flat[0]:.2f}, HH ${flat[1]:.3f}). Months before the "
            f"first listed contract use it. Flat decks follow the Summary dropdown.")


def short_note(trade, last_y):
    d = dt.date.fromisoformat(trade)
    if LABEL.get("deck"):
        return LABEL["deck"].split(";")[0]
    return f"NYMEX settlement strip, {d.strftime('%b')} {d.day}, {d.year}, held flat at the {last_y} average after {last_y}"


def flat_note(flat):
    return f"Flat ${flat[0]:.2f} WTI / ${flat[1]:.2f} HH, every month (Davis), in place of the NYMEX strip"


def apply_wb(wb, path=None, flat=None):
    """Load the newest strip (or path) into an open workbook's Prices tab; flat=(wti, hh) loads a flat deck instead (the
    'Strip' deck slot then carries the flat deck, so the solved premium / max price and the grid's base row use it)."""
    if flat:
        flat = (float(flat[0]), float(flat[1]))
        price, label = (lambda m: flat), f"flat {flat[0]:.2f} / {flat[1]:.2f}"
        long_note = short = flat_note(flat)
    else:
        path = path or latest()
        trade, strip = read(path)
        price, last_y, fl = deck(strip, trade)
        label, long_note, short = f"strip {trade}", note(trade, last_y, fl), short_note(trade, last_y)
    P = wb["Prices"]
    if str(P["B5"].value).startswith("Month #"):          # Non-Op: row 6 = month 0 = the valuation month (Inputs C37)
        v = wb["Inputs"]["C37"].value
        m0 = ym(v) if isinstance(v, dt.datetime) else (min(strip) if not flat else ym(dt.date.today()))
        r = 6
        while P.cell(r, 2).value is not None:
            w, h = price(add(m0, P.cell(r, 2).value))
            P.cell(r, 4, round(w, 4)); P.cell(r, 5, round(h, 4))
            r += 1
        P["B3"] = long_note + f" Row 0 = {m0} (Inputs C37)."
        wb["Summary"]["D6"] = f'=IF(C6="Strip","{short}","Flat "&C6&" (oil / gas)")'
        wb["Inputs"]["D38"] = short
        kind = f"Non-Op, month 0 = {m0}, {r - 6} months"
    else:                                                  # PDP: column B = calendar month
        m0 = (ym(P["B6"].value) if isinstance(P["B6"].value, dt.datetime) else ym(dt.date.today())) if flat else trade[:7]
        r = 6
        while P.cell(r, 2).value is not None:
            m = add(m0, r - 6)
            P.cell(r, 2, dt.datetime(int(m[:4]), int(m[5:7]), 1))
            w, h = price(m)
            P.cell(r, 3, round(w, 4)); P.cell(r, 4, round(h, 4))
            r += 1
        P["B3"] = long_note + " Extended to 600 months; the Package looks each month up by date."
        wb["Summary"]["D5"] = f"Strip slot = {short} (Prices tab); the other decks hold WTI / HH flat"
        kind = f"PDP, from {m0}, {r - 6} months"
    return label, kind


def relabel(ws, flat, col=2):
    """With a flat deck in the Strip slot, say so in the labels of a Summary sheet (column B text, not the dropdown)."""
    tag = f"${float(flat[0]):g}/${float(flat[1]):.2f} flat"
    for row in ws.iter_rows(min_col=col, max_col=col):
        c = row[0]
        if isinstance(c.value, str) and not c.value.startswith("="):
            v = c.value
            if v.strip() == "Strip":
                v = f"{tag} (base)"
            v = v.replace(", strip,", f", {tag},").replace(", strip", f", {tag}").replace(" strip ", f" {tag} ")
            if v != c.value:
                c.value = v


def apply(model, path=None, out=None, flat=None):
    wb = openpyxl.load_workbook(model)
    label, kind = apply_wb(wb, path, flat)
    wb.save(out or model)
    print(f"{os.path.basename(out or model)}: {label} loaded ({kind})")
    return label


if __name__ == "__main__":
    a = sys.argv[1:]
    if "--flat" in a:                                     # strip.py <model> --flat 70 3.25
        k = a.index("--flat"); apply(a[0], flat=(a[k + 1], a[k + 2]))
    else:
        apply(a[0], a[1] if len(a) > 1 else None)
