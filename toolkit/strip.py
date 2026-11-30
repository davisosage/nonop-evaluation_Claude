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
import csv, datetime as dt, glob, os, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def read(path):
    rows = [r for r in csv.reader(open(path)) if r and not r[0].startswith("#")]
    hdr = [h.strip().lower() for h in rows[0]]
    out = {}
    for r in rows[1:]:
        v = dict(zip(hdr, r))
        if v.get("wti") and v.get("hh"):
            out[v["month"][:7]] = (float(v["wti"]), float(v["hh"]))
    trade = os.path.basename(path).replace("strip_", "").replace(".csv", "")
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
    return (f"NYMEX settlement strip, {d.strftime('%b')} {d.day}, {d.year} (CME Group; prices/strip_{trade}.csv), month by month "
            f"through Dec {last_y}, then held flat at the {last_y} average (WTI ${flat[0]:.2f}, HH ${flat[1]:.3f}). Months before the "
            f"first listed contract use it. Flat decks follow the Summary dropdown.")


def short_note(trade, last_y):
    d = dt.date.fromisoformat(trade)
    return f"NYMEX settlement strip, {d.strftime('%b')} {d.day}, {d.year}, held flat at the {last_y} average after {last_y}"


def apply(model, path=None, out=None):
    path = path or latest()
    trade, strip = read(path)
    price, last_y, flat = deck(strip, trade)
    wb = openpyxl.load_workbook(model)
    P = wb["Prices"]
    if str(P["B5"].value).startswith("Month #"):          # Non-Op: row 6 = month 0 = the valuation month (Inputs C37)
        v = wb["Inputs"]["C37"].value
        m0 = ym(v) if isinstance(v, dt.datetime) else min(strip)
        r = 6
        while P.cell(r, 2).value is not None:
            w, h = price(add(m0, P.cell(r, 2).value))
            P.cell(r, 4, round(w, 4)); P.cell(r, 5, round(h, 4))
            r += 1
        P["B3"] = note(trade, last_y, flat) + f" Row 0 = {m0} (Inputs C37)."
        short = short_note(trade, last_y)
        wb["Summary"]["D6"] = f'=IF(C6="Strip","{short}","Flat "&C6&" (oil / gas)")'
        wb["Inputs"]["D38"] = short
        kind = f"Non-Op, month 0 = {m0}, {r - 6} months"
    else:                                                  # PDP: column B = calendar month, from the trade month
        m0 = trade[:7]
        r = 6
        while P.cell(r, 2).value is not None:
            m = add(m0, r - 6)
            P.cell(r, 2, dt.datetime(int(m[:4]), int(m[5:7]), 1))
            w, h = price(m)
            P.cell(r, 3, round(w, 4)); P.cell(r, 4, round(h, 4))
            r += 1
        P["B3"] = note(trade, last_y, flat) + " Extended flat to 600 months; the Package looks each month up by date."
        wb["Summary"]["D5"] = f"Strip = {short_note(trade, last_y)} (Prices tab); flat decks hold WTI / HH flat"
        kind = f"PDP, from {m0}, {r - 6} months"
    wb.save(out or model)
    print(f"{os.path.basename(out or model)}: strip {trade} loaded ({kind}); flat after {last_y} at WTI {flat[0]:.2f} / HH {flat[1]:.3f}")
    return trade


if __name__ == "__main__":
    apply(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
