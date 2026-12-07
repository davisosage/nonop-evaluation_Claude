"""Operating costs from operator JIB invoice packages (EnergyLink 'Operator Invoice - JIB' text, pdftotext -layout), for
comparison with the templates' LOE inputs (Basins rows 14-18: fixed $/well/month, $/Mcf, $/bbl oil, water / disposal).

Usage: python3 jib_loe.py jibs_permian [deals/<deal>/pdp_data.py]
Each EXP / CAP line: account, description, partner %, activity month, gross (8/8) and net. Totals are 8/8 by well and activity
month; with a pdp_data.py (SUBJECT: Enverus monthly oil / gas) it also gives $/BOE and $/bbl oil for the activity months that
have volumes. Every venture's lines are tied to its 'Total Venture' line.
"""
import glob, json, os, re, sys
from collections import defaultdict

MON = r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d\d)"
NUM = r"\(?-?[\d,]+\.\d+\)?"
M3 = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def num(s):
    s = s.replace(",", ""); neg = s.startswith("(")
    v = float(s.strip("()")); return -v if neg else v


def parse(path):
    rows, ties = [], []
    acct_month = re.search(r"Op Accounting Month\s+(\w+ \d{4})", open(path).read())
    well = venture = None; vsum = 0.0
    for ln in open(path):
        t = ln.rstrip()
        m = re.match(r"\s*Venture:\s+(\S+)\s+(.*?)(/EG=\S+)?\s*$", t)
        if m:                                                   # a venture can repeat its header across a page / AFE section
            if m.group(1) != venture or well is None:
                vsum = 0.0
            venture, well = m.group(1), m.group(2).strip(); continue
        m = re.match(r"\s+([A-Z]{3})\.(\S+)\s{2,}(.+?)\s{2,}([\d.]+)\s+" + MON + r"\s+(.*)$", t)
        if m and well:
            vals = [num(x) for x in re.findall(NUM, m.group(7))]
            gross, net = (vals[0], vals[1]) if len(vals) >= 2 else (0.0, vals[0])
            rows.append(dict(file=os.path.basename(path), acct_month=acct_month.group(1) if acct_month else None, venture=venture,
                             well=well, kind=m.group(1), account=m.group(1) + "." + m.group(2), desc=m.group(3).strip(), pct=float(m.group(4)),
                             month=f"20{m.group(6)}-{M3.index(m.group(5)) + 1:02d}", gross=gross, net=net))
            vsum += net; continue
        m = re.search(r"Total Venture:\s+(" + NUM + r")\s+(" + NUM + r")", t)
        if m and well:
            ties.append((well, round(vsum, 2), num(m.group(2)))); well = None; venture = None
    return rows, ties


def summarize(rows, vols=None):
    by = defaultdict(lambda: defaultdict(float))
    for r in rows:
        if r["kind"] == "EXP":
            by[(r["well"], r["month"])][r["desc"]] += r["gross"]
    out = []
    for (w, mo), d in sorted(by.items()):
        tot = sum(d.values())
        rec = dict(well=w, month=mo, loe_8_8=tot, **{k: v for k, v in d.items()})
        if vols and w in vols and mo in vols[w]:
            o, g = vols[w][mo]
            rec.update(oil=o, gas=g, per_boe=tot / (o + g / 6) if o + g else None, per_bbl=tot / o if o else None)
        out.append(rec)
    return out


if __name__ == "__main__":
    rows, ties = [], []
    for f in sorted(glob.glob(sys.argv[1] + "/*.txt")):
        r, t = parse(f); rows += r; ties += t
    bad = [t for t in ties if abs(t[1] - t[2]) > 0.02]
    print(f"{len(rows)} lines, {len(ties)} ventures, {len(ties) - len(bad)} tie to Total Venture", bad[:5])
    vols = None
    if len(sys.argv) > 2:
        import importlib.util, pandas as pd
        s = importlib.util.spec_from_file_location("p", sys.argv[2]); p = importlib.util.module_from_spec(s); s.loader.exec_module(p)
        vols = {}
        for a, v in p.SUBJECT.items():
            ms = pd.period_range(v[2], periods=len(v[3]), freq="M").strftime("%Y-%m")
            vols[v[0]] = dict(zip(ms, zip(v[3], v[4])))
    S = summarize(rows, vols)
    json.dump(dict(lines=rows, by_well_month=S), open(os.path.join(sys.argv[1], "jib_loe.json"), "w"), indent=1)
    for r in S:
        print(r["well"], r["month"], round(r["loe_8_8"]), r.get("oil"), r.get("gas"), r.get("per_boe") and round(r["per_boe"], 2))
