"""Parses EOG's EnergyLink JIB invoice packages for the Bear Den 60-2019H / 61-2008H / 62-2016H (Corps Capital, partner 492754;
jibs/*.txt from pdftotext -layout). Every line item: invoice, op month, well, AFE (blank = the well's operating cost center),
AFE type, section (Capital / Expense), category, account, description, partner %, activity month, gross 8/8, invoiced net.
Each package must tie to its Report Total. Writes jib_lines.csv and prints a per-well / per-month summary.
Usage: python3 jib_parse.py"""
import csv, glob, os, re
H = os.path.dirname(os.path.abspath(__file__))
num = lambda s: -float(s.strip("()").replace(",", "")) if s.startswith("(") else float(s.replace(",", ""))
NUM = r"\(?-?[\d,]+\.\d{2}\)?"
rows, ties = [], []
for f in sorted(glob.glob(os.path.join(H, "jibs", "*.txt"))):
    t = open(f).read()
    inv = re.search(r"Invoice Number\s+(\d{8})", t).group(1)
    opm = re.search(r"Op Accounting Month\s+([A-Z][a-z]+ \d{4})", t).group(1)
    total = num(re.search(r"Report Total\s+(" + NUM + r")", t).group(1))
    afe = afe_desc = well = sect = cat = None
    for ln in t.split("\n"):
        m = re.match(r"\s*AFE\s+(\d{6})\s+(.+?),\s*BAKKEN", ln)
        if m: afe, afe_desc = m.group(1), m.group(2).strip(); continue
        if re.match(r"\s*AFE\s*$", ln): afe, afe_desc = None, None; continue
        m = re.match(r"\s*Cost Center\s+\S+ \d\d\s+(BEAR DEN \S+)", ln)
        if m: well = m.group(1); continue
        s = ln.strip()
        if s in ("Capital", "Expense"): sect = s; continue
        if re.fullmatch(r"[A-Z][A-Z &/\-]+", s) and not s.startswith("CONFIDENTIAL"): cat = s; continue
        m = re.match(r"\s+(\d{2}\.\d{6})\s+(.+?)\s{2,}(\d\.\d{8})\s+(.*)$", ln)
        if m:
            rest = m.group(4).split()
            nums = [x for x in rest if re.fullmatch(NUM, x)]
            other = [x for x in rest if not re.fullmatch(NUM, x)]
            gross, net = num(nums[-2]), num(nums[-1])
            kind = (afe_desc.split("--")[-1].strip().split()[0] if afe_desc and "--" in afe_desc else ("FAC" if afe_desc and afe_desc.endswith("FAC") else ("" if not afe else "OTHER")))
            rows.append(dict(invoice=inv, op_month=opm, well=well, afe=afe or "", afe_type=kind if afe else "LOE", section=sect, category=cat,
                             account=m.group(1), desc=m.group(2).strip(), pct=float(m.group(3)), activity=" ".join(other),
                             gross=gross, net=net))
    s = sum(r["net"] for r in rows if r["invoice"] == inv)
    ties.append((inv, opm, total, round(s, 2), abs(s - total) < 0.02))
w = csv.DictWriter(open(os.path.join(H, "jib_lines.csv"), "w"), fieldnames=list(rows[0]))
w.writeheader(); w.writerows(rows)
if __name__ == "__main__":
    for x in ties: print("tie", x)
    import collections
    agg = collections.defaultdict(float)
    for r in rows:
        agg[(r["op_month"], r["well"], r["afe_type"])] += r["gross"]
    for k in sorted(agg, key=lambda k: (k[1], k[0])): print(k, round(agg[k]))
