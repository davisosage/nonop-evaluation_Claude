"""Parse EnergyLink owner revenue statements (Oxy, Bison IV, Anschutz, Petro-Hunt layouts) (pdftotext -layout) into line items."""
import re, sys, json, glob, os
MON = r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d\d)"
NUM = r"\(?-?[\d,]+\.\d+\)?"
def num(s): 
    s = s.replace(",", ""); neg = s.startswith("(")
    v = float(s.strip("()")); return -v if neg else v
PRODUCTS = {"OIL", "GAS", "LIQUID PRODUCTS", "PLANT CONDENSATE", "WITHHOLDING", "CONDENSATE", "PLANT PRODUCTS", "NGL", "NATURAL GAS LIQUIDS", "RESIDUE GAS", "PRODUCTS"}
def parse(path):
    rows = []; prop = name = prod = None; last_main = None
    check = re.search(r"_([A-Z]?\d{5,10})_(\d{4}-\d\d)", path)
    for ln in open(path):
        m = re.match(r"\s*Property:\s+(\S+)\s+(.*?)(, State:.*)?$", ln.rstrip())
        if m: prop, name = m.group(1), re.sub(r",\s*SECTION:.*$", "", m.group(2).strip()); prod = None; continue
        s = ln.strip()
        if s in PRODUCTS: prod = s; continue
        m = re.match(r"\s*([A-Za-z][A-Za-z/ \-&\.]+?)\s{2,}" + MON + r"\s+(.*)$", ln.rstrip())
        if not m or prop is None: continue
        label = m.group(1).strip(); mon = f"20{m.group(3)}-{['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'].index(m.group(2))+1:02d}"
        toks = re.findall(NUM, m.group(4))
        vals = [num(t) for t in toks]
        indent = len(ln) - len(ln.lstrip())
        if len(vals) >= 6 and re.search(r"INTEREST|ROYALTY|OWNER|^WB$|^RI$|^WI$|^ORRI$", label.upper()):   # interest line (reversals are negative)
            ov = vals[-1]
            if len(vals) == 8: btu, vol, price, val, oi, di, ovol = vals[:7]
            elif len(vals) == 7: btu = None; vol, price, val, oi, di, ovol = vals[:6]
            else: btu = None; vol, price, val, oi, di = vals[:5]; ovol = None
            r = dict(check=check.group(1), stmt=check.group(2), prop=prop, well=name, product=prod, kind="main", label=label, month=mon,
                     btu=btu, vol=vol, price=price, value=val, oi=oi, di=di, owner_vol=ovol, owner_value=ov)
            rows.append(r); last_main = r
        elif len(vals) >= 4:
            val, oi, di, ov = vals[-4:]
            rows.append(dict(check=check.group(1), stmt=check.group(2), prop=prop, well=name, product=prod, kind="ded", label=label, month=mon,
                             value=val, oi=oi, di=di, owner_value=ov))
    return rows
if __name__ == "__main__":
    out = []
    for f in sorted(glob.glob(sys.argv[1] + "/*.txt")): out += parse(f)
    json.dump(out, open(sys.argv[2], "w"))
    print(len(out))
