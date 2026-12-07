"""Parse EnergyLink owner revenue statements (Oxy, Bison IV, Anschutz, Petro-Hunt, Kraken, Diamondback layouts; XTO's column layout in parse_xto) (pdftotext -layout) into line items."""
import re, sys, json, glob, os
MON = r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d\d)"
NUM = r"\(?-?[\d,]+\.\d+\)?"
def num(s): 
    s = s.replace(",", ""); neg = s.startswith("(")
    v = float(s.strip("()")); return -v if neg else v
PRODUCTS = {"OIL", "GAS", "LIQUID PRODUCTS", "PLANT CONDENSATE", "WITHHOLDING", "CONDENSATE", "PLANT PRODUCTS", "NGL", "NATURAL GAS LIQUIDS", "RESIDUE GAS", "PRODUCTS", "RESIDUE", "REVENUE", "UNPROCESSED GAS, FUEL, FLARE, L & U"}
def parse(path):
    if re.search(r"(?m)^\s*Production\s+Interest\s+Tax or", open(path).read()):   # XTO column layout
        return parse_xto(path)
    rows = []; prop = name = prod = None; last_main = None
    check = re.search(r"_([A-Z]?\d{5,12})_(\d{4}-\d\d)", path)
    for ln in open(path):
        m = re.match(r"\s*Property:\s+(\S+)\s+(.*?)(, State:.*)?$", ln.rstrip())
        if m: prop, name = m.group(1), re.sub(r",\s*SECTION:.*$", "", m.group(2).strip()); prod = None; continue
        s = ln.strip()
        if s in PRODUCTS: prod = s; continue
        if prop == "CHECK_ADJ":                                 # check-level withholding (no production month): non-revenue
            m = re.match(r"\s*([A-Z][A-Z /\-&\.]+?)\s{2,}(.*)$", ln.rstrip())
            if m and "TOTAL" not in m.group(1).upper():
                vals = [num(t) for t in re.findall(NUM, m.group(2))]
                if vals:
                    rows.append(dict(check=check.group(1), stmt=check.group(2), prop=prop, well=name, product=prod, kind="adj",
                                     label=m.group(1).strip(), month=None, value=None, oi=None, di=None, owner_value=vals[-1]))
            continue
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
def parse_xto(path):
    """XTO layout: one row per product with the property 8/8 and owner columns side by side; the severance tax sits on the
    product row (owner 'Taxes and Deductions'), each deduct (GAT gathering, PRO processing, TRN transportation, TRT treating)
    on its own row. Recorded as a main line plus a SEV tax line plus one line per deduct; CHECK_ADJ rows (FW backup
    withholding) are non-revenue."""
    rows = []; prop = name = prod = None
    check = re.search(r"_([A-Z]?\d{5,12})_(\d{4}-\d\d)", path)
    ck = dict(check=check.group(1), stmt=check.group(2))
    for ln in open(path):
        t = ln.rstrip()
        m = re.match(r"\s*(\S+)\s{2,}(.*?), State:", t)
        if m and not t.lstrip().startswith(("Production", "Date")):
            prop, name, prod = m.group(1), m.group(2).strip(), None; continue
        if t.strip().startswith("CHECK_ADJ"):
            prop, name, prod = "CHECK_ADJ", "CHECK ADJUSTMENTS", None; continue
        if t.strip() in PRODUCTS: prod = t.strip(); continue
        m = re.match(r"\s*" + MON + r"\s+(?:(WI|RI|ORRI|RY|OR|NPRI)\s+)?([A-Z]{2,4})\s+(.*)$", t)
        if not m or prop is None: continue
        mon = f"20{m.group(2)}-{['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'].index(m.group(1))+1:02d}"
        itype, code = m.group(3), m.group(4)
        vals = [num(x) for x in re.findall(NUM, m.group(5))]
        base = dict(ck, prop=prop, well=name, product=prod, month=mon)
        if itype:
            unproc = (prod or "").startswith("UNPROCESSED")
            oval, otd = vals[-3], vals[-2]                      # owner value, owner taxes (severance) on every product row
            oi, di = vals[0], vals[1]
            if unproc or len(vals) < 11:                        # fuel / flare / L&U, or a value-only prior-period adjustment
                rows.append(dict(base, kind="adj", label=itype + " " + code, value=vals[2] if len(vals) > 2 else None, oi=oi, di=di,
                                 owner_value=oval))
            else:
                if len(vals) == 12: _, _, btu, vol, price, val, td8, af8, ovol = vals[:9]
                else: _, _, vol, price, val, td8, af8, ovol = vals[:8]; btu = None
                rows.append(dict(base, kind="main", label=itype, btu=btu, vol=vol, price=price, value=val, oi=oi, di=di,
                                 owner_vol=ovol, owner_value=oval, after8=af8))
            rows.append(dict(base, kind="ded", label=code, value=None, oi=oi, di=di, owner_value=otd))
        else:
            rows.append(dict(base, kind="ded", label=code, value=None, oi=vals[0] if len(vals) > 1 else None,
                             di=vals[1] if len(vals) > 2 else None, owner_value=vals[-1]))
    return rows


def check_total(path):
    """The check's owner net value (EnergyLink 'Check Total' line, last number) or the header 'Check Amount'."""
    txt = open(path).read()
    m = re.findall(r"Check Total\s+(.*)", txt)
    if m:
        return num(re.findall(NUM, m[-1])[-1])
    m = re.search(r"Check Amount\s+(" + NUM + ")", txt)
    return num(m.group(1)) if m else None


def tie(folder):
    """Every check's parsed lines sum to its check total."""
    out = []
    for f in sorted(glob.glob(folder + "/*.txt")):
        rows = parse(f); tot = check_total(f)
        s = round(sum(r["owner_value"] or 0 for r in rows), 2)
        out.append((os.path.basename(f)[:60], tot, s, tot is not None and abs(s - tot) < 0.02))
    return out


if __name__ == "__main__":
    out = []
    for f in sorted(glob.glob(sys.argv[1] + "/*.txt")): out += parse(f)
    json.dump(out, open(sys.argv[2], "w"))
    print(len(out))
