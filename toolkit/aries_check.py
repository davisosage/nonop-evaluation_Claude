"""Checks the ARIES forecast lines written by aries_export.py against the model's monthly forecast (FORECAST_MO):
integrates each line set month by month (secant-effective declines) and prints month 1, 12-month, 60-month and life differences.

    python3 aries_check.py ../deals/<slug>
"""
import csv, math, os, sys
import numpy as np


def rate_chain(lines):
    fns, tt, qprev = [], 0.0, None
    for ex in lines:
        p = ex.split(); qi = qprev if p[0] == "X" else float(p[0]); dur = float(p[3]); meth = p[5]; de = float(p[6]) / 100
        if meth == "EXP":
            d = -math.log(1 - de); f = (lambda qi, d: lambda x: qi * math.exp(-d * x))(qi, d)
        else:
            b = float(meth[2:]); dn = ((1 - de) ** (-b) - 1) / b
            f = (lambda qi, b, dn: lambda x: qi * (1 + b * dn * x) ** (-1 / b))(qi, b, dn)
        fns.append((tt, tt + dur, f)); qprev = f(dur); tt += dur

    def rate(x):
        for a, bb, f in fns:
            if x < bb:
                return f(x - a)
        return 0.0
    return rate


def monthly(lines, n):
    r = rate_chain(lines); out = np.zeros(n)
    for i in range(n):
        xs = np.linspace(i / 12, (i + 1) / 12, 21)
        out[i] = np.trapezoid([r(x) for x in xs], xs) * 12
    return out


def main(deal_dir):
    d = os.path.join(deal_dir, "aries")
    E = list(csv.DictReader(open(os.path.join(d, "AC_ECONOMIC.csv"))))
    FM = list(csv.DictReader(open(os.path.join(d, "FORECAST_MO.csv"))))
    worst = 0.0
    for api in dict.fromkeys(r["PROPNUM"] for r in FM):
        fm = [r for r in FM if r["PROPNUM"] == api]; n = len(fm)
        for prod in ("OIL", "GAS"):
            lines, on = [], False
            for r in E:
                if r["PROPNUM"] != api or r["SECTION"] != "2":
                    continue
                if r["KEYWORD"] == prod:
                    on = True; lines.append(r["EXPRESSION"]); continue
                if r["KEYWORD"] == '"' and on:
                    lines.append(r["EXPRESSION"]); continue
                on = False
            v = monthly(lines, n); m = np.array([float(r[prod]) for r in fm])
            life = v.sum() / m.sum() - 1; worst = max(worst, abs(life))
            print(f"{api} {prod}: month 1 {v[0]:,.0f} vs {m[0]:,.0f} | 12 mo {v[:12].sum() / m[:12].sum() - 1:+.2%} | "
                  f"60 mo {v[:60].sum() / m[:60].sum() - 1:+.2%} | to the economic limit ({n} mo) {life:+.2%}")
    print("ARIES lines tie to the model" if worst < 0.005 else f"CHECK: worst life difference {worst:.2%}")


if __name__ == "__main__":
    main(sys.argv[1])
