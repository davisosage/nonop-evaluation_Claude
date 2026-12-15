"""What-if (Davis, Dec 14 2026): MEG Fund I sells the Denali / Arches WI delivering an 80% NRI and keeps a 7.5% ORRI
(87.5% lease NRI - 80%). Values (conservative curves, strip Dec 11 2026, model as built):
  - ORRI kept: ORRI decimal = WI x 7.5%; royalty math as the template's Minerals mode (revenue less taxes; bears its share of gas /
    NGL G&P per EOG's statements, Inputs C61 = 1; no oil transport, no LOE, no capex).
  - Promote: buyer pays 100% of the WI capex and LOE at an 80% NRI; what a buyer would pay = PV20 of the buyer's net cash flow at
    valuation (Dec 2026), i.e. the price that gives the buyer a 20% return. Also the max premium for a 20% IRR on the template's terms.
Run from toolkit/: python3 ../deals/eog-denali-arches/orri_split.py"""
import copy, sys, numpy as np
sys.path.insert(0, ".")
import engine as E
M = E.load_model("../deals/eog-denali-arches/EOG Denali Arches Powder River Non-Op Model.xlsx")
o, g = M["oil"], M["gas"]
NRI_SOLD = float(sys.argv[1]) if len(sys.argv) > 1 else 0.80   # NRI delivered to the buyer
ORRI = round(0.875 - NRI_SOLD, 4)                                  # ORRI kept = lease NRI 87.5% - NRI sold
t = np.arange(400)
pv = lambda cf, r: float((cf / (1 + r) ** ((t + 0.5) / 12)).sum())


def cash(wells, **kw):
    p = dict(M["glob"], **kw)
    return sum(E.well_cf(o, g, w, p, M["strip"], M["zones"]) for w in wells)


def report(label, cf):
    print(f"{label:44s} PV10 ${pv(cf, .10):>9,.0f}  PV20 ${pv(cf, .20):>9,.0f}  undiscounted ${cf.sum():>9,.0f}")
    return cf


keep = report("Keep the WI (87.5% NRI), 0% premium", cash(M["wells"], premium=0))
ow = []
for w in M["wells"]:
    w = copy.deepcopy(w); w["mnri"] = w["wi"] * ORRI; ow.append(w)
orri = report(f"ORRI kept ({ORRI:.1%} x WI; bears G&P)", cash(ow, minerals=True, price=0, price_mult=1, min_gp=1))
orri_free = report("  same ORRI if cost-free (no G&P)", cash(ow, minerals=True, price=0, price_mult=1, min_gp=0))
bw = []
for w in M["wells"]:
    w = copy.deepcopy(w); w["lease_nri"] = NRI_SOLD; bw.append(w)
buy = report(f"Buyer WI at {NRI_SOLD:.1%} NRI, 0% premium", cash(bw, premium=0))
r = E.run(M, o, g, wells=bw, premium=0)
mp = E.max_premium(M, o, g, wells=bw)
net = sum(w["wi"] * (w["drill"] + w["compl"] + w["fac"]) for w in bw)
print(f"NRI sold {NRI_SOLD:.1%}, ORRI kept {ORRI:.1%}"); print(f"Buyer at 0% premium: IRR {r['irr']:.1%}, MOIC {r['moic']:.2f}x; max premium for 20% IRR {mp:.1%} of ${net:,.0f} net capex = ${mp * net:,.0f} "
      "(paid at drilling)")
print(f"\nSell + keep ORRI: ORRI PV10 ${pv(orri, .10):,.0f} + promote (buyer PV20) ${pv(buy, .20):,.0f} = ${pv(orri, .10) + pv(buy, .20):,.0f}"
      f"   vs keep the WI: NPV10 ${pv(keep, .10):,.0f}")
for f in (0.8, 0.7):
    k_ = cash(M["wells"], premium=0, tc_mult=f); o_ = cash(ow, minerals=True, price=0, price_mult=1, min_gp=1, tc_mult=f)
    b_ = cash(bw, premium=0, tc_mult=f)
    print(f"Curve {f:.0%}: keep NPV10 ${pv(k_, .1):,.0f} | ORRI PV10 ${pv(o_, .1):,.0f} + promote PV20 ${max(pv(b_, .2), 0):,.0f} = ${pv(o_, .1) + max(pv(b_, .2), 0):,.0f}")
