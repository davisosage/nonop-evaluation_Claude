"""Deal-specific edits to a copy of the Non-Op Evaluation Template for the three undeveloped Osage 2979 CO minerals deals.
    python3 fill_nonop.py <key> <template copy.xlsx> <purchase price $>
Run from toolkit/. Then: strip.py <model> ../prices/deck_2026-12-11_wti70.csv, recalc, write_model.py, recalc."""
import datetime as dt, os, sys, importlib.util
import openpyxl
D = dt.datetime
H = os.path.dirname(os.path.abspath(__file__))
def dd(dir_):
    s = importlib.util.spec_from_file_location("dd", os.path.join(H, "..", dir_, "deal_data.py")); m = importlib.util.module_from_spec(s); s.loader.exec_module(m); return m
EFF = ("Effective date / closing / month 0 = Jan 1, 2027 (Davis). Price deck: NYMEX strip of Dec 11, 2026 with WTI held at $70 "
       "once the strip reaches $70 (Dec-27 on), HH on the strip (Davis 12/14).")
DEALS = {
 "durdy": dict(dir="durdy-magnolia-35", seller="Durdy", op="Occidental (Oxy)", nma=0.167, roy=0.1667, acres=960,
   title="Durdy: Oxy Magnolia 35, 5 permitted 3-mile wells, 960-ac DSU (Sec 35-T1N-R65W pad, Weld Co CO), minerals",
   spud=D(2027, 4, 1), frac=D(2027, 8, 1), fs=D(2027, 10, 1), status="Permitted",
   timing="First production Oct 1, 2027 (Davis); spud Apr-27 and frac Aug-27 assumed.",
   wells=[("MAGNOLIA 35-1HZ", "05-123-53474", 15138, "Niobrara C", 0.10), ("MAGNOLIA 35-2HZ", "05-123-53475", 14234, "Niobrara A", 0.05),
          ("MAGNOLIA 35-3HZ", "05-123-53476", 15025, "Niobrara B", 0.10), ("MAGNOLIA 35-4HZ", "05-123-53477", 15082, "Niobrara C", 0.10),
          ("MAGNOLIA 35-5HZ", "05-123-53478", 15538, "Codell", 0.05)],
   wnote="Lateral = permit MD - TVD - 800 ft (Enverus permit lateral fields are partial); ~3-mile E-W laterals assumed across the 960-ac DSU. ",
   parents=("PARENTS (1-mile check, no date cutoff, plus the 5-mile list): Verdad Fawn 2734-13H / 14H (Nio C / B, Aug-23, ~9,800 ft, "
            "~2,050 lb/ft) run N-S through Secs 27/34 and cross the west third of the DSU; Dunamis Double J 35-11 pad (Nio B / C, "
            "May-23) heels sit on the DSU's south line; Verdad Rowe 01N-65W-26-8N (Nio B, 2015, 4,269 ft) ~0.3 mi north. "
            "Haircuts: Niobrara B / C 10% (same benches as the Fawn wells), Niobrara A and Codell 5%."),
   haircut_note="Per-well parent haircuts (Wells Q): Niobrara B / C 10% (Verdad Fawn 2023 laterals cross the west third of the DSU), Niobrara A / Codell 5%"),
 "kacha": dict(dir="kacha-mojack-ab27", seller="Kacha", op="Chevron", nma=0.37, roy=0.1875, acres=1280,
   title="Kacha: Chevron Mojack AB27, 12 DUCs, 1,280-ac DSU (T7N-R64W, Weld Co CO), minerals",
   spud=D(2025, 12, 20), frac=D(2027, 2, 1), fs=D(2027, 4, 1), status="DUC",
   timing="First production Apr 1, 2027 (Davis); drilled Dec-25, frac Feb-27 assumed.",
   wells=[("MOJACK AB27-615 + AB27-678", "05-123-53105 / 53113", 10164, "Niobrara C", 0), ("MOJACK AB27-622 + AB27-685", "05-123-53117 / 53115", 10211, "Niobrara B", 0),
          ("MOJACK AB27-627", "05-123-53127", 10068, "Niobrara C", 0), ("MOJACK AB27-635", "05-123-53110", 10295, "Niobrara C", 0),
          ("MOJACK AB27-641", "05-123-53109", 10130, "Niobrara C", 0.05), ("MOJACK AB27-646", "05-123-53116", 10218, "Niobrara B", 0.025),
          ("MOJACK AB27-654", "05-123-53123", 10262, "Niobrara C", 0.05), ("MOJACK AB27-659", "05-123-53119", 10245, "Niobrara B", 0.025),
          ("MOJACK AB27-665", "05-123-53125", 10253, "Niobrara C", 0.05), ("MOJACK AB27-673", "05-123-53128", 10238, "Niobrara A", 0),
          ],
   double=2,   # first two rows carry two wells each (template holds 10): 615 + 678 (Nio C), 622 + 685 (Nio B), NRI x 2, average lateral
   wnote="",
   parents=("PARENTS (1.2-mile check, no date cutoff): Chevron Richter USX AB27-65HN (Nio C, Nov-11, 3,713 ft, ~1,090 lb/ft, still "
            "producing) runs E-W inside the DSU at ~40.545 N beside the middle wells over ~1/3 of their laterals; Cecil 31-26H (Nio B, "
            "2011, 4,163 ft) crosses the east end N-S; the Mojack 28HN wells (2015-17) sit at the heels and the Richter 34 pad (2014) "
            "south of the DSU. Haircuts: 641 / 654 / 665 (Nio C) 5%, 646 / 659 (Nio B) 2.5%, others 0%."),
   haircut_note="Per-well parent haircuts (Wells Q): Nio C 641 / 654 / 665 5%, Nio B 646 / 659 2.5% (2011 Richter USX AB27-65HN inside the DSU)"),
 "vera": dict(dir="vera-sharlene-cartwright", seller="Vera Sharlene", op="Bison", nma=0.7125, roy=None, acres=None, nri=0.00007423,
   title="Vera Sharlene: Bison Cartwright 5-61 24-1-5 to 24-1-10, 6 producing 3-mile wells (Weld Co CO), minerals",
   spud=D(2026, 1, 17), frac=D(2026, 4, 23), fs=D(2026, 7, 1), status="Producing",
   timing="First production Jul-26 (Enverus); month 0 (Jan-27) is producing month 7. Only 3 months of history, so run as type-curve wells.",
   wells=[("CARTWRIGHT 5-61 24-1-5", "05-123-53238", 15545, "Niobrara B", 0), ("CARTWRIGHT 5-61 24-1-6", "05-123-53239", 15609, "Niobrara C", 0),
          ("CARTWRIGHT 5-61 24-1-7", "05-123-53240", 15700, "Niobrara B", 0.05), ("CARTWRIGHT 5-61 24-1-8", "05-123-53241", 16054, "Niobrara C", 0.05),
          ("CARTWRIGHT 5-61 24-1-9", "05-123-53242", 15338, "Niobrara B", 0), ("CARTWRIGHT 5-61 24-1-10", "05-123-53243", 15706, "Niobrara C", 0)],
   wnote="In pay: Bison IV stubs (checks 220083 / 221983 / 223955) pay RI 0.00007423 on these 6 wells; 24-24-2 / 24-24-4 / 24-19-3 run south into another unit and are not paid. ",
   parents=("PARENTS (1.5-mile check, no date cutoff): Bison Pronghorn K-O-12HNB (Nio B, Sep-14, 4,346 ft, inactive) runs N-S inside the "
            "unit at ~-104.156 between 24-1-7 and 24-1-8 over ~1/4 of their laterals. Haircuts 5% on 24-1-7 / 24-1-8, 0% others. "
            "The SM Grotheer 5-61 pads (2023) are ~0.9-1.5 mi west."),
   haircut_note="Per-well parent haircuts (Wells Q): 24-1-7 / 24-1-8 5% (2014 Pronghorn K-O-12HNB inside the unit), others 0%",
   overrides={"E41": -0.55, "E42": 0, "E43": -0.56, "E44": 0.195, "E45": 120, "E46": 0.30, "E50": 0.0615, "E51": 0.0615, "C61": 0},
   override_note=("Realized terms from the Bison IV stubs (Sep-26 production, 24-1-5: 22,983 bbl sold vs Enverus 23,026): oil $96.76 vs EIA WTI "
                  "$97.31 (-$0.55), no transport; residue 25,134 / 31,231 wellhead Mcf = 19.5% shrink at $2.39 (-$0.56 to HH); NGL "
                  "120 bbl/MMcf at $0.70/gal (30% of WTI); no G&P charged to the royalty (C61 = 0); taxes 6.15% (ad valorem 5%, "
                  "severance 1%, conservation 0.15%).")),
 "beets": dict(dir="beets-padilla-windflower", seller="Beets & Padilla", op="Occidental (Oxy)", nma=1.186851, roy=0.18, acres=1920,
   title="Beets & Padilla: Oxy Windflower South, 9 wells (permits in process), 3-mile laterals, Secs 34-36-T8N-R65W (1,920-ac DSU, Weld Co CO), minerals",
   spud=D(2028, 1, 1), frac=D(2028, 5, 1), fs=D(2028, 7, 1), status="Permits in process",
   timing="First production Jul 1, 2028 (Davis); spud Jan-28 and frac May-28 assumed.",
   wells=[(f"WINDFLOWER SOUTH {k + 1} (assumed)", "", 15000, z, (0.025 if k < 2 else 0)) for k, z in enumerate(
          ["Niobrara A", "Codell", "Niobrara B", "Niobrara C", "Niobrara A", "Niobrara C", "Codell", "Niobrara B", "Niobrara C"])],
   wnote="Not in Enverus yet (permits in process): names, landing zones (2 Nio A, 2 Nio B, 3 Nio C, 2 Codell) and 15,000-ft laterals ASSUMED. ",
   parents=("PARENTS (2-mile check, no date cutoff): no horizontal producer inside the DSU or within ~1.1 mi of its centroid. Prairie "
            "Operating's Elder pad (Nio A/B/C + Codell, 2020-22 and May-26) runs N-S in Sec 2-T7N with toes on the DSU's south line; "
            "the Rusch (2025) and Dotsero (2022) pads sit 1.6-1.9 mi SW / SE. Haircut 2.5% on the two southern wells, 0% others."),
   haircut_note="Per-well parent haircuts (Wells Q): 2.5% on the two southern wells (Prairie Elder toes on the south line), 0% others"),
}
key, f, price = sys.argv[1], sys.argv[2], float(sys.argv[3])
c = DEALS[key]; m = dd(c["dir"])
NRI = c.get("nri") or round(c["nma"] / c["acres"] * c["roy"], 12)
wells = c["wells"] + c.get("extra_wells", [])
wb = openpyxl.load_workbook(f)
W = wb["Wells"]
cap = 10
if len(wells) > cap:
    raise SystemExit(f"{len(wells)} wells > template's 10")
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX": W[f"{col}{r}"] = None
    W[f"R{r}"] = 1; W[f"Q{r}"] = "=Inputs!$C$12"
UNIT = (f"{c['seller']}: {c['nma']} NMA (Davis's table); paid RI {NRI} per the check stubs = {NRI * 100:.6f}% NRI." if c.get("nri") else f"{c['seller']}: {c['nma']} NMA in the {c['acres']:,}-ac DSU at a {c['roy']:.2%} royalty -> NRI {c['nma']} / {c['acres']} x "
        f"{c['roy']:.2%} = {NRI * 100:.6f}% (Davis's table).")
for k, (nm, api, lat, zone, hc) in enumerate(wells):
    r = 7 + k
    dbl = k < c.get("double", 0)
    vals = dict(C=nm, D=api or None, E=lat, F=0, G=1 - (c["roy"] or 0.1875), I=0, J=0, K=0, N=c["spud"], O=c["frac"], P=c["fs"], Q=hc, R=1,
                S=c["status"], T=(("TWO WELLS ON ONE ROW (template holds 10 wells): mineral NRI x 2, average lateral. " if dbl else "")
                                  + f"{c['wnote']}{UNIT} {c['timing']} Parent haircut {hc:.1%}."), U=NRI * (2 if dbl else 1), X=zone)
    for col, v in vals.items(): W[f"{col}{r}"] = v
    for col in "NOP": W[f"{col}{r}"].number_format = "mmm-yy"
I = wb["Inputs"]
I["B2"] = c["title"] + ": Minerals Model Inputs"
I["C18"] = "Minerals"; I["C19"] = "DJ (CO)"
I["B3"] = ("Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the seller or the operator. "
           "ASSUMPTION = added by Osage Manka, not from the seller or Enverus.")
wb["Summary"]["F14"] = "Mid-month from Jan 2027 (month 0)"
I["C20"] = price
I["D20"] = "Max purchase price for a 20% IRR on the deck (no asking price given); paid at closing Jan-27"
I["C21"] = D(2027, 1, 1); I["D21"] = "Closing = effective date Jan 1, 2027 (Davis)"
I["C37"] = D(2027, 1, 1); I["D37"] = "Month 0 = Jan 2027 (effective date, Davis)"
I["D12"] = c["haircut_note"]
for cell, v in c.get("overrides", {}).items():
    I[cell] = v
    I["D" + cell[1:]] = c["override_note"][:250] if cell in ("E41", "C61") else "Bison IV stub (Sep-26)"
S = wb["Summary"]
S["B2"] = c["title"] + ": Buy or Not"
S["B78"] = f"Confirm with the seller ({c['seller']}) and {c['op']}"
S["B3"] = (f"Mineral / royalty interest: {UNIT} {len(wells)} {c['op']} wells. Minerals: no capex or LOE; revenue at the mineral NRI "
           f"less production taxes and the royalty's share of gas G&P (DJ basin defaults, statement-calibrated). {EFF} {c['timing']} "
           "Inputs C20 = the max purchase price for a 20% IRR on that deck.")
notes = ["- Asking price: none given; C20 = max purchase price for a 20% IRR",
         (f"- Interest: RI {NRI} from the check stubs ({c['nma']} NMA in Davis's table)" if c.get("nri") else f"- Interest: {c['nma']} NMA / {c['acres']:,} ac x {c['roy']:.2%} (Davis's table); confirm with the division order / pooling order"),
         f"- Timing: {c['timing']}", "- " + c["parents"][:230], "- Deck: strip 12/11/26, WTI held at $70 from Dec-27; HH strip"]
for k in range(8): S[f"B{79 + k}"] = notes[k] if k < len(notes) else None
T = wb["TypeCurve"]
z1 = list(m.ZONES)[0]
T["B2"] = f"{z1} Type Curve per 10,000 ft lateral (zone 1; gross 8/8; oil bbl/month, gas Mcf/month)"
T["B3"] = (f"Enverus offsets: Niobrara A/B/C and Codell horizontals, lateral midpoint within 5 mi of the DSU centroid {m.MAP['centroid']} "
           "(10 mi where a zone has under 6), first production 2020-01 to 2025-09, lateral >= 5,000 ft, >= 1,100 lb/ft. "
           + ("3-mile deal wells: curves fitted at 15,000 ft (2-mile offsets moved up on the lateral rule), then moved to the 10,000 ft basis. " if getattr(m, "MODEL_LATERAL", None) else "")
           + "Other zones on 'Zone Curves'. " + c["parents"])
if c["fs"] < D(2027, 1, 1):      # wells already producing at month 0: row 6's producing flag treats the prior month as on
    for k in range(10):
        ws = wb[f"CF W{k + 1}"]
        ws["T6"] = "=IF(OR(D6<1,D6>360),0,IF(D6=1,1,IF(OR(D6<=24,S6>0),1,0)))"
for sh in ("Comps", "5mi vs 10mi", "Comps 5mi"):
    if sh in wb.sheetnames: del wb[sh]
wb.save(f)
print(key, "filled;", len(wells), "wells; NRI", NRI)
