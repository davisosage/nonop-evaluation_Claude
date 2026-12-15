"""Fills a copy of the Non-Op Evaluation Template (Minerals) for the undeveloped OMEF III deals.
    python3 fill_nonop.py <key> <template copy.xlsx> <purchase price $>     (run from toolkit/)
More than 10 wells: wells of the same zone and similar lateral share a row (mineral NRI x count, average lateral)."""
import datetime as dt, os, sys, importlib.util
import openpyxl
D = dt.datetime
H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H)
import nonop_subjects as N
OXY = ({"E41": -2.82, "E42": 0}, "Oxy (Anadarko E&P) stubs, Sep-26 production: oil $94.49 vs EIA WTI $97.31 (-$2.82); transportation is shown but not charged to the royalty.")
BISON = ({"E41": -2.89, "E42": 0, "E47": 2.44, "E50": 0.0493, "E51": 0.0493}, "Bison IV stubs to OMEF III (Benelli 7-60, Sep-26): oil $95.69 vs WTI $97.31 less gathering + transport $1.27/bbl (-$2.89 net); gas gathering $2.44/Mcf charged to the royalty; taxes 4.93% (AV 3.0%, severance 1.0%, CO production 0.78%, conservation 0.15%).")
DEALS = {
 "parsnip": dict(dir="huett-parsnip", S=N.PARSNIP, nri=1.465 / 1280 * 0.125, op="Oxy", seller="Huett",
    title="Huett: Oxy Parsnip Fed 20-1 to 20-11HZ, 11 DUCs (Weld Co CO), minerals",
    nri_note="Interest: 1.465 NMA x 12.5% (Davis's table) / 1,280-ac DSU ASSUMED (the file has no NRI for Parsnip; 11 wells ~2.2 mi long x 0.9 mi wide) = {pct}.",
    spud=D(2026, 10, 1), frac=D(2027, 4, 1), fs=D(2027, 7, 1), status="DUC", ovr=OXY,
    timing="First production Jul 1, 2027 (OMEF III property file); drilled Oct-26, frac Apr-27 assumed."),
 "mountainview": dict(dir="steinbock-mountain-view", S=N.MOUNTAINVIEW, nri=0.0000396909, op="Chevron", seller="Steinbock",
    title="Steinbock: Chevron Mountain View 01N-24N, 24 wells (12 DUC/drilling, 12 permitted), Weld Co CO, minerals",
    nri_note="Interest: NRI {pct} per the OMEF III property file (1.2885 NMA x 12.5% in Davis's table).",
    spud=D(2026, 10, 1), frac=D(2027, 4, 1), fs=D(2027, 7, 1), status="DUC / permitted", ovr=({}, ""),
    timing="First production Jul 1, 2027 for all 24 (property file); 01N-11N spud Oct-26, 12N-24N assumed drilled with them."),
 "ruh": dict(dir="omef2-ruh-state", S=N.RUH, nri=0.0000288867, op="Verdad", seller="OMEF II Minerals",
    title="OMEF II Minerals: Verdad Ruh State 11-12-7, 8 DUCs (Weld Co CO), minerals",
    nri_note="Interest: NRI {pct} per the property file (0.3 NMA x 12.5% / ~1,300 ac). Wells 2HB / 4HB / 5HC land in Niobrara A (only 4 Nio A offsets, none with 24 months): priced on the Niobrara B curve.",
    spud=D(2026, 3, 30), frac=D(2027, 7, 1), fs=D(2027, 10, 1), status="DUC", ovr=({}, ""),
    timing="First production Oct 1, 2027 (Davis 12/14); still DUCs in Enverus (spud Jan-25 / Mar-26)."),
 "acacia": dict(dir="omef2-acacia", S=N.ACACIA, nri=0.0000104180859, op="Oxy", seller="OMEF II Minerals",
    title="OMEF II Minerals: Oxy Acacia 17-1 to 17-8HZ (permitted) + 17-14HZ (producing), Weld Co CO, minerals",
    nri_note="Interest: NRI {pct} on the 8 permits and 0.002226% on 17-14HZ per the property file (0.13 NMA x 20% in Davis's table). No Codell offsets within 10 mi: 17-3 / 17-6 / 17-7HZ (Codell) priced on the Niobrara B curve.",
    spud=D(2027, 7, 1), frac=D(2027, 10, 1), fs=D(2028, 1, 1), status="Permitted", ovr=OXY,
    timing="First production Jan 1, 2028 for the 8 permits (Davis 12/14); 17-14HZ has produced since Jun-25 (month 0 picks it up at producing month 20)."),
 "blacktip": dict(dir="beckman-blacktip", S=N.BLACKTIP, nri=0.000428296095, op="Bison", seller="Beckman Johnston",
    title="Beckman Johnston: Bison Blacktip / Blacktip 4.0, 16 wells (permits in process), T7N-R63W Secs 1, 2, 11-14, 24, minerals",
    nri_note="Interest: NRI {pct} on all 16 wells (Davis 12/14; property file). Wells not in Enverus: 8 x 15,000 ft and 8 x 20,000 ft per the file; landing zones and positions ASSUMED, so every well runs on one modern-design Niobrara curve (Bison 2025 wells around the unit + 2018-19 long-history wells).",
    spud=D(2028, 7, 1), frac=D(2028, 10, 1), fs=D(2029, 1, 1), status="Permits in process", ovr=BISON,
    timing="First production Jan 1, 2029 (property file); spud Jul-28 / frac Oct-28 assumed."),
}
HC = {   # parent / neighbor haircuts (1.5 mi Enverus check from the DSU centroid, first production from 2000, all intervals, 12/14/26)
 "parsnip": (dict({a: 0.025 for a in N.PARSNIP}, **{"0512353356": 0.075, "0512353355": 0.075}),
    "Parents: 2017 Chevron Dittmer KE 20 (N-S, 9,800 ft) ~0.15 mi off every heel; 2017 Oxy Meese / Garfield 35 at the toes; 2018-21 Oxy Quarter Circle 24 heels at the north row; Bison Dittmer 01H-16H (Jan-25, E-W) 0.15-0.4 mi south of 20-10 / 20-11HZ. Haircut 2.5% all, 7.5% on 20-10 and 20-11HZ. The offsets are themselves infill."),
 "mountainview": ({a: 0.025 for a in N.MOUNTAINVIEW},
    "Parents: Chevron Spaur 10 pad (16 x ~4,000 ft Nio B / C / Codell, Jul-16) ~0.4 mi south of the 01N-18N line; 2017 Chevron SRC Williams (6,500 ft) ~0.25 mi north of the west end; 2022 Oxy Point Three 16 to the south. None inside the DSU. Haircut 2.5% on every well."),
 "ruh": ({a: 0.025 for a in N.RUH},
    "Parents: SM Ruh 6-62-11 B2 (four 9,400 ft Nio B / C, May-17) run N-S ~0.1 mi west of the heels; 2013 Greasewood 08-18H (P&A) and Dutch Lake 11-13H (short) to the south, Greasewood 4-8H east of the toes. Haircut 2.5% on every well."),
 "acacia": ({a: (0.10 if "17-2HZ" in v[0] or "17-4HZ" in v[0] else 0.05 if any(t in v[0] for t in ("17-1HZ", "17-3HZ", "17-5HZ")) else 0) for a, v in N.ACACIA.items() if "17-14" not in v[0]},
    "Parent: ACACIA 17-14HZ (Nio B, 10,541 ft, 1,504 lb/ft, first prod Jun-25) inside the DSU; 17-2HZ and 17-4HZ (Nio B, 0.05-0.1 mi either side) 10%, 17-1 / 17-3 / 17-5HZ 5%, the rest 0%. Verdad KBL 1930 (2021) and 1830 (2026) 0.7-1.2 mi west."),
 "blacktip": ({a: 0.025 for a in N.BLACKTIP},
    "Parents: Chevron Wahlert AC23 pad (4 x ~4,000 ft Nio B / C, Nov-13, now 2 P&A / 2 inactive) at the south edge of the assumed footprint (likely Sec 23, next to Secs 14 and 24); 2012 Carmichael 26 and Ball Ranch (short, inactive / P&A) ~1.4 mi out. Well positions are assumed, so haircut 2.5% on every well."),
}
EFF = "Effective date / closing / month 0 = Jan 1, 2027 (Davis). Deck: NYMEX strip 12/11/26, WTI held at $70 from Dec-27, HH strip (Davis 12/14)."
def rows_for(S):
    """Group wells (same zone, laterals within 1,500 ft) so that the count fits 10 rows."""
    w = sorted(S.items(), key=lambda kv: (kv[1][1], kv[1][6]))
    if len(w) <= 10: return [[x] for x in w]
    groups = [[x] for x in w]
    while len(groups) > 10:
        best = None
        for i in range(len(groups) - 1):
            a, b = groups[i], groups[i + 1]
            if a[0][1][1] != b[0][1][1]: continue
            spread = max(x[1][6] for x in a + b) - min(x[1][6] for x in a + b)
            key = (len(a) + len(b), spread)
            if spread <= 1500 and (best is None or key < best[0]): best = (key, i)
        if best is None: raise SystemExit("cannot fit wells into 10 rows")
        i = best[1]; groups[i:i + 2] = [groups[i] + groups[i + 1]]
    return groups
key, f, price = sys.argv[1], sys.argv[2], float(sys.argv[3])
c = DEALS[key]; NRI = c["nri"]; pct = f"{NRI * 100:.6f}%"
wb = openpyxl.load_workbook(f); W = wb["Wells"]
for k in range(10):
    r = 7 + k
    for col in "CDEFGIJKNOPSTUX": W[f"{col}{r}"] = None
    W[f"R{r}"] = 1; W[f"Q{r}"] = "=Inputs!$C$12"
groups = rows_for(c["S"])
for k, g in enumerate(groups):
    r = 7 + k; n = len(g)
    names = " + ".join(x[1][0] for x in g); lat = round(sum(x[1][6] for x in g) / n)
    nri = sum((0.00002226 if a == "0512352632" else NRI) for a, _ in g)
    fs = D(2025, 6, 1) if any(a == "0512352632" for a, _ in g) else c["fs"]
    sp = D(2024, 12, 14) if fs < D(2026, 1, 1) else c["spud"]; fr = D(2025, 4, 28) if fs < D(2026, 1, 1) else c["frac"]
    if key == "blacktip" and lat >= 19000:
        c = dict(c, timing=c["timing"] + " 20,000 ft (4-mile) wells at 0.85 x the linear-scaled curve (Davis's EOG Denali convention, Dec 2026): no 4-mile DJ history to prove linear scaling.")
    note = ((f"{n} WELLS ON ONE ROW (template holds 10): mineral NRI x {n}, average lateral. " if n > 1 else "") + c["nri_note"].format(pct=pct)
            + " " + c["timing"])
    vals = dict(C=names[:120], D=(g[0][0] if g[0][0][:2] == "05" and n == 1 else None), E=lat, F=0, G=0.8, I=0, J=0, K=0, N=sp, O=fr, P=fs,
                Q=round(sum(HC[key][0].get(a, 0) for a, _ in g) / n, 4), R=(0.85 if key == "blacktip" and lat >= 19000 else 1), S=("Producing" if fs < D(2026, 1, 1) else c["status"]), T=note[:1000], U=nri, X=(None if key == "blacktip" else g[0][1][1]))
    for col, v in vals.items(): W[f"{col}{r}"] = v
    for col in "NOP": W[f"{col}{r}"].number_format = "mmm-yy"
I = wb["Inputs"]
I["B2"] = c["title"] + ": Minerals Model Inputs"
I["B3"] = "Blue = hard-coded input. Black = formula. Yellow = key assumption to confirm with the operator. ASSUMPTION = added by Osage Manka."
I["C18"] = "Minerals"; I["C19"] = "DJ (CO)"; I["C20"] = price
I["D20"] = "Max purchase price for a 20% IRR on the deck (valuation of an interest OMEF III already holds)"
I["C21"] = D(2027, 1, 1); I["D21"] = "Effective date Jan 1, 2027 (Davis)"; I["C37"] = D(2027, 1, 1); I["D37"] = "Month 0 = Jan 2027"
I["D12"] = ("Fund default 0%; per-well haircuts in Wells Q. " + HC[key][1])[:255]
ov, on = c["ovr"]
for cell, v in ov.items():
    I[cell] = v; I["D" + cell[1:]] = (on[:250] if cell == "E41" else "Stub-derived (see E41 note)")
S = wb["Summary"]
S["B2"] = c["title"] + ": Valuation"; S["B78"] = f"Confirm with {c['op']} division orders"; S["F14"] = "Mid-month from Jan 2027 (month 0)"
S["B3"] = (f"{c['nri_note'].format(pct=pct)} {len(c['S'])} {c['op']} wells. Minerals: no capex or LOE; revenue at the NRI less production taxes "
           f"and the royalty's share of gas G&P. {EFF} {c['timing']}")
notes = ["- " + HC[key][1][:250], "- Price (C20) = max price for a 20% IRR (no asking price; OMEF III holding)", "- " + c["timing"][:200], "- " + EFF[:200]]
for k in range(8): S[f"B{79 + k}"] = notes[k] if k < len(notes) else None
spec = importlib.util.spec_from_file_location("dd", os.path.join(os.path.dirname(H), c["dir"], "deal_data.py")); m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
fpf = {"ruh": "2017-01", "blacktip": "2017-01"}.get(key, "2020-01")
T = wb["TypeCurve"]; z1 = list(m.ZONES)[0] if getattr(m, "ZONES", None) else "Niobrara"
T["B2"] = f"{z1} Type Curve per 10,000 ft lateral (zone 1; gross 8/8; oil bbl/month, gas Mcf/month)"
T["B3"] = (f"Enverus offsets: Niobrara A/B/C and Codell horizontals, lateral midpoint within 5 mi of the DSU centroid {m.MAP['centroid']} "
           f"(10 mi where a zone has under 6), first production {fpf} to 2025-09, lateral >= 5,000 ft, >= 1,100 lb/ft. "
           + ("Deal wells 15,000-20,000 ft: curves fitted at 15,000 ft, then moved to the 10,000 ft basis. " if getattr(m, "MODEL_LATERAL", None) else "")
           + "Other zones on 'Zone Curves'. " + HC[key][1])
if c["fs"] < D(2027, 1, 1) or any(a == "0512352632" for a in c["S"]):
    for k in range(10):
        wb[f"CF W{k + 1}"]["T6"] = "=IF(OR(D6<1,D6>360),0,IF(D6=1,1,IF(OR(D6<=24,S6>0),1,0)))"
for sh in ("Comps", "5mi vs 10mi", "Comps 5mi"):
    if sh in wb.sheetnames: del wb[sh]
wb.save(f); print(key, len(c["S"]), "wells on", len(groups), "rows")
