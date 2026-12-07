"""Realized pricing terms for the Nelson / Carson wells (deal 01_04_NELSON), from Oxy (Anadarko E&P Onshore) revenue statements
to OMEF III, checks 2156942 (Jul 2026) to 2217801 (Nov 2026), production months Jul-Sep 2026 (revenue_statements/; parsed by
revenue_statements/parse_oxy.py, every check ties to its Check Total). Benchmarks: EIA monthly WTI Cushing spot Jul / Aug / Sep 2026
$80.46 / $83.90 / $97.31, Henry Hub $2.89 / $2.78 / $2.95.

What the statements show (owner level, royalty / NPRI / ORRI interests):
  Owner decimals equal Davis's list for every well (e.g. Nelson 35-19HZ 0.01384278). Statement volumes equal Enverus volumes.
  NELSON oil: $84.70/bbl vs WTI $87.08 (-$2.38); no transportation charged to the royalty; severance / ad valorem 13.36%.
  NELSON gas: sold as wet gas (1.35 BTU), $3.23/Mcf vs HH $2.87 (+$0.36), no separate NGL or condensate; processing fee 25.27%
     of value charged to the royalty; no tax withheld on gas.
  CARSON oil: -$2.28 to WTI, tax 10.13%. Gas: residue is 83% of the wellhead (Enverus) volume, $2.33/Mcf vs HH (-$0.55),
     gathering + processing 53.9% of residue value; NGL 131.3 bbl per MMcf of residue at 34.8% of WTI (1.0% fee, 9.9% tax);
     plant condensate 8.8 bbl/MMcf at 66.6% of WTI (11.3% fee, 10.1% tax).

The PDP engine applies one tax rate to all revenue and no deducts to royalty interests, so each well's terms are expressed in
its own parameters (Wells p_* columns) to give the same net revenue per wellhead bbl / Mcf:
  Nelson: tax 13.36%; gas (1 - shrink) x (HH + 0.36) x (1 - 13.36%) = 74.73% x (HH + 0.36)  ->  shrink 13.75%, gas diff +$0.36,
          NGL yield 0 (liquids are in the wet-gas price).
  Carson: tax 10.13%; gas 83% x 46.1% x (HH - 0.55) -> shrink 57.42%, diff -$0.55; NGL + condensate -> 120.6 bbl/MMcf at 34.8% WTI.
"""
NELSON = dict(odiff=-2.38, gdiff=0.36, shrink=0.1375, ngly=0.0, nglp=0.30, tax1=0.1336, tax2=0.1336)
CARSON = dict(odiff=-2.28, gdiff=-0.55, shrink=0.5742, ngly=120.6, nglp=0.348, tax1=0.1013, tax2=0.1013)
NELSON_APIS = ["0512351242", "0512351243", "0512351244", "0512351246", "0512351249", "0512351250", "0512351251", "0512351252",
               "0512351253", "0512351254"]          # Nelson 35-19, -8, -13, -16, -5, -17, -2, -15, -11, -3
CARSON_APIS = ["0512348110", "0512348121"]          # Carson 1-4HZ, 1-2HZ
REALIZED = {**{a: NELSON for a in NELSON_APIS}, **{a: CARSON for a in CARSON_APIS}}
